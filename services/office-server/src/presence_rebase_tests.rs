use serde_json::{Value, json};

use crate::mutations;
use crate::presence_rebase;
use crate::protocol::{Changeset, Mutation, PROTOCOL_VERSION, Segment};

fn key(value: &str) -> Segment {
    Segment::Key(value.into())
}

fn id(value: &str) -> Segment {
    Segment::Id(value.into())
}

fn paragraph() -> Value {
    json!({"id":"paragraph", "type":"paragraph", "runs":[{"id":"run", "text":"A😀B"}]})
}

fn table() -> Value {
    json!({"id":"table", "type":"table", "runs":[], "metadata":{"table":{"rows":[
        {"id":"row", "cells":[{"id":"cell", "blocks":[paragraph()], "style":{}}]}
    ]}}})
}

fn point() -> Value {
    json!({"blockId":"table", "row":0, "col":0, "cellBlockId":"paragraph", "offset":3})
}

fn presence(point: &Value) -> Value {
    json!({"version":1, "revision":1, "position":{"kind":"document", "location":{
        "kind":"body", "selection":{"anchor":point, "focus":point}
    }}})
}

fn apply(before: &Value, value: &mut Value, changes: Vec<Mutation>) -> Value {
    let mut after = before.clone();
    for mutation in &changes {
        mutations::apply(&mut after, mutation).expect("the confirmed mutation has a live author");
    }
    let change = Changeset {
        protocol_version: PROTOCOL_VERSION,
        unit_id: "doc".into(),
        client_id: "remote".into(),
        transaction_id: "change".into(),
        user_id: "alice".into(),
        base_server_revision: 1,
        server_revision: 2,
        mutations: changes,
        timestamp: 0,
        label: None,
    };
    presence_rebase::advance(value, &change, before, &after);
    after
}

#[test]
fn table_caret_follows_the_stable_row_and_utf16_text() {
    let before = json!({"blocks":[table()]});
    let mut value = presence(&point());
    apply(
        &before,
        &mut value,
        vec![
            Mutation::Insert {
                path: vec![
                    key("blocks"),
                    id("table"),
                    key("metadata"),
                    key("table"),
                    key("rows"),
                ],
                before_id: Some("row".into()),
                value: json!({"id":"added", "cells":[]}),
            },
            Mutation::Text {
                path: vec![
                    key("blocks"),
                    id("table"),
                    key("metadata"),
                    key("table"),
                    key("rows"),
                    id("row"),
                    key("cells"),
                    id("cell"),
                    key("blocks"),
                    id("paragraph"),
                    key("runs"),
                    id("run"),
                    key("text"),
                ],
                offset: 0,
                delete: 0,
                insert: "😃".into(),
            },
        ],
    );
    let moved = &value["position"]["location"]["selection"]["anchor"];
    assert_eq!(moved["row"], 1);
    assert_eq!(moved["offset"], 5);
    assert_eq!(moved["cellBlockId"], "paragraph");
    assert_eq!(value["revision"], 2);
}

#[test]
fn nested_container_move_changes_a_table_target_without_losing_its_text() {
    let before = json!({"blocks":[
        {"id":"quote", "type":"quote", "children":[paragraph()], "runs":[]}, table()
    ]});
    // Give the table a separate author so the source paragraph is unambiguous.
    let mut before = before;
    before["blocks"][1]["metadata"]["table"]["rows"][0]["cells"][0]["blocks"] = json!([]);
    let mut value = presence(&json!({"blockId":"paragraph", "offset":1}));
    apply(
        &before,
        &mut value,
        vec![Mutation::Move {
            from_path: Some(vec![key("blocks"), id("quote"), key("children")]),
            path: vec![
                key("blocks"),
                id("table"),
                key("metadata"),
                key("table"),
                key("rows"),
                id("row"),
                key("cells"),
                id("cell"),
                key("blocks"),
            ],
            id: "paragraph".into(),
            before_id: None,
            next_id: None,
        }],
    );
    let moved = &value["position"]["location"]["selection"]["anchor"];
    assert_eq!(moved["blockId"], "table");
    assert_eq!(moved["cellBlockId"], "paragraph");
    assert_eq!(moved["row"], 0);
    assert_eq!(moved["offset"], 1);
}

#[test]
fn deleting_a_table_author_drops_its_caret_at_the_confirmed_revision() {
    let before = json!({"blocks":[table()]});
    let mut value = presence(&point());
    apply(
        &before,
        &mut value,
        vec![Mutation::Remove {
            path: vec![key("blocks"), id("table")],
            next_id: None,
        }],
    );
    assert!(
        value.get("position").is_none(),
        "the deleted table has no live text target"
    );
    assert_eq!(value["revision"], 2);
}

#[test]
fn columns_and_stored_story_hosts_preserve_their_owners() {
    let column = json!({"id":"group", "type":"columns", "runs":[], "columns":{"columns":[
        {"id":"left", "blocks":[paragraph()]}, {"id":"right", "blocks":[]}
    ]}});
    let before =
        json!({"sectionHeaderFooters":{"first":{"storyContent":{"header":{"blocks":[column]}}}}});
    let host = json!({"kind":"story", "sectionId":"first", "story":"header"});
    let mut value =
        presence(&json!({"blockId":"paragraph", "offset":3, "bidiAffinity":"trailing"}));
    value["position"]["location"]["host"] = host.clone();
    value["position"]["location"]["stored"] = json!(true);
    apply(
        &before,
        &mut value,
        vec![Mutation::Text {
            path: vec![
                key("sectionHeaderFooters"),
                key("first"),
                key("storyContent"),
                key("header"),
                key("blocks"),
                id("group"),
                key("columns"),
                key("columns"),
                id("left"),
                key("blocks"),
                id("paragraph"),
                key("runs"),
                id("run"),
                key("text"),
            ],
            offset: 0,
            delete: 0,
            insert: "C".into(),
        }],
    );
    let location = &value["position"]["location"];
    assert_eq!(location["host"], host);
    assert_eq!(location["stored"], true);
    assert_eq!(location["selection"]["anchor"]["offset"], 4);
    assert_eq!(location["selection"]["anchor"]["bidiAffinity"], "trailing");
}
