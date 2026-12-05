//! Store-level worksheet discussion tests with durable, rebased changesets.
use serde_json::json;

use super::{Fixture, grant, id, key, request};
use crate::{
    permissions::{Action, Scope},
    protocol::{CreateUnit, Mutation, PROTOCOL_VERSION},
};

const THREAD: &str = "sheet-thread:00000000-0000-0000-0000-000000000001";

#[test]
fn worksheet_threads_rebase_replies_and_check_the_relocated_scope() {
    let mut fixture = Fixture::new();
    let store = fixture.store();
    store
        .create_unit(
            "owner",
            CreateUnit {
                protocol_version: PROTOCOL_VERSION,
                unit_id: Some("book".into()),
                model: json!({"id":"book","kind":"workbook","sheets":[{"id":"sheet","cells":{}}]}),
            },
        )
        .expect("a workbook without comments can be created");
    store
        .set_grants(
            "book",
            "owner",
            0,
            vec![
                grant("can-read", Scope::Unit, vec![Action::View], false),
                grant(
                    "can-edit-a1",
                    Scope::Range {
                        sheet_id: "sheet".into(),
                        start_row: 0,
                        end_row: 0,
                        start_column: 0,
                        end_column: 0,
                    },
                    vec![Action::Edit],
                    false,
                ),
            ],
        )
        .expect("Alice has only the first cell's edit permission");
    let threads = vec![key("sheets"), id("sheet"), key("cellThreads")];
    let first = request(
        "first",
        0,
        vec![Mutation::Insert {
            path: threads.clone(),
            before_id: None,
            value: json!({"id":THREAD,"row":0,"col":0,"resolved":false,"root":{
            "id":"00000000-0000-0000-0000-000000000001","author":{"displayName":"Alice"},"text":"First"}}),
        }],
    );
    store
        .commit("book", "alice", first)
        .expect("the first insertion uses the new anchor for permission");
    let mut owner = threads;
    owner.push(id(THREAD));
    let mut replies = owner.clone();
    replies.push(key("replies"));
    let reply = |number: u8| Mutation::Insert {
        path: replies.clone(),
        before_id: None,
        value: json!({
            "id": format!("{{00000000-0000-0000-0000-{number:012}}}"),"author":{"displayName":"A writer"},"text":number.to_string(),
        }),
    };
    let mut remote = request("remote-reply", 1, vec![reply(2)]);
    remote.client_id = "owner-client".into();
    let mut local = request("alice-reply", 1, vec![reply(3)]);
    local.client_id = "alice-client".into();
    store
        .commit("book", "owner", remote)
        .expect("the second client adds a reply");
    store
        .commit("book", "alice", local)
        .expect("the first client rebases its concurrent reply");
    let mut row = owner;
    row.push(key("row"));
    store
        .commit(
            "book",
            "owner",
            request(
                "move",
                3,
                vec![Mutation::Set {
                    path: row,
                    value: json!(1),
                }],
            ),
        )
        .expect("the owner may relocate the discussion to the next row");
    assert!(
        store
            .commit("book", "alice", request("late-reply", 3, vec![reply(4)]))
            .is_err(),
        "initial access to the A1 anchor cannot authorize a rebased publication at A2"
    );
    fixture.reopen();
    let actual = fixture
        .store()
        .snapshot("book", "owner", None)
        .expect("reopen persisted workbook");
    assert_eq!(
        actual.revision, 4,
        "denied reply must not create a revision"
    );
    let thread = &actual.model["sheets"][0]["cellThreads"][0];
    assert_eq!(thread["row"], 1, "replies stay with the relocated thread");
    let replies = thread["replies"]
        .as_array()
        .expect("saved reply collection");
    assert_eq!(
        replies.len(),
        2,
        "both concurrent replies survive; the denied one is absent"
    );
    assert!(
        replies.iter().any(|reply| reply["text"] == "2")
            && replies.iter().any(|reply| reply["text"] == "3"),
        "the two reply payloads must be exact"
    );
}

#[test]
fn a_scoped_commenter_can_author_a_discussion_without_gaining_cell_edit() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store
        .create_unit(
            "owner",
            CreateUnit {
                protocol_version: PROTOCOL_VERSION,
                unit_id: Some("book".into()),
                model: json!({"id":"book","kind":"workbook","sheets":[{"id":"sheet","cells":{},
            "mergedRanges":[{"startRow":0,"endRow":0,"startCol":0,"endCol":1}]}]}),
            },
        )
        .expect("workbook with merged A1:B1");
    let scope = |end_column| Scope::Range {
        sheet_id: "sheet".into(),
        start_row: 0,
        end_row: 0,
        start_column: 0,
        end_column,
    };
    let grants = |end_column| {
        vec![
            grant("read", Scope::Unit, vec![Action::View], false),
            grant("comment", scope(end_column), vec![Action::Comment], false),
        ]
    };
    store
        .set_grants("book", "owner", 0, grants(0))
        .expect("A1 only");
    let collection = vec![key("sheets"), id("sheet"), key("cellThreads")];
    let owner = [collection.clone(), vec![id(THREAD)]].concat();
    let root_text = [owner.clone(), vec![key("root"), key("text")]].concat();
    let replies = [owner.clone(), vec![key("replies")]].concat();
    let make = |author: &str| Mutation::Insert {
        path: collection.clone(),
        before_id: None,
        value: json!({"id":THREAD,"row":0,"col":0,"resolved":false,"replies":[],"root":{
            "id":"{00000000-0000-0000-0000-000000000001}","author":{"displayName":author,"providerId":"OfficeViewer","userId":author},"text":"Root"}}),
    };
    let reply = |author: &str| Mutation::Insert {
        path: replies.clone(),
        before_id: None,
        value: json!({"id":"{00000000-0000-0000-0000-000000000002}","author":{"displayName":author,"providerId":"OfficeViewer","userId":author},"text":"Reply"}),
    };
    let set = |path, value| Mutation::Set { path, value };
    let reject = |base, transaction, changes| {
        let result = store.commit("book", "alice", request(transaction, base, changes));
        assert_eq!(
            result.expect_err("changeset must be rejected").code,
            "PERMISSION_DENIED",
            "{transaction}"
        );
    };
    reject(0, "partial-merge", vec![make("alice")]);
    store
        .set_grants("book", "owner", 1, grants(1))
        .expect("complete merged A1:B1");
    reject(0, "wrong-author", vec![make("owner")]);
    let cell = vec![key("sheets"), id("sheet"), key("cells"), key("0:0")];
    let cell_change = || set(cell.clone(), json!({"row":0,"col":0,"value":"grid edit"}));
    reject(
        0,
        "comment-is-not-a-grid-edit",
        vec![make("alice"), cell_change()],
    );
    let append_text = Mutation::Text {
        path: root_text.clone(),
        offset: 4,
        delete: 0,
        insert: " edited".into(),
    };
    store
        .commit(
            "book",
            "alice",
            request(
                "create-edit-reply",
                0,
                vec![make("alice"), append_text, reply("alice")],
            ),
        )
        .expect("each message in a single changeset is checked against its true author");
    let anchor = [owner.clone(), vec![key("row")]].concat();
    reject(1, "relocation-requires-edit", vec![set(anchor, json!(1))]);
    let state = [owner, vec![key("resolved")]].concat();
    store
        .commit(
            "book",
            "alice",
            request("resolve", 1, vec![set(state.clone(), json!(true))]),
        )
        .expect("resolve needs Comment, not Edit");
    store
        .commit(
            "book",
            "alice",
            request("undo-resolution", 2, vec![set(state.clone(), json!(false))]),
        )
        .expect("undo uses current Comment rights");
    store
        .set_grants(
            "book",
            "owner",
            2,
            vec![
                grant("read", Scope::Unit, vec![Action::View], false),
                grant("grid-edit", Scope::Unit, vec![Action::Edit], false),
                grant(
                    "deny-b1-comments",
                    Scope::Range {
                        sheet_id: "sheet".into(),
                        start_row: 0,
                        end_row: 0,
                        start_column: 1,
                        end_column: 1,
                    },
                    vec![Action::Comment],
                    true,
                ),
            ],
        )
        .expect("revoked comments but grid remains editable");
    reject(
        2,
        "late-comment-under-new-policy",
        vec![set(state.clone(), json!(true))],
    );
    reject(
        3,
        "mixed-change-under-comment-denial",
        vec![cell_change(), set(state, json!(true))],
    );
    store
        .commit(
            "book",
            "alice",
            request("edit-data-only", 3, vec![cell_change()]),
        )
        .expect("a Comment denial does not deny normal grid edits");
    let result = store
        .snapshot("book", "owner", None)
        .expect("confirmed revision");
    assert_eq!(
        result.revision, 4,
        "denials did not publish partial changesets"
    );
    let thread = &result.model["sheets"][0]["cellThreads"][0];
    assert_eq!(thread["root"]["text"], "Root edited");
    assert_eq!(thread["replies"][0]["text"], "Reply");
    assert_eq!(thread["resolved"], false);
}
