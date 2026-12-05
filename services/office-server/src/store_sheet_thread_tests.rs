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
