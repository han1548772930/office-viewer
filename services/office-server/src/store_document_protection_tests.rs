//! Verify the same native protection contract at the persisted commit boundary.

use serde_json::{Value, json};

use crate::permissions::{Action, Scope};
use crate::protocol::Mutation;
use crate::store::{CommentWrite, RestoreRequest};

use super::{Fixture, PROTOCOL_VERSION, grant, id, key, request};

fn protect(settings: Value) -> Mutation {
    Mutation::Set {
        path: vec![key("metadata"), key("documentReviewProtection")],
        value: settings,
    }
}

fn install_paragraph() -> Mutation {
    Mutation::Insert {
        path: vec![key("blocks")],
        value: json!({"id":"p","type":"paragraph","runs":[{"id":"run","text":"A"}]}),
        before_id: None,
    }
}

fn type_text() -> Mutation {
    Mutation::Text {
        path: vec![key("blocks"), id("p"), key("runs"), id("run"), key("text")],
        offset: 1,
        delete: 0,
        insert: "B".into(),
    }
}

fn metadata(settings: Value) -> Mutation {
    Mutation::Set {
        path: vec![key("metadata")],
        value: json!({"documentReviewProtection": settings}),
    }
}

#[test]
fn native_read_only_is_rechecked_after_rebase_and_in_history_and_comments() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store
        .commit(
            "doc",
            "owner",
            request("paragraph", 0, vec![install_paragraph()]),
        )
        .expect("an editable document accepts its first paragraph");
    store
        .commit(
            "doc",
            "owner",
            request("readonly", 1, vec![metadata(json!({"edit":"readOnly"}))]),
        )
        .expect("owner installs passwordless Office protection separately from editing");

    for (transaction, base) in [("offline-edit", 1), ("current-edit", 2)] {
        let err = store
            .commit(
                "doc",
                "owner",
                request(transaction, base, vec![type_text()]),
            )
            .expect_err("ordinary writes cannot change protected text");
        assert_eq!(err.code, "DOCUMENT_PROTECTED");
    }

    let error = store
        .restore(
            "doc",
            "owner",
            RestoreRequest {
                protocol_version: PROTOCOL_VERSION,
                request_id: "restore".into(),
                client_id: "owner".into(),
                base_server_revision: 2,
                source_revision: 1,
            },
        )
        .expect_err("history cannot restore a native lock to an earlier value");
    assert_eq!(error.code, "DOCUMENT_PROTECTED");

    let error = store
        .write_comment(
            "doc",
            "owner",
            CommentWrite {
                comment_id: "comment".into(),
                thread_id: None,
                body: Some("Review note".into()),
                anchor: None,
                resolved: None,
                deleted: None,
                source_revision: 2,
                expected_updated_at: None,
            },
        )
        .expect_err("view-only mode applies to the independent comment writer");
    assert_eq!(error.code, "DOCUMENT_PROTECTED");
    assert_eq!(
        store
            .snapshot("doc", "owner", None)
            .expect("locked snapshot")
            .revision,
        2
    );

    let unlock = request(
        "unprotect",
        2,
        vec![protect(json!({"edit":"readOnly","enforcement":"0"}))],
    );
    let first = store
        .commit("doc", "owner", unlock.clone())
        .expect("passwordless protection can be removed");
    assert_eq!(first.server_revision, 3);
    let duplicate = store
        .commit("doc", "owner", unlock)
        .expect("a settings commit is idempotent");
    assert_eq!(duplicate.server_revision, first.server_revision);
    store
        .commit(
            "doc",
            "owner",
            request("after-unprotect", 3, vec![type_text()]),
        )
        .expect("editing resumes after the settings transaction is confirmed");
}

#[test]
fn tracked_text_requires_review_records_in_the_same_commit() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store
        .commit(
            "doc",
            "owner",
            request("paragraph", 0, vec![install_paragraph()]),
        )
        .expect("the owner establishes the text before protection");
    store
        .set_grants(
            "doc",
            "owner",
            0,
            vec![grant(
                "editor",
                Scope::Unit,
                vec![Action::View, Action::Edit],
                false,
            )],
        )
        .expect("Alice has editing rights without Manage");
    let settings = json!({"edit":"trackedChanges","enforcement":"on"});
    assert_eq!(
        store
            .commit(
                "doc",
                "alice",
                request(
                    "protect-without-manage",
                    1,
                    vec![metadata(settings.clone())]
                )
            )
            .expect_err("native settings require Manage")
            .code,
        "PERMISSION_DENIED"
    );
    assert_eq!(
        store
            .commit(
                "doc",
                "owner",
                request(
                    "protect-and-edit",
                    1,
                    vec![metadata(settings.clone()), type_text()]
                )
            )
            .expect_err("protection settings must be committed separately from author content")
            .code,
        "DOCUMENT_PROTECTED"
    );
    store
        .commit(
            "doc",
            "owner",
            request("protect", 1, vec![metadata(settings)]),
        )
        .expect("protect and keep existing content");
    assert_eq!(
        store
            .commit("doc", "alice", request("untracked", 2, vec![type_text()]))
            .expect_err("a body write without a revision violates tracked mode")
            .code,
        "DOCUMENT_PROTECTED"
    );

    let revision = |author: &str| Mutation::Set {
        path: vec![key("metadata"), key("documentRevisions")],
        value: json!({"version":1,"tracking":false,"unresolved":[],"changes":[{
            "id":"insert","author":"Alice","authorId":author,"blockId":"p","kind":"insertion","startOffset":1,"endOffset":2
        }]}),
    };
    assert_eq!(
        store
            .commit(
                "doc",
                "alice",
                request("different-author", 2, vec![type_text(), revision("owner")])
            )
            .expect_err("a new revision attributes the change to the authenticated editor")
            .code,
        "DOCUMENT_PROTECTED"
    );
    store
        .commit(
            "doc",
            "alice",
            request("tracked", 2, vec![type_text(), revision("alice")]),
        )
        .expect("recorded text publishes through the normal collaboration flow");
    let confirmed = store
        .snapshot("doc", "owner", None)
        .expect("persisted tracked edit");
    assert_eq!(confirmed.revision, 3);
    assert_eq!(confirmed.model["blocks"][0]["runs"][0]["text"], "AB");
}

#[test]
fn password_protection_cannot_be_removed_by_a_settings_only_content_change() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store
        .commit(
            "doc",
            "owner",
            request(
                "protected",
                0,
                vec![metadata(json!({
                    "edit":"trackedChanges","enforcement":"1","algorithmName":"SHA-512",
                    "spinCount":"100000","hashValue":"fixture","saltValue":"fixture"
                }))],
            ),
        )
        .expect("the metadata preserves authored credentials");
    let error = store
        .commit(
            "doc",
            "owner",
            request("disable", 1, vec![protect(json!({"enforcement":"0"}))]),
        )
        .expect_err("a native password must be independently verified by the service");
    assert_eq!(error.code, "DOCUMENT_PROTECTION_PASSWORD_REQUIRED");
    let current = store
        .snapshot("doc", "owner", None)
        .expect("the protected revision stays confirmed");
    assert_eq!(current.revision, 1);
}
