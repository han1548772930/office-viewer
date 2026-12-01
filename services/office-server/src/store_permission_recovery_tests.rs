//! Recovery uses Manage only for authored policies, with content checked both
//! against the offline base and against the current confirmed document.
use serde_json::json;

use crate::permissions::{Action, Scope};
use crate::protocol::{CreateUnit, Mutation, PROTOCOL_VERSION};

use super::{Fixture, grant, id, key, request};

fn view_denial(user: &str) -> serde_json::Value {
    json!([{"id":"host-view-denial", "scope":"paragraph", "targetId":"a",
        "action":"view", "effect":"deny", "userIds":[user]}])
}

#[test]
fn owner_recovers_authored_view_denial_without_reading_hidden_content() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store
        .commit(
            "doc",
            "owner",
            request(
                "deny",
                0,
                vec![Mutation::Set {
                    path: vec![key("permissionRules")],
                    value: view_denial("owner"),
                }],
            ),
        )
        .expect("Manage may set an authored view denial");
    assert!(
        store.snapshot("doc", "owner", None).is_err(),
        "Hidden content remains unreadable"
    );
    let policy = store
        .permission_grants("doc", "owner")
        .expect("Manage can inspect only policy");
    assert_eq!(policy["capabilities"]["view"], false);
    assert_eq!(policy["canManage"], true);
    let restore = request(
        "recover",
        1,
        vec![Mutation::Set {
            path: vec![key("permissionRules")],
            value: json!([]),
        }],
    );
    let confirmed = store
        .commit("doc", "owner", restore.clone())
        .expect("A policy-only recovery does not need hidden content access");
    assert_eq!(confirmed.server_revision, 2);
    assert_eq!(
        store
            .commit("doc", "owner", restore)
            .expect("Recovery is idempotent")
            .server_revision,
        2
    );
    let snapshot = store
        .snapshot("doc", "owner", None)
        .expect("The restored author is readable");
    assert_eq!(snapshot.model["containers"][0]["blocks"][0]["text"], "AB");
}

#[test]
fn delegated_manager_needs_no_content_view_or_edit_grant_to_recover_a_policy() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store
        .set_grants(
            "doc",
            "owner",
            0,
            vec![grant("manager", Scope::Unit, vec![Action::Manage], false)],
        )
        .expect("Policy administration is separate from author editing");
    store
        .commit(
            "doc",
            "owner",
            request(
                "deny-alice",
                0,
                vec![Mutation::Set {
                    path: vec![key("permissionRules")],
                    value: view_denial("alice"),
                }],
            ),
        )
        .expect("The owner installs the restricted policy");
    assert_eq!(
        store
            .permission_grants("doc", "alice")
            .expect("The manager sees policy")["canManage"],
        true
    );
    store
        .commit(
            "doc",
            "alice",
            request(
                "manager-recover",
                1,
                vec![Mutation::Set {
                    path: vec![key("permissionRules")],
                    value: json!([]),
                }],
            ),
        )
        .expect("Delegated Manage restores policy without Edit");
    assert!(
        store.snapshot("doc", "alice", None).is_err(),
        "Manage still supplies no content read grant"
    );
    assert_eq!(
        store
            .snapshot("doc", "owner", None)
            .expect("The owner reads the result")
            .revision,
        2
    );
}

#[test]
fn editing_grant_cannot_remove_authored_permissions_without_manage() {
    let fixture = Fixture::new();
    let store = fixture.store();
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
        .expect("Alice can edit author content only");
    let error = store
        .commit(
            "doc",
            "alice",
            request(
                "editor-policy",
                0,
                vec![Mutation::Set {
                    path: vec![key("permissionRules")],
                    value: view_denial("owner"),
                }],
            ),
        )
        .expect_err("Only Manage changes permission ownership");
    assert_eq!(error.code, "PERMISSION_DENIED");
    assert_eq!(
        store
            .snapshot("doc", "owner", None)
            .expect("No partial transaction")
            .revision,
        0
    );
}

#[test]
fn recovery_with_a_hidden_author_edit_is_rejected_atomically() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store
        .commit(
            "doc",
            "owner",
            request(
                "deny-mixed",
                0,
                vec![Mutation::Set {
                    path: vec![key("permissionRules")],
                    value: view_denial("owner"),
                }],
            ),
        )
        .expect("The owner denies their host view");
    let error = store
        .commit(
            "doc",
            "owner",
            request(
                "mixed-recover",
                1,
                vec![
                    Mutation::Set {
                        path: vec![key("permissionRules")],
                        value: json!([]),
                    },
                    Mutation::Set {
                        path: vec![
                            key("containers"),
                            id("left"),
                            key("blocks"),
                            id("a"),
                            key("text"),
                        ],
                        value: json!("HIDDEN EDIT"),
                    },
                ],
            ),
        )
        .expect_err("Manage must not bypass author permissions");
    assert_eq!(error.code, "PERMISSION_DENIED");
    store
        .commit(
            "doc",
            "owner",
            request(
                "clean-recover",
                1,
                vec![Mutation::Set {
                    path: vec![key("permissionRules")],
                    value: json!([]),
                }],
            ),
        )
        .expect("The previous denial remains until a clean recovery");
    let snapshot = store
        .snapshot("doc", "owner", None)
        .expect("Recovered author can be inspected");
    assert_eq!(snapshot.revision, 2);
    assert_eq!(snapshot.model["containers"][0]["blocks"][0]["text"], "AB");
}

#[test]
fn stale_policy_delta_preserves_a_concurrent_author_edit() {
    let fixture = Fixture::new();
    let store = fixture.store();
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
        .expect("A second client edits the unrestricted author");
    store
        .commit(
            "doc",
            "owner",
            request(
                "deny-stale",
                0,
                vec![Mutation::Set {
                    path: vec![key("permissionRules")],
                    value: view_denial("owner"),
                }],
            ),
        )
        .expect("Only the owner loses author view");
    store
        .commit(
            "doc",
            "alice",
            request(
                "concurrent",
                1,
                vec![Mutation::Set {
                    path: vec![
                        key("containers"),
                        id("left"),
                        key("blocks"),
                        id("a"),
                        key("text"),
                    ],
                    value: json!("REMOTE"),
                }],
            ),
        )
        .expect("The second author commits first");
    store
        .commit(
            "doc",
            "owner",
            request(
                "stale-recover",
                1,
                vec![Mutation::Set {
                    path: vec![key("permissionRules")],
                    value: json!([]),
                }],
            ),
        )
        .expect("The offline policy-only delta can be rebased");
    let snapshot = store
        .snapshot("doc", "owner", None)
        .expect("The recovered view sees current content");
    assert_eq!(snapshot.revision, 3);
    assert_eq!(
        snapshot.model["containers"][0]["blocks"][0]["text"],
        "REMOTE"
    );
}

#[test]
fn a_parent_sheet_replacement_must_preserve_all_non_policy_descendants() {
    let fixture = Fixture::new();
    let store = fixture.store();
    let sheet = json!({"id":"sheet", "metadata":{}, "cells":{"0:0":{"row":0,"col":0,"value":"AUTHOR"}},
        "worksheetProtection":{"ownerUserId":"alice", "viewState":"noOneElseCanView"}});
    store
        .create_unit(
            "owner",
            CreateUnit {
                protocol_version: PROTOCOL_VERSION,
                unit_id: Some("book".into()),
                model: json!({"id":"book", "kind":"workbook", "sheets":[sheet]}),
            },
        )
        .expect("A workbook may contain an authored sheet policy");
    let mut mixed = sheet.clone();
    mixed
        .as_object_mut()
        .expect("Sheet is an object")
        .remove("worksheetProtection");
    mixed["cells"]["0:0"]["value"] = json!("REPLACED");
    assert!(
        store
            .commit(
                "book",
                "owner",
                request(
                    "mixed-parent",
                    0,
                    vec![Mutation::Set {
                        path: vec![key("sheets"), id("sheet")],
                        value: mixed,
                    }]
                )
            )
            .is_err(),
        "A broad parent must not conceal an author edit"
    );
    let mut clean = sheet;
    clean
        .as_object_mut()
        .expect("Sheet is an object")
        .remove("worksheetProtection");
    store
        .commit(
            "book",
            "owner",
            request(
                "clean-parent",
                0,
                vec![Mutation::Set {
                    path: vec![key("sheets"), id("sheet")],
                    value: clean,
                }],
            ),
        )
        .expect("Identical author descendants permit policy recovery");
    let snapshot = store
        .snapshot("book", "owner", None)
        .expect("Recovered workbook is visible");
    assert_eq!(
        snapshot.model["sheets"][0]["cells"]["0:0"]["value"],
        "AUTHOR"
    );
    assert_eq!(snapshot.revision, 1);
}
