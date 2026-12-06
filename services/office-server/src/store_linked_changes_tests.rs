//! Drafts for the unified validation phase: rollback, retry, ACL and restart.

use serde_json::json;

use super::{Fixture, grant, id, key, request};
use crate::permissions::{Action, Scope};
use crate::protocol::{CreateUnit, Mutation, PROTOCOL_VERSION};
use crate::store::{LinkedChangesetParticipant, LinkedChangesetRequest};

fn books(fixture: &Fixture) {
    for (unit, cells) in [
        (
            "source",
            json!({"0:0":{"id":"0:0","row":0,"col":0,"value":7}}),
        ),
        ("target", json!({})),
    ] {
        fixture.store().create_unit("owner", CreateUnit {
            protocol_version: PROTOCOL_VERSION,
            unit_id: Some(unit.into()),
            model: json!({"id":unit,"kind":"workbook","sheets":[{"id":"sheet","cells":cells}]}),
        }).expect("both independent workbooks exist before the move");
    }
}

fn movement() -> LinkedChangesetRequest {
    LinkedChangesetRequest {
        protocol_version: PROTOCOL_VERSION,
        client_id: "linked-client".into(),
        transaction_id: "move-1".into(),
        participants: vec![
            LinkedChangesetParticipant {
                unit_id: "source".into(),
                client_id: "source-client".into(),
                base_server_revision: 0,
                label: Some("move".into()),
                mutations: vec![Mutation::Remove {
                    path: vec![key("sheets"), id("sheet"), key("cells"), key("0:0")],
                    next_id: None,
                }],
            },
            LinkedChangesetParticipant {
                unit_id: "target".into(),
                client_id: "target-client".into(),
                base_server_revision: 0,
                label: Some("move".into()),
                mutations: vec![Mutation::Set {
                    path: vec![key("sheets"), id("sheet"), key("cells"), key("0:0")],
                    value: json!({"id":"0:0","row":0,"col":0,"value":7}),
                }],
            },
        ],
    }
}

#[test]
fn linked_confirmation_and_retry_survive_restart() {
    let mut fixture = Fixture::new();
    books(&fixture);
    let first = fixture
        .store()
        .commit_linked("owner", movement())
        .expect("both units commit together");
    assert_eq!(first.changesets.len(), 2);
    for unit in ["source", "target"] {
        assert_eq!(
            fixture
                .store()
                .snapshot(unit, "owner", None)
                .expect("unit remains readable")
                .revision,
            1
        );
    }
    fixture.reopen();
    let retry = fixture
        .store()
        .commit_linked("owner", movement())
        .expect("identical durable retry returns original receipts");
    assert_eq!(
        serde_json::to_value(first).expect("receipts serialize"),
        serde_json::to_value(retry).expect("receipts serialize")
    );
    let source = fixture
        .store()
        .snapshot("source", "owner", None)
        .expect("source remains readable");
    let target = fixture
        .store()
        .snapshot("target", "owner", None)
        .expect("target remains readable");
    assert!(
        source.model["sheets"][0]["cells"]["0:0"].is_null(),
        "the source cell is removed exactly once"
    );
    assert_eq!(target.model["sheets"][0]["cells"]["0:0"]["value"], 7);
    let mut changed = movement();
    changed.participants.swap(0, 1);
    assert!(
        fixture.store().commit_linked("owner", changed).is_err(),
        "a changed ordered payload cannot reuse the group identity"
    );
}

#[test]
fn unchanged_member_keeps_the_shared_confirmation_boundary() {
    let fixture = Fixture::new();
    books(&fixture);
    let mut change = movement();
    change.participants[0].mutations.clear();
    let receipt = fixture
        .store()
        .commit_linked("owner", change)
        .expect("linked no-op member is retained");
    assert_eq!(receipt.changesets.len(), 2);
    assert!(receipt.changesets[0].mutations.is_empty());
    assert_eq!(receipt.changesets[0].server_revision, 1);
    assert_eq!(receipt.changesets[1].server_revision, 1);
    let source = fixture
        .store()
        .snapshot("source", "owner", None)
        .expect("source exists");
    assert_eq!(source.model["sheets"][0]["cells"]["0:0"]["value"], 7);
}

#[test]
fn second_participant_failure_rolls_back_models_logs_snapshots_and_retry_key() {
    let fixture = Fixture::new();
    books(&fixture);
    fixture.store().connection().expect("test owns the database").execute_batch(
        "CREATE TRIGGER fail_linked_target BEFORE INSERT ON changesets WHEN NEW.unit_id='target'
         BEGIN SELECT RAISE(ABORT,'injected second participant failure'); END;"
    ).expect("test injects a real mid-transaction failure");
    assert!(
        fixture.store().commit_linked("owner", movement()).is_err(),
        "partial confirmation is rejected"
    );
    for unit in ["source", "target"] {
        assert_eq!(
            fixture
                .store()
                .snapshot(unit, "owner", None)
                .expect("old state remains readable")
                .revision,
            0
        );
    }
    let connection = fixture
        .store()
        .connection()
        .expect("database remains usable");
    for table in ["changesets", "linked_changesets"] {
        let count: i64 = connection
            .query_row(&format!("SELECT COUNT(*) FROM {table}"), [], |row| {
                row.get(0)
            })
            .expect("table exists");
        assert_eq!(
            count, 0,
            "{table} must roll back with the second participant"
        );
    }
    let snapshots: i64 = connection
        .query_row(
            "SELECT COUNT(*) FROM snapshots WHERE revision>0",
            [],
            |row| row.get(0),
        )
        .expect("snapshots exist");
    assert_eq!(snapshots, 0);
    connection
        .execute_batch("DROP TRIGGER fail_linked_target")
        .expect("failure is removed");
    drop(connection);
    fixture
        .store()
        .commit_linked("owner", movement())
        .expect("the failed identity can be retried unchanged");
}

#[test]
fn every_participant_rechecks_permissions_and_foreign_single_receipts_cannot_join() {
    let fixture = Fixture::new();
    books(&fixture);
    fixture
        .store()
        .set_grants(
            "source",
            "owner",
            0,
            vec![grant(
                "edit",
                Scope::Unit,
                vec![Action::View, Action::Edit],
                false,
            )],
        )
        .expect("Alice can edit the source");
    fixture
        .store()
        .set_grants(
            "target",
            "owner",
            0,
            vec![grant("view", Scope::Unit, vec![Action::View], false)],
        )
        .expect("Alice can only view the target");
    assert!(
        fixture.store().commit_linked("alice", movement()).is_err(),
        "permission failure cannot clear the source"
    );
    assert_eq!(
        fixture
            .store()
            .snapshot("source", "owner", None)
            .expect("source exists")
            .revision,
        0
    );
    let group = movement();
    let mut solo = request(
        &group.transaction_id,
        0,
        group.participants[0].mutations.clone(),
    );
    solo.client_id = group.participants[0].client_id.clone();
    solo.label = group.participants[0].label.clone();
    fixture
        .store()
        .commit("source", "owner", solo)
        .expect("an unrelated single-unit request has its own receipt");
    assert!(
        fixture.store().commit_linked("owner", movement()).is_err(),
        "already confirmed single changes cannot be adopted into a group"
    );
    assert_eq!(
        fixture
            .store()
            .snapshot("target", "owner", None)
            .expect("target exists")
            .revision,
        0
    );
}
