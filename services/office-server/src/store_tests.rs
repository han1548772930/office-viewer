use serde_json::json;
use crate::{config::Config, permissions::{Action, Grant, Scope}, protocol::{ChangesetRequest, CreateUnit, Mutation, Segment, PROTOCOL_VERSION}, store::{CommentAnchor, CommentWrite, RestoreRequest, Store}};

#[path = "store_permission_recovery_tests.rs"]
mod permission_recovery;

#[path = "store_attachment_creation_tests.rs"]
mod attachment_creation;

#[path = "store_document_protection_tests.rs"]
mod document_protection;

#[path = "store_sheet_thread_tests.rs"]
mod sheet_threads;

#[path = "store_linked_changes_tests.rs"]
mod linked_changes;

#[path = "store_pdf_tests.rs"]
mod pdf;

struct Fixture { path:std::path::PathBuf, config:Config, store:Option<Store> }
impl Fixture {
    fn new()->Self {
        let path=std::env::temp_dir().join(format!("office-server-contract-{}",uuid::Uuid::new_v4()));
        let config=Config{bind:"127.0.0.1:0".into(),data_dir:path.clone(),workers:1,job_workers:1,max_json_bytes:4*1024*1024,max_media_bytes:1024*1024,max_queue:8,job_timeout_seconds:10,allowed_origin:None};
        let store=Store::open(config.clone()).unwrap();store.create_identity("owner","Owner").unwrap();store.create_identity("alice","Alice").unwrap();
        store.create_unit("owner",CreateUnit{protocol_version:PROTOCOL_VERSION,unit_id:Some("doc".into()),model:json!({"id":"doc","kind":"document","page":{},"blocks":[],"containers":[{"id":"left","blocks":[{"id":"a","text":"AB"}]},{"id":"right","blocks":[{"id":"locked","text":"L"}]}]})}).unwrap();
        Self{path,config,store:Some(store)}
    }
    fn store(&self)->&Store { self.store.as_ref().unwrap() }
    fn reopen(&mut self) { self.store.take();self.store=Some(Store::open(self.config.clone()).unwrap()); }
}
impl Drop for Fixture { fn drop(&mut self) { self.store.take();let _=std::fs::remove_dir_all(&self.path); } }
fn key(value:&str)->Segment { Segment::Key(value.into()) }
fn id(value:&str)->Segment { Segment::Id(value.into()) }
fn container(value:&str)->Vec<Segment> { vec![key("containers"),id(value),key("blocks")] }
fn request(transaction:&str,base:u64,mutations:Vec<Mutation>)->ChangesetRequest {
    ChangesetRequest{protocol_version:PROTOCOL_VERSION,client_id:"alice-client".into(),transaction_id:transaction.into(),base_server_revision:base,mutations,label:None}
}
fn grant(name:&str,scope:Scope,actions:Vec<Action>,deny:bool)->Grant {
    Grant{grant_id:name.into(),user_id:"alice".into(),scope,actions,deny}
}

#[test]
fn presence_is_scoped_to_authenticated_user_and_kept_outside_content_history() {
    let mut fixture = Fixture::new();
    let store = fixture.store();
    store
        .set_grants(
            "doc",
            "owner",
            0,
            vec![grant("view", Scope::Unit, vec![Action::View], false)],
        )
        .expect("Alice needs unit read access");
    let payload = json!({"version": 1, "revision": 0, "displayName": "Impersonator"});
    store
        .set_presence("doc", "alice", "tab-a", payload)
        .expect("A reader can publish temporary presence");
    store
        .set_presence(
            "doc",
            "owner",
            "tab-a",
            json!({"version": 1, "revision": 0}),
        )
        .expect("The same client name is independent for a different identity");
    store
        .remove_presence("doc", "owner", "tab-a")
        .expect("The owner leaves only their session");
    let members = store
        .presence("doc", "owner")
        .expect("The owner can read presence");
    assert_eq!(members.len(), 1);
    assert_eq!(members[0].user_id, "alice");
    assert_eq!(members[0].display_name, "Alice");
    assert!(
        members[0].expires_at > crate::config::now_ms(),
        "A joined reader has a live lease"
    );
    assert_eq!(
        store
            .snapshot("doc", "owner", None)
            .expect("The author exists")
            .revision,
        0
    );
    fixture.reopen();
    assert!(
        fixture
            .store()
            .presence("doc", "owner")
            .expect("The restarted unit is readable")
            .is_empty(),
        "Presence is cleared when the service restarts",
    );
}

#[test]
fn document_presence_follows_a_utf16_offset_then_clears_after_its_author_is_removed() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store.commit(
        "doc", "owner", request("add-paragraph", 0, vec![Mutation::Insert {
            path: vec![key("blocks")],
            before_id: None,
            value: json!({"id":"paragraph","type":"paragraph","runs":[{"id":"run","text":"A😀B"}]}),
        }]),
    ).expect("the workbench creates a paragraph with UTF-16 text");
    let presence = store.set_presence("doc", "owner", "owner-tab", json!({
        "version":1, "revision":1, "position": {"kind":"document", "location":{"kind":"body", "selection":{
            "anchor":{"blockId":"paragraph","offset":1}, "focus":{"blockId":"paragraph","offset":3},
        }}}
    })).expect("the owner selects an entire emoji");
    store.commit(
        "doc", "owner", request("insert-text", 1, vec![Mutation::Text {
            path: vec![key("blocks"), id("paragraph"), key("runs"), id("run"), key("text")],
            offset: 0, delete: 0, insert: "😃".into(),
        }]),
    ).expect("a remote text insertion arrives before the selection");
    let moved = store.presence("doc", "owner").expect("presence remains available");
    let selection = &moved[0].value["position"]["location"]["selection"];
    assert_eq!(selection["anchor"]["offset"], 3);
    assert_eq!(selection["focus"]["offset"], 5);
    assert_eq!(moved[0].expires_at, presence.expires_at);
    assert_eq!(moved[0].value["revision"], 2);
    store.commit(
        "doc", "owner", request("remove-paragraph", 2, vec![Mutation::Remove {
            path: vec![key("blocks"), id("paragraph")], next_id: None,
        }]),
    ).expect("the paragraph is now removed");
    let member = store.presence("doc", "owner").expect("membership remains active");
    assert_eq!(member[0].value["revision"], 3);
    assert!(member[0].value.get("position").is_none(), "a removed paragraph has no live caret");
}

#[test]
fn document_presence_preserves_the_stored_note_owner_when_the_note_text_moves() {
    let fixture = Fixture::new();
    let store = fixture.store();
    let note = [key("footnotes"), key("note")];
    store.commit(
        "doc", "owner", request("add-note", 0, vec![Mutation::Set {
            path: vec![key("footnotes")],
            value: json!({"note": {"content":{"blocks":[{"id":"paragraph","runs":[{"id":"run","text":"Note"}]}]}}}),
        }]),
    ).expect("the confirmed document contains a stored note");
    let host = json!({"kind":"note","noteKind":"footnote","noteId":"note"});
    let point = json!({"blockId":"paragraph","offset":2});
    store.set_presence("doc", "owner", "owner-tab", json!({
        "version":1, "revision":1, "position":{"kind":"document","location":{
            "kind":"body","host":host,"stored":true,"selection":{"anchor":point,"focus":point}
        }}
    })).expect("presence targets the note's own author");
    let path = [note.as_slice(), &[key("content"), key("blocks"), id("paragraph"), key("runs"), id("run"), key("text")]].concat();
    store.commit("doc", "owner", request("update-note", 1, vec![Mutation::Text {
        path, offset: 0, delete: 0, insert: "A ".into(),
    }])).expect("a change in the note advances the position");
    let members = store.presence("doc", "owner").expect("the stored note's cursor is live");
    let position = &members[0].value["position"]["location"];
    assert_eq!(position["host"], host);
    assert_eq!(position["stored"], true);
    assert_eq!(position["selection"]["anchor"]["offset"], 4);
}

#[test]
fn policy_commit_acknowledges_the_generation_when_a_manager_withdraws_access() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store
        .set_grants(
            "doc",
            "owner",
            0,
            vec![grant(
                "manager",
                Scope::Unit,
                vec![Action::View, Action::Manage],
                false,
            )],
        )
        .expect("The owner can grant view and manage rights");
    assert!(
        store.set_grants("doc", "alice", 0, Vec::new()).is_err(),
        "A stale draft cannot replace the current permission generation",
    );
    let committed = store
        .set_grants("doc", "alice", 1, Vec::new())
        .expect("The current manager's removal commits, including their own access");
    assert_eq!(committed["generation"], 2);
    assert_eq!(committed["capabilities"]["view"], false);
    assert_eq!(committed["capabilities"]["manage"], false);
    assert!(
        store.permission_grants("doc", "alice").is_err(),
        "A subsequent read respects the new policy"
    );
    assert_eq!(
        store
            .snapshot("doc", "owner", None)
            .expect("The owner still has access")
            .revision,
        0
    );
}

#[test]
fn embedding_keeps_reference_access_separate_and_preserves_snapshot_revision() {
    let mut fixture = Fixture::new();
    let store = fixture.store();
    store
        .create_unit(
            "owner",
            CreateUnit {
                protocol_version: PROTOCOL_VERSION,
                unit_id: Some("sheet".into()),
                model: json!({
                    "id": "sheet", "kind": "workbook", "name": "First",
                    "sheets": [
                        {"id": "data", "name": "Sheet1", "visible": true, "cells": {}},
                        {"id": "private-grid", "name": "Hidden", "visible": false, "cells": {}}
                    ]
                }),
            },
        )
        .expect("The referenced workbook exists");
    store
        .set_grants(
            "doc",
            "owner",
            0,
            vec![grant("view", Scope::Unit, vec![Action::View], false)],
        )
        .expect("Alice has only parent access");
    for mode in ["reference", "snapshot"] {
        store
            .set_embedding(
                "doc",
                "owner",
                crate::store::Embedding {
                    embedding_id: mode.into(),
                    child_id: "sheet".into(),
                    mode: mode.into(),
                    child_revision: None,
                    snapshot: None,
                },
            )
            .expect("The owner can attach either storage mode");
    }
    store
        .commit(
            "sheet",
            "owner",
            request(
                "child-edit",
                0,
                vec![Mutation::Set {
                    path: vec![key("name")],
                    value: json!("Second"),
                }],
            ),
        )
        .expect("A child edit confirms separately");
    let retry = store
        .set_embedding(
            "doc",
            "owner",
            crate::store::Embedding {
                embedding_id: "snapshot".into(),
                child_id: "sheet".into(),
                mode: "snapshot".into(),
                child_revision: None,
                snapshot: None,
            },
        )
        .expect("A create retry with the same relation ID acknowledges the pinned version");
    assert_eq!(retry.child_revision, Some(0));
    fixture.reopen();
    let store = fixture.store();
    let rows = store
        .embedding_catalog("doc", "alice")
        .expect("The parent relationship list is public to its reader");
    assert_eq!(rows.len(), 2);
    assert!(
        rows.iter().all(|row| row.snapshot.is_none()),
        "Listing never loads the snapshot bodies"
    );
    assert!(
        store.embedding("doc", "alice", "reference").is_err(),
        "A reference still requires child view access"
    );
    assert!(
        store.embedding_targets("doc", "alice", "reference").is_err(),
        "Target discovery checks the same child access"
    );
    let targets = store.embedding_targets("doc", "alice", "snapshot").expect("Pinned targets may be listed");
    assert_eq!(targets["worksheets"], json!([{ "subUnitId": "data", "name": "Sheet1" }]));
    assert!(targets["embedding"]["snapshot"].is_null(), "Target discovery carries no child body");
    let saved = store
        .embedding("doc", "alice", "snapshot")
        .expect("The parent has a permitted separate copy");
    assert_eq!(saved.child_revision, Some(0));
    assert_eq!(
        saved
            .snapshot
            .expect("A snapshot carries its pinned content")["name"],
        "First"
    );
    assert_eq!(
        store
            .snapshot("sheet", "owner", None)
            .expect("The child exists")
            .model["name"],
        "Second"
    );
    assert_eq!(
        store
            .snapshot("doc", "owner", None)
            .expect("The parent exists")
            .revision,
        0
    );
    store
        .remove_embedding("doc", "owner", "snapshot")
        .expect("The writer can remove a relation");
    assert!(
        store.embedding("doc", "owner", "snapshot").is_err(),
        "The removed relation is unavailable"
    );
    assert_eq!(
        store
            .snapshot("sheet", "owner", None)
            .expect("Removing the relation leaves its child")
            .revision,
        1
    );
}

#[test]
fn duplicate_comment_creation_acknowledges_only_the_identical_author_and_content() {
    let fixture = Fixture::new();
    let store = fixture.store();
    let write = CommentWrite {
        comment_id: "comment-retry".into(),
        thread_id: None,
        body: Some("Original".into()),
        anchor: None,
        resolved: None,
        deleted: None,
        source_revision: 0,
        expected_updated_at: None,
    };
    let first = store
        .write_comment("doc", "owner", write.clone())
        .expect("The original author's comment commits");
    let retry = store
        .write_comment("doc", "owner", write.clone())
        .expect("An identical create retries without a second thread");
    assert_eq!(first.updated_at, retry.updated_at);
    let changed = CommentWrite {
        body: Some("Different".into()),
        ..write
    };
    assert!(
        store.write_comment("doc", "owner", changed).is_err(),
        "A create retry cannot replace a different comment body",
    );
    assert_eq!(
        store
            .comments("doc", "owner")
            .expect("The owner can read comments")
            .len(),
        1
    );
}

#[test]
fn source_and_destination_grants_can_jointly_authorize_one_move() {
    let fixture=Fixture::new();let store=fixture.store();
    store.set_grants("doc","owner",0,vec![
        grant("view",Scope::Unit,vec![Action::View],false),
        grant("left",Scope::Path{path:container("left")},vec![Action::Edit],false),
        grant("right",Scope::Path{path:container("right")},vec![Action::Edit],false),
        grant("locked",Scope::Entity{id:"locked".into()},vec![Action::Edit],true),
    ]).unwrap();
    let change=store.commit("doc","alice",request("move",0,vec![Mutation::Move{path:container("right"),from_path:Some(container("left")),id:"a".into(),before_id:None,next_id:Some("spoofed".into())}])).unwrap();
    assert_eq!(change.server_revision,1);
    assert!(matches!(&change.mutations[0],Mutation::Move{next_id:None,..}));
    let model=store.snapshot("doc","owner",None).unwrap().model;
    assert_eq!(model["containers"][0]["blocks"],json!([]));assert_eq!(model["containers"][1]["blocks"][1]["id"],"a");
}

#[test]
fn a_destination_grant_cannot_authorize_removal_from_a_denied_source() {
    let fixture=Fixture::new();let store=fixture.store();
    store.set_grants("doc","owner",0,vec![
        grant("view",Scope::Unit,vec![Action::View],false),
        grant("right",Scope::Path{path:container("right")},vec![Action::Edit],false),
    ]).unwrap();
    assert!(store.commit("doc","alice",request("move",0,vec![Mutation::Move{path:container("right"),from_path:Some(container("left")),id:"a".into(),before_id:None,next_id:None}])).is_err());
    assert_eq!(store.snapshot("doc","owner",None).unwrap().revision,0);
}

#[test]
fn comments_follow_moved_authors_and_utf16_edits_then_survive_restart() {
    let mut fixture=Fixture::new();let mut path=container("left");path.extend([id("a"),key("text")]);
    fixture.store().write_comment("doc","owner",CommentWrite{comment_id:"comment".into(),thread_id:None,body:Some("Anchored".into()),anchor:Some(CommentAnchor{path,start:Some(1),end:Some(2),additional_ranges:Vec::new(),orphaned:false,displaced_cell:None}),resolved:None,deleted:None,source_revision:0,expected_updated_at:None}).unwrap();
    let mut path=container("right");path.extend([id("a"),key("text")]);
    fixture.store().commit("doc","owner",request("move-comment",0,vec![
        Mutation::Move{path:container("right"),from_path:Some(container("left")),id:"a".into(),before_id:None,next_id:None},
        Mutation::Text{path:path.clone(),offset:0,delete:0,insert:"🙂".into()},
    ])).unwrap();
    fixture.reopen();let comments=fixture.store().comments("doc","owner").unwrap();let anchor=comments[0].anchor.as_ref().unwrap();
    assert_eq!(anchor.path,path);assert_eq!((anchor.start,anchor.end),(Some(3),Some(4)));assert!(!anchor.orphaned);assert_eq!(comments[0].source_revision,1);
}

#[test]
fn acknowledgement_is_deduplicated_and_restore_keeps_the_original_log_and_snapshots() {
    let mut fixture=Fixture::new();let source=fixture.store().snapshot("doc","owner",Some(0)).unwrap();
    let original=request("move",0,vec![Mutation::Move{path:container("right"),from_path:Some(container("left")),id:"a".into(),before_id:None,next_id:Some("spoofed".into())}]);
    let first=fixture.store().commit("doc","owner",original.clone()).unwrap();let second=fixture.store().commit("doc","owner",original).unwrap();assert_eq!(first.server_revision,second.server_revision);
    fixture.reopen();let restored=fixture.store().restore("doc","owner",RestoreRequest{protocol_version:PROTOCOL_VERSION,request_id:"restore".into(),client_id:"history".into(),base_server_revision:1,source_revision:0}).unwrap();
    assert_eq!(restored.server_revision,2);assert_eq!(fixture.store().snapshot("doc","owner",None).unwrap().model,source.model);
    assert_eq!(fixture.store().history("doc","owner",None,10).unwrap().versions.len(),3);
    assert_eq!(fixture.store().changesets("doc","owner",0,10).unwrap().changesets.len(),2);
    assert_eq!(fixture.store().snapshot("doc","owner",Some(1)).unwrap().revision,1);
}

#[test]
fn restoring_a_version_cannot_remove_a_locked_content_control() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store
        .commit(
            "doc",
            "owner",
            request(
                "lock",
                0,
                vec![Mutation::Set {
                    path: vec![key("contentControls")],
                    value: json!([{"id": "control", "lock": "sdtContentLocked", "blockId": "a"}]),
                }],
            ),
        )
        .expect("a document owner can first introduce a locked control");
    let error = store
        .restore(
            "doc",
            "owner",
            RestoreRequest {
                protocol_version: PROTOCOL_VERSION,
                request_id: "restore-locked".into(),
                client_id: "history".into(),
                base_server_revision: 1,
                source_revision: 0,
            },
        )
        .expect_err("history restoration must obey the currently locked control");
    assert_eq!(error.code, "CONTENT_LOCKED");
    assert_eq!(
        store.snapshot("doc", "owner", None).expect("the unit still exists").revision,
        1,
    );
}

#[test]
fn revision_comparison_rechecks_policy_when_a_view_grant_changes() {
    use crate::protocol::{CreateJob, JobKind};

    let fixture = Fixture::new();
    let store = fixture.store();
    store
        .set_grants("doc", "owner", 0, vec![grant("view", Scope::Unit, vec![Action::View], false)])
        .expect("a viewer can compare allowed historical snapshots");
    store
        .create_job("doc", "alice", CreateJob {
            protocol_version: PROTOCOL_VERSION,
            request_id: "comparison-permission".into(),
            source_revision: 0,
            kind: JobKind::RevisionDiff { from_revision: 0 },
        })
        .expect("a comparison is queued for the authorized user");
    let job = store.claim_job().expect("claim can access the queue").expect("queued job");
    let mut authorized = None;
    store.job_checkpoint(&job, "comparing", 512, None, &mut authorized)
        .expect("the initial policy generation authorizes progress");
    store.set_grants("doc", "owner", 1, Vec::new()).expect("the owner removes Alice's grant");
    let error = store.job_checkpoint(&job, "comparing", 1024, None, &mut authorized)
        .expect_err("the checkpoint must reauthorize after changing the grant generation");
    assert_eq!(error.code, "PERMISSION_DENIED");
}

#[test]
fn confirms_an_offline_literal_cell_at_its_new_coordinate_after_remote_row_insert() {
    let fixture = Fixture::new();
    let store = fixture.store();
    store.create_unit("owner", CreateUnit {
        protocol_version: PROTOCOL_VERSION,
        unit_id: Some("book".into()),
        model: json!({"kind": "workbook", "id": "book", "sheets": [
            {"id": "sheet", "metadata": {}, "cells": {"0:0": {"id":"0:0", "row":0, "col":0, "value":"old"}}}
        ]}),
    }).expect("the workbook author and its single original cell are valid");
    store.set_grants("book", "owner", 0, vec![grant("alice-edit", Scope::Unit, vec![Action::View, Action::Edit], false)])
        .expect("Alice may edit its cells");
    let presence = store.set_presence("book", "alice", "alice-tab", json!({
        "version": 1, "revision": 0, "position": { "kind": "sheet", "sheetId": "sheet", "range": {
            "startRow": 0, "startCol": 0, "endRow": 0, "endCol": 0,
        }},
    })).expect("Alice publishes a cursor before the row is inserted");
    let sheet = [key("sheets"), id("sheet")];
    let prefixed = |tail: &[Segment]| [sheet.as_slice(), tail].concat();
    store.commit("book", "owner", request("remote-row", 0, vec![
        Mutation::Set { path: prefixed(&[key("metadata"), key("officeAxisIdentity")]), value: json!({
            "version":1, "row":[{"origin":"inserted", "first":0, "length":1},
                {"origin":"original", "first":0, "length":1_048_575}]
        }) },
        Mutation::Set { path: prefixed(&[key("cells")]), value: json!({
            "0:0":{"id":"0:0", "row":0, "col":0, "value":"remote"},
            "1:0":{"id":"1:0", "row":1, "col":0, "value":"old"}
        }) },
    ])).expect("the inserted row keeps the old author on the second row");
    let positioned = store.presence("book", "owner").expect("the owner can inspect live selections");
    assert_eq!(positioned.len(), 1);
    assert_eq!(positioned[0].expires_at, presence.expires_at);
    assert_eq!(positioned[0].value["position"]["range"]["startRow"], 1);
    assert_eq!(positioned[0].value["revision"], 1);
    let confirmed = store.commit("book", "alice", request("offline-cell", 0, vec![
        Mutation::Set { path: prefixed(&[key("cells"), key("0:0"), key("value")]), value: json!("local") },
    ])).expect("an offline cell mutation can follow the unchanged stable author");
    assert_eq!(crate::mutations::path(&confirmed.mutations[0]), &prefixed(&[key("cells"), key("1:0"), key("value")]));
    let snapshot = store.snapshot("book", "owner", None).expect("a new revision is persisted");
    assert_eq!(snapshot.model["sheets"][0]["cells"]["0:0"]["value"], "remote");
    assert_eq!(snapshot.model["sheets"][0]["cells"]["1:0"]["value"], "local");
    let rejected = store.commit("book", "alice", request("second-offline", 0, vec![
        Mutation::Set { path: prefixed(&[key("cells"), key("0:0"), key("value")]), value: json!("conflicts") },
    ])).expect_err("a now-changed author must not be silently overwritten");
    assert_eq!(rejected.code, "REVISION_CONFLICT");
}
