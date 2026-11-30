use serde_json::json;
use crate::{config::Config, permissions::{Action, Grant, Scope}, protocol::{ChangesetRequest, CreateUnit, Mutation, Segment, PROTOCOL_VERSION}, store::{CommentAnchor, CommentWrite, RestoreRequest, Store}};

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
