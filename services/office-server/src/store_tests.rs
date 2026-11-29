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
    fixture.store().write_comment("doc","owner",CommentWrite{comment_id:"comment".into(),thread_id:None,body:Some("Anchored".into()),anchor:Some(CommentAnchor{path,start:Some(1),end:Some(2),orphaned:false}),resolved:None,deleted:None,source_revision:0,expected_updated_at:None}).unwrap();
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
