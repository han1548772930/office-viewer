use crate::config::Config;
use crate::permissions::{Action, Grant, Scope};
use crate::protocol::{ChangesetRequest, CreateUnit, Mutation, PROTOCOL_VERSION, Segment};
use crate::store::{RestoreRequest, Store};
use serde_json::json;

struct Fixture {
    store: Option<Store>,
    path: std::path::PathBuf,
}
impl Drop for Fixture {
    fn drop(&mut self) {
        self.store.take();
        let _ = std::fs::remove_dir_all(&self.path);
    }
}

#[test]
fn historical_signature_pair_requires_manage_even_for_retried_restoration() {
    let path =
        std::env::temp_dir().join(format!("office-signature-history-{}", uuid::Uuid::new_v4()));
    let config = Config {
        bind: "127.0.0.1:0".into(),
        data_dir: path.clone(),
        workers: 1,
        job_workers: 1,
        max_json_bytes: 4 * 1024 * 1024,
        max_media_bytes: 1024 * 1024,
        max_queue: 8,
        job_timeout_seconds: 10,
        allowed_origin: None,
    };
    let fixture = Fixture {
        store: Some(Store::open(config).expect("open store")),
        path,
    };
    let store = fixture.store.as_ref().expect("store remains alive");
    store
        .create_identity("owner", "Owner")
        .expect("create owner");
    store
        .create_identity("editor", "Editor")
        .expect("create editor");
    let source = json!({"id":"signed","kind":"document","page":{},"blocks":[{"id":"p","type":"paragraph","runs":[{"text":"original"}]}],
        "nativeSignature":{"partNames":["_xmlsignatures/sig1.xml"],"graphErrors":[],"packageBase64":"AQID"}});
    store
        .create_unit(
            "owner",
            CreateUnit {
                protocol_version: PROTOCOL_VERSION,
                unit_id: Some("signed".into()),
                model: source.clone(),
            },
        )
        .expect("persist signed source");
    let change = |id: &str, base, mutations| ChangesetRequest {
        protocol_version: PROTOCOL_VERSION,
        client_id: "owner-client".into(),
        transaction_id: id.into(),
        base_server_revision: base,
        mutations,
        label: None,
    };
    let blocks = Mutation::Set {
        path: vec![Segment::Key("blocks".into())],
        value: json!([]),
    };
    assert!(
        store
            .commit(
                "signed",
                "owner",
                change("forged-restore", 0, vec![blocks.clone()])
            )
            .is_err(),
        "ordinary changes cannot impersonate history restoration"
    );
    store
        .commit(
            "signed",
            "owner",
            change(
                "remove",
                0,
                vec![Mutation::Remove {
                    path: vec![Segment::Key("nativeSignature".into())],
                    next_id: None,
                }],
            ),
        )
        .expect("remove source separately");
    store
        .commit("signed", "owner", change("edit", 1, vec![blocks]))
        .expect("edit unsigned author");
    let grants = |manage| {
        vec![Grant {
            grant_id: "editor".into(),
            user_id: "editor".into(),
            scope: Scope::Unit,
            actions: if manage {
                vec![Action::View, Action::Edit, Action::Restore, Action::Manage]
            } else {
                vec![Action::View, Action::Edit, Action::Restore]
            },
            deny: false,
        }]
    };
    store
        .set_grants("signed", "owner", 0, grants(false))
        .expect("delegate restore without Manage");
    let restore = RestoreRequest {
        protocol_version: PROTOCOL_VERSION,
        request_id: "restore".into(),
        client_id: "history".into(),
        base_server_revision: 2,
        source_revision: 0,
    };
    assert!(
        store.restore("signed", "editor", restore.clone()).is_err(),
        "signed restoration requires Manage"
    );
    store
        .set_grants("signed", "owner", 1, grants(true))
        .expect("grant Manage");
    let acknowledgement = store
        .restore("signed", "editor", restore.clone())
        .expect("restore stored pair");
    assert_eq!(
        acknowledgement.server_revision, 3,
        "restoration appends history"
    );
    assert_eq!(
        store
            .snapshot("signed", "owner", None)
            .expect("read restored model")
            .model,
        source
    );
    assert_eq!(
        store
            .restore("signed", "editor", restore.clone())
            .expect("idempotent restore")
            .server_revision,
        3
    );
    store
        .set_grants("signed", "owner", 2, grants(false))
        .expect("revoke Manage");
    assert!(
        store.restore("signed", "editor", restore).is_err(),
        "retry must recheck the original signed transition"
    );
}
