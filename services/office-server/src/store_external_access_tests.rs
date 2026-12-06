use crate::config::{self, Config};
use crate::permissions::{Action, Grant, Scope};
use crate::protocol::{CreateUnit, PROTOCOL_VERSION};
use crate::store::{
    ChatWrite, DirectoryRequest, ExternalAccessCreate, ExternalAccessUpdate, Store,
};
use serde_json::json;

struct Fixture {
    config: Config,
    store: Option<Store>,
}
impl Fixture {
    fn new() -> Self {
        let config = Config {
            bind: "127.0.0.1:0".into(),
            data_dir: std::env::temp_dir()
                .join(format!("office-external-{}", uuid::Uuid::new_v4())),
            workers: 1,
            job_workers: 1,
            max_json_bytes: 4 * 1024 * 1024,
            max_media_bytes: 1024 * 1024,
            max_queue: 8,
            job_timeout_seconds: 10,
            allowed_origin: None,
        };
        let store = Store::open(config.clone()).expect("open external fixture");
        store
            .create_identity("owner", "Owner")
            .expect("create owner");
        store
            .create_identity("unrelated", "Unrelated account")
            .expect("create unrelated identity");
        for id in ["doc", "other"] {
            store
                .create_unit(
                    "owner",
                    CreateUnit {
                        protocol_version: PROTOCOL_VERSION,
                        unit_id: Some(id.into()),
                        model: json!({"id":id,"kind":"document","blocks":[],"page":{}}),
                    },
                )
                .expect("create document");
        }
        Self {
            config,
            store: Some(store),
        }
    }
    fn store(&self) -> &Store {
        self.store.as_ref().expect("store remains open")
    }
    fn request(&self) -> ExternalAccessCreate {
        ExternalAccessCreate {
            protocol_version: PROTOCOL_VERSION,
            request_id: "invite".into(),
            token: "ab".repeat(32),
            display_name: "Guest".into(),
            actions: vec![Action::View, Action::Edit, Action::Chat],
            expires_at: config::now_ms() + 86_400_000,
        }
    }
}
impl Drop for Fixture {
    fn drop(&mut self) {
        self.store.take();
        let _ = std::fs::remove_dir_all(&self.config.data_dir);
    }
}
fn query(kind: &str, ids: Vec<String>) -> DirectoryRequest {
    DirectoryRequest {
        protocol_version: PROTOCOL_VERSION,
        kind: kind.into(),
        ids,
        after: String::new(),
        search: String::new(),
    }
}
#[test]
fn invitation_is_idempotent_document_scoped_and_survives_restart() {
    let mut fixture = Fixture::new();
    let input = fixture.request();
    let encoded = serde_json::to_value(&input).expect("serialize retry");
    let access = fixture
        .store()
        .create_external_access("doc", "owner", input)
        .expect("issue");
    let token = "ab".repeat(32);
    assert!(
        fixture.store().authenticate(&token).is_err(),
        "unaccepted credential cannot authenticate"
    );
    let retried = fixture
        .store()
        .create_external_access(
            "doc",
            "owner",
            serde_json::from_value(encoded.clone()).expect("retry input"),
        )
        .expect("retry");
    assert_eq!(access.access_id, retried.access_id);
    assert_eq!(
        fixture
            .store()
            .snapshot("doc", "owner", None)
            .expect("snapshot")
            .revision,
        0
    );
    let (_, identity) = fixture
        .store()
        .accept_external_access(&token, "离线访客🙂")
        .expect("accept");
    assert_eq!(identity.user_id, access.user_id);
    fixture
        .store()
        .authorize("doc", &identity.user_id, Action::Edit)
        .expect("allowed edit");
    fixture
        .store()
        .set_grants(
            "other",
            "owner",
            0,
            vec![Grant {
                grant_id: "wildcard".into(),
                user_id: "*".into(),
                scope: Scope::Unit,
                actions: vec![Action::View, Action::Edit],
                deny: false,
            }],
        )
        .expect("wildcard on unrelated document");
    assert!(
        fixture
            .store()
            .snapshot("other", &identity.user_id, None)
            .is_err()
    );
    assert!(
        fixture
            .store()
            .create_unit(
                &identity.user_id,
                CreateUnit {
                    protocol_version: 1,
                    unit_id: Some("escape".into()),
                    model: json!({"id":"escape","kind":"document","blocks":[],"page":{}})
                }
            )
            .is_err()
    );
    let directory = fixture
        .store()
        .directory("doc", "owner", query("mention", vec![]))
        .expect("offline directory");
    assert!(directory.members.iter().any(|member| member.user_id == identity.user_id && member.display_name == "离线访客🙂"));
    assert!(
        !directory
            .members
            .iter()
            .any(|member| member.user_id == "unrelated")
    );
    fixture.store.take();
    fixture.store = Some(Store::open(fixture.config.clone()).expect("reopen"));
    assert_eq!(
        fixture
            .store()
            .authenticate(&token)
            .expect("persisted acceptance")
            .display_name,
        "离线访客🙂"
    );
    assert_eq!(
        fixture
            .store()
            .create_external_access(
                "doc",
                "owner",
                serde_json::from_value(encoded).expect("retry input")
            )
            .expect("retry after restart")
            .access_id,
        access.access_id
    );
}
#[test]
fn revoked_access_cannot_resume_and_historical_chat_attribution_is_preserved() {
    let fixture = Fixture::new();
    let input = fixture.request();
    let token = input.token.clone();
    let access = fixture
        .store()
        .create_external_access("doc", "owner", input)
        .expect("issue");
    fixture
        .store()
        .accept_external_access(&token, "Original")
        .expect("accept");
    fixture
        .store()
        .send_chat(
            "doc",
            &access.user_id,
            ChatWrite {
                protocol_version: 1,
                request_id: "sent".into(),
                text: "before rename".into(),
            },
        )
        .expect("chat");
    fixture
        .store()
        .rename_external_identity(&access.user_id, "Updated")
        .expect("rename");
    assert_eq!(
        fixture
            .store()
            .chat("doc", "owner", None, 100)
            .expect("chat history")
            .messages[0]
            .display_name,
        "Original"
    );
    let ticket = fixture
        .store()
        .ticket("doc", &access.user_id)
        .expect("ticket");
    let revoke = || ExternalAccessUpdate {
        protocol_version: 1,
        expected_generation: access.generation,
        actions: access.actions.clone(),
        expires_at: access.expires_at,
        revoked: true,
    };
    fixture
        .store()
        .update_external_access("doc", "owner", &access.access_id, revoke())
        .expect("revoke");
    fixture
        .store()
        .update_external_access("doc", "owner", &access.access_id, revoke())
        .expect("lost revoke response retry");
    assert!(fixture.store().authenticate(&token).is_err());
    assert!(
        fixture
            .store()
            .consume_ticket("doc", ticket["ticket"].as_str().expect("token"))
            .is_err()
    );
    assert!(
        fixture
            .store()
            .accept_external_access(&token, "Reentry")
            .is_err()
    );
    assert!(
        fixture
            .store()
            .update_external_access(
                "doc",
                "owner",
                &access.access_id,
                ExternalAccessUpdate {
                    protocol_version: 1,
                    expected_generation: 1,
                    actions: access.actions,
                    expires_at: access.expires_at,
                    revoked: false
                }
            )
            .is_err()
    );
    let info = fixture
        .store()
        .directory("doc", "owner", query("info", vec![access.user_id.clone()]))
        .expect("historical member");
    assert_eq!(info.members[0].display_name, "Updated");
    assert!(!info.members[0].available);
    assert!(
        fixture
            .store()
            .directory("doc", "owner", query("mention", vec![access.user_id]))
            .expect("mention filter")
            .members
            .is_empty()
    );
}
#[test]
fn expiry_and_content_action_ceiling_apply_after_wildcard_grants() {
    let fixture = Fixture::new();
    let mut input = fixture.request();
    input.actions = vec![Action::View];
    let token = input.token.clone();
    let access = fixture
        .store()
        .create_external_access("doc", "owner", input)
        .expect("issue read only");
    fixture
        .store()
        .accept_external_access(&token, "Reader")
        .expect("accept");
    let policy = fixture
        .store()
        .permission_grants("doc", "owner")
        .expect("policy");
    fixture
        .store()
        .set_grants(
            "doc",
            "owner",
            policy["generation"].as_u64().expect("generation"),
            vec![Grant {
                grant_id: "broad".into(),
                user_id: "*".into(),
                scope: Scope::Unit,
                actions: vec![Action::View, Action::Edit, Action::Manage, Action::Restore],
                deny: false,
            }],
        )
        .expect("wildcard");
    for action in [Action::Edit, Action::Manage, Action::Restore] {
        assert!(
            fixture
                .store()
                .authorize("doc", &access.user_id, action)
                .is_err()
        );
    }
    fixture
        .store()
        .connection()
        .expect("connection")
        .execute(
            "UPDATE external_access SET expires_at=0 WHERE access_id=?",
            [&access.access_id],
        )
        .expect("expire without sleeping");
    assert!(fixture.store().authenticate(&token).is_err());
    assert!(
        fixture
            .store()
            .snapshot("doc", &access.user_id, None)
            .is_err()
    );
    let mut unsafe_input = fixture.request();
    unsafe_input.request_id = "unsafe".into();
    unsafe_input.actions.push(Action::Manage);
    assert!(
        fixture
            .store()
            .create_external_access("doc", "owner", unsafe_input)
            .is_err()
    );
}
