use super::ChatWrite;
use crate::config::Config;
use crate::permissions::{Action, Grant, Scope};
use crate::protocol::{CreateUnit, PROTOCOL_VERSION};
use crate::store::Store;
use serde_json::json;

struct Fixture {
    path: std::path::PathBuf,
    config: Config,
    store: Option<Store>,
}
impl Fixture {
    fn new() -> Self {
        let path = std::env::temp_dir().join(format!("office-chat-{}", uuid::Uuid::new_v4()));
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
        let store = Store::open(config.clone()).expect("open chat fixture");
        store
            .create_identity("owner", "Owner")
            .expect("create owner");
        store
            .create_identity("reader", "Reader")
            .expect("create independent reader");
        store
            .create_unit(
                "owner",
                CreateUnit {
                    protocol_version: PROTOCOL_VERSION,
                    unit_id: Some("doc".into()),
                    model: json!({"id":"doc","kind":"document","blocks":[],"page":{}}),
                },
            )
            .expect("create chat document");
        Self {
            path,
            config,
            store: Some(store),
        }
    }
    fn store(&self) -> &Store {
        self.store.as_ref().expect("fixture remains open")
    }
}
impl Drop for Fixture {
    fn drop(&mut self) {
        self.store.take();
        let _ = std::fs::remove_dir_all(&self.path);
    }
}
fn request(id: &str, text: &str) -> ChatWrite {
    ChatWrite {
        protocol_version: PROTOCOL_VERSION,
        request_id: id.into(),
        text: text.into(),
    }
}

#[test]
fn utf16_chunking_preserves_emoji_and_atomic_retry_survives_reopen() {
    let mut fixture = Fixture::new();
    let text = format!("{}🙂\n第二行", "a".repeat(2047));
    let sent = fixture
        .store()
        .send_chat("doc", "owner", request("one", &text))
        .expect("send chunks");
    assert_eq!(
        sent.messages.len(),
        2,
        "surrogate pairs must not be cut at 2048"
    );
    assert_eq!(
        sent.messages
            .iter()
            .map(|message| message.text.as_str())
            .collect::<String>(),
        text,
        "no text may be dropped"
    );
    assert!(
        sent.messages
            .iter()
            .all(|message| message.text.encode_utf16().count() <= 2048),
        "chunk budget is UTF-16"
    );
    fixture.store.take();
    fixture.store = Some(Store::open(fixture.config.clone()).expect("reopen persisted chat"));
    let retry = fixture
        .store()
        .send_chat("doc", "owner", request("one", &text))
        .expect("retry confirmation");
    assert_eq!(retry.next_sequence, 2, "retry must not add messages");
    assert_eq!(
        retry.messages[0].timestamp, sent.messages[0].timestamp,
        "retry returns original acknowledgement"
    );
    assert_eq!(
        fixture
            .store()
            .snapshot("doc", "owner", None)
            .expect("read content")
            .revision,
        0,
        "chat never edits content history"
    );
    assert!(
        fixture
            .store()
            .send_chat("doc", "owner", request("one", "different"))
            .is_err(),
        "retry identity is immutable"
    );
}

#[test]
fn reader_chat_permission_does_not_grant_edit_and_is_revoked_before_retry() {
    let fixture = Fixture::new();
    let grant = |actions| Grant {
        grant_id: "reader".into(),
        user_id: "reader".into(),
        scope: Scope::Unit,
        actions,
        deny: false,
    };
    fixture
        .store()
        .set_grants("doc", "owner", 0, vec![grant(vec![Action::View])])
        .expect("grant view");
    assert!(
        fixture.store().chat("doc", "reader", None, 10).is_err(),
        "view alone is not chat"
    );
    fixture
        .store()
        .set_grants(
            "doc",
            "owner",
            1,
            vec![grant(vec![Action::View, Action::Chat])],
        )
        .expect("grant independent chat");
    let sent = fixture
        .store()
        .send_chat("doc", "reader", request("reader-msg", "Hello"))
        .expect("reader may chat");
    assert_eq!(
        sent.messages[0].display_name, "Reader",
        "author names come from the identity database"
    );
    assert!(
        fixture
            .store()
            .authorize("doc", "reader", Action::Edit)
            .is_err(),
        "chat does not enable content writes"
    );
    fixture
        .store()
        .set_grants("doc", "owner", 2, vec![grant(vec![Action::View])])
        .expect("revoke chat");
    assert!(
        fixture
            .store()
            .send_chat("doc", "reader", request("reader-msg", "Hello"))
            .is_err(),
        "even acknowledged retries recheck current ACL"
    );
    assert!(
        fixture.store().chat("doc", "reader", None, 10).is_err(),
        "revoked reader cannot read chat"
    );
}

#[test]
fn ordered_pages_and_invalid_inputs_do_not_publish_partial_messages() {
    let fixture = Fixture::new();
    for index in 0..5 {
        fixture
            .store()
            .send_chat("doc", "owner", request(&format!("msg-{index}"), "text"))
            .expect("append ordered message");
    }
    let latest = fixture
        .store()
        .chat("doc", "owner", None, 2)
        .expect("latest page");
    assert_eq!(
        latest.messages[0].sequence, 4,
        "initial page shows the latest messages"
    );
    let earlier = fixture
        .store()
        .chat("doc", "owner", Some(0), 2)
        .expect("first page");
    assert!(earlier.has_more, "continuation is explicit");
    assert_eq!(
        earlier.next_sequence, 2,
        "cursor includes only returned messages"
    );
    for invalid in [String::new(), " \n".into(), "x".repeat(32_769)] {
        assert!(
            fixture
                .store()
                .send_chat("doc", "owner", request("invalid", &invalid))
                .is_err(),
            "invalid input never commits a prefix"
        );
    }
    assert_eq!(
        fixture
            .store()
            .chat("doc", "owner", Some(5), 10)
            .expect("after tail")
            .messages
            .len(),
        0,
        "failed writes append nothing"
    );
    assert!(
        fixture.store().chat("doc", "owner", Some(6), 10).is_err(),
        "future cursor is invalid"
    );
    fixture
        .store()
        .disable_identity("owner")
        .expect("disable owner");
    assert!(
        fixture.store().chat("doc", "owner", None, 10).is_err(),
        "disabled owner loses chat access"
    );
}
