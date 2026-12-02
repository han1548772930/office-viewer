//! Initial attachment publication is atomic and remains an immutable retry key.

use base64::engine::general_purpose::STANDARD;
use serde_json::json;

use super::Fixture;
use crate::protocol::PROTOCOL_VERSION;
use crate::store::{self, CreateUnitWithMedia, PreparedMedia};

fn creation(unit: &str) -> CreateUnitWithMedia {
    use base64::Engine;

    let media = [
        b"first attachment".as_slice(),
        b"second attachment".as_slice(),
    ]
    .into_iter()
    .enumerate()
    .map(|(index, bytes)| PreparedMedia {
        media_id: format!("initial-media-{index}"),
        name: format!("attachment-{index}.bin"),
        mime_type: "application/octet-stream".into(),
        size: bytes.len(),
        sha256: store::digest(bytes),
        data_base64: STANDARD.encode(bytes),
    })
    .collect();
    CreateUnitWithMedia {
        protocol_version: PROTOCOL_VERSION,
        unit_id: unit.into(),
        model: json!({"id":unit,"kind":"document","blocks":[],"page":{},"metadata":{
            "attachments":[{"unitId":unit,"mediaId":"initial-media-0"},
                {"unitId":unit,"mediaId":"initial-media-1"}]}}),
        media,
    }
}

#[test]
fn creation_retries_keep_one_initial_snapshot_and_exact_binaries_after_restart() {
    let mut fixture = Fixture::new();
    let first = fixture
        .store()
        .create_unit_with_media("owner", creation("attachment-doc"))
        .expect("the model and its exact attachment bytes commit together");
    let repeated = fixture
        .store()
        .create_unit_with_media("owner", creation("attachment-doc"))
        .expect("an identical creation is idempotent");
    assert_eq!(repeated.model, first.model);
    assert_eq!(repeated.timestamp, first.timestamp);
    assert_eq!(repeated.revision, 0);
    assert_eq!(
        fixture
            .store()
            .media_manifest("attachment-doc", "owner")
            .expect("the owner can read the retained directory")
            .len(),
        2
    );
    fixture.reopen();
    let retained = fixture
        .store()
        .media("attachment-doc", "owner", "initial-media-1")
        .expect("the attachment survives a service restart");
    assert_eq!(retained.1, b"second attachment");
    let recovered = fixture
        .store()
        .create_unit_with_media("owner", creation("attachment-doc"))
        .expect("the immutable retry key survives the restart");
    assert_eq!(recovered.model, first.model);
    assert_eq!(recovered.timestamp, first.timestamp);
}

#[test]
fn a_failed_second_binary_insert_rolls_back_the_model_snapshot_and_first_binary() {
    let fixture = Fixture::new();
    fixture
        .store()
        .connection()
        .expect("the test owns the database")
        .execute_batch(
            "CREATE TRIGGER fail_second_initial_media BEFORE INSERT ON media
             WHEN NEW.media_id = 'initial-media-1'
             BEGIN SELECT RAISE(ABORT, 'test retained binary insertion failure'); END;",
        )
        .expect("the fixture injects a real mid-transaction persistence failure");
    assert!(
        fixture
            .store()
            .create_unit_with_media("owner", creation("failed-attachment-doc"))
            .is_err(),
        "an incomplete attachment directory must never publish its document"
    );
    let connection = fixture
        .store()
        .connection()
        .expect("the database remains usable");
    for table in ["units", "snapshots", "media", "media_refs"] {
        let count: i64 = connection
            .query_row(
                &format!("SELECT COUNT(*) FROM {table} WHERE unit_id=?"),
                ["failed-attachment-doc"],
                |row| row.get(0),
            )
            .expect("the fixture table exists");
        assert_eq!(count, 0, "{table} must roll back with the failed creation");
    }
}

#[test]
fn creation_rejects_foreign_ownership_corrupt_bytes_and_changed_retry_content() {
    let fixture = Fixture::new();
    fixture
        .store()
        .create_unit_with_media("owner", creation("attachment-doc"))
        .expect("the initial immutable model exists");
    assert!(
        fixture
            .store()
            .create_unit_with_media("alice", creation("attachment-doc"))
            .is_err(),
        "another user cannot claim an existing creation identity"
    );
    let mut changed = creation("attachment-doc");
    changed.model["name"] = json!("a different initial author");
    assert!(
        fixture
            .store()
            .create_unit_with_media("owner", changed)
            .is_err(),
        "the same identity cannot overwrite its initial author content"
    );
    let mut corrupt = creation("corrupt-attachment-doc");
    corrupt.media[1].sha256 = "0".repeat(64);
    assert!(
        fixture
            .store()
            .create_unit_with_media("owner", corrupt)
            .is_err(),
        "declared bytes must match their digest before publication"
    );
    assert!(
        fixture
            .store()
            .snapshot("corrupt-attachment-doc", "owner", None)
            .is_err(),
        "a failed preflight must not leave a document behind"
    );
    let bytes = fixture
        .store()
        .media("attachment-doc", "owner", "initial-media-0")
        .expect("failed retries leave the original retained resource intact")
        .1;
    assert_eq!(bytes, b"first attachment");
}
