//! Durable PDF units use the shared confirmed journal and permissions.

use base64::engine::general_purpose::STANDARD;
use serde_json::{Value, json};

use super::{Fixture, grant, id, key, request};
use crate::permissions::{Action, Scope};
use crate::protocol::{CreateUnit, Mutation, PROTOCOL_VERSION};
use crate::store::{self, CreateUnitWithMedia, PreparedMedia, RestoreRequest};

fn model(unit: &str, source: Value) -> Value {
    json!({"kind":"pdf", "version":1, "id":unit, "name":"Field report", "source":source,
        "pages":[{"id":"p1","sourceIndex":0,"width":240,"height":320,"rotation":0,
                "annotations":[],"removedAnnotations":[],"formValues":[]},
            {"id":"p2","sourceIndex":1,"width":320,"height":260,"rotation":0,
                "annotations":[],"removedAnnotations":[],"formValues":[]}], "imageAssets":[]})
}

fn resource(unit: &str, bytes: &[u8]) -> Value {
    let hash = store::digest(bytes);
    let unit_hash = store::digest(unit.as_bytes());
    json!({"unitId":unit,"mediaId":format!("pdf-{unit_hash}-pdf-{hash}"),"size":bytes.len(),"sha256":hash})
}

fn creation(unit: &str, bytes: &[u8]) -> CreateUnitWithMedia {
    use base64::Engine;

    let source = resource(unit, bytes);
    let media = PreparedMedia {
        media_id: source["mediaId"]
            .as_str()
            .expect("derived media identity")
            .into(),
        name: "source.pdf".into(),
        mime_type: "application/pdf".into(),
        size: bytes.len(),
        sha256: store::digest(bytes),
        data_base64: STANDARD.encode(bytes),
    };
    CreateUnitWithMedia {
        protocol_version: PROTOCOL_VERSION,
        unit_id: unit.into(),
        model: model(unit, source),
        media: vec![media],
    }
}

#[test]
fn pdf_image_formats_stage_and_reopen_with_the_original_confirmed_media() {
    // Media-binding fixtures only. Frontend Worker and native PDF tests decode real images.
    for format in ["avif", "bmp", "gif", "jpeg", "png", "webp"] {
        let mut fixture = Fixture::new();
        let unit = format!("durable-pdf-{format}");
        fixture
            .store()
            .create_unit_with_media("owner", creation(&unit, b"%PDF source fixture"))
            .expect("create the PDF before staging authored media");
        let bytes = format!("{format} media-binding fixture").into_bytes();
        let sha256 = store::digest(&bytes);
        let media_id = format!("pdf-{}-{format}-{sha256}", store::digest(unit.as_bytes()));
        fixture
            .store()
            .stage_pdf_media(
                &unit,
                "owner",
                &media_id,
                &format!("image/{format}"),
                &format!("sample.{format}"),
                &bytes,
            )
            .expect("stage the original format without converting media on the server");
        let image_reference = json!({"unitId":unit, "mediaId":media_id,
            "size":bytes.len(), "sha256":sha256});
        let changes = request(
            &format!("insert-{format}"),
            0,
            vec![
                Mutation::Set {
                    path: vec![key("imageAssets")],
                    value: json!([{"id":"image", "format":format, "reference":image_reference}]),
                },
                Mutation::Set {
                    path: vec![key("pages"), id("p1"), key("contentObjects")],
                    value: json!([{"id":"image-object", "kind":"image", "image":{"assetId":"image"}}]),
                },
            ],
        );
        fixture
            .store()
            .commit(&unit, "owner", changes)
            .expect("confirm the image and its owning page atomically");
        fixture.reopen();
        let stored = fixture
            .store()
            .media(&unit, "owner", &media_id)
            .expect("original media remains readable after server restart");
        assert_eq!(
            stored.1, bytes,
            "the server must retain original image bytes"
        );
        assert!(
            fixture
                .store()
                .stage_pdf_media(
                    &unit,
                    "owner",
                    &media_id,
                    "image/svg+xml",
                    "bad.svg",
                    &bytes
                )
                .is_err(),
            "an unregistered PDF image format must not reuse confirmed media"
        );
    }
}

#[test]
fn pdf_media_history_and_export_remain_bound_to_confirmed_revision_after_restart() {
    let mut fixture = Fixture::new();
    let unit = "durable-pdf";
    let initial_bytes = b"%PDF-1.7 original fixture";
    let replacement = b"%PDF-1.7 jointly edited fixture";
    let replacement_reference = resource(unit, replacement);
    let media_id = replacement_reference["mediaId"]
        .as_str()
        .expect("replacement ID");
    let written = fixture
        .store()
        .create_unit_with_media("owner", creation(unit, initial_bytes))
        .expect("create PDF and original bytes atomically");
    assert_eq!(written.revision, 0);
    fixture
        .store()
        .set_grants(
            unit,
            "owner",
            0,
            vec![grant("pdf-view", Scope::Unit, vec![Action::View], false)],
        )
        .expect("grant PDF viewing without export");
    let change = request(
        "pdf-source-replacement",
        0,
        vec![Mutation::Set {
            path: vec![key("source")],
            value: replacement_reference.clone(),
        }],
    );
    let missing = fixture
        .store()
        .commit(unit, "owner", change.clone())
        .expect_err("never confirm a missing PDF resource");
    assert_eq!(missing.status, 400);
    fixture
        .store()
        .stage_pdf_media(
            unit,
            "owner",
            media_id,
            "application/pdf",
            "replacement.pdf",
            replacement,
        )
        .expect("stage immutable replacement");
    assert!(
        fixture.store().media(unit, "alice", media_id).is_err(),
        "only the uploader can read the unconfirmed resource"
    );
    assert_eq!(
        fixture
            .store()
            .media_manifest(unit, "alice")
            .expect("viewer can list confirmed media")
            .len(),
        1
    );
    let confirmed = fixture
        .store()
        .commit(unit, "owner", change.clone())
        .expect("confirmed snapshot and media binding");
    assert_eq!(confirmed.server_revision, 1);
    assert_eq!(
        fixture
            .store()
            .commit(unit, "owner", change)
            .expect("same retry returns receipt")
            .server_revision,
        1
    );
    assert_eq!(
        fixture
            .store()
            .media(unit, "alice", media_id)
            .expect("viewer can read confirmed resources")
            .1,
        replacement
    );
    assert_eq!(
        fixture
            .store()
            .pdf_export_snapshot(unit, "alice", Some(1))
            .expect_err("view and export are distinct")
            .status,
        403
    );
    fixture.reopen();
    let restored = fixture
        .store()
        .restore(
            unit,
            "owner",
            RestoreRequest {
                protocol_version: PROTOCOL_VERSION,
                request_id: "restore-revision-zero".into(),
                client_id: "restore-client".into(),
                base_server_revision: 1,
                source_revision: 0,
            },
        )
        .expect("restore creates a new confirmed revision");
    assert_eq!(restored.server_revision, 2);
    assert_eq!(
        fixture
            .store()
            .pdf_export_snapshot(unit, "owner", Some(1))
            .expect("export exact confirmed revision")
            .model["source"],
        replacement_reference
    );
    assert_eq!(
        fixture
            .store()
            .pdf_export_snapshot(unit, "owner", None)
            .expect("export latest confirmed revision")
            .model["source"],
        written.model["source"]
    );
    assert_eq!(
        fixture
            .store()
            .history(unit, "owner", None, 5)
            .expect("retain old history")
            .versions
            .iter()
            .map(|item| item.revision)
            .collect::<Vec<_>>(),
        [2, 1, 0]
    );
    assert!(
        fixture
            .store()
            .delete_media(unit, "owner", media_id)
            .is_err(),
        "historical PDF still owns its media after restore"
    );
}

#[test]
fn pdf_rebases_disjoint_pages_and_checks_scoped_rights_on_the_actual_page() {
    let fixture = Fixture::new();
    let store = fixture.store();
    let unit = "scoped-pdf";
    store
        .create_unit_with_media("owner", creation(unit, b"%PDF-1.7 PDF page scope fixture"))
        .expect("create shared PDF");
    store
        .set_grants(
            unit,
            "owner",
            0,
            vec![
                grant("pdf-view", Scope::Unit, vec![Action::View], false),
                grant(
                    "second-page",
                    Scope::Entity { id: "p2".into() },
                    vec![Action::Edit],
                    false,
                ),
            ],
        )
        .expect("grant editing one page");
    let rotate = |page: &str| Mutation::Set {
        path: vec![key("pages"), id(page), key("rotation")],
        value: json!(90),
    };
    store
        .commit(unit, "owner", request("owner-p1", 0, vec![rotate("p1")]))
        .expect("first client's independent page edit");
    store
        .commit(unit, "alice", request("alice-p2", 0, vec![rotate("p2")]))
        .expect("rebase authorized page edit from the same original revision");
    assert_eq!(
        store
            .commit(
                unit,
                "alice",
                request("alice-wrong-page", 2, vec![rotate("p1")])
            )
            .expect_err("reject a different page")
            .status,
        403
    );
    let snapshot = store
        .snapshot(unit, "owner", None)
        .expect("load the acknowledged PDF");
    assert_eq!(snapshot.revision, 2);
    assert_eq!(snapshot.model["pages"][0]["rotation"], 90);
    assert_eq!(snapshot.model["pages"][1]["rotation"], 90);
}

#[test]
fn pdf_creation_requires_real_unit_bound_media_and_removes_no_existing_units_on_failure() {
    let fixture = Fixture::new();
    let unit = "invalid-pdf";
    let bytes = b"%PDF-1.7 no stored resource";
    let result = fixture.store().create_unit(
        "owner",
        CreateUnit {
            protocol_version: PROTOCOL_VERSION,
            unit_id: Some(unit.into()),
            model: model(unit, resource(unit, bytes)),
        },
    );
    assert!(
        result.is_err(),
        "a plain creation cannot publish a model with an absent resource"
    );
    assert!(
        fixture.store().snapshot(unit, "owner", None).is_err(),
        "a failed PDF creation leaves no unit"
    );
    let mut wrong = creation(unit, bytes);
    wrong.model["source"]["unitId"] = json!("doc");
    assert!(
        fixture
            .store()
            .create_unit_with_media("owner", wrong)
            .is_err(),
        "foreign resources must not be retained"
    );
    assert!(
        fixture.store().snapshot("doc", "owner", None).is_ok(),
        "the unrelated unit remains readable"
    );
}

#[test]
fn pdf_scoped_form_and_annotation_actions_are_checked_on_stable_author_paths() {
    let fixture = Fixture::new();
    let store = fixture.store();
    let unit = "pdf-form-and-comment";
    store
        .create_unit_with_media("owner", creation(unit, b"%PDF-1.7 scoped author fixture"))
        .expect("create PDF for scoped permissions");
    store
        .set_grants(
            unit,
            "owner",
            0,
            vec![
                grant("pdf-view", Scope::Unit, vec![Action::View], false),
                grant(
                    "approved-field",
                    Scope::Entity {
                        id: "contact-name".into(),
                    },
                    vec![Action::Edit],
                    false,
                ),
                grant(
                    "page-comment",
                    Scope::Entity { id: "p1".into() },
                    vec![Action::Comment],
                    false,
                ),
            ],
        )
        .expect("separately grant a field and a page's annotations");
    let field = |field_id: &str| Mutation::Insert {
        path: vec![key("pages"), id("p1"), key("formValues")],
        value: json!({"id":field_id,"fieldId":field_id,"value":{"kind":"text","text":"A name"}}),
        before_id: None,
    };
    store
        .commit(
            unit,
            "alice",
            request("permitted-field", 0, vec![field("contact-name")]),
        )
        .expect("independently authorized native field is editable");
    assert_eq!(
        store
            .commit(
                unit,
                "alice",
                request("other-field", 1, vec![field("account-number")])
            )
            .expect_err("other fields require separate permission")
            .status,
        403
    );
    let annotation = |page: &str| Mutation::Insert {
        path: vec![key("pages"), id(page), key("annotations")],
        value: json!({"id":"note","kind":"text","bounds":[0.1,0.1,0.2,0.2],
            "quads":[],"strokes":[],"color":[1,0.8,0],"lineWidth":1.5,
            "opacity":1,"content":"Review note","author":"Alice","rotation":0}),
        before_id: None,
    };
    store
        .commit(
            unit,
            "alice",
            request("permitted-comment", 1, vec![annotation("p1")]),
        )
        .expect("comment access supports native annotations independently of edit");
    let denied = store
        .commit(
            unit,
            "alice",
            request("other-page", 2, vec![annotation("p2")]),
        )
        .expect_err("another page requires its own comment permission");
    assert_eq!(denied.status, 403);
    store
        .commit(
            unit,
            "alice",
            request(
                "permitted-field-update",
                2,
                vec![Mutation::Set {
                    path: vec![
                        key("pages"),
                        id("p1"),
                        key("formValues"),
                        id("contact-name"),
                        key("value"),
                        key("text"),
                    ],
                    value: json!("Updated name"),
                }],
            ),
        )
        .expect("a later transaction uses the same field identity");
    let layer = |page: &str| Mutation::Set {
        path: vec![key("pages"), id(page), key("annotationOrder")],
        value: json!([{"id":"note"}]),
    };
    let denied = store.commit(unit, "alice", request("other-layer", 3, vec![layer("p2")]))
        .expect_err("layer order is restricted to the granted page");
    assert_eq!(denied.status, 403);
    store.commit(unit, "alice", request("note-layer", 3, vec![layer("p1")]))
        .expect("the same comment grant applies to note order");
    let document = store
        .snapshot(unit, "alice", None)
        .expect("read authorized PDF");
    assert_eq!(document.revision, 4);
    assert_eq!(document.model["pages"][0]["annotationOrder"][0]["id"], "note");
    assert_eq!(
        document.model["pages"][0]["formValues"][0]["value"]["text"],
        "Updated name"
    );
    assert_eq!(
        document.model["pages"][0]["annotations"][0]["content"],
        "Review note"
    );
}

#[test]
fn editable_pdf_annotation_geometry_and_stroke_are_validated_before_persistence() {
    let mut fixture = Fixture::new();
    let unit = "pdf-annotation-geometry";
    let mut payload = creation(unit, b"%PDF fixture");
    let annotation = json!({
        "id":"a", "kind":"highlight", "bounds":[0.1,0.1,0.5,0.5],
        "frame":{"bounds":[0.2,0.2,0.4,0.4],"angle":45,"flipX":false,"flipY":true},
        "paint":{"color":[0.2,0.3,0.4],"inheritOpacity":false,"style":{
            "opacity":0.4,"dash":[4,2],"dashPhase":1,"lineCap":"round","lineJoin":"bevel","miterLimit":10
        }}
    });
    payload.model["pages"][0]["annotations"] = json!([annotation]);
    let store = fixture.store();
    store.create_unit_with_media("owner", payload).expect("valid placement and stroke");
    for (index, path, value) in [
        (0, vec![key("frame"), key("angle")], json!(360)),
        (1, vec![key("paint"), key("style"), key("dash")], json!([0,0])),
        (2, vec![key("paint"), key("color")], json!([0,2,0])),
    ] {
        let mut target = vec![key("pages"), id("p1"), key("annotations"), id("a")];
        target.extend(path);
        store.commit(unit, "owner", request(&format!("invalid-style-{index}"), 0,
            vec![Mutation::Set { path: target, value }])).expect_err("invalid annotation patch");
    }
    let snapshot = store.snapshot(unit, "owner", None).unwrap();
    assert_eq!(snapshot.revision, 0);
    assert_eq!(snapshot.model["pages"][0]["annotations"][0], annotation);
}

#[test]
fn pdf_link_movement_requires_a_native_reference_and_valid_geometry() {
    let unit = "pdf-link-move";
    let mut document = model(unit, resource(unit, b"%PDF fixture"));
    document["pages"][0]["removedLinks"] = json!([{"id":"native-link-0-1"}]);
    document["pages"][0]["links"] = json!([{
        "id":"native-link-0-1", "bounds":[0.1,0.4,0.7,0.5], "preserveSourceTarget":true,
        "target":{"kind":"page","pageId":"p2"}
    }]);
    crate::pdf_model::validate(&document, unit).expect("native action reference");
    for (field, value) in [
        ("bounds", json!([0,0,1,0])), ("bounds", json!([-0.1,0,1,1])),
        ("preserveSourceTarget", json!(false)), ("id", json!("office-link-2")),
        ("target", json!({"kind":"uri","url":"file:///tmp/other"})),
    ] {
        let mut invalid = document.clone();
        invalid["pages"][0]["links"][0][field] = value;
        assert!(crate::pdf_model::validate(&invalid, unit).is_err(), "{field}");
    }
    document["pages"][0]["sourceIndex"] = Value::Null;
    assert!(crate::pdf_model::validate(&document, unit).is_err());
    document["pages"][0]["removedLinks"] = json!([]);
    document["pages"][0]["links"][0].as_object_mut().unwrap().remove("preserveSourceTarget");
    document["pages"][0]["links"][0]["id"] = json!("office-link-2");
    crate::pdf_model::validate(&document, unit).expect("authored link on blank page");
}

#[test]
fn stamp_frame_uses_the_authored_rotation_and_rejects_a_forged_envelope() {
    let unit = "pdf-stamp-geometry";
    let mut document = model(unit, resource(unit, b"%PDF fixture"));
    let page = &mut document["pages"][0];
    page["width"] = json!(400);
    page["height"] = json!(600);
    page["rotation"] = json!(0);
    page["annotations"] = json!([{
        "id":"stamp", "kind":"stamp", "stampName":"Draft", "rotation":90,
        "bounds":[0.4,0.2,0.6,0.8],
        "frame":{"bounds":[0.3,0.35,0.7,0.65],"angle":90,"flipX":true,"flipY":false}
    }]);
    crate::pdf_model::validate(&document, unit).expect("authored stamp placement");
    document["pages"][0]["annotations"][0]["bounds"][0] = json!(0.2);
    crate::pdf_model::validate(&document, unit).expect_err("inconsistent stamp envelope");
}
