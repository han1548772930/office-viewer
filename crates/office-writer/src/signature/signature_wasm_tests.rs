use js_sys::{Array, Reflect, Uint8Array};
use office_wasm_bridge;
use office_wasm_bridge::{TaskBudget, TaskControl, TaskKind};
use wasm_bindgen::JsValue;
use wasm_bindgen_test::wasm_bindgen_test;

use super::{MaterialBuffer, SignatureInspection};
use crate::package_signature::tests::{self, ARCHIVE_FIRST, ARCHIVE_PART};
use crate::signature_evidence_wasm;

fn context() -> TaskControl {
    TaskControl {
        protocol_version: office_wasm_bridge::CONTROL_VERSION,
        request_id: "signature-material".into(),
        unit_id: "signed-document".into(),
        base_revision: 2,
        kind: TaskKind::OfficeSignature,
        budget: TaskBudget {
            max_input_bytes: 4096,
            max_output_bytes: 4096,
            max_working_bytes: 16384,
        },
    }
}

#[wasm_bindgen_test]
fn public_material_copies_are_independent_and_survive_owner_release() {
    let mut material = MaterialBuffer::default();
    let span = material
        .append(&[11, 22, 33], 4096)
        .expect("bounded public bytes append");
    assert_eq!(
        span.byte_length, 3,
        "material spans cover only the actual public bytes"
    );
    let mut owner = SignatureInspection {
        context: context(),
        reports: Vec::new(),
        signatures: Vec::new(),
        certificates: Vec::new(),
        material,
        transfer: Default::default(),
    };
    let first = owner.copy_material().expect("public material copy");
    first.set_index(0, 99);
    let second = owner
        .copy_material()
        .expect("second independent material copy");
    assert_eq!(
        second.get_index(0),
        11,
        "JS writes must not mutate retained WASM owner data"
    );
    let metadata = owner.metadata().expect("typed metadata serializes");
    let transfer = Reflect::get(&metadata, &JsValue::from_str("transfer")).expect("transfer DTO");
    assert_eq!(
        Reflect::get(&transfer, &JsValue::from_str("outputCopies"))
            .expect("copy counter")
            .as_f64(),
        Some(2.0),
        "each independent copy is counted"
    );
    drop(owner);
    assert_eq!(
        second.to_vec(),
        [11, 22, 33],
        "independent output remains valid after owner release"
    );
}

#[wasm_bindgen_test(async)]
async fn signature_input_rejects_wrong_domain_and_small_budget() {
    let bytes = Uint8Array::from([1, 2, 3].as_slice());
    let mut control = context();
    control.kind = TaskKind::Export;
    let result = super::inspect_package_signatures_with_references(
        bytes.clone(),
        office_wasm_bridge::to_control(&control).expect("control DTO"),
        None,
        None,
    )
    .await;
    assert!(
        result.is_err(),
        "an export domain cannot call the signature binding"
    );
    control.kind = TaskKind::OfficeSignature;
    control.budget.max_input_bytes = 2;
    let result = super::inspect_package_signatures_with_references(
        bytes.clone(),
        office_wasm_bridge::to_control(&control).expect("control DTO"),
        None,
        None,
    )
    .await;
    assert!(
        result.is_err(),
        "input budget is checked before allocating package data"
    );
    assert_eq!(
        bytes.to_vec(),
        [1, 2, 3],
        "failed binding must not detach or mutate caller bytes"
    );
}

#[wasm_bindgen_test(async)]
async fn external_signature_sources_are_checked_and_counted_at_wasm_ingress() {
    let package = tests::archive_input();
    let input = Uint8Array::from(package.as_slice());
    let mut control = context();
    control.budget = TaskBudget {
        max_input_bytes: 100_000,
        max_output_bytes: 100_000,
        max_working_bytes: 4_000_000,
    };
    let uris = Array::new();
    uris.push(&JsValue::from_str(
        "https://files.example.invalid/report.xml",
    ));
    let sources = Array::new();
    let bytes = Uint8Array::from([65, 66, 67].as_slice());
    sources.push(bytes.as_ref());
    let mut owner = super::inspect_package_signatures_with_references(
        input.clone(),
        office_wasm_bridge::to_control(&control).expect("inspection DTO"),
        Some(uris.clone()),
        Some(sources.clone()),
    )
    .await
    .expect("a supplied file remains independent of the package input");
    let metadata = owner.metadata().expect("inspection metadata");
    let transfer = Reflect::get(&metadata, &JsValue::from_str("transfer")).expect("copy stats");
    assert_eq!(
        Reflect::get(&transfer, &JsValue::from_str("inputBytes"))
            .expect("ingress bytes")
            .as_f64(),
        Some((package.len() + 3) as f64),
        "each supplied file is included in ingress accounting"
    );
    drop(owner);
    assert_eq!(
        bytes.to_vec(),
        b"ABC",
        "inspection leaves the caller's reference buffer intact"
    );
    control.budget.max_input_bytes = package.len() as u32;
    let overflow = super::inspect_package_signatures_with_references(
        input,
        office_wasm_bridge::to_control(&control).expect("bounded inspection DTO"),
        Some(uris),
        Some(sources),
    )
    .await;
    assert!(
        overflow.is_err(),
        "package and detached sources share the input budget"
    );
}

#[wasm_bindgen_test(async)]
async fn archive_owner_consumes_the_package_and_counts_tsp_copies() {
    let input = tests::archive_input();
    let bytes = Uint8Array::from(input.as_slice());
    let nonce = Uint8Array::from([1; 16].as_slice());
    let mut control = context();
    control.budget = TaskBudget {
        max_input_bytes: 100_000,
        max_output_bytes: 100_000,
        max_working_bytes: 4_000_000,
    };
    let mut options = serde_json::json!({ "partName": ARCHIVE_PART });
    let dto = office_wasm_bridge::to_control(&control).expect("signature task DTO");
    let mut owner = super::prepare_package_archive_timestamp_with_references(
        bytes.clone(),
        nonce,
        dto,
        office_wasm_bridge::to_control(&options).expect("archive DTO"),
        None,
        None,
        None,
    )
    .await
    .expect("signed part and request are retained");
    let request = owner
        .copy_request()
        .expect("copy original timestamp request");
    let original_first_byte = request.get_index(0);
    request.set_index(0, 0);
    assert_eq!(
        owner
            .copy_request()
            .expect("repeat independent copy")
            .get_index(0),
        original_first_byte,
        "mutating a JS request cannot change its retained WASM copy",
    );
    let reply = Uint8Array::from(ARCHIVE_FIRST);
    let mut output = owner
        .finish_archive_timestamp(reply.clone())
        .expect("matching first reply");
    assert!(
        owner.copy_request().is_err(),
        "successful finish consumes the prepare owner"
    );
    assert!(
        owner.finish_archive_timestamp(reply).is_err(),
        "the same response cannot reuse the owner"
    );
    drop(owner);
    assert_eq!(
        bytes.to_vec(),
        input,
        "the input file remains independently owned by JS"
    );
    assert!(
        !output
            .copy_bytes()
            .expect("independent archive output")
            .to_vec()
            .is_empty(),
        "the completed file outlives its preparation owner"
    );
    let metadata = output.metadata().expect("archive output metadata");
    let transfer = Reflect::get(&metadata, &JsValue::from_str("transfer")).expect("transfer DTO");
    assert_eq!(
        Reflect::get(&transfer, &JsValue::from_str("inputBytes"))
            .expect("input copy count")
            .as_f64(),
        Some((input.len() + 16 + ARCHIVE_FIRST.len()) as f64),
        "all package, nonce and response ingress bytes are counted",
    );
    options["partName"] = serde_json::json!("docProps/ordinary.xml");
    let failure = super::prepare_package_archive_timestamp_with_references(
        bytes,
        Uint8Array::from([1; 16].as_slice()),
        office_wasm_bridge::to_control(&control).expect("signature task DTO"),
        office_wasm_bridge::to_control(&options).expect("ordinary part DTO"),
        None,
        None,
        None,
    )
    .await;
    assert!(
        failure.is_err(),
        "an authored payload cannot obtain a signature owner"
    );
}

#[wasm_bindgen_test(async)]
async fn revocation_evidence_survives_owner_release_and_counts_ingress() {
    const CRL: &[u8] =
        include_bytes!("../../../office-io-common/tests/fixtures/office-signatures/revoked.der");
    let mut control = context();
    control.budget.max_working_bytes = 2_000_000;
    let input = Uint8Array::from(CRL);
    let mut owner = signature_evidence_wasm::inspect_signature_crl(
        input,
        office_wasm_bridge::to_control(&control).expect("CRL control DTO"),
        office_wasm_bridge::to_control(&["02"]).expect("serial query DTO"),
    )
    .await
    .expect("X.509 CRL should cross the signature binding");
    let first = owner
        .copy_material()
        .expect("first independent CRL material");
    let second = owner
        .copy_material()
        .expect("second independent CRL material");
    assert!(first.length() > 0, "the CRL owner retains signed material");
    let original = second.get_index(0);
    first.set_index(0, original ^ 0xff);
    let metadata = owner.metadata().expect("typed CRL metadata");
    let transfer = Reflect::get(&metadata, &JsValue::from_str("transfer")).expect("copy ledger");
    assert_eq!(
        Reflect::get(&transfer, &JsValue::from_str("inputBytes"))
            .expect("ingress bytes")
            .as_f64(),
        Some(CRL.len() as f64)
    );
    assert_eq!(
        Reflect::get(&transfer, &JsValue::from_str("outputCopies"))
            .expect("output copies")
            .as_f64(),
        Some(2.0)
    );
    drop(owner);
    assert_eq!(
        second.get_index(0),
        original,
        "independent output remains valid after owner release"
    );
}

#[wasm_bindgen_test(async)]
async fn ocsp_response_owner_returns_independent_material_and_bound_context() {
    const OCSP: &[u8] =
        include_bytes!("../../../office-io-common/tests/fixtures/office-signatures/good.ocsp");
    let mut control = context();
    control.budget.max_working_bytes = 2_000_000;
    control.budget.max_output_bytes = 32_768;
    let mut owner = signature_evidence_wasm::inspect_signature_ocsp(
        Uint8Array::from(OCSP),
        office_wasm_bridge::to_control(&control).expect("OCSP control DTO"),
    )
    .await
    .expect("OCSP response should decode in the writer WASM");
    let bytes = owner
        .copy_material()
        .expect("independent outbound material");
    let info = owner.metadata().expect("metadata bound to the owner");
    let result =
        Reflect::get(&info, &JsValue::from_str("ocspResponse")).expect("OCSP response metadata");
    let report = Reflect::get(&result, &JsValue::from_str("info")).expect("signed response facts");
    assert!(
        Reflect::get(&report, &JsValue::from_str("responderKeyHash"))
            .expect("responder key hash")
            .is_string(),
        "the fixture contains the ResponderID by-key choice"
    );
    assert_eq!(
        Reflect::get(&info, &JsValue::from_str("byteLength"))
            .expect("material length")
            .as_f64(),
        Some(f64::from(bytes.length()))
    );
    drop(owner);
    assert!(
        bytes.length() > 0 && bytes.get_index(0) != 0,
        "independent bytes survive releasing the Rust owner"
    );
}
