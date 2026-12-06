use js_sys::Uint8Array;
use office_wasm_bridge::{TaskBudget, TaskControl, TaskKind};
use wasm_bindgen_test::wasm_bindgen_test;

fn context() -> TaskControl {
    TaskControl {
        protocol_version: office_wasm_bridge::CONTROL_VERSION,
        request_id: "pfx-owner".into(),
        unit_id: "signed-file".into(),
        base_revision: 1,
        kind: TaskKind::OfficeSignature,
        budget: TaskBudget {
            max_input_bytes: 4096,
            max_output_bytes: 4096,
            max_working_bytes: 1024 * 1024,
        },
    }
}
#[wasm_bindgen_test(async)]
async fn rejects_wrong_domain_and_budget_without_touching_input_password() {
    let input = Uint8Array::from([0x30, 0].as_slice());
    let password = Uint8Array::from(b"secret".as_slice());
    let mut control = context();
    control.kind = TaskKind::Export;
    let result = super::decode_signature_pkcs12(
        input.clone(),
        password.clone(),
        office_wasm_bridge::to_control(&control).expect("DTO"),
    )
    .await;
    assert!(
        result.is_err(),
        "wrong task domain cannot create a secret owner"
    );
    control.kind = TaskKind::OfficeSignature;
    control.budget.max_input_bytes = 1;
    let result = super::decode_signature_pkcs12(
        input.clone(),
        password.clone(),
        office_wasm_bridge::to_control(&control).expect("DTO"),
    )
    .await;
    assert!(result.is_err(), "budget rejects before copying secrets");
    assert_eq!(
        password.to_vec(),
        b"secret",
        "caller input stays caller-owned"
    );
}

fn tlv(tag: u8, values: &[&[u8]]) -> Vec<u8> {
    let bytes = values.concat();
    let mut output = vec![tag];
    if bytes.len() < 128 {
        output.push(bytes.len() as u8);
    } else {
        output.extend_from_slice(&[0x81, bytes.len() as u8]);
    }
    output.extend(bytes);
    output
}
fn fixture() -> Vec<u8> {
    let key = [
        0x30, 17, 2, 1, 0, 0x30, 5, 6, 3, 0x2b, 0x65, 0x70, 4, 5, 4, 3, 1, 2, 3,
    ];
    let key_oid = [6, 11, 0x2a, 0x86, 0x48, 0x86, 0xf7, 13, 1, 12, 10, 1, 1];
    let cert_oid = [6, 11, 0x2a, 0x86, 0x48, 0x86, 0xf7, 13, 1, 12, 10, 1, 3];
    let x509_oid = [6, 10, 0x2a, 0x86, 0x48, 0x86, 0xf7, 13, 1, 9, 22, 1];
    let data_oid = [6, 9, 0x2a, 0x86, 0x48, 0x86, 0xf7, 13, 1, 7, 1];
    let key_bag = tlv(0x30, &[&key_oid, &tlv(0xa0, &[&key])]);
    let certificate = tlv(0x30, &[&x509_oid, &tlv(0xa0, &[&[4, 2, 0x30, 0]])]);
    let cert_bag = tlv(0x30, &[&cert_oid, &tlv(0xa0, &[&certificate])]);
    let safe = tlv(0x30, &[&key_bag, &cert_bag]);
    let content = tlv(0x30, &[&data_oid, &tlv(0xa0, &[&tlv(4, &[&safe])])]);
    let auth = tlv(0x30, &[&content]);
    let content = tlv(0x30, &[&data_oid, &tlv(0xa0, &[&tlv(4, &[&auth])])]);
    tlv(0x30, &[&[2, 1, 3], &content])
}
#[wasm_bindgen_test(async)]
async fn pfx_secret_copies_survive_owner_release_and_memory_growth() {
    use wasm_bindgen::JsCast;
    let input = Uint8Array::from(fixture().as_slice());
    let password = Uint8Array::new_with_length(0);
    let mut owner = super::decode_signature_pkcs12(
        input,
        password,
        office_wasm_bridge::to_control(&context()).expect("DTO"),
    )
    .await
    .expect("bounded format owner");
    let first = owner.copy_key(0).expect("first key copy");
    first.set_index(0, 0);
    let second = owner.copy_key(0).expect("independent copy");
    assert_eq!(
        second.get_index(0),
        0x30,
        "JS cannot mutate a retained private key through its copy"
    );
    assert!(owner.copy_key(1).is_err(), "absent key indices are checked");
    let certificate = owner.copy_certificate(0).expect("public certificate copy");
    drop(owner);
    let memory: js_sys::WebAssembly::Memory = wasm_bindgen::memory().unchecked_into();
    memory.grow(1);
    assert_eq!(
        second.get_index(0),
        0x30,
        "independent output survives owner wipe and memory.grow"
    );
    assert_eq!(
        certificate.to_vec(),
        [0x30, 0],
        "public copy survives owner release"
    );
    second.fill(0, 0, second.length());
}
#[wasm_bindgen_test(async)]
async fn pkcs8_owner_returns_independent_secret_and_counts_copies() {
    let input = Uint8Array::from(
        [
            0x30, 17, 2, 1, 0, 0x30, 5, 6, 3, 0x2b, 0x65, 0x70, 4, 5, 4, 3, 1, 2, 3,
        ]
        .as_slice(),
    );
    let mut owner = crate::signature_private_key_wasm::decode_signature_private_key(
        input.clone(),
        Uint8Array::new_with_length(0),
        office_wasm_bridge::to_control(&context()).expect("DTO"),
    )
    .await
    .expect("PKCS8 owner");
    let copy = owner.copy_key().expect("secret copy");
    copy.set_index(0, 0);
    assert_eq!(
        owner.copy_key().expect("second copy").get_index(0),
        0x30,
        "copy writes cannot mutate owner memory"
    );
    let metadata = owner.metadata().expect("metadata");
    let transfer = js_sys::Reflect::get(&metadata, &"transfer".into()).expect("transfer DTO");
    assert_eq!(
        js_sys::Reflect::get(&transfer, &"outputCopies".into())
            .expect("copy count")
            .as_f64(),
        Some(2.0),
        "each secret copy is explicitly counted"
    );
    drop(owner);
    assert_eq!(
        input.get_index(0),
        0x30,
        "owner release leaves caller input intact"
    );
}
