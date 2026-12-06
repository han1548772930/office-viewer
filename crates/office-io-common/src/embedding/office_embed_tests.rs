//! Native source policy, JSON validation and XML carrier contracts.

use base64::Engine as _;
use base64::engine::general_purpose::STANDARD;
use serde_json::{Value, json};

use crate::conditional_format_xml as xml;
use crate::office_embed::{self, EmbeddedAnchor};

fn read(value: &Value) -> Result<EmbeddedAnchor, String> {
    EmbeddedAnchor::from_metadata(&json!({"anchor":value}), "anchor")?
        .ok_or_else(|| "Missing test anchor".into())
}

fn anchor() -> Value {
    json!({"version":1,"embeddingId":"embed😀","childId":"local-child",
        "source":{"ref":{"file":{"kind":"relative","path":"../data/账簿.xlsx"},
            "unit":{"selector":"resource-selector","type":"sheet"},
            "part":{"kind":"range","ref":"Data!A1:B3","sheetName":"Data","range":"A1:B3",
                "columns":["A","B"]},"extensions":{"provider":["local","v1"]}},
            "unitType":2,"creationConfig":{"locale":"zhCN","nested":{"enabled":true}}},
        "interaction":"readonly",
        "sourceMeta":{"renderHost":"sheets-drawing-dom","verticalWheelMode":"host",
            "horizontalWheelMode":"expand-then-self",
            "floating":{"enabled":true,"layout":"full","fullscreen":false},
            "tab":{"enabled":true,"container":"sheet-tab","replaceHostMenu":true,
                "hideHostFxBar":true,"lockHostRibbon":true,"thumbnail":false}},
        "snapshot":{"revision":4,"model":{"id":"local-child","kind":"workbook","sheets":[]}}})
}

#[test]
fn typed_sources_and_policy_roundtrip_with_a_materialized_child_id() {
    let value = anchor();
    let source = read(&value).expect("typed source is valid");
    let text = source
        .element(Some("office_embed_v1_1"))
        .expect("XML serializes");
    assert!(
        text.contains("interaction=\"readonly\""),
        "interaction is explicit native author data"
    );
    assert!(
        text.contains("<ov:source>"),
        "resource locator is carried independently of its snapshot"
    );
    let restored = EmbeddedAnchor::from_element(&xml::parse(&text).expect("XML is valid"))
        .expect("native source restores");
    assert_eq!(
        serde_json::to_value(restored).expect("anchor serializes"),
        value
    );
}

#[test]
fn short_worksheet_payload_only_carries_identity_and_target() {
    let mut value = anchor();
    value["parentUnitId"] = json!("parent");
    value["displayTarget"] = json!({"subUnitId":"sheet"});
    let source = read(&value).expect("typed source is valid");
    let identity: Value =
        serde_json::from_slice(&source.worksheet_payload().expect("identity serializes"))
            .expect("identity is JSON");
    assert_eq!(
        identity,
        json!({"version":1,"embeddingId":"embed😀","childId":"local-child",
        "parentUnitId":"parent","displayTarget":{"subUnitId":"sheet"}})
    );
    assert_eq!(
        source
            .snapshot_model()
            .and_then(|model| model["id"].as_str()),
        Some("local-child")
    );
}

#[test]
fn false_presentation_and_public_fragment_sources_remain_distinct_from_missing_fields() {
    let value = json!({"version":1,"embeddingId":"e","childId":"d",
        "source":{"ref":"#unit=d&type=doc","unitType":1},"interaction":"interactive",
        "sourceMeta":{"floating":false,"tab":false}});
    let source = read(&value).expect("false policies and source fragment are valid");
    let text = source.element(None).expect("XML serializes");
    let restored = EmbeddedAnchor::from_element(&xml::parse(&text).expect("valid XML"))
        .expect("source restores");
    assert_eq!(
        serde_json::to_value(restored).expect("anchor serializes"),
        value
    );
}

#[test]
fn native_source_dtos_reject_unknown_fields_invalid_values_and_reserved_json_keys() {
    let mut cases = Vec::new();
    let mut value = anchor();
    value["unknown"] = json!(true);
    cases.push(value);
    let mut value = anchor();
    value["source"]["unitType"] = json!(3);
    cases.push(value);
    let mut value = anchor();
    value["source"]["unknown"] = json!(true);
    cases.push(value);
    let mut value = anchor();
    value["source"]["ref"]["file"]["kind"] = json!("self");
    cases.push(value);
    let mut value = anchor();
    value["source"]["ref"]["unit"]["selector"] = json!(" ");
    cases.push(value);
    let mut value = anchor();
    value["source"]["ref"]["extensions"]["invalid"] = json!(42);
    cases.push(value);
    let mut value = anchor();
    value["source"]["ref"]["part"]["range"] = json!(["A1"]);
    cases.push(value);
    let mut value = anchor();
    value["source"]["creationConfig"]["__proto__"] = json!({});
    cases.push(value);
    let mut value = anchor();
    value["interaction"] = json!("editing");
    cases.push(value);
    let mut value = anchor();
    value["sourceMeta"]["floating"] = json!(true);
    cases.push(value);
    let mut value = anchor();
    value["sourceMeta"]["tab"]["container"] = json!("document");
    cases.push(value);
    let mut value = anchor();
    value["sourceMeta"]["tab"]["unknown"] = json!(true);
    cases.push(value);
    let mut value = anchor();
    value["sourceMeta"]["verticalWheelMode"] = json!("expand-then-self");
    cases.push(value);
    for value in cases {
        assert!(
            read(&value).is_err(),
            "invalid native author DTO must be rejected: {value}"
        );
    }
}

#[test]
fn native_xml_rejects_duplicate_foreign_and_invalid_payload_children() {
    let source = read(&anchor()).expect("typed source is valid");
    let text = source.element(None).expect("XML serializes");
    let duplicate = format!(
        "<ov:source>{}</ov:source>",
        STANDARD.encode(br##"{"ref":"#unit=d&type=doc","unitType":1}"##)
    );
    for text in [
        text.replace("<ov:sourceMeta>", "<ov:source>")
            .replace("</ov:sourceMeta>", "</ov:source>"),
        text.replace("<ov:sourceMeta>", "<ov:unknown>")
            .replace("</ov:sourceMeta>", "</ov:unknown>"),
        text.replace("readonly", "invalid"),
        text.replace("</ov:anchor>", &format!("{duplicate}</ov:anchor>")),
    ] {
        let root = xml::parse(&text).expect("invalid DTO is still well-formed XML");
        assert!(
            EmbeddedAnchor::from_element(&root).is_err(),
            "invalid native payload must fail"
        );
    }
}

#[test]
fn source_config_and_snapshot_share_bounded_json_validation() {
    let mut value = anchor();
    value["source"]["creationConfig"]["large"] = json!("x".repeat(office_embed::SNAPSHOT_BYTES));
    assert!(
        read(&value).is_err(),
        "creation options cannot exceed the existing JSON byte budget"
    );
    let mut nested = Value::Null;
    for _ in 0..65 {
        nested = json!({"child":nested});
    }
    let mut value = anchor();
    value["snapshot"]["model"]["nested"] = nested;
    assert!(
        read(&value).is_err(),
        "native snapshots enforce the browser depth boundary"
    );
}
