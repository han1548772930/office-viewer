//! Deferred author/source/tile contracts; no execution in this implementation pass.
use super::*;
use serde_json::json;

const PNG: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
fn author() -> Watermark {
    serde_json::from_value(json!({"version":1,"type":"text","config":{"text":{
        "x":60,"y":36,"repeat":true,"spacingX":200,"spacingY":100,"rotate":-30,"opacity":0.15,
        "fontSize":16,"color":"rgb(0,0,0)","bold":false,"italic":false,"direction":"ltr","content":"作者 <&> 😀"
    }}})).unwrap()
}
fn source() -> WatermarkSource {
    WatermarkSource { version: 1, watermark: author(), projections: vec![WatermarkProjection {
        office_sheet_id: 1, shape_id: 1, fingerprint: "0123456789abcdef".into(), media_fingerprint: "fedcba9876543210".into(),
    }] }
}
fn tile() -> WatermarkTile {
    WatermarkTile { source: format!("data:image/png;base64,{PNG}"), width: 0.5, height: 0.5, offset_x: -0.25, offset_y: 36.125, repeat: true, author_fingerprint: author_fingerprint(&author()).unwrap() }
}

#[test]
fn author_source_preserves_unicode_profiles_and_projection_identity_through_bounded_xml() {
    let source = source(); let xml = source.to_xml().unwrap();
    assert!(!xml.contains("作者")); assert!(xml.contains("encoding=\"base64\""));
    let reopened = WatermarkSource::from_xml(&xml).unwrap();
    assert_eq!(serde_json::to_value(reopened).unwrap(), serde_json::to_value(source).unwrap());
}

#[test]
fn author_fingerprint_uses_numeric_identity_and_canonicalizes_negative_zero() {
    let mut first = author(); let mut second = author();
    first.config.text.as_mut().unwrap().insert("x".into(), json!(-0.0)); second.config.text.as_mut().unwrap().insert("x".into(), json!(0));
    assert_eq!(author_fingerprint(&first).unwrap(), author_fingerprint(&second).unwrap());
    second.config.text.as_mut().unwrap().insert("content".into(), json!("changed"));
    assert_ne!(author_fingerprint(&first).unwrap(), author_fingerprint(&second).unwrap());
}

#[test]
fn inactive_image_profiles_keep_actual_bytes_unknown_resource_metadata_and_utf16_key_names() {
    let mut source = author(); let bytes = STANDARD.decode(PNG).unwrap(); let url = format!("data:image/png;base64,{PNG}");
    source.config.image = Some(serde_json::from_value(json!({"x":0,"y":0,"repeat":false,"spacingX":0,"spacingY":0,"rotate":0,"opacity":1,
        "url":url,"width":1,"height":1,"maintainAspectRatio":true,"originRatio":1,"resource":{
            "id":"image","name":"watermark.png","source":url,"mimeType":"image/png","width":1,"height":1,"byteLength":bytes.len(),
            "metadata":{"\u{e000}":"bmp","\u{10000}":"astral","originalSourceUrl":"https://example.test/a.png","unknown":[null,false,1.0]}
        }})).unwrap());
    source.validate().unwrap(); let roundtrip: Watermark = serde_json::from_value(serde_json::to_value(&source).unwrap()).unwrap();
    assert_eq!(author_fingerprint(&source).unwrap(), author_fingerprint(&roundtrip).unwrap());
    source.config.image.as_mut().unwrap().get_mut("resource").unwrap()["byteLength"] = json!(bytes.len() + 1);
    assert!(source.validate().unwrap_err().contains("resource bytes"));
}

#[test]
fn invalid_author_profiles_and_missing_active_config_reject_before_native_publication() {
    let mut missing = author(); missing.config.text = None; assert!(missing.validate().is_err());
    for (key, value) in [("opacity", json!(2)), ("fontSize", json!(0)), ("direction", json!("auto")), ("unknown", json!(true))] {
        let mut invalid = author(); invalid.config.text.as_mut().unwrap().insert(key.into(), value); assert!(invalid.validate().is_err(), "{key}");
    }
}

#[test]
fn native_source_rejects_duplicate_sheet_owners_and_unproven_projection_identity() {
    let mut value = source(); value.projections.push(value.projections[0].clone()); assert!(value.validate().is_err());
    value.projections.pop(); value.projections[0].fingerprint = "not-a-hash".into(); assert!(value.validate().is_err());
    value.projections.clear(); assert!(value.validate().is_err());
}

#[test]
fn malformed_source_xml_namespace_version_encoding_and_dtd_are_not_accepted() {
    let xml = source().to_xml().unwrap();
    for invalid in [xml.replace(NAMESPACE, "urn:foreign"), xml.replace("version=\"1\"", "version=\"2\""),
        xml.replace("base64", "json"), format!("<!DOCTYPE sheetWatermark [<!ENTITY x 'a'>]>{xml}"), format!("{xml}{xml}")] {
        assert!(WatermarkSource::from_xml(&invalid).is_err());
    }
}

#[test]
fn fractional_tile_geometry_uses_actual_png_backing_and_respects_decoded_pixel_limits() {
    let tile = tile(); let png = tile.png().unwrap(); assert_eq!((png.width, png.height), (1, 1));
    assert_eq!(tile.width, 0.5); assert_eq!(tile.offset_x, -0.25);
    let mut oversized = png.bytes; oversized[16..20].copy_from_slice(&16_777_217u32.to_be_bytes()); assert!(png_dimensions(&oversized).is_err());
    let mut invalid = tile; invalid.width = f64::INFINITY; assert!(invalid.png().is_err());
}

#[test]
fn valid_large_spacing_is_not_rejected_by_an_unrelated_author_image_dimension_limit() {
    let mut tile = tile(); tile.width = 150_000.0; tile.height = 1.0; tile.png().unwrap();
    tile.offset_x = -150_000.25; tile.png().unwrap();
}

fn image_author() -> Watermark {
    serde_json::from_value(json!({"version":1,"type":"image","config":{"image":{
        "x":0,"y":0,"repeat":false,"spacingX":0,"spacingY":0,"rotate":90,"opacity":0.5,
        "url":"https://example.test/watermark.png","width":30,"height":20,"originRatio":1.25,"maintainAspectRatio":false
    }}})).unwrap()
}
#[test]
fn image_crop_fill_tile_and_flip_author_fields_roundtrip_and_each_affect_preparation_identity() {
    let original = image_author(); let fingerprint = author_fingerprint(&original).unwrap();
    for (field,property) in [
        ("flipX",json!(true)), ("flipY",json!(true)),
        ("crop",json!({"left":0.1,"top":0.25,"right":0.2,"bottom":0.25})),
        ("fillRect",json!({"left":-0.25,"top":0.0,"right":-0.25,"bottom":0.0})),
        ("tile",json!({"offsetX":2.0,"offsetY":-1.0,"scaleX":0.1,"scaleY":0.125,"align":"br","flip":"xy","dpi":120.0}))
    ] {
        let mut value = original.clone(); value.config.image.as_mut().unwrap().insert(field.into(),property);
        value.validate().unwrap(); assert_ne!(author_fingerprint(&value).unwrap(),fingerprint,"{field}");
        let state = WatermarkSource { watermark:value, ..source() }; let xml = state.to_xml().unwrap();
        let reopened = WatermarkSource::from_xml(&xml).unwrap();
        assert_eq!(serde_json::to_value(&state).unwrap(),serde_json::to_value(&reopened).unwrap());
        assert_eq!(author_fingerprint(&state.watermark).unwrap(),author_fingerprint(&reopened.watermark).unwrap());
    }
    assert!(serde_json::to_value(original).unwrap()["config"]["image"].get("flipX").is_none());
}
#[test]
fn image_rectangle_tile_and_flip_contracts_reject_invalid_or_conflicting_values() {
    for (field,value) in [
        ("flipX",json!(1)), ("flipY",Value::Null),
        ("crop",json!({"left":0.6,"top":0,"right":0.4,"bottom":0})),
        ("crop",json!({"left":0,"top":0,"right":0,"bottom":0,"extra":true})),
        ("fillRect",json!({"left":0,"top":0,"right":0})),
        ("tile",json!({"offsetX":0,"offsetY":0,"scaleX":0,"scaleY":1,"align":"tl","flip":"none"})),
        ("tile",json!({"offsetX":0,"offsetY":0,"scaleX":1,"scaleY":1,"align":"centre","flip":"none"})),
        ("tile",json!({"offsetX":0,"offsetY":0,"scaleX":1,"scaleY":1,"align":"tl","flip":"both"})),
        ("tile",json!({"offsetX":0,"offsetY":0,"scaleX":1,"scaleY":1,"align":"tl","flip":"none","dpi":0})),
        ("tile",json!({"offsetX":0,"offsetY":0,"scaleX":1,"scaleY":1,"align":"tl","flip":"none","unknown":true}))
    ] {
        let mut invalid = image_author(); invalid.config.image.as_mut().unwrap().insert(field.into(),value);
        assert!(invalid.validate().unwrap_err().starts_with("SHEET_WATERMARK_INVALID:"),"{field}");
    }
    let mut conflicting = image_author(); let profile = conflicting.config.image.as_mut().unwrap();
    profile.insert("fillRect".into(),json!({"left":0,"top":0,"right":0,"bottom":0}));
    profile.insert("tile".into(),json!({"offsetX":0,"offsetY":0,"scaleX":1,"scaleY":1,"align":"tl","flip":"none"}));
    assert!(conflicting.validate().unwrap_err().contains("mutually exclusive"));
}
