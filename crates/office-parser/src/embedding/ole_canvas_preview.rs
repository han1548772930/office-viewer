//! Canvas images are projections. Original media and native relationships
//! remain in the package even when a metafile cannot be displayed.
use office_io_common::document_custom_xml as opc;
use office_io_common::office_ole;
use office_io_common::ole_metafile;
use office_io_common::sheet_shape::Resource;
use serde_json::{json, Value};

/// Prefer a decodable local relationship over a placeholder, including when
/// the only bitmap is carried by the legacy VML shape. Bind any generated
/// projection to the original part so a user replacement is never refreshed.
pub(crate) fn select(
    resources: impl IntoIterator<Item = Resource>,
    source: &mut Value,
    program: &str,
    width: f64,
    height: f64,
    sheet: bool,
) -> Option<(String, String)> {
    let mut unavailable = None;
    for resource in resources {
        if resource.kind != "image" {
            continue;
        }
        let (Some(mime), Some(data)) = (resource.mime_type, resource.data_base64) else {
            continue;
        };
        if !matches!(
            mime.as_str(),
            "image/emf" | "image/wmf" | "image/x-emf" | "image/x-wmf"
        ) {
            if !sheet
                || matches!(
                    mime.as_str(),
                    "image/png" | "image/jpeg" | "image/gif" | "image/bmp" | "image/webp"
                )
            {
                return Some((mime, data));
            }
            continue;
        }
        if data.len() > 4 * 1024 * 1024 {
            continue;
        }
        let Ok(original) = opc::decode_resource(&data) else {
            continue;
        };
        if let Some(bmp) = ole_metafile::bitmap(&original, &mime) {
            source["previewProjection"] = json!({"original":office_ole::native_payload_sha256(&original),"display":office_ole::native_payload_sha256(&bmp)});
            return Some(("image/bmp".into(), opc::encode_resource(&bmp)));
        }
        unavailable.get_or_insert_with(|| office_ole::native_payload_sha256(&original));
    }
    if sheet && unavailable.is_none() {
        return None;
    }
    let svg = format!(
        r##"<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}"><rect width="100%" height="100%" fill="#f5f5f5"/><text x="12" y="24" font-size="14">{}</text></svg>"##,
        office_io_common::conditional_format_xml::escape(program)
    );
    if let Some(original) = unavailable {
        source["previewProjection"] = json!({"original":original,"display":office_ole::native_payload_sha256(svg.as_bytes())});
    }
    Some(("image/svg+xml".into(), opc::encode_resource(svg.as_bytes())))
}

#[cfg(test)]
mod tests {
    use super::*;
    fn image(mime: &str, data: &[u8]) -> Resource {
        Resource {
            id: "rId1".into(),
            kind: "image".into(),
            target: None,
            mime_type: Some(mime.into()),
            data_base64: Some(opc::encode_resource(data)),
        }
    }
    #[test]
    fn placeholder_is_bound_only_when_no_raster_relationship_is_available() {
        for sheet in [false, true] {
            let mut source = json!({});
            let (mime, data) = select(
                [image("image/x-emf", b"complex")],
                &mut source,
                "A&B",
                320.,
                128.,
                sheet,
            )
            .unwrap();
            assert_eq!(mime, "image/svg+xml");
            let bytes = opc::decode_resource(&data).unwrap();
            assert_eq!(
                source["previewProjection"]["original"],
                office_ole::native_payload_sha256(b"complex")
            );
            assert_eq!(
                source["previewProjection"]["display"],
                office_ole::native_payload_sha256(&bytes)
            );
            assert!(std::str::from_utf8(&bytes).unwrap().contains("A&amp;B"));
            let mut source = json!({});
            let result = select(
                [
                    image("image/wmf", b"complex"),
                    image("image/gif", b"legacy"),
                ],
                &mut source,
                "A",
                320.,
                128.,
                sheet,
            )
            .unwrap();
            assert_eq!(result.0, "image/gif");
            assert!(source.get("previewProjection").is_none());
        }
    }
}
