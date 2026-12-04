//! Native Word tracked changes through the existing Duke paragraph/source projection.

use duke_pages::DocumentRevision;
use office_io_common::conditional_format_xml;
use serde::Serialize;

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STRICT_WORD: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const MAX_REVISIONS: usize = 20_000;

/// The native source normalized into editable or retained revisions in the frontend.
#[derive(Debug, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct DocumentRevisionPayload {
    version: u8,
    tracking: bool,
    revisions: Vec<DocumentRevision>,
}

pub(crate) fn read(
    revisions: Vec<DocumentRevision>,
    settings: Option<&str>,
) -> Result<Option<DocumentRevisionPayload>, String> {
    if revisions.len() > MAX_REVISIONS {
        return Err("DOCX_REVISION_LIMIT: too many pending tracked changes".into());
    }
    let tracking = settings
        .filter(|xml| xml.contains("trackRevisions"))
        .map(tracking_setting)
        .transpose()?
        .unwrap_or(false);
    Ok(
        (tracking || !revisions.is_empty()).then_some(DocumentRevisionPayload {
            version: 1,
            tracking,
            revisions,
        }),
    )
}

fn tracking_setting(source: &str) -> Result<bool, String> {
    let root = conditional_format_xml::parse(source)?;
    let word = [WORD, STRICT_WORD];
    if !word.iter().any(|namespace| root.is(namespace, "settings")) {
        return Err("DOCX_REVISION_SETTINGS: invalid Word settings root".into());
    }
    let mut nodes = root.children.iter().filter(|node| {
        word.iter()
            .any(|namespace| node.is(namespace, "trackRevisions"))
    });
    let Some(node) = nodes.next() else {
        return Ok(false);
    };
    if nodes.next().is_some() {
        return Err("DOCX_REVISION_SETTINGS: duplicate trackRevisions setting".into());
    }
    match word
        .iter()
        .find_map(|namespace| node.attribute_ns(namespace, "val"))
    {
        None | Some("true" | "1" | "on") => Ok(true),
        Some("false" | "0" | "off") => Ok(false),
        Some(_) => Err("DOCX_REVISION_SETTINGS: invalid trackRevisions value".into()),
    }
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read};

    use serde_json::{Value, json};
    use zip::ZipArchive;

    use super::*;

    #[test]
    fn native_run_revisions_preserve_text_author_ranges_and_settings_after_reopen() {
        let model = json!({
            "kind": "document", "name": "revision-roundtrip", "blocks": [{
                "id": "p", "type": "paragraph", "runs": [{ "text": "A🙂C" }]
            }], "metadata": { "documentRevisions": {
                "version": 1, "tracking": true, "changes": [{
                    "id": "removed", "blockId": "p", "kind": "deletion", "author": "Mira & Ren",
                    "date": "2026-12-04T01:02:00Z", "startOffset": 1, "endOffset": 1,
                    "runs": [{ "text": "B <&", "bold": true }]
                }, {
                    "id": "added", "blockId": "p", "kind": "insertion", "author": "Jo",
                    "startOffset": 1, "endOffset": 3
                }], "unresolved": []
            } }
        });
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
            .expect("supported native revisions should export");
        let mut zip = ZipArchive::new(Cursor::new(&bytes)).expect("DOCX should be a ZIP package");
        let mut xml = String::new();
        zip.by_name("word/document.xml")
            .expect("main part")
            .read_to_string(&mut xml)
            .expect("main part is UTF-8 XML");
        assert!(
            xml.contains("<w:delText xml:space=\"preserve\">B &lt;&amp;</w:delText>"),
            "deleted text must not be written as current w:t content"
        );
        assert!(
            xml.contains("<w:ins ") && xml.contains("<w:b/>"),
            "native insertion and deletion formatting should remain in the package"
        );
        let parsed = super::super::parse_office_bytes(&bytes, "revision-roundtrip.docx")
            .expect("the production parser should reopen the written DOCX");
        let envelope = serde_json::to_value(parsed).expect("parser envelope should serialize");
        let payload = &envelope["payload"]["data"];
        assert!(
            payload["blocks"]
                .as_array()
                .expect("document blocks")
                .iter()
                .any(|block| block["content"] == "A🙂C"),
            "current body text must never include the pending deletion"
        );
        let state = &payload["documentRevisions"];
        assert_eq!(state["tracking"], true);
        let changes = state["revisions"]
            .as_array()
            .expect("tracked changes should be extracted");
        let find = |kind: &str| -> &Value {
            changes
                .iter()
                .find(|change| change["kind"] == kind)
                .expect("tracked kind should reopen")
        };
        let removed = find("deletion");
        assert_eq!(removed["text"], "B <&");
        assert_eq!(removed["author"], "Mira & Ren");
        assert_eq!(removed["date"], "2026-12-04T01:02:00Z");
        assert_eq!(removed["sourceRefs"][0]["start"], 1);
        assert_eq!(removed["sourceRefs"][0]["end"], 1);
        let added = find("insertion");
        assert_eq!(added["text"], "🙂");
        assert_eq!(added["sourceRefs"][0]["start"], 1);
        assert_eq!(added["sourceRefs"][0]["end"], 3);
    }

    #[test]
    fn only_the_direct_word_setting_enables_tracking() {
        let settings = |body: &str| {
            format!(
                "<o:settings xmlns:o=\"{STRICT_WORD}\" xmlns:e=\"urn:other\">{body}</o:settings>"
            )
        };
        assert!(tracking_setting(&settings("<o:trackRevisions/>")).expect("strict Word settings"));
        assert!(
            !tracking_setting(&settings("<o:trackRevisions o:val=\"0\"/>"))
                .expect("disabled tracking")
        );
        assert!(
            !tracking_setting(&settings("<e:trackRevisions/>")).expect("extension is independent")
        );
        assert!(tracking_setting(&settings("<o:trackRevisions/><o:trackRevisions/>")).is_err());
    }
}
