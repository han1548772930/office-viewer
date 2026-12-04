//! Native Word tracked changes and review protection, projected through the DOCX reader.

use std::collections::BTreeMap;

use duke_pages::DocumentRevision;
use office_io_common::conditional_format_xml;
use serde::Serialize;

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STRICT_WORD: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const MAX_REVISIONS: usize = 20_000;
const WORD_NAMESPACES: [&str; 2] = [WORD, STRICT_WORD];
// ONLYOFFICE core 17bd0351: DocxFormat/Settings/Settings.cpp, CDocProtect.
// Retain the actual attribute spelling, including both credential families.
const PROTECTION_ATTRIBUTES: [&str; 20] = [
    "edit",
    "enforcement",
    "formatting",
    "algorithmName",
    "hashValue",
    "saltValue",
    "spinCount",
    "cryptProviderType",
    "cryptAlgorithmClass",
    "cryptAlgorithmType",
    "cryptAlgorithmSid",
    "cryptSpinCount",
    "cryptProvider",
    "algIdExt",
    "algIdEx",
    "algIdExtSource",
    "cryptProviderTypeExt",
    "cryptProviderTypeExtSource",
    "hash",
    "salt",
];

#[derive(Debug, Default)]
struct ReviewSettings {
    tracking: bool,
    protection: Option<BTreeMap<&'static str, String>>,
}

/// The native source normalized into editable or retained revisions in the frontend.
#[derive(Debug, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct DocumentRevisionPayload {
    version: u8,
    tracking: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    protection: Option<BTreeMap<&'static str, String>>,
    revisions: Vec<DocumentRevision>,
}

pub(crate) fn read(
    revisions: Vec<DocumentRevision>,
    settings: Option<&str>,
) -> Result<Option<DocumentRevisionPayload>, String> {
    if revisions.len() > MAX_REVISIONS {
        return Err("DOCX_REVISION_LIMIT: too many pending tracked changes".into());
    }
    let settings = settings
        .filter(|xml| xml.contains("trackRevisions") || xml.contains("documentProtection"))
        .map(read_settings)
        .transpose()?
        .unwrap_or_default();
    Ok(
        (settings.tracking || settings.protection.is_some() || !revisions.is_empty()).then_some(
            DocumentRevisionPayload {
                version: 1,
                tracking: settings.tracking,
                protection: settings.protection,
                revisions,
            },
        ),
    )
}

fn read_settings(source: &str) -> Result<ReviewSettings, String> {
    let root = conditional_format_xml::parse(source)?;
    if !WORD_NAMESPACES
        .iter()
        .any(|namespace| root.is(namespace, "settings"))
    {
        return Err("DOCX_REVISION_SETTINGS: invalid Word settings root".into());
    }
    let mut settings = ReviewSettings::default();
    let mut has_tracking = false;
    for node in &root.children {
        if !WORD_NAMESPACES.contains(&node.namespace.as_str()) {
            continue;
        }
        let attribute = |name| node.attribute_ns(&node.namespace, name);
        match node.name.as_str() {
            "trackRevisions" => {
                if std::mem::replace(&mut has_tracking, true) {
                    return Err("DOCX_REVISION_SETTINGS: duplicate trackRevisions setting".into());
                }
                settings.tracking = match attribute("val") {
                    None | Some("true" | "1" | "on") => true,
                    Some("false" | "0" | "off") => false,
                    Some(_) => {
                        return Err("DOCX_REVISION_SETTINGS: invalid trackRevisions value".into());
                    }
                };
            }
            "documentProtection" => {
                if settings.protection.is_some() {
                    return Err(
                        "DOCX_REVISION_SETTINGS: duplicate documentProtection setting".into(),
                    );
                }
                let mut attrs = BTreeMap::new();
                for name in PROTECTION_ATTRIBUTES {
                    if let Some(value) = attribute(name) {
                        if value.len() > 4096
                            || matches!(name, "enforcement" | "formatting")
                                && !matches!(value, "false" | "0" | "off" | "true" | "1" | "on")
                        {
                            return Err(format!(
                                "DOCX_REVISION_SETTINGS: invalid documentProtection {name}"
                            ));
                        }
                        attrs.insert(name, value.into());
                    }
                }
                settings.protection = Some(attrs);
            }
            _ => {}
        }
    }
    Ok(settings)
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read};

    use serde_json::{Value, json};
    use zip::ZipArchive;

    use super::*;

    fn tracking_setting(source: &str) -> Result<bool, String> {
        Ok(read_settings(source)?.tracking)
    }

    #[test]
    fn native_review_protection_is_not_the_document_tracking_flag() {
        let source = format!(
            r#"<w:settings xmlns:w="{STRICT_WORD}" xmlns:e="urn:unrelated"><w:documentProtection w:edit="trackedChanges" w:enforcement="1" w:algorithmName="SHA-512" w:spinCount="4" w:hashValue="AQID" w:saltValue="BAUG" e:enforcement="0"/></w:settings>"#
        );
        let input = read(Vec::new(), Some(&source))
            .expect("well-formed Strict settings")
            .expect("protection alone needs a parser payload");
        assert!(
            !input.tracking,
            "requirement is separate from global tracking"
        );
        let protection = input.protection.expect("native protection attributes");
        assert_eq!(protection.get("enforcement").map(String::as_str), Some("1"));
        assert_eq!(
            protection.get("hashValue").map(String::as_str),
            Some("AQID")
        );

        for settings in [
            json!({"edit": "trackedChanges", "enforcement": "1", "algorithmName": "SHA-512", "spinCount": "4", "hashValue": "AQID", "saltValue": "BAUG"}),
            json!({"edit": "trackedChanges", "enforcement": "off", "cryptProviderType": "rsaAES", "cryptAlgorithmSid": "14", "cryptSpinCount": "100000", "hash": "AQID", "salt": "BAUG"}),
            json!({"edit": "readOnly", "enforcement": "1"}),
            json!({"edit": "comments", "enforcement": "true"}),
            json!({"edit": "forms", "enforcement": "1", "formatting": "0"}),
            json!({"edit": "forms", "enforcement": "0"}),
            json!({"edit": "forms", "formatting": "0", "cryptProvider": "Publisher & Co."}),
        ] {
            let model = json!({"kind": "document", "name": "native-review-protection", "blocks": [{
                "id": "p", "type": "paragraph", "runs": [{ "text": "Existing draft" }]
            }], "metadata": { "documentReviewProtection": settings.clone() } });
            let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
                .expect("protection should generate a native settings part and relationship");
            let reopened =
                super::super::parse_office_bytes(&bytes, "native-review-protection.docx")
                    .expect("the production parser should reopen the written DOCX");
            let envelope = serde_json::to_value(reopened).expect("parsed payload should serialize");
            let review = &envelope["payload"]["data"]["documentRevisions"];
            assert_eq!(
                review["tracking"], false,
                "protection must not rewrite tracking"
            );
            assert_eq!(
                review["protection"], settings,
                "retain both credential families and other modes"
            );
        }

        let duplicated = format!(
            r#"<w:settings xmlns:w="{WORD}"><w:documentProtection/><w:documentProtection/></w:settings>"#
        );
        assert!(
            read_settings(&duplicated).is_err(),
            "ambiguous Word protection must not be ignored"
        );
    }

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
