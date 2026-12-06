//! Upgrade partial legacy picture/chart sources by proving their unique complete
//! drawing in the retained story. The ordinary complete-carrier audit remains
//! authoritative; a picture inside an unproved group cannot prove that group.

use serde_json::{Value, json};

use super::{ExportError, get, key, source_xml};

const PIC: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const WP: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

pub(super) struct LegacyDrawingSources {
    part: String,
    root: source_xml::Element,
}

#[cfg(test)]
mod tests {
    use super::{LegacyDrawingSources, PIC, WP, XDR};
    use serde_json::{Value, json};

    const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    fn story(member: &str, count: usize) -> Value {
        let drawing = format!(
            "<w:drawing><wp:inline><wp:extent cx=\"400\" cy=\"300\"/><wp:docPr id=\"7\" name=\"kept\"/><a:graphic>{member}</a:graphic></wp:inline></w:drawing>"
        );
        let xml = format!(
            "<w:hdr xmlns:w=\"{WORD}\" xmlns:wp=\"{WP}\" xmlns:a=\"{DRAWING}\" xmlns:r=\"{REL}\" xmlns:c=\"{CHART}\" xmlns:pic=\"{PIC}\"><w:p><w:r>{}</w:r></w:p></w:hdr>",
            drawing.repeat(count)
        );
        json!({"metadata": {
            "officeStoryBlockSource": {"version":1,"partName":"word/header1.xml"},
            "officeSource": {"version":1,"xml":xml}
        }})
    }

    fn chart_source() -> Value {
        json!({"version":1,"package":{"ownerPart":"word/header1.xml"},
        "graphicDataXml":format!(
            "<g:graphicData xmlns:g=\"{DRAWING}\" xmlns:c=\"{CHART}\" xmlns:r=\"{REL}\" uri=\"{CHART}\">\n  <c:chart r:id=\"rId9\"/>\n</g:graphicData>"
        )})
    }

    fn image_source(id: &str) -> Value {
        json!({"version":1,"package":{"ownerPart":"word/header1.xml"},
        "sheetImageSource":{"anchorXml":format!(
            "<x:oneCellAnchor xmlns:x=\"{XDR}\" xmlns:a=\"{DRAWING}\" xmlns:r=\"{REL}\"><x:pic><x:nvPicPr><x:cNvPr id=\"7\" name=\"image\"/></x:nvPicPr><x:blipFill><a:blip r:embed=\"{id}\"/></x:blipFill></x:pic></x:oneCellAnchor>"
        )}})
    }

    #[test]
    fn chart_proves_the_complete_unique_drawing_after_prefix_and_indentation_changes() {
        let member =
            format!("<a:graphicData uri=\"{CHART}\"><c:chart r:id=\"rId9\"/></a:graphicData>");
        let legacy = LegacyDrawingSources::new(&story(&member, 1), "word/header1.xml")
            .expect("retained story must parse")
            .expect("story must have an owner");
        let proof = legacy
            .proof(&chart_source())
            .expect("unique chart must match")
            .expect("chart must prove its entire drawing");
        let encoded = proof.to_string();
        assert!(
            encoded.contains("docPr") && encoded.contains("extent"),
            "a partial chart reference must recover the complete placement and identity"
        );
    }

    #[test]
    fn legacy_xdr_picture_correspondence_uses_namespaces_and_actual_relationship_identity() {
        let member = format!(
            "<a:graphicData uri=\"{PIC}\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"7\" name=\"image\"/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rId4\"/></pic:blipFill></pic:pic></a:graphicData>"
        );
        let legacy = LegacyDrawingSources::new(&story(&member, 1), "/word/header1.xml")
            .expect("retained picture story must parse")
            .expect("story must have an owner");
        assert!(
            legacy
                .proof(&image_source("rId4"))
                .expect("picture lookup must succeed")
                .is_some(),
            "equivalent XDR and PIC picture vocabularies must recover the full carrier"
        );
        assert!(
            legacy
                .proof(&image_source("rId5"))
                .expect("mismatched lookup must be checked")
                .is_none(),
            "another relationship cannot borrow the original picture carrier"
        );
    }

    #[test]
    fn duplicate_carriers_and_conflicting_part_owners_are_not_guessed() {
        let member =
            format!("<a:graphicData uri=\"{CHART}\"><c:chart r:id=\"rId9\"/></a:graphicData>");
        let duplicate = LegacyDrawingSources::new(&story(&member, 2), "word/header1.xml")
            .expect("duplicate source must parse")
            .expect("source must have an owner");
        assert!(
            duplicate.proof(&chart_source()).is_err(),
            "two complete drawings with one partial reference require an explicit owner"
        );
        let unique = LegacyDrawingSources::new(&story(&member, 1), "word/header1.xml")
            .expect("unique source must parse")
            .expect("source must have an owner");
        let mut wrong = chart_source();
        wrong["partName"] = json!("word/footer1.xml");
        assert!(
            unique
                .proof(&wrong)
                .expect("owner conflict must be checked")
                .is_none(),
            "package and author part identities cannot conflict"
        );
    }

    #[test]
    fn one_group_member_cannot_prove_the_group_or_unknown_graphic_siblings() {
        let member = format!(
            "<a:graphicData uri=\"{PIC}\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"7\" name=\"image\"/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rId4\"/></pic:blipFill></pic:pic><a:extLst/></a:graphicData>"
        );
        let legacy = LegacyDrawingSources::new(&story(&member, 1), "word/header1.xml")
            .expect("source with extension must parse")
            .expect("source must have an owner");
        assert!(
            legacy
                .proof(&image_source("rId4"))
                .expect("partial proof must be checked")
                .is_none(),
            "an unproved sibling is outside the partial picture source"
        );
    }
}

fn vocabulary(namespace: &str) -> &str {
    match namespace {
        XDR
        | "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing"
        | "http://purl.oclc.org/ooxml/drawingml/picture" => PIC,
        "http://purl.oclc.org/ooxml/drawingml/main" => source_xml::DRAWING_NAMESPACE,
        "http://purl.oclc.org/ooxml/drawingml/chart" => {
            "http://schemas.openxmlformats.org/drawingml/2006/chart"
        }
        "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing" => WP,
        "http://purl.oclc.org/ooxml/officeDocument/relationships" => {
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        }
        _ => namespace,
    }
}

fn semantic_key(node: &source_xml::Element) -> Value {
    let mut attributes = node
        .attributes
        .iter()
        .filter(|attribute| attribute.namespace != source_xml::XMLNS_NAMESPACE)
        .map(|attribute| {
            (
                vocabulary(&attribute.namespace),
                &attribute.local,
                &attribute.value,
            )
        })
        .collect::<Vec<_>>();
    attributes.sort();
    let container = node.children().next().is_some();
    let content = node
        .content
        .iter()
        .filter_map(|content| match content {
            source_xml::Content::Text(text) if container && text.trim().is_empty() => None,
            source_xml::Content::Text(text) => Some(json!([0, text])),
            source_xml::Content::Element(child) => Some(json!([1, semantic_key(child)])),
        })
        .collect::<Vec<_>>();
    json!([vocabulary(&node.namespace), node.local, attributes, content])
}

fn single<'source>(
    node: &'source source_xml::Element,
    namespace: &str,
    local: &str,
) -> Option<&'source source_xml::Element> {
    let mut children = node
        .children()
        .filter(|child| vocabulary(&child.namespace) == namespace && child.local == local);
    let child = children.next()?;
    children.next().is_none().then_some(child)
}

fn graphic_data(drawing: &source_xml::Element) -> Option<&source_xml::Element> {
    let mut placements = drawing.children().filter(|child| {
        vocabulary(&child.namespace) == WP && matches!(child.local.as_str(), "inline" | "anchor")
    });
    let placement = placements.next()?;
    if placements.next().is_some() {
        return None;
    }
    let graphic = single(placement, source_xml::DRAWING_NAMESPACE, "graphic")?;
    single(graphic, source_xml::DRAWING_NAMESPACE, "graphicData")
}

// Native OPC sources use absolute PartNames as well as archive-relative paths.
// Canonicalize only at this source-comparison boundary.
fn source_part_key(part: &str) -> Result<String, ExportError> {
    office_io_common::document_custom_xml::part_name_key(part.strip_prefix('/').unwrap_or(part))
        .map_err(ExportError::invalid)
}

impl LegacyDrawingSources {
    pub(super) fn new(content: &Value, part: &str) -> Result<Option<Self>, ExportError> {
        let metadata = get(content, "metadata");
        let owner = get(metadata, "officeStoryBlockSource");
        let Some(owner_part) = get(owner, "partName").as_str() else {
            return Ok(None);
        };
        let part = source_part_key(part)?;
        if source_part_key(owner_part)? != part {
            return Ok(None);
        }
        let Some(xml) = get(get(metadata, "officeSource"), "xml").as_str() else {
            return Ok(None);
        };
        if get(owner, "version").as_u64() != Some(1) {
            return Err(ExportError::invalid("旧绘图载体缺少完整内容区来源映射。"));
        }
        let mut root = source_xml::parse_xml(xml, true).map_err(ExportError::invalid)?;
        source_xml::canonicalize_office_namespaces(&mut root).map_err(ExportError::invalid)?;
        Ok(Some(Self { part, root }))
    }

    pub(super) fn proof(&self, source: &Value) -> Result<Option<Value>, ExportError> {
        if get(source, "version").as_u64() != Some(1) {
            return Ok(None);
        }
        let package = get(source, "package");
        let owner = get(source, "partName")
            .as_str()
            .or_else(|| get(package, "ownerPart").as_str());
        let Some(owner) = owner else {
            return Ok(None);
        };
        if source_part_key(owner)? != self.part {
            return Ok(None);
        }
        if let Some(owner) = get(package, "ownerPart").as_str() {
            if source_part_key(owner)? != self.part {
                return Ok(None);
            }
        }
        let chart = get(source, "graphicDataXml").as_str();
        let image = get(get(source, "sheetImageSource"), "anchorXml").as_str();
        let xml = match (chart, image) {
            (Some(xml), None) | (None, Some(xml)) => xml,
            _ => return Ok(None),
        };
        let mut fragment = source_xml::parse_xml(xml, true).map_err(ExportError::invalid)?;
        source_xml::canonicalize_office_namespaces(&mut fragment).map_err(ExportError::invalid)?;
        let expected = if chart.is_some() {
            if fragment.namespace != source_xml::DRAWING_NAMESPACE
                || fragment.local != "graphicData"
            {
                return Ok(None);
            }
            semantic_key(&fragment)
        } else {
            let Some(picture) = single(&fragment, PIC, "pic") else {
                return Ok(None);
            };
            semantic_key(picture)
        };
        let mut matches = Vec::new();
        self.find(&self.root, &expected, chart.is_some(), &mut matches)?;
        match matches.as_slice() {
            [] => Ok(None),
            [drawing] => Ok(Some(key(drawing))),
            _ => Err(ExportError::invalid(
                "旧图片或图表对应多个完整原生载体，不能推断归属。",
            )),
        }
    }

    fn find<'source>(
        &self,
        node: &'source source_xml::Element,
        expected: &Value,
        chart: bool,
        matches: &mut Vec<&'source source_xml::Element>,
    ) -> Result<(), ExportError> {
        if node.is_word("drawing") {
            if let Some(data) = graphic_data(node) {
                let member = if chart {
                    Some(data)
                } else if data.children().count() == 1 {
                    single(data, PIC, "pic")
                } else {
                    None
                };
                if member.is_some_and(|member| semantic_key(member) == *expected) {
                    matches.push(node);
                    if matches.len() > 1 {
                        return Err(ExportError::invalid("旧图片或图表载体身份不唯一。"));
                    }
                }
            }
            return Ok(());
        }
        for child in node.children() {
            self.find(child, expected, chart, matches)?;
        }
        Ok(())
    }
}
