//! Text-box fragments use the already opened Duke package, real story rIds and
//! style sheet. This never parses a second Office package or guesses a second
//! body paragraph tree. The outer source model is restored before returning.
use std::{cell::RefCell, collections::{BTreeMap, HashMap}};
use duke_pages::{DocModel, OoxmlPackage, parse::{ParseContext, ParsedStyleSheet, parse_content_types, parse_document_xml, relationship_part_name_for_part, resolve_part_path}};
use serde_json::{Value, json};
use super::*;

pub(crate) fn restore_text_documents(restoration: &mut Restoration, source: &mut DocModel, package: &OoxmlPackage, styles: &ParsedStyleSheet) -> Result<(), String> {
    let content_types = parse_content_types(package);
    for author in &mut restoration.shapes {
        if author.get("shapeData").and_then(|data| data.get("text")).and_then(|text| text.get("document")).is_some() { continue; }
        let Some(native) = author.get("metadata").and_then(|metadata| metadata.get("officeDocumentShapeSource")) else { continue; };
        if native.get("wholeNative").and_then(Value::as_bool) == Some(true) { continue; }
        let owner = native.get("partName").and_then(Value::as_str).ok_or_else(|| invalid("text-box source has no story owner"))?.to_owned();
        let drawing = xml::parse(native.get("drawingXml").and_then(Value::as_str).ok_or_else(|| invalid("text-box source has no native XML"))?)?;
        let Some(mut body) = drawing.descendants("txbxContent").into_iter().find(|node| node.is(contract::WORD_NS, "txbxContent")) else { continue; };
        body.name = "body".into(); body.namespace = contract::WORD_NS.into(); body.qualified_name = "w:body".into(); body.set_attr("xmlns:w", contract::WORD_NS);
        let canonical = crate::document_format_sidecar::canonical_resource(&body.render(), "w:body")?;
        let relationships = package.parts.get(&relationship_part_name_for_part(&owner)).map(|part| opc::relationships(&part.content)).transpose()?
            .into_iter().flatten().map(|relation| {
                let target = if relation.external { relation.target } else { resolve_part_path(&owner, &relation.target) }; (relation.id, target)
            }).collect::<HashMap<_, _>>();
        let context = ParseContext { relationships, content_types: content_types.clone(), parts: &package.parts, binary_assets: &package.binary_assets, style_sheet: styles, warnings: RefCell::new(Vec::new()) };
        let nodes = parse_document_xml(&canonical, &context);
        let shape_id = author.get("id").and_then(Value::as_str).ok_or_else(|| invalid("text-box source has no actual author"))?.to_owned();
        let mut metadata: duke_pages::DocModelMetadata = serde_json::from_value(json!({"sourceParts":1,"warnings":[],"headerSections":[],"footerSections":[],"paragraphStyles":[]})).map_err(|error| invalid(&error.to_string()))?;
        metadata.document_id = Some(format!("textbox-{shape_id}")); metadata.source_part_names = Some(BTreeMap::from([("document".into(), owner.clone())]));
        metadata.document_open_tag = source.metadata.document_open_tag.clone(); metadata.paragraph_styles = source.metadata.paragraph_styles.clone();
        metadata.numbering_definitions = source.metadata.numbering_definitions.clone(); metadata.default_paragraph_style_id = source.metadata.default_paragraph_style_id.clone(); metadata.default_tab_stop_twips = source.metadata.default_tab_stop_twips;
        let original_nodes = std::mem::replace(&mut source.nodes, nodes); let original_metadata = std::mem::replace(&mut source.metadata, metadata);
        let extracted = (|| {
            duke_pages::structured::assign_source_ids(source, &format!("textbox-{shape_id}"));
            let mut document = crate::document_block_extraction::extract_with_resources(source, Some(package), styles);
            let warnings=crate::document_table_sidecar::restore(&mut document, source, None, None)?;document.warnings.extend(warnings);
            let warnings=crate::document_paragraph_source::restore(&mut document, source, None, Some(styles))?;document.warnings.extend(warnings);
            let fields = crate::document_text_fields::restore(&mut document, source, &HashMap::new()); document.warnings.extend(fields.warnings);
            let mut value = serde_json::to_value(document).map_err(|error| invalid(&error.to_string()))?;
            if let Some(numbering) = &source.metadata.numbering_definitions { value["numberingDefinitions"] = serde_json::to_value(numbering).map_err(|error| invalid(&error.to_string()))?; }
            if let Some(tab) = source.metadata.default_tab_stop_twips { value["defaultTabStopTwips"] = json!(tab); }
            Ok::<_, String>(value)
        })();
        source.nodes = original_nodes; source.metadata = original_metadata;
        let document = extracted?;
        author["metadata"]["officeDocumentShapeText"] = json!({"version":1,"partName":owner,"document":document});
        if let Some(unresolved)=author.get_mut("metadata").and_then(|metadata|metadata.get_mut("officeDocumentShapeSource")).and_then(|source|source.get_mut("unresolved")).and_then(Value::as_array_mut){unresolved.retain(|value|value.as_str()!=Some("DOCUMENT_SHAPE_NATIVE_STRUCTURED_TEXT_SOURCE"));}
        restoration.warnings.extend(context.warnings.into_inner());
    }
    // restore_markers reads the same enriched author, including its stable
    // run identity. It must never keep the pre-hydration copy as another owner.
    for author in restoration.markers.values_mut() {
        if let Some(current) = restoration.shapes.iter().find(|shape| shape.get("id") == author.get("id")) { *author = current.clone(); }
    }
    for group in &mut restoration.current_groups{if let Some(unresolved)=group.get_mut("metadata").and_then(|metadata|metadata.get_mut("officeDocumentGroupSource")).and_then(|source|source.get_mut("unresolved")).and_then(Value::as_array_mut){unresolved.retain(|value|value.as_str()!=Some("DOCUMENT_SHAPE_NATIVE_STRUCTURED_TEXT_SOURCE"));}}
    Ok(())
}
