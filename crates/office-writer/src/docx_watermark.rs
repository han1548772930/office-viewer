//! Native DrawingML page decorations use the same prepared transparent tiles as
//! the editor/print scene. Author source, media and freshness are separate.
use std::collections::BTreeMap;
use serde::Deserialize;
use serde_json::Value;
use office_io_common::{chart_xml, document_watermark::{self as contract, Author, Layer, Projection, Scope, Source, StoryAssociation}, sheet_watermark::{WatermarkTile, author_fingerprint, media_fingerprint}};
use super::{get, source_xml, xml, xml_attribute, WriteContext, PageGeometry, CONTENT_NAMESPACES, REL_IMAGE};
use crate::{ExportError, opc::Package};

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct PreparedTile { rule_id: String, tile: WatermarkTile }
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct PageAnchor { rule_id: String, page_index: u32, section_id: String, width: f64, height: f64, block_id: String, offset: usize, owner: String }
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct UnprojectedPage { rule_id: String, page_index: u32, reason: String }
#[derive(Default, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct PageAnchors { anchors: Vec<PageAnchor>, unprojected_pages: Vec<UnprojectedPage> }
pub(super) struct PhysicalEvent { pub owner: String, pub offset: usize, pub xml: String }
struct MediaTile { tile: WatermarkTile, bytes: Option<Vec<u8>>, media_part: Option<String>, media_signature: String, png_width: u32, png_height: u32 }
pub(super) struct Plan { source: Option<Source>, tiles: BTreeMap<String, MediaTile>, next_drawing: u32, next_media: u32, page_anchors: PageAnchors }
fn invalid(message: &str) -> ExportError { ExportError::invalid(format!("DOCX_WATERMARK_INVALID: {message}")) }
impl Plan {
    pub fn new(model: &Value, sections: &[super::section_geometry::Section]) -> Result<Self, ExportError> {
        let raw = get(model, "watermark");
        let mut plan = Self { source: None, tiles: BTreeMap::new(), next_drawing: 1_610_612_736, next_media: 1, page_anchors: PageAnchors::default() };
        if raw.is_null() {
            if !get(model, "officeDocumentWatermarkTiles").is_null() || !get(model, "officeDocumentWatermarkPageAnchors").is_null() { return Err(invalid("prepared tiles/anchors have no author")); }
            return Ok(plan);
        }
        let author: Author = serde_json::from_value(raw.clone()).map_err(|error| invalid(&error.to_string()))?;
        author.validate().map_err(ExportError::invalid)?;
        if author.rules.is_empty() { return Ok(plan); }
        let indices = sections.iter().enumerate().map(|(index, section)| (section.id.as_str(), index as u32)).collect::<BTreeMap<_, _>>();
        let mut section_indices = BTreeMap::new();
        for rule in &author.rules { if let Scope::Section { section_id } = &rule.scope {
            let index = indices.get(section_id.as_str()).ok_or_else(|| invalid("author scope refers to an unknown section"))?;
            section_indices.insert(rule.id.clone(), *index);
        } }
        let supplied: Vec<PreparedTile> = serde_json::from_value(get(model, "officeDocumentWatermarkTiles").clone())
            .map_err(|_| invalid("prepared Canvas tiles are required for authored watermarks"))?;
        let rules = author.rules.iter().map(|rule| (rule.id.as_str(), rule)).collect::<BTreeMap<_, _>>();
        let mut resident = 0usize;
        for prepared in supplied {
            let rule = rules.get(prepared.rule_id.as_str()).ok_or_else(|| invalid("prepared tile has no matching author rule"))?;
            if plan.tiles.contains_key(&prepared.rule_id) || prepared.tile.author_fingerprint != author_fingerprint(&rule.watermark).map_err(ExportError::invalid)? { return Err(invalid("duplicate or stale prepared tile")); }
            let png = prepared.tile.png().map_err(ExportError::invalid)?;
            resident = resident.checked_add(png.bytes.len()).filter(|bytes| *bytes <= 64 * 1024 * 1024).ok_or_else(|| invalid("prepared PNG media exceeds 64 MiB"))?;
            plan.tiles.insert(prepared.rule_id, MediaTile { tile: prepared.tile, media_signature: media_fingerprint(&png.bytes), bytes: Some(png.bytes), media_part: None, png_width: png.width, png_height: png.height });
        }
        if plan.tiles.len() != author.rules.len() { return Err(invalid("some authored objects have no prepared tile")); }
        if author.rules.iter().any(|rule| matches!(rule.scope, Scope::Pages { .. })) {
            plan.page_anchors = serde_json::from_value(get(model, "officeDocumentWatermarkPageAnchors").clone()).map_err(|_| invalid("physical-page scope needs current layout anchor preparation"))?;
        }
        if plan.page_anchors.anchors.len() + plan.page_anchors.unprojected_pages.len() > 4096 { return Err(invalid("physical page anchor budget")); }
        let mut seen_pages = std::collections::BTreeSet::new();
        for (id, page) in plan.page_anchors.anchors.iter().map(|anchor| (&anchor.rule_id, anchor.page_index)).chain(plan.page_anchors.unprojected_pages.iter().map(|page| (&page.rule_id, page.page_index))) {
            let rule = rules.get(id.as_str()).ok_or_else(|| invalid("physical page anchor has no author rule"))?;
            if !matches!(rule.scope, Scope::Pages { start_page, end_page } if page + 1 >= start_page && page + 1 <= end_page)
                || !seen_pages.insert((id, page)) { return Err(invalid("duplicate/out-of-scope physical page anchor")); }
        }
        if plan.page_anchors.anchors.iter().any(|anchor| !indices.contains_key(anchor.section_id.as_str())) { return Err(invalid("physical page anchor refers to an unknown section")); }
        let unprojected_rules = plan.page_anchors.unprojected_pages.iter().map(|page| page.rule_id.clone()).collect::<std::collections::BTreeSet<_>>().into_iter().collect();
        plan.source = Some(Source { version: 1, author, section_indices, projections: Vec::new(), story_associations: Vec::new(), physical_layout_sources: BTreeMap::new(), unprojected_rules });
        Ok(plan)
    }
    pub fn prepare_physical(&mut self, context: &mut WriteContext<'_>, groups: &[&[Value]]) -> Result<std::collections::HashMap<String, Vec<PhysicalEvent>>, ExportError> {
        let mut events = std::collections::HashMap::<String, Vec<PhysicalEvent>>::new();
        let anchors = std::mem::take(&mut self.page_anchors.anchors);
        let Some(source) = self.source.as_mut() else { return Ok(events); };
        let paragraphs = groups.iter().map(|blocks| super::text_fields::story_paragraphs(blocks)).collect::<Result<Vec<_>, _>>()?
            .into_iter().flatten().map(|paragraph| (paragraph.id.clone(), paragraph)).collect::<BTreeMap<_, _>>();
        for anchor in anchors {
            let paragraph = paragraphs.get(&anchor.block_id).ok_or_else(|| invalid("physical page anchor paragraph no longer exists after native model preparation"))?;
            if anchor.offset != 0 || super::slice_utf16(&paragraph.text, anchor.offset, anchor.offset).is_none() { return Err(invalid("physical page projection needs a paragraph start; a later UTF-16 run is not an independent Word page anchor")); }
            let owner = match anchor.owner.as_str() { "document" => "word/document.xml", "footnotes" => "word/footnotes.xml", "endnotes" => "word/endnotes.xml", _ => return Err(invalid("physical page anchor owner")) };
            if anchor.section_id.is_empty() || !anchor.width.is_finite() || !anchor.height.is_finite() || anchor.width < 1.0 || anchor.height < 1.0 || anchor.width > 1e6 || anchor.height > 1e6 { return Err(invalid("physical page anchor geometry")); }
            let (order, rule) = source.author.rules.iter().enumerate().find(|(_, rule)| rule.id == anchor.rule_id).ok_or_else(|| invalid("physical page anchor rule vanished"))?;
            let tile = self.tiles.get_mut(&rule.id).ok_or_else(|| invalid("physical page anchor tile vanished"))?;
            let media_part = if let Some(part) = &tile.media_part { part.clone() } else {
                let path = loop {
                    let path = format!("word/media/officeDocumentWatermark{}.png", self.next_media);
                    self.next_media = self.next_media.checked_add(1).ok_or_else(|| invalid("media identity overflow"))?;
                    if !context.package.contains_part(&path) { break path; }
                };
                context.package.add_binary(&path, "image/png", tile.bytes.take().ok_or_else(|| invalid("prepared physical page PNG ownership was already released"))?)?;
                tile.media_part = Some(path.clone()); path
            };
            let mut relation_index = 1u32;
            let relationship = loop {
                let id = format!("rIdOfficeWatermark{relation_index}");
                if !context.package.contains_relationship(Some(owner), &id) { break id; }
                relation_index = relation_index.checked_add(1).ok_or_else(|| invalid("physical page relationship identity overflow"))?;
            };
            context.package.add_relationship(Some(owner), &relationship, REL_IMAGE, media_part.strip_prefix("word/").ok_or_else(|| invalid("physical page media owner"))?, false)?;
            let drawing_id = self.next_drawing;
            self.next_drawing = self.next_drawing.checked_add(1).ok_or_else(|| invalid("physical drawing identity overflow"))?;
            let page = PageGeometry { width: (anchor.width * 15.0).round() as u32, height: (anchor.height * 15.0).round() as u32, top: 0, bottom: 0, left: 0, right: 0 };
            let drawing = drawing_xml(&tile.tile, tile.png_width, tile.png_height, page, drawing_id, &relationship, rule.layer, order)?;
            if source.projections.len() >= 4096 { return Err(invalid("native projections exceed 4096 objects")); }
            source.projections.push(Projection { rule_id: rule.id.clone(), part_name: owner.into(), drawing_id: drawing_id.to_string(), relationship_id: relationship,
                native_signature: contract::native_signature(&chart_xml::parse(&drawing).map_err(ExportError::invalid)?), media_signature: tile.media_signature.clone() });
            events.entry(anchor.block_id).or_default().push(PhysicalEvent { owner: owner.into(), offset: anchor.offset, xml: format!("<w:r {CONTENT_NAMESPACES}>{drawing}</w:r>") });
        }
        for page in &self.page_anchors.unprojected_pages {
            if !["parityBlank", "noNativeTextAnchor"].contains(&page.reason.as_str()) { return Err(invalid("unprojected physical page reason")); }
            context.warn("DOCX_WATERMARK_PHYSICAL_PAGE_UNPROJECTED", format!("Watermark {} on physical page {} has no faithful native paragraph anchor ({}); authored source remains retained.", page.rule_id, page.page_index + 1, page.reason));
        }
        Ok(events)
    }
    pub fn materialize_headers(&self) -> bool { self.source.as_ref().is_some_and(|source| source.author.rules.iter().any(|rule| !matches!(rule.scope, Scope::Pages { .. }))) }
    pub fn append_header(&mut self, package: &mut Package, path: &str, section: &str, section_index: u32, story: &str, linked: bool, page: PageGeometry) -> Result<(), ExportError> {
        if !self.materialize_headers() { return Ok(()); }
        let source = self.source.as_mut().ok_or_else(|| invalid("author source is missing"))?;
        let mut fragments = Vec::new();
        for (order, rule) in source.author.rules.iter().enumerate() {
            let matches = match &rule.scope { Scope::Document => true, Scope::Section { section_id } => section_id == section, Scope::Pages { .. } => false };
            if !matches { continue; }
            if source.projections.len() >= 4096 { return Err(invalid("native projections exceed 4096 objects")); }
            let tile = self.tiles.get_mut(&rule.id).ok_or_else(|| invalid("prepared tile vanished"))?;
            let media_part = if let Some(part) = &tile.media_part { part.clone() } else {
                let path = loop {
                    let path = format!("word/media/officeDocumentWatermark{}.png", self.next_media);
                    self.next_media = self.next_media.checked_add(1).ok_or_else(|| invalid("media identity overflow"))?;
                    if !package.contains_part(&path) { break path; }
                };
                package.add_binary(&path, "image/png", tile.bytes.take().ok_or_else(|| invalid("prepared PNG ownership was already released"))?)?;
                tile.media_part = Some(path.clone()); path
            };
            let mut relation_index = 1u32;
            let relationship = loop {
                let id = format!("rIdOfficeWatermark{relation_index}");
                if !package.contains_relationship(Some(path), &id) { break id; }
                relation_index = relation_index.checked_add(1).ok_or_else(|| invalid("relationship identity overflow"))?;
            };
            package.add_relationship(Some(path), &relationship, REL_IMAGE, media_part.strip_prefix("word/").ok_or_else(|| invalid("media part owner"))?, false)?;
            let drawing_id = self.next_drawing;
            self.next_drawing = self.next_drawing.checked_add(1).ok_or_else(|| invalid("drawing identity overflow"))?;
            let drawing = drawing_xml(&tile.tile, tile.png_width, tile.png_height, page, drawing_id, &relationship, rule.layer, order)?;
            let native = chart_xml::parse(&drawing).map_err(ExportError::invalid)?;
            source.projections.push(Projection { rule_id: rule.id.clone(), part_name: path.into(), drawing_id: drawing_id.to_string(), relationship_id: relationship,
                native_signature: contract::native_signature(&native), media_signature: tile.media_signature.clone() });
            fragments.push(format!("<w:r {CONTENT_NAMESPACES}>{drawing}</w:r>"));
        }
        let mut content_signature = String::new();
        package.rewrite_xml(path, |xml| {
            content_signature = contract::native_signature(&chart_xml::parse(xml).map_err(ExportError::invalid)?);
            let mut root = source_xml::parse_xml(xml, true).map_err(ExportError::invalid)?;
            if !root.is_word("hdr") { return Err(invalid("native projection owner is not a header")); }
            let paragraph = first_paragraph(&mut root).ok_or_else(|| invalid("native header has no paragraph anchor"))?;
            for fragment in &fragments { paragraph.content.push(source_xml::Content::Element(source_xml::parse_xml(fragment, true).map_err(ExportError::invalid)?)); }
            paragraph.empty = false;
            Ok(format!("{}{}", xml::DECL, root.render(None)))
        })?;
        source.story_associations.push(StoryAssociation { part_name: path.into(), section_index, story: story.into(), linked_to_previous: linked, content_signature });
        Ok(())
    }
    pub fn write_source(&mut self, context: &mut WriteContext<'_>) -> Result<(), ExportError> {
        if let Some(source) = &mut self.source {
            if source.author.rules.iter().any(|rule| matches!(rule.scope, Scope::Pages { .. })) {
                for path in ["word/document.xml", "word/footnotes.xml", "word/endnotes.xml"] {
                    if !context.package.contains_part(path) { continue; }
                    context.package.rewrite_xml(path, |xml| {
                        source.physical_layout_sources.insert(path.into(), contract::layout_source_signature(&chart_xml::parse(xml).map_err(ExportError::invalid)?, &source.projections));
                        Ok(xml.into())
                    })?;
                }
            }
        }
        let Some(source) = &self.source else { return Ok(()); };
        for id in &source.unprojected_rules {
            context.warn("DOCX_WATERMARK_PHYSICAL_SCOPE_UNPROJECTED", format!("Watermark {id} retains its authored physical-page scope; some requested pages have no compatible native text anchor and no PAGE-field approximation was emitted."));
        }
        let xml = source.to_xml().map_err(ExportError::invalid)?;
        context.package.add_xml(contract::PART_NAME, "application/xml", xml)?;
        context.relationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml", "../customXml/officeDocumentWatermark.xml", false)?;
        Ok(())
    }
}
fn first_paragraph(node: &mut source_xml::Element) -> Option<&mut source_xml::Element> {
    if node.is_word("p") { return Some(node); }
    for child in &mut node.content { if let source_xml::Content::Element(child) = child {
        if let Some(paragraph) = first_paragraph(child) { return Some(paragraph); }
    } }
    None
}
fn coordinate(value: f64) -> Result<i64, ExportError> {
    let value = value * 9525.0;
    if !value.is_finite() || value.abs() > 272_730_423_169.0 { return Err(invalid("native drawing coordinate exceeds OOXML range")); }
    Ok(value.round() as i64)
}
fn drawing_xml(tile: &WatermarkTile, png_width: u32, png_height: u32, page: PageGeometry, id: u32, relationship: &str, layer: Layer, order: usize) -> Result<String, ExportError> {
    let (x, y, width, height) = if tile.repeat { (0, 0, i64::from(page.width) * 635, i64::from(page.height) * 635) }
        else { (coordinate(tile.offset_x)?, coordinate(tile.offset_y)?, coordinate(tile.width)?, coordinate(tile.height)?) };
    let fill = if tile.repeat {
        let sx = (tile.width / f64::from(png_width) * 100_000.0).round();
        let sy = (tile.height / f64::from(png_height) * 100_000.0).round();
        if !(1.0..=2_147_483_647.0).contains(&sx) || !(1.0..=2_147_483_647.0).contains(&sy) { return Err(invalid("native tile scaling exceeds OOXML range")); }
        format!("<a:tile tx=\"{}\" ty=\"{}\" sx=\"{sx:.0}\" sy=\"{sy:.0}\" flip=\"none\" algn=\"tl\"/>", coordinate(tile.offset_x)?, coordinate(tile.offset_y)?)
    } else { "<a:stretch><a:fillRect/></a:stretch>".into() };
    let behind = if matches!(layer, Layer::BehindText) { 1 } else { 0 };
    let z = 268_435_456 + order;
    Ok(format!("<w:drawing {CONTENT_NAMESPACES}><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"{z}\" behindDoc=\"{behind}\" locked=\"0\" layoutInCell=\"0\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"page\"><wp:posOffset>{x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"page\"><wp:posOffset>{y}</wp:posOffset></wp:positionV><wp:extent cx=\"{width}\" cy=\"{height}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:wrapNone/><wp:docPr id=\"{id}\" name=\"Office Studio Author Watermark {id}\"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"{id}\" name=\"Watermark tile\"/><pic:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></pic:cNvPicPr></pic:nvPicPr><pic:blipFill dpi=\"96\"><a:blip r:embed=\"{}\"/>{fill}</pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{width}\" cy=\"{height}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>", xml_attribute(relationship)))
}
