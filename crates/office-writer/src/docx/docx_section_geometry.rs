//! One nominal geometry plan for native sections and their real content hosts.
//! This mirrors documentEffectiveSectionSetup; physical pagination stays in the
//! layout engine. Repeated notes/special stories use a documented static width.
use std::collections::{BTreeSet, HashMap, HashSet};

use serde_json::{Value, json};

use super::{NoteKind, PageGeometry, get, source_xml};
use crate::ExportError;

#[path = "docx_section_grid.rs"]
mod grid;
#[path = "docx_section_legacy_geometry.rs"]
mod legacy;
pub(super) fn migrate_legacy_section_geometry(model: &mut Value) -> Result<usize, ExportError> {
    legacy::migrate(model)
}

fn invalid(message: &str) -> ExportError {
    ExportError::invalid(format!("DOCX_SECTION_GEOMETRY: {message}"))
}
fn number(value: &Value, key: &str, default: f64, min: f64, max: f64) -> Result<f64, ExportError> {
    match value.get(key) {
        None => Ok(default),
        Some(value) => value
            .as_f64()
            .filter(|value| value.is_finite() && *value >= min && *value <= max)
            .ok_or_else(|| invalid(&format!("{key} is outside its finite measurement range"))),
    }
}

#[derive(Clone)]
pub(super) struct Section {
    pub id: String,
    pub page: PageGeometry,
    pub orientation: String,
    pub count: usize,
    pub gap: u32,
    pub header: u32,
    pub footer: u32,
    pub page_start: Option<u32>,
    pub setup: Value,
    pub columns: Vec<Column>,
    column_xml: String,
    pub grid_xml: String,
    title_value: Option<&'static str>,
}
#[derive(Clone)]
pub(super) struct Column {
    pub width: f64,
    pub padding_end: f64,
}
impl Section {
    pub fn title_page_xml(&self, enabled: bool) -> &'static str {
        match (enabled, self.title_value) {
            (true, Some("1")) => r#"<w:titlePg w:val="1"/>"#,
            (true, Some("on")) => r#"<w:titlePg w:val="on"/>"#,
            (true, Some("true")) => r#"<w:titlePg w:val="true"/>"#,
            (false, Some("0")) => r#"<w:titlePg w:val="0"/>"#,
            (false, Some("off")) => r#"<w:titlePg w:val="off"/>"#,
            (false, Some("false")) => r#"<w:titlePg w:val="false"/>"#,
            (true, _) => "<w:titlePg/>",
            (false, _) => "",
        }
    }

    pub fn content_width(&self) -> f64 {
        f64::from(self.page.width - self.page.left - self.page.right) / 15.0
    }
    pub fn body_width(&self) -> f64 {
        self.columns
            .iter()
            .map(|column| column.width)
            .fold(f64::INFINITY, f64::min)
    }
    pub fn columns_xml(&self) -> String {
        self.column_xml.clone()
    }
}

const AUTHOR_NAMESPACE: &str = "urn:office-studio:section-columns:1";
const MC_NAMESPACE: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
fn contains_word_content(node: &source_xml::Element) -> bool {
    node.namespace == source_xml::WORD_NAMESPACE || node.children().any(contains_word_content)
}

fn fit_columns(columns: &[Column], available: f64) -> Vec<Column> {
    let total = columns.iter().map(|column| column.width).sum::<f64>();
    if total > available {
        return columns
            .iter()
            .map(|column| Column {
                width: column.width / total * available,
                padding_end: 0.0,
            })
            .collect();
    }
    let gaps = columns
        .iter()
        .enumerate()
        .map(|(index, column)| {
            if index + 1 == columns.len() {
                0.0
            } else {
                column.padding_end
            }
        })
        .collect::<Vec<_>>();
    let sum = gaps.iter().sum::<f64>();
    let budget = available - total;
    let scale = if sum > budget && sum > 0.0 {
        budget / sum
    } else {
        1.0
    };
    columns
        .iter()
        .zip(gaps)
        .map(|(column, gap)| Column {
            width: column.width,
            padding_end: gap * scale,
        })
        .collect()
}

fn column_xml(
    setup: &Value,
    count: usize,
    gap: u32,
    separator: bool,
    declared: Option<&[Column]>,
    fitted: &[Column],
    host_width: f64,
) -> Result<String, ExportError> {
    let mut root = if let Some(source) = setup.get("columnSource") {
        if get(source, "version").as_u64() != Some(1) {
            return Err(invalid("invalid native column source version"));
        }
        let xml = get(source, "xml")
            .as_str()
            .filter(|xml| xml.len() <= 1024 * 1024)
            .ok_or_else(|| invalid("native column source XML is missing or exceeds budget"))?;
        let mut root = source_xml::parse_xml(xml, true).map_err(ExportError::invalid)?;
        source_xml::canonicalize_office_namespaces(&mut root).map_err(ExportError::invalid)?;
        if !root.is_word("cols") {
            return Err(invalid("native column source has the wrong root"));
        }
        if !root.text().trim().is_empty()
            || root.children().any(|node| {
                if node.is_word("col") {
                    !node.text().trim().is_empty() || node.children().any(contains_word_content)
                } else {
                    contains_word_content(node)
                }
            })
        {
            return Err(invalid(
                "native column source contains unmapped Word content",
            ));
        }
        root
    } else {
        source_xml::Element::word("cols")
    };
    root.set_word_attribute("equalWidth", if declared.is_some() { "0" } else { "1" });
    root.set_word_attribute("num", count.to_string());
    root.set_word_attribute("space", gap.to_string());
    root.set_word_attribute("sep", u8::from(separator).to_string());
    root.attributes
        .retain(|attribute| attribute.namespace != AUTHOR_NAMESPACE || attribute.local != "author");
    if let Some(declared) = declared {
        let original = root
            .children()
            .filter(|node| node.is_word("col"))
            .cloned()
            .collect::<Vec<_>>();
        root.content.retain(
            |node| !matches!(node,source_xml::Content::Element(node) if node.is_word("col")),
        );
        let mut native = Vec::new();
        for (index, column) in fitted.iter().enumerate() {
            let mut node = original
                .get(index)
                .cloned()
                .unwrap_or_else(|| source_xml::Element::word("col"));
            let width = (column.width * 15.0).round().max(1.0) as u32;
            let space = (if index + 1 == count {
                declared[index].padding_end
            } else {
                column.padding_end
            } * 15.0)
                .round() as u32;
            node.set_word_attribute("w", width.to_string());
            node.set_word_attribute("space", space.to_string());
            native.push(json!([width, space]));
            root.content.push(source_xml::Content::Element(node));
        }
        let changed = declared
            .iter()
            .zip(fitted)
            .enumerate()
            .any(|(index, (declared, fitted))| {
                (declared.width - fitted.width).abs() > 1.0 / 30.0
                    || index + 1 < count
                        && (declared.padding_end - fitted.padding_end).abs() > 1.0 / 30.0
            });
        if changed {
            let mut prefix = "ovsc".to_owned();
            while root.attributes.iter().any(|attribute| {
                attribute.name == format!("xmlns:{prefix}") && attribute.value != AUTHOR_NAMESPACE
            }) {
                prefix.push('_');
            }
            if !root
                .attributes
                .iter()
                .any(|attribute| attribute.name == format!("xmlns:{prefix}"))
            {
                root.attributes.push(source_xml::Attribute {
                    name: format!("xmlns:{prefix}"),
                    namespace: source_xml::XMLNS_NAMESPACE.into(),
                    local: prefix.clone(),
                    value: AUTHOR_NAMESPACE.into(),
                });
            }
            let author = json!({"version":1,"hostTwips":(host_width*15.0).round()as u32,"native":native,"columns":declared.iter().map(|column|json!({"width":column.width,"paddingEnd":column.padding_end})).collect::<Vec<_>>()});
            root.attributes.push(source_xml::Attribute {
                name: format!("{prefix}:author"),
                namespace: AUTHOR_NAMESPACE.into(),
                local: "author".into(),
                value: serde_json::to_string(&author)
                    .map_err(|error| ExportError::invalid(error.to_string()))?,
            });
            let mut mc = "mc".to_owned();
            while root.attributes.iter().any(|attribute| {
                attribute.name == format!("xmlns:{mc}") && attribute.value != MC_NAMESPACE
            }) {
                mc.push('_');
            }
            if !root
                .attributes
                .iter()
                .any(|attribute| attribute.name == format!("xmlns:{mc}"))
            {
                root.attributes.push(source_xml::Attribute {
                    name: format!("xmlns:{mc}"),
                    namespace: source_xml::XMLNS_NAMESPACE.into(),
                    local: mc.clone(),
                    value: MC_NAMESPACE.into(),
                });
            }
            if let Some(attribute) = root.attributes.iter_mut().find(|attribute| {
                attribute.namespace == MC_NAMESPACE && attribute.local == "Ignorable"
            }) {
                if !attribute
                    .value
                    .split_whitespace()
                    .any(|value| value == prefix)
                {
                    attribute.value.push(' ');
                    attribute.value.push_str(&prefix);
                }
            } else {
                root.attributes.push(source_xml::Attribute {
                    name: format!("{mc}:Ignorable"),
                    namespace: MC_NAMESPACE.into(),
                    local: "Ignorable".into(),
                    value: prefix,
                });
            }
        }
    }
    root.empty = root.content.is_empty();
    Ok(root.render(Some(&std::collections::BTreeMap::from([(
        "w".into(),
        source_xml::WORD_NAMESPACE.into(),
    )]))))
}

pub(super) struct Plan {
    pub sections: Vec<Section>,
    index: HashMap<String, usize>,
    note_sections: HashMap<(NoteKind, String), HashSet<usize>>,
    story_widths: HashMap<(String, String), f64>,
    endnote_destinations: Vec<usize>,
    legacy_full_width_endnotes: BTreeSet<usize>,
}
impl Plan {
    pub fn new(model: &Value) -> Result<Self, ExportError> {
        if get(get(get(model, "metadata"), "source"), "sectionLayout")
            .as_array()
            .into_iter()
            .flatten()
            .any(|section| {
                get(get(section, "geometry"), "unsupportedFeatures")
                    .as_array()
                    .is_some_and(|features| !features.is_empty())
            })
        {
            return Err(invalid(
                "native section column definitions still need a complete domain mapping; original section XML is retained",
            ));
        }
        let blocks = get(model, "blocks")
            .as_array()
            .ok_or_else(|| invalid("document blocks must be an array"))?;
        let mut setups = vec![(
            "first".to_owned(),
            get(model, "sectionSetup").clone(),
            &model["metadata"]["univerBodyFirstSectionSource"],
        )];
        for block in blocks {
            if get(block, "type").as_str() == Some("sectionBreak") {
                let id = get(block, "id")
                    .as_str()
                    .filter(|id| !id.trim().is_empty())
                    .ok_or_else(|| invalid("section marker needs an identity"))?;
                setups.push((
                    id.to_owned(),
                    get(get(block, "sectionBreak"), "setup").clone(),
                    &block["metadata"]["univerBodySectionSource"],
                ));
            }
        }
        let modern = get(get(model, "metadata"), "documentFlavor").as_u64() == Some(2);
        let base = get(model, "page");
        let mut retained = grid::retained(model)?;
        let mut sections = Vec::new();
        let mut index = HashMap::new();
        for (id, setup, public_section) in setups {
            if !setup.is_null() && !setup.is_object() {
                return Err(invalid("section setup must be an object"));
            }
            let mut page = serde_json::Map::new();
            for (key, default, min) in [
                ("width", 794.0, 1.0),
                ("height", 1123.0, 1.0),
                ("marginTop", 72.0, 0.0),
                ("marginBottom", 72.0, 0.0),
                ("marginLeft", 72.0, 0.0),
                ("marginRight", 72.0, 0.0),
            ] {
                let fallback = number(base, key, default, min, 1e6)?;
                let value = if modern && key.starts_with("margin") {
                    200.0 / 3.0
                } else if modern {
                    fallback
                } else {
                    number(&setup, key, fallback, min, 1e6)?
                };
                page.insert(key.into(), json!(value));
            }
            let page = super::page_geometry(&Value::Object(page))?;
            let declared=setup.get("columnProperties").map(|columns|{
                let columns=columns.as_array().filter(|columns|!columns.is_empty()&&columns.len()<=45).ok_or_else(||invalid("explicit columns need 1 to 45 definitions"))?;
                columns.iter().map(|column|{
                    let width=column.get("width").and_then(Value::as_f64).filter(|value|value.is_finite()&&*value>0.0&&*value<=1e6).ok_or_else(||invalid("explicit column width must be a positive finite number"))?;
                    let padding_end=column.get("paddingEnd").and_then(Value::as_f64).filter(|value|value.is_finite()&&*value>=0.0&&*value<=1e6).ok_or_else(||invalid("explicit column padding must be a non-negative finite number"))?;
                    Ok(Column{width,padding_end})
                }).collect::<Result<Vec<_>,ExportError>>()
            }).transpose()?;
            if let Some(columns) = &declared {
                if setup.get("columnCount").is_some()
                    && number(&setup, "columnCount", 1.0, 1.0, 45.0)? != columns.len() as f64
                {
                    return Err(invalid(
                        "section column count and explicit definitions disagree",
                    ));
                }
            }
            let count = if let Some(columns) = &declared {
                columns.len() as f64
            } else {
                number(&setup, "columnCount", 1.0, 1.0, 45.0)?
            };
            if count.fract() != 0.0 {
                return Err(invalid("section column count must be integral"));
            }
            let gap = (number(&setup, "columnGap", 18.0, 0.0, 1e6)? * 15.0).round() as u32;
            if declared.is_none()
                && page.width - page.left - page.right <= gap.saturating_mul(count as u32 - 1)
            {
                return Err(invalid(
                    "section columns and gaps leave no usable content width",
                ));
            }
            let separator = match get(&setup, "columnSeparator").as_str() {
                None | Some("none") => false,
                Some("line") => true,
                _ => return Err(invalid("section column separator is invalid")),
            };
            let page_start = setup
                .get("pageNumberStart")
                .map(|value| {
                    value
                        .as_u64()
                        .filter(|value| *value > 0 && *value <= u32::MAX as u64)
                        .map(|value| value as u32)
                        .ok_or_else(|| {
                            invalid("page number start must be a positive native integer")
                        })
                })
                .transpose()?;
            let orientation = if modern {
                get(get(model, "metadata"), "documentPageOrientation")
                    .as_str()
                    .unwrap_or("portrait")
            } else {
                get(&setup, "orientation")
                    .as_str()
                    .unwrap_or(if page.width > page.height {
                        "landscape"
                    } else {
                        "portrait"
                    })
            };
            if !matches!(orientation, "portrait" | "landscape") {
                return Err(invalid("page orientation is invalid"));
            }
            let available = f64::from(page.width - page.left - page.right) / 15.0;
            let columns = if let Some(columns) = &declared {
                fit_columns(columns, available)
            } else {
                let width = (available - f64::from(gap) / 15.0 * (count - 1.0)) / count;
                (0..count as usize)
                    .map(|index| Column {
                        width,
                        padding_end: if index + 1 == count as usize {
                            0.0
                        } else {
                            f64::from(gap) / 15.0
                        },
                    })
                    .collect()
            };
            let column_xml = column_xml(
                &setup,
                count as usize,
                gap,
                separator,
                declared.as_deref(),
                &columns,
                available,
            )?;
            let source = retained.remove(&id).unwrap_or_default();
            let section = Section {
                id: id.clone(),
                page,
                orientation: orientation.to_owned(),
                count: count as usize,
                gap,
                columns,
                column_xml,
                title_value: source.title_value,
                grid_xml: source.into_grid_xml(public_section)?,
                header: (number(&setup, "marginHeader", 48.0, 0.0, 200.0)? * 15.0).round() as u32,
                footer: (number(&setup, "marginFooter", 48.0, 0.0, 200.0)? * 15.0).round() as u32,
                page_start,
                setup,
            };
            if index.insert(id, sections.len()).is_some() {
                return Err(invalid("section identities repeat"));
            }
            sections.push(section);
        }
        let mut destinations = vec![sections.len() - 1; sections.len()];
        let mut next = sections.len() - 1;
        for index in (0..sections.len()).rev() {
            if get(&sections[index].setup, "suppressEndnotes").as_bool() != Some(true) {
                next = index;
            }
            destinations[index] = next;
        }
        let mut result = Self {
            sections,
            index,
            note_sections: HashMap::new(),
            story_widths: HashMap::new(),
            endnote_destinations: destinations,
            legacy_full_width_endnotes: BTreeSet::new(),
        };
        let mut section = 0;
        for block in blocks {
            if get(block, "type").as_str() == Some("sectionBreak") {
                section = *result
                    .index
                    .get(get(block, "id").as_str().unwrap_or_default())
                    .ok_or_else(|| invalid("unknown section marker"))?;
            }
            result.collect_notes(std::slice::from_ref(block), section, 0)?;
        }
        for story in [
            "header",
            "footer",
            "firstPageHeader",
            "firstPageFooter",
            "evenPageHeader",
            "evenPageFooter",
        ] {
            let mut owner = 0;
            for index in 0..result.sections.len() {
                let section_id = result.sections[index].id.clone();
                let value = get(get(model, "sectionHeaderFooters"), &section_id);
                let legacy = index > 0
                    && (value.is_null() || get(value, "linkToPrevious").as_bool() == Some(true));
                let linked = index > 0
                    && get(get(value, "storyLinkToPrevious"), story)
                        .as_bool()
                        .unwrap_or(legacy);
                if !linked {
                    owner = index;
                }
                let width = result
                    .story_widths
                    .entry((result.sections[owner].id.clone(), story.to_owned()))
                    .or_insert(f64::INFINITY);
                *width = width.min(result.sections[index].content_width());
                // One linked story source can contain a real note reference on
                // several sections; each consumer supplies its own geometry.
                let source = get(
                    get(
                        get(model, "sectionHeaderFooters"),
                        &result.sections[owner].id,
                    ),
                    "storyContent",
                );
                if let Some(blocks) = get(get(source, story), "blocks").as_array() {
                    result.collect_notes(blocks, index, 0)?;
                }
            }
        }
        let mut expanded = HashSet::new();
        loop {
            let pending = result
                .note_sections
                .iter()
                .flat_map(|((kind, id), sections)| {
                    sections
                        .iter()
                        .map(move |section| (*kind, id.clone(), *section))
                })
                .filter(|entry| !expanded.contains(entry))
                .collect::<Vec<_>>();
            if pending.is_empty() {
                break;
            }
            for (kind, id, section) in pending {
                if expanded.len() >= 250_000 {
                    return Err(invalid("note host geometry exceeds the reference budget"));
                }
                expanded.insert((kind, id.clone(), section));
                let content = get(get(get(model, kind.collection()), &id), "content");
                if let Some(blocks) = get(content, "blocks").as_array() {
                    result.collect_notes(blocks, section, 0)?;
                }
            }
        }
        result.legacy_full_width_endnotes = result.legacy_endnote_frames(model);
        Ok(result)
    }
    fn collect_notes(
        &mut self,
        blocks: &[Value],
        section: usize,
        depth: usize,
    ) -> Result<(), ExportError> {
        if depth > 64 {
            return Err(invalid("note host nesting exceeds 64"));
        }
        for block in blocks {
            for run in get(block, "runs").as_array().into_iter().flatten() {
                if let Some(reference) = super::note_reference(run) {
                    self.note_sections
                        .entry(reference)
                        .or_default()
                        .insert(section);
                }
            }
            if get(block, "type").as_str() == Some("columns") {
                for column in get(get(block, "columns"), "columns")
                    .as_array()
                    .into_iter()
                    .flatten()
                {
                    self.collect_notes(
                        get(column, "blocks")
                            .as_array()
                            .map_or(&[][..], Vec::as_slice),
                        section,
                        depth + 1,
                    )?;
                }
            } else if get(block, "type").as_str() == Some("table") {
                for group in
                    super::table_writer::content_groups(get(get(block, "metadata"), "table"))?
                {
                    self.collect_notes(group.blocks, section, depth + 1)?;
                }
            } else if let Some(children) = get(block, "children").as_array() {
                self.collect_notes(children, section, depth + 1)?;
            }
        }
        Ok(())
    }
    pub fn section(&self, id: &str) -> Result<&Section, ExportError> {
        self.index
            .get(id)
            .map(|index| &self.sections[*index])
            .ok_or_else(|| invalid("content refers to an unknown section"))
    }
    pub fn story_width(&self, id: &str, story: &str) -> Result<f64, ExportError> {
        self.section(id)?;
        self.story_widths
            .get(&(id.to_owned(), story.to_owned()))
            .copied()
            .ok_or_else(|| invalid("stored header/footer has no actual section consumer"))
    }
    fn endnote_destination(&self, model: &Value, index: usize) -> usize {
        let own = get(
            get(&self.sections[index].setup, "noteProperties"),
            "endnote",
        );
        let document = get(get(model, "noteSettings"), "endnote");
        let position = get(own, "position")
            .as_str()
            .or_else(|| get(document, "position").as_str())
            .unwrap_or("docEnd");
        if position == "sectEnd" {
            self.endnote_destinations[index]
        } else {
            self.sections.len() - 1
        }
    }
    /// Actual endnote consumers share the same suppression and destination
    /// contract as nominal table geometry, including linked story references.
    pub fn endnote_destination_sections(&self, model: &Value) -> BTreeSet<usize> {
        let mut destinations = BTreeSet::new();
        for ((kind, _), references) in &self.note_sections {
            if *kind == NoteKind::Endnote {
                for index in references {
                    destinations.insert(self.endnote_destination(model, *index));
                }
            }
        }
        destinations
    }

    /// Existing prepared full-width page boundaries must use the same frame
    /// when replayed. Current section-column proofs use the native columns.
    fn legacy_endnote_frames(&self, model: &Value) -> BTreeSet<usize> {
        let anchor_plan = get(model, "officeDocumentWatermarkPageAnchors");
        let frames = [
            get(model, "officeDocumentNoteBreakProjections"),
            get(anchor_plan, "noteBreakProjections"),
        ];
        let mut candidates = HashMap::<usize, bool>::new();
        for frame in frames.into_iter().filter_map(Value::as_array).flatten() {
            if get(frame, "noteKind").as_str() != Some("endnote") {
                continue;
            }
            let (Some(note), Some(width), Some(page_width), Some(page_height)) = (
                get(frame, "noteId").as_str(),
                get(frame, "columnWidth").as_f64(),
                get(frame, "pageWidth").as_f64(),
                get(frame, "pageHeight").as_f64(),
            ) else {
                continue;
            };
            let Some(references) = self
                .note_sections
                .get(&(NoteKind::Endnote, note.to_owned()))
            else {
                continue;
            };
            let matches = |a: f64, b: f64| (a - b).abs() <= 1.0 / 15.0;
            for index in references {
                let index = self.endnote_destination(model, *index);
                let section = &self.sections[index];
                if section.count <= 1
                    || !matches(page_width, f64::from(section.page.width) / 15.0)
                    || !matches(page_height, f64::from(section.page.height) / 15.0)
                {
                    continue;
                }
                let full_width = matches(width, section.content_width())
                    && !section
                        .columns
                        .iter()
                        .any(|column| matches(width, column.width));
                candidates
                    .entry(index)
                    .and_modify(|candidate| *candidate &= full_width)
                    .or_insert(full_width);
            }
        }
        candidates
            .into_iter()
            .filter_map(|(index, legacy)| legacy.then_some(index))
            .collect()
    }

    pub fn legacy_full_width_endnotes(&self) -> &BTreeSet<usize> {
        &self.legacy_full_width_endnotes
    }

    pub fn note_width(&self, model: &Value, kind: NoteKind, id: &str) -> Result<f64, ExportError> {
        let indices = self
            .note_sections
            .get(&(kind, id.to_owned()))
            .cloned()
            .unwrap_or_else(|| HashSet::from([0]));
        let mut widths = Vec::new();
        for index in indices {
            let reference = &self.sections[index];
            if kind == NoteKind::Footnote {
                let document = get(get(model, "noteSettings"), "footnote");
                let own = get(get(&reference.setup, "noteProperties"), "footnote");
                let inherited = number(document, "columnCount", 0.0, 0.0, 4.0)?;
                let count = number(own, "columnCount", inherited, 0.0, 4.0)?;
                if count.fract() != 0.0 {
                    return Err(invalid("footnote column count must be integral"));
                }
                if count == 0.0 {
                    widths.push(reference.body_width());
                    continue;
                }
                let count = if count == 0.0 {
                    reference.count
                } else {
                    count as usize
                };
                let width = reference.content_width();
                let gap = if count == reference.count {
                    f64::from(reference.gap) / 15.0
                } else {
                    48.0f64.min(width / (count.max(1) * 2) as f64)
                };
                widths.push((width - gap * (count - 1) as f64) / count as f64);
            } else {
                let owner_index = self.endnote_destination(model, index);
                let owner = &self.sections[owner_index];
                widths.push(if self.legacy_full_width_endnotes.contains(&owner_index) {
                    owner.content_width()
                } else {
                    owner.body_width()
                });
            }
        }
        Ok(widths.into_iter().fold(f64::INFINITY, f64::min))
    }
    pub fn decoration_width(&self) -> f64 {
        self.sections
            .iter()
            .map(Section::content_width)
            .fold(f64::INFINITY, f64::min)
    }
}

#[cfg(test)]
#[path = "docx_section_columns_tests.rs"]
mod tests;
