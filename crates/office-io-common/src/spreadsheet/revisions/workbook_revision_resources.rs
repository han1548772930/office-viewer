//! Rebind historical cell styles when the workbook writer regenerates its
//! worksheet styles. SpreadsheetML shared string indices keep their old order.

use std::collections::BTreeMap;

use super::{WorkbookRevisions, root, sheet_node};
use crate::conditional_format_xml::{self as xml, Element};

const SECTIONS: [&str; 10] = [
    "numFmts",
    "fonts",
    "fills",
    "borders",
    "cellStyleXfs",
    "cellXfs",
    "cellStyles",
    "dxfs",
    "tableStyles",
    "colors",
];
const INDEXED_STYLES: [(&str, &str); 5] = [
    ("fonts", "font"),
    ("fills", "fill"),
    ("borders", "border"),
    ("cellStyleXfs", "xf"),
    ("cellXfs", "xf"),
];

impl WorkbookRevisions {
    /// A workbook without cell revisions uses no historical cell style indices.
    pub fn cell_resource_usage(&self) -> Result<(bool, bool), String> {
        let mut styled = false;
        let mut shared = false;
        for log in &self.logs {
            let document = root(&log.xml, "revisions")?;
            visit(&document, &mut |node| {
                if revision_cell(node) {
                    styled |= node.attribute_ns("", "s").is_some();
                    shared |= node.attribute_ns("", "t") == Some("s");
                }
                styled |= sheet_node(node, "phoneticPr");
                Ok(())
            })?;
        }
        Ok((styled || shared, shared))
    }

    /// Append only the historical styles and dependencies that native revision
    /// records use. Current worksheet indices and custom format IDs stay fixed.
    pub fn project_resources(&mut self, generated: String) -> Result<String, String> {
        let Some(styles) = &self.styles_xml else {
            return Ok(generated);
        };
        let previous = root(styles, "styleSheet")?;
        let current = root(&generated, "styleSheet")?;
        let mut projection = Projection::new(&previous, current)?;
        for log in &mut self.logs {
            let mut parsed = root(&log.xml, "revisions")?;
            let changed = project_log(&mut parsed, &mut projection)?;
            if changed {
                log.xml = parsed.render();
            }
        }
        if let Some(strings) = &mut self.shared_strings_xml {
            let mut parsed = root(strings, "sst")?;
            let mut changed = false;
            visit_mut(&mut parsed, &mut |node| {
                changed |= remap_phonetic(node, &mut projection)?;
                Ok(())
            })?;
            if changed {
                *strings = parsed.render();
            }
        }
        projection.current.validate_fragment()?;
        Ok(projection.current.render())
    }
}

fn revision_cell(node: &Element) -> bool {
    sheet_node(node, "oc") || sheet_node(node, "nc")
}

fn visit(
    node: &Element,
    callback: &mut impl FnMut(&Element) -> Result<(), String>,
) -> Result<(), String> {
    callback(node)?;
    for child in &node.children {
        visit(child, callback)?;
    }
    Ok(())
}

fn visit_mut(
    node: &mut Element,
    callback: &mut impl FnMut(&mut Element) -> Result<(), String>,
) -> Result<(), String> {
    callback(node)?;
    for child in &mut node.children {
        visit_mut(child, callback)?;
    }
    Ok(())
}

fn index(node: &Element, field: &str) -> Result<Option<usize>, String> {
    node.attribute_ns("", field)
        .map(|value| {
            value
                .parse::<usize>()
                .map_err(|_| format!("Invalid XLSX revision style index {field}"))
        })
        .transpose()
}

fn remap_phonetic(node: &mut Element, projection: &mut Projection<'_>) -> Result<bool, String> {
    if sheet_node(node, "phoneticPr")
        && let Some(old) = index(node, "fontId")?
    {
        let new = projection.restore("fonts", old)?;
        if old != new {
            node.set_attr("fontId", new.to_string());
            return Ok(true);
        }
    }
    Ok(false)
}

fn project_log(root: &mut Element, projection: &mut Projection<'_>) -> Result<bool, String> {
    let mut changed = false;
    visit_mut(root, &mut |node| {
        if revision_cell(node)
            && let Some(old) = index(node, "s")?
        {
            let new = projection.restore("cellXfs", old)?;
            if old != new {
                node.set_attr("s", new.to_string());
                changed = true;
            }
        }
        changed |= remap_phonetic(node, projection)?;
        Ok(())
    })?;
    Ok(changed)
}

struct StyleRows<'source> {
    original_section: Option<&'source Element>,
    original_rows: Vec<&'source Element>,
    projected: BTreeMap<usize, usize>,
    output: BTreeMap<String, usize>,
    output_len: usize,
}

struct Projection<'source> {
    previous: &'source Element,
    current: Element,
    rows: BTreeMap<&'static str, StyleRows<'source>>,
    original_formats: BTreeMap<usize, &'source str>,
    output_formats: BTreeMap<String, usize>,
    highest_format: usize,
}

impl<'source> Projection<'source> {
    fn new(previous: &'source Element, current: Element) -> Result<Self, String> {
        let mut rows = BTreeMap::new();
        for (name, tag) in INDEXED_STYLES {
            let original_section = previous.child(name);
            let original_rows = index_rows(original_section, tag).collect();
            let mut output = BTreeMap::new();
            let mut output_len = 0;
            for (index, entry) in index_rows(current.child(name), tag).enumerate() {
                output.entry(entry.fingerprint()).or_insert(index);
                output_len = index + 1;
            }
            rows.insert(
                name,
                StyleRows {
                    original_section,
                    original_rows,
                    projected: BTreeMap::new(),
                    output,
                    output_len,
                },
            );
        }
        let mut original_formats = BTreeMap::new();
        for row in index_rows(previous.child("numFmts"), "numFmt") {
            let id = index(row, "numFmtId")?.ok_or("XLSX revision number format has no ID")?;
            let code = row
                .attribute_ns("", "formatCode")
                .ok_or("XLSX revision number format has no code")?;
            original_formats.insert(id, code);
        }
        let mut output_formats = BTreeMap::new();
        let mut highest_format = 163;
        for row in index_rows(current.child("numFmts"), "numFmt") {
            let id = index(row, "numFmtId")?.ok_or("Generated XLSX number format has no ID")?;
            let code = row
                .attribute_ns("", "formatCode")
                .ok_or("Generated XLSX number format has no code")?;
            output_formats.entry(code.to_owned()).or_insert(id);
            highest_format = highest_format.max(id);
        }
        Ok(Self {
            previous,
            current,
            rows,
            original_formats,
            output_formats,
            highest_format,
        })
    }

    fn restore(&mut self, catalog: &'static str, old: usize) -> Result<usize, String> {
        let rows = &self.rows[catalog];
        if let Some(new) = rows.projected.get(&old) {
            return Ok(*new);
        }
        let source = rows
            .original_section
            .ok_or_else(|| format!("Missing XLSX revision {catalog} catalog"))?;
        let native = rows
            .original_rows
            .get(old)
            .ok_or_else(|| format!("XLSX revision {catalog} index is invalid"))?;
        let mut next = source.detached_child(native);
        use_current_namespace(&mut next);
        if matches!(catalog, "cellXfs" | "cellStyleXfs") {
            for (field, catalog) in [
                ("fontId", "fonts"),
                ("fillId", "fills"),
                ("borderId", "borders"),
            ] {
                if let Some(old_index) = index(&next, field)? {
                    let new_index = self.restore(catalog, old_index)?;
                    next.set_attr(field, new_index.to_string());
                }
            }
            if catalog == "cellXfs"
                && let Some(old_index) = index(&next, "xfId")?
            {
                let new_index = self.restore("cellStyleXfs", old_index)?;
                next.set_attr("xfId", new_index.to_string());
            }
            if let Some(old_id) = index(&next, "numFmtId")? {
                let new_id = self.restore_format(old_id)?;
                next.set_attr("numFmtId", new_id.to_string());
            }
        }
        self.resolve_indexed_colors(&mut next)?;
        let fingerprint = next.fingerprint();
        let rows = self
            .rows
            .get_mut(catalog)
            .ok_or("Missing XLSX style catalog")?;
        let mut appended = None;
        let new = *rows.output.entry(fingerprint).or_insert_with(|| {
            let index = rows.output_len;
            rows.output_len += 1;
            appended = Some(index);
            index
        });
        rows.projected.insert(old, new);
        if let Some(index) = appended {
            let target = self.section(catalog)?;
            target.push(next);
            target.set_attr("count", (index + 1).to_string());
        }
        Ok(new)
    }

    fn restore_format(&mut self, old: usize) -> Result<usize, String> {
        let Some(code) = self.original_formats.get(&old).copied() else {
            return Ok(old);
        };
        if let Some(&matching) = self.output_formats.get(code) {
            return Ok(matching);
        }
        let next = self
            .highest_format
            .checked_add(1)
            .ok_or("XLSX revision number format index overflow")?;
        self.highest_format = next;
        self.output_formats.insert(code.into(), next);
        let formats = self.section("numFmts")?;
        let mut entry = Element::new(xml::MAIN_NAMESPACE, "numFmt");
        entry.set_attr("numFmtId", next.to_string());
        entry.set_attr("formatCode", code);
        formats.push(entry);
        formats.set_attr("count", formats.children.len().to_string());
        Ok(next)
    }

    fn section(&mut self, catalog: &str) -> Result<&mut Element, String> {
        if self.current.child(catalog).is_none() {
            let order = SECTIONS
                .iter()
                .position(|section| *section == catalog)
                .ok_or("Unknown XLSX style catalog")?;
            self.current.insert_before(
                |node| {
                    SECTIONS
                        .iter()
                        .position(|section| *section == node.name)
                        .is_none_or(|next| next > order)
                },
                Element::new(xml::MAIN_NAMESPACE, catalog),
            );
        }
        self.current
            .child_mut(catalog)
            .ok_or_else(|| format!("Missing generated XLSX style catalog {catalog}"))
    }

    fn resolve_indexed_colors(&self, node: &mut Element) -> Result<(), String> {
        let palette = self
            .previous
            .child("colors")
            .and_then(|colors| colors.child("indexedColors"));
        let Some(palette) = palette else {
            return Ok(());
        };
        visit_mut(node, &mut |entry| {
            if entry.namespace == xml::MAIN_NAMESPACE
                && let Some(index) = index(entry, "indexed")?
                && let Some(rgb) = palette
                    .children
                    .iter()
                    .filter(|color| sheet_node(color, "rgbColor"))
                    .nth(index)
                    .and_then(|color| color.attribute_ns("", "rgb"))
            {
                entry.remove_attr("indexed");
                entry.set_attr("rgb", rgb);
            }
            Ok(())
        })
    }
}

fn index_rows<'source>(
    section: Option<&'source Element>,
    tag: &'static str,
) -> impl Iterator<Item = &'source Element> {
    section
        .into_iter()
        .flat_map(|section| &section.children)
        .filter(move |node| sheet_node(node, tag))
}

fn use_current_namespace(node: &mut Element) {
    if node.namespace == xml::STRICT_MAIN_NAMESPACE || node.namespace == xml::MAIN_NAMESPACE {
        node.namespace = xml::MAIN_NAMESPACE.into();
        node.qualified_name.clone_from(&node.name);
    }
    for child in &mut node.children {
        use_current_namespace(child);
    }
}
