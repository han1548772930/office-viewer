//! Recover editable validation rules from native Excel source names and text cells.

use std::collections::{BTreeMap, BTreeSet};
use std::io::Cursor;

use office_io_common::chart_xml::{self, Node};
use office_io_common::formula_references;
use office_io_common::sheet_validation_source as source;
use zip::ZipArchive;

use crate::model::{SheetPayload, WorkbookPayload};
use crate::xlsx_parts;

#[derive(Clone, Copy)]
struct SourceRange {
    sheet: usize,
    column: u16,
    first_row: u32,
    last_row: u32,
}

struct Binding {
    range: SourceRange,
    multiple: bool,
    options_json: Option<String>,
}

type RestoredNames = BTreeMap<String, BTreeSet<String>>;

/// Restore fresh author choices, while preserving worksheet/name ownership after outside edits.
pub(crate) fn restore_native_list_sources(
    bytes: &[u8],
    workbook: &mut WorkbookPayload,
    warnings: &mut Vec<String>,
) {
    let bindings = bindings(workbook);
    let mut restored = RestoredNames::new();
    let mut inline_rules = Vec::new();
    let mut changed = false;
    for (sheet_index, sheet) in workbook.sheets.iter_mut().enumerate() {
        for (rule_index, rule) in sheet.data_validations.iter_mut().enumerate() {
            let saved = rule.extensions.remove(source::NATIVE_LIST_ALIAS_FIELD);
            if !matches!(rule.validation_type.as_str(), "list" | "listMultiple") {
                continue;
            }
            let saved_alias = saved.as_ref().and_then(serde_json::Value::as_str);
            let alias = saved_alias
                .unwrap_or(&rule.formula1)
                .trim()
                .trim_start_matches('=');
            let Some((_, _)) = source::native_list_name(alias) else {
                continue;
            };
            let name = alias.to_ascii_lowercase();
            let Some(binding) = bindings.get(&name) else {
                if saved_alias.is_some() {
                    rule.formula1 = format!("={alias}");
                    changed = true;
                }
                continue;
            };
            let shadowed = workbook.local_defined_names.iter().any(|defined| {
                defined.sheet.eq_ignore_ascii_case(&sheet.name)
                    && defined.name.eq_ignore_ascii_case(alias)
            });
            rule.validation_type = if binding.multiple {
                "listMultiple"
            } else {
                "list"
            }
            .into();
            if let Some(options) = binding.options_json.as_ref().filter(|_| !shadowed) {
                let original = if saved_alias.is_some() {
                    &rule.formula1
                } else {
                    options
                };
                inline_rules.push((sheet_index, rule_index, original.clone()));
                restored.entry(sheet.name.clone()).or_default().insert(name);
            } else {
                changed = true;
            }
            rule.formula1 = format!("={alias}");
        }
    }
    if changed {
        warnings.push(
            "XLSX_VALIDATION_NATIVE_EDITS: kept the current named ranges for externally changed list sources.".into(),
        );
    }
    if bindings.is_empty() || changed {
        return;
    }
    let Some(helpers) = owned_helpers(workbook, &bindings) else {
        return;
    };
    let helper_names = helpers
        .iter()
        .map(|index| workbook.sheets[*index].name.to_ascii_lowercase())
        .collect::<BTreeSet<_>>();
    let aliases = bindings.keys().cloned().collect::<BTreeSet<_>>();
    match has_foreign_reference(bytes, &helper_names, &aliases, &restored) {
        Ok(false) => {
            for (sheet_index, rule_index, formula) in inline_rules {
                workbook.sheets[sheet_index].data_validations[rule_index].formula1 = formula;
            }
            workbook.active_sheet = workbook.active_sheet.and_then(|index| {
                (!helpers.contains(&index)).then(|| index - helpers.range(..index).count())
            });
            let mut index = 0;
            workbook.sheets.retain(|_| {
                let retain = !helpers.contains(&index);
                index += 1;
                retain
            });
            workbook.defined_names.retain(|item| {
                !aliases.contains(&item.name.to_ascii_lowercase())
            });
        }
        Ok(true) => {}
        Err(error) => warnings.push(format!(
            "XLSX_VALIDATION_NATIVE_SOURCES_RETAINED: could not inspect the workbook for named list dependencies: {error}"
        )),
    }
}

fn bindings(workbook: &WorkbookPayload) -> BTreeMap<String, Binding> {
    let helpers = workbook
        .sheets
        .iter()
        .enumerate()
        .filter(|(_, sheet)| has_marker(sheet))
        .map(|(index, sheet)| (sheet.name.to_ascii_lowercase(), index))
        .collect::<BTreeMap<_, _>>();
    if helpers.is_empty() {
        return BTreeMap::new();
    }
    let mut by_sheet = BTreeMap::<usize, BTreeMap<(u32, u16), &str>>::new();
    for index in helpers.values() {
        let sheet = &workbook.sheets[*index];
        let cells = sheet
            .cells
            .iter()
            .filter(|cell| cell.formula.is_none())
            .filter_map(|cell| {
                cell.value
                    .as_str()
                    .map(|value| ((cell.row, cell.col), value))
            })
            .collect();
        by_sheet.insert(*index, cells);
    }
    let mut result = BTreeMap::new();
    let mut budget = source::WORKBOOK_ELEMENT_LIMIT;
    for definition in &workbook.defined_names {
        let Some((multiple, fingerprint)) = source::native_list_name(&definition.name) else {
            continue;
        };
        let Some(range) = parse_range(&definition.refers_to, &helpers) else {
            continue;
        };
        let count = (range.last_row - range.first_row + 1) as usize;
        let cells = &by_sheet[&range.sheet];
        let options_json = if count <= budget && count <= cells.len() {
            budget -= count;
            let labels = (range.first_row..=range.last_row)
                .map(|row| {
                    cells
                        .get(&(row, range.column))
                        .copied()
                        .filter(|label| !label.is_empty())
                })
                .collect::<Option<Vec<_>>>();
            labels
                .filter(|items| {
                    source::native_list_fingerprint(items.iter().copied())
                        .eq_ignore_ascii_case(fingerprint)
                })
                .and_then(|items| serde_json::to_string(&items).ok())
        } else {
            None
        };
        result.insert(
            definition.name.to_ascii_lowercase(),
            Binding {
                range,
                multiple,
                options_json,
            },
        );
    }
    result
}

fn has_marker(sheet: &SheetPayload) -> bool {
    sheet.cells.iter().any(|cell| {
        cell.row == 0
            && cell.col == 0
            && cell.formula.is_none()
            && cell.value.as_str() == Some(source::NATIVE_LIST_MARKER)
    })
}

fn parse_range(reference: &str, helpers: &BTreeMap<String, usize>) -> Option<SourceRange> {
    let (name, coordinates) = reference.trim().trim_start_matches('=').rsplit_once('!')?;
    let name = name
        .trim_matches('\'')
        .replace("''", "'")
        .to_ascii_lowercase();
    let sheet = *helpers.get(&name)?;
    let (first, last) = coordinates
        .split_once(':')
        .unwrap_or((coordinates, coordinates));
    let (first_row, column) = absolute_cell(first)?;
    let (last_row, last_column) = absolute_cell(last)?;
    if column != last_column || first_row == 0 || first_row > last_row {
        return None;
    }
    Some(SourceRange {
        sheet,
        column,
        first_row,
        last_row,
    })
}

fn absolute_cell(value: &str) -> Option<(u32, u16)> {
    let (column_text, row) = value.strip_prefix('$')?.split_once('$')?;
    if column_text.is_empty() || column_text.len() > 3 {
        return None;
    }
    let mut column = 0_u32;
    for byte in column_text.bytes() {
        if !byte.is_ascii_alphabetic() {
            return None;
        }
        column = column * 26 + u32::from(byte.to_ascii_uppercase() - b'A') + 1;
    }
    let row = row.parse::<u32>().ok()?.checked_sub(1)?;
    (row < 1_048_576 && column <= 16_384).then_some((row, (column - 1) as u16))
}

fn owned_helpers(
    workbook: &WorkbookPayload,
    bindings: &BTreeMap<String, Binding>,
) -> Option<BTreeSet<usize>> {
    let mut footprints = BTreeMap::new();
    for binding in bindings.values() {
        binding.options_json.as_ref()?;
        let range = binding.range;
        let cells = footprints
            .entry(range.sheet)
            .or_insert_with(|| BTreeSet::from([(0, 0)]));
        for row in range.first_row..=range.last_row {
            if !cells.insert((row, range.column)) {
                return None;
            }
        }
    }
    for (&index, cells) in &footprints {
        let sheet = &workbook.sheets[index];
        if !sheet
            .name
            .to_ascii_lowercase()
            .starts_with(source::NATIVE_LIST_SHEET_PREFIX)
            || !sheet.visible.eq_ignore_ascii_case("veryHidden")
            || sheet.tab_color.is_some()
            || sheet.native_tab_color.is_some()
            || sheet.freeze_panes.is_some()
            || sheet.right_to_left
            || sheet.outline.is_some()
            || !sheet.hyperlinks.is_empty()
            || !sheet.data_validations.is_empty()
            || !sheet.conditional_formats.is_empty()
            || !sheet.charts.is_empty()
            || !sheet.shapes.is_empty()
            || !sheet.images.is_empty()
            || sheet.background_image.is_some()
            || !sheet.merged_ranges.is_empty()
            || sheet.cells.len() != cells.len()
            || sheet.cells.iter().any(|cell| {
                !cells.contains(&(cell.row, cell.col))
                    || cell.formula.is_some()
                    || cell.hyperlink.is_some()
                    || cell.sparkline.is_some()
                    || !cell.rich_text.is_empty()
            })
            || workbook.active_sheet == Some(index)
            || workbook
                .local_defined_names
                .iter()
                .any(|name| name.sheet.eq_ignore_ascii_case(&sheet.name))
        {
            return None;
        }
    }
    (footprints.len() < workbook.sheets.len()).then(|| footprints.into_keys().collect())
}

fn has_foreign_reference(
    bytes: &[u8],
    helpers: &BTreeSet<String>,
    aliases: &BTreeSet<String>,
    restored: &RestoredNames,
) -> Result<bool, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    let sheet_names = parts
        .sheets
        .iter()
        .map(|part| (part.path.as_str(), part.name.as_str()))
        .collect::<BTreeMap<_, _>>();
    let paths = archive
        .file_names()
        .map(|name| name.map(|path| path.into_owned()))
        .collect::<Result<Vec<_>, _>>()
        .map_err(|error| error.to_string())?;
    let mut inspected = 0usize;
    for path in paths {
        let lower = path.to_ascii_lowercase();
        if lower.ends_with("/vbaproject.bin") {
            return Ok(true);
        }
        if !lower.ends_with(".xml")
            || lower == "[content_types].xml"
            || lower.ends_with("/styles.xml")
            || lower.ends_with("/sharedstrings.xml")
            || lower.starts_with("docprops/")
        {
            continue;
        }
        let sheet = sheet_names.get(path.as_str()).copied();
        let own_sheet = sheet.is_some_and(|sheet| helpers.contains(&sheet.to_ascii_lowercase()));
        if own_sheet
            && archive
                .by_name(&xlsx_parts::relationship_part_path(&path))
                .is_ok()
        {
            return Ok(true);
        }
        let xml = xlsx_parts::required_xml_part(&mut archive, &path)?;
        inspected = inspected.saturating_add(xml.len());
        if inspected > source::WORKBOOK_BYTE_LIMIT {
            return Err("reached the XML inspection budget".into());
        }
        if !own_sheet && !may_reference(&xml, helpers) && !(xml.contains('!') && xml.contains(':'))
        {
            continue;
        }
        let root = chart_xml::parse(&xml)?;
        if own_sheet {
            if has_authored_sheet_features(&root) {
                return Ok(true);
            }
        } else if foreign_node(
            &root,
            path == parts.workbook_path,
            sheet.and_then(|name| restored.get(name)),
            helpers,
            aliases,
            false,
        ) {
            return Ok(true);
        }
    }
    Ok(false)
}

fn has_authored_sheet_features(root: &Node) -> bool {
    root.children.iter().any(|node| {
        !matches!(
            node.name.as_str(),
            "sheetPr"
                | "dimension"
                | "sheetViews"
                | "sheetFormatPr"
                | "sheetData"
                | "pageMargins"
                | "extLst"
        )
    }) || root
        .children
        .iter()
        .filter(|node| node.name == "sheetData")
        .any(|data| {
            data.children.iter().any(|row| {
                row.attrs
                    .keys()
                    .any(|name| !matches!(name.as_str(), "r" | "spans"))
                    || row.children.iter().any(|cell| {
                        cell.attrs.get("s").is_some_and(|style| style != "0")
                            || cell.children.iter().any(|child| child.name == "f")
                    })
            })
        })
}

fn may_reference(value: &str, helpers: &BTreeSet<String>) -> bool {
    let text = value.to_ascii_lowercase();
    text.contains(&source::NATIVE_LIST_NAME_PREFIX.to_ascii_lowercase())
        || helpers.iter().any(|name| text.contains(name.as_str()))
        || text.contains("indirect")
}

fn foreign_node(
    node: &Node,
    workbook: bool,
    restored: Option<&BTreeSet<String>>,
    helpers: &BTreeSet<String>,
    aliases: &BTreeSet<String>,
    validation_list: bool,
) -> bool {
    if workbook && node.name == "sheets" {
        return false;
    }
    if workbook
        && node.name == "definedName"
        && node
            .attrs
            .get("name")
            .is_some_and(|name| aliases.contains(&name.to_ascii_lowercase()))
        && !node.attrs.contains_key("localSheetId")
    {
        return false;
    }
    if node.name == "ext"
        && node
            .attrs
            .get("uri")
            .is_some_and(|uri| uri == source::MODEL_EXTENSION_URI)
    {
        return false;
    }
    if validation_list
        && node.name == "formula1"
        && restored.is_some_and(|names| {
            names.contains(
                &node
                    .text
                    .trim()
                    .trim_start_matches('=')
                    .to_ascii_lowercase(),
            )
        })
    {
        return false;
    }
    let crosses_sheets = node.name == "f"
        && node.text.contains('!')
        && node.text.contains(':')
        && formula_references::references(&node.text)
            .iter()
            .any(|reference| reference.prefix.contains(':'));
    if crosses_sheets
        || !matches!(node.name.as_str(), "t" | "v") && may_reference(&node.text, helpers)
        || node
            .attrs
            .values()
            .any(|value| may_reference(value, helpers))
    {
        return true;
    }
    let list =
        node.name == "dataValidation" && node.attrs.get("type").is_some_and(|kind| kind == "list");
    node.children
        .iter()
        .any(|child| foreign_node(child, workbook, restored, helpers, aliases, list))
}
