//! Resolve deleted-cell XFs through the existing XLSX reader. Revision logs
//! refer to styles in the workbook catalog even after all live cells using
//! those styles have been removed.

use std::collections::BTreeSet;

use office_io_common::workbook_revisions::WorkbookRevisions;

pub(super) fn restore(source: &mut WorkbookRevisions) {
    let mut ids = BTreeSet::new();
    for entry in source.entries.iter().filter(|entry| entry.can_reject) {
        if let Some(axis) = &entry.row_column {
            ids.extend(axis.removed_cells.iter().filter_map(|cell| cell.style_id));
        }
        if let Some(styles) = &entry.cell_styles {
            ids.extend([styles.before, styles.after]);
        }
    }
    if ids.is_empty() {
        return;
    }
    if let Some(styles) = &source.styles_xml
        && let Ok(projection) =
            crate::workbook_style_catalog::style_package(styles, source.theme_xml.as_deref(), &ids)
        && let Ok(workbook) = crate::workbook_reader::open(&projection)
        && let Some(sheet) = workbook.sheets.first()
    {
        for (row, id) in ids.into_iter().enumerate() {
            if let Some(style) = sheet
                .cell_style(row as u32, 0)
                .or_else(|| (id == 0).then(|| sheet.default_cell_style()).flatten())
                && let Ok(style) = serde_json::to_value(crate::parser::style_payload(style))
            {
                source.restored_styles.insert(id, style);
            }
        }
    }
    for entry in &mut source.entries {
        if let Some(styles) = &entry.cell_styles {
            entry.can_reject &= source.restored_styles.contains_key(&styles.before)
                && source.restored_styles.contains_key(&styles.after);
        }
        if let Some(change) = &entry.row_column {
            entry.can_reject &= change.removed_cells.iter().all(|cell| {
                cell.style_id
                    .is_none_or(|id| source.restored_styles.contains_key(&id))
            });
        }
    }
}
