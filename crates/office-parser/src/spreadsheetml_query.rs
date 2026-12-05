//! Cache ownership from SpreadsheetML 2003 QueryTable. See Microsoft Excel 2003
//! XML reference (QueryTable/RefreshInfo) and ONLYOFFICE core's Table/QueryTable.h
//! for the separate overwrite/insert, preserve-formatting and refresh flags.

use std::collections::BTreeSet;

use office_io_common::conditional_format_xml::Element;
use office_io_common::sheet_legacy_query::{LegacyQueryTable, RefreshPolicy};

use super::{Budget, X, entries, flag};

fn enabled(node: &Element, name: &str) -> bool {
    entries(node, X, name).any(|child| child.children.is_empty() && flag(&child.text))
}

pub(super) fn project(
    sheet: &Element,
    budget: &mut Budget,
    warnings: &mut BTreeSet<&'static str>,
) -> Result<Vec<LegacyQueryTable>, String> {
    let mut queries = Vec::new();
    let mut names = BTreeSet::new();
    for query in entries(sheet, X, "QueryTable").take(129) {
        let mut candidates = entries(query, X, "Name");
        let Some(name) = candidates.next().filter(|name| name.children.is_empty()) else {
            warnings.insert(
                "SpreadsheetML query without a usable name was retained only in source XML",
            );
            continue;
        };
        if candidates.next().is_some() || queries.len() >= 128 {
            warnings.insert(
                "Ambiguous or excessive SpreadsheetML queries were retained only in source XML",
            );
            return Ok(Vec::new());
        }
        let mut source = entries(query, X, "QuerySource");
        let mut refresh = entries(query, X, "RefreshInfo");
        let simple_mapping = refresh
            .next()
            .is_none_or(|info| info.children.iter().all(|child| child.is(X, "NextId")));
        let policy = if enabled(query, "DisableRefresh") {
            RefreshPolicy::Disabled
        } else if enabled(query, "OverwriteCells")
            && source.next().is_some()
            && source.next().is_none()
            && simple_mapping
            && refresh.next().is_none()
            && ![
                "InsertEntireRows",
                "Filled",
                "RowNumbers",
                "NoPreserveFormatting",
                "NoSaveData",
            ]
            .iter()
            .any(|option| enabled(query, option))
        {
            RefreshPolicy::FixedOverwrite
        } else {
            RefreshPolicy::CacheOnly
        };
        let Some(query) =
            LegacyQueryTable::new(name.text.trim(), !enabled(query, "NoTitles"), policy)
        else {
            warnings.insert("Invalid SpreadsheetML query name was retained only in source XML");
            continue;
        };
        budget.charge(512 + query.name.len() * 8)?;
        if !names.insert(query.name.to_lowercase()) {
            warnings.insert("Duplicate SpreadsheetML query names were retained only in source XML");
            return Ok(Vec::new());
        }
        queries.push(query);
    }
    if queries
        .iter()
        .any(|query| query.policy == RefreshPolicy::CacheOnly)
    {
        warnings.insert(
            "Complex SpreadsheetML query layout was retained only as source and worksheet cache",
        );
    }
    Ok(queries)
}
