//! Preserve the shared-workbook history alongside the regenerated workbook.

use std::collections::BTreeMap;

use office_io_common::workbook_revisions::{HEADERS, LOG, USERS, WorkbookRevisions};

use super::{REL_NS, WorkbookInput};
use crate::{ExportError, opc::Package};

const WORKBOOK_PART: &str = "xl/workbook.xml";
const HEADERS_PART: &str = "xl/revisions/revisionHeaders.xml";
const USERS_PART: &str = "xl/revisions/userNames.xml";

pub(super) fn output_sheet_id(ids: &[u32], index: usize) -> usize {
    ids.get(index).copied().map_or(index + 1, |id| id as usize)
}

pub(super) fn take_source(
    workbook: &mut WorkbookInput,
) -> Result<Option<WorkbookRevisions>, ExportError> {
    let mut source: Option<WorkbookRevisions> = workbook
        .metadata
        .as_mut()
        .and_then(|metadata| metadata.as_object_mut()?.remove("nativeWorkbookRevisions"))
        .map(|value| {
            serde_json::from_value(value)
                .map_err(|error| ExportError::invalid(error.to_string()))
        })
        .transpose()?;
    if let Some(history) = &mut source {
        history.bind_review_captions(workbook.sheets.iter().map(|sheet| {
            (sheet.id.as_str(), sheet.name.as_str())
        }));
    }
    Ok(source)
}

pub(super) fn sheet_ids(
    source: &WorkbookRevisions,
    workbook: &WorkbookInput,
) -> Result<Vec<u32>, ExportError> {
    let mut highest = source
        .highest_reserved_sheet_id()
        .map_err(ExportError::invalid)?;
    let mut bindings: BTreeMap<_, _> = source
        .sheets
        .iter()
        .map(|binding| (binding.sheet_key.as_str(), binding.native_id))
        .collect();
    workbook
        .sheets
        .iter()
        .map(|sheet| {
            if let Some(id) = bindings.remove(sheet.id.as_str()) {
                return Ok(id);
            }
            highest = highest.checked_add(1).ok_or_else(|| {
                ExportError::invalid(
                    "XLSX revision history has exhausted native sheet IDs",
                )
            })?;
            Ok(highest)
        })
        .collect()
}

/// Existing drawing and formula writers key their temporary projections by
/// one-based tab position. Use the workbook's native IDs when writing the parts
/// so the reader can bind them through the same keys as the revision logs.
pub(super) fn bind_projection_id(ids: &[u32], projection_id: &mut u32) -> Result<(), ExportError> {
    *projection_id = projection_id
        .checked_sub(1)
        .and_then(|index| ids.get(index as usize))
        .copied()
        .ok_or_else(|| {
            ExportError::invalid("XLSX source projection refers to an unknown sheet position")
        })?;
    Ok(())
}

pub(super) fn write(source: WorkbookRevisions, package: &mut Package) -> Result<(), ExportError> {
    if let Some(headers) = source.headers {
        package.add_xml(
            HEADERS_PART,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.revisionHeaders+xml",
            headers,
        )?;
        package.add_relationship(
            Some(WORKBOOK_PART),
            "rIdRevisionHeaders",
            &format!("{REL_NS}/{HEADERS}"),
            "revisions/revisionHeaders.xml",
            false,
        )?;
        for (index, log) in source.logs.into_iter().enumerate() {
            let filename = format!("revisionLog{}.xml", index + 1);
            package.add_xml(
                &format!("xl/revisions/{filename}"),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.revisionLog+xml",
                log.xml,
            )?;
            package.add_relationship(
                Some(HEADERS_PART),
                &log.relationship_id,
                &format!("{REL_NS}/{LOG}"),
                &filename,
                false,
            )?;
        }
    }
    if let Some(users) = source.users {
        package.add_xml(
            USERS_PART,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.userNames+xml",
            users,
        )?;
        package.add_relationship(
            Some(WORKBOOK_PART),
            "rIdRevisionUsers",
            &format!("{REL_NS}/{USERS}"),
            "revisions/userNames.xml",
            false,
        )?;
    }
    if let Some(strings) = source.shared_strings_xml {
        let root = office_io_common::conditional_format_xml::parse(&strings)
            .map_err(ExportError::invalid)?;
        if !root.is_main("sst") {
            return Err(ExportError::invalid(
                "Invalid XLSX revision shared strings",
            ));
        }
        package.add_xml(
            "xl/sharedStrings.xml",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
            strings,
        )?;
        package.add_relationship(
            Some(WORKBOOK_PART),
            "rIdRevisionSharedStrings",
            &format!("{REL_NS}/sharedStrings"),
            "sharedStrings.xml",
            false,
        )?;
    }
    Ok(())
}
