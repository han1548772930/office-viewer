//! Read native Word mail-merge connection settings without fetching external data.

use std::io::Cursor;

use zip::ZipArchive;

use office_io_common::document_mail_merge::{self as connection, DocumentMailMergeConnection};

use crate::sheet_shapes;

pub(crate) fn read(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    settings_name: &str,
    settings_xml: &str,
) -> Result<Option<DocumentMailMergeConnection>, String> {
    let Some(node) = connection::from_settings(settings_xml)? else {
        return Ok(None);
    };
    let types = sheet_shapes::content_types(archive)?;
    let package = sheet_shapes::dependencies(archive, settings_name, &node, &types)?;
    DocumentMailMergeConnection::new(&node, package).map(Some)
}
