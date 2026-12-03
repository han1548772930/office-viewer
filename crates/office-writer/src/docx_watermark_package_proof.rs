//! Capture one complete projected package after all native guards are final.

use office_io_common::conditional_format_xml;
use office_io_common::document_custom_xml;
use office_io_common::document_watermark;
use office_io_common::document_watermark_package_proof::{self as proof, PackageProof, Part};
use office_io_common::document_watermark_page_flow;

use crate::ExportError;
use crate::opc::Package;

const OWNER: &str = "word/document.xml";
const RELATIONSHIP_ID: &str = "rIdOfficeWatermarkPackageProof";

#[non_exhaustive]
pub(super) enum Finish {
    Written,
    ExceedsBudget { detail: String },
}

fn reserved_xml() -> String {
    format!(
        "<documentWatermarkPackageProof xmlns=\"{}\"/>",
        proof::NAMESPACE
    )
}

fn limit(detail: &str) -> ExportError {
    ExportError::invalid(format!("{}: {detail}", proof::LIMIT_CODE))
}

struct Capture {
    parts: Vec<Part>,
    xml_bytes: usize,
}

impl Capture {
    fn push(&mut self, part: Part) -> Result<(), ExportError> {
        if self.parts.len() == proof::MAX_PARTS {
            return Err(limit("package part count"));
        }
        if let Some(xml) = &part.xml {
            self.xml_bytes = self
                .xml_bytes
                .checked_add(xml.len())
                .filter(|bytes| *bytes <= proof::MAX_JSON_BYTES)
                .ok_or_else(|| limit("retained XML byte budget"))?;
        } else if part.byte_length > 256 * 1024 * 1024 {
            return Err(limit("binary resource budget"));
        }
        self.parts
            .try_reserve(1)
            .map_err(|_| limit("part allocation"))?;
        self.parts.push(part);
        Ok(())
    }
}

/// Reserve the edge before bound-store relationship/content-type guards run.
pub(super) fn prepare(package: &mut Package) -> Result<(), ExportError> {
    package.add_xml(proof::PART_NAME, "application/xml", reserved_xml())?;
    package.add_relationship(
        Some(OWNER),
        RELATIONSHIP_ID,
        document_custom_xml::CUSTOM_XML_RELATIONSHIP,
        "../customXml/officeDocumentWatermarkPackageProof.xml",
        false,
    )
}

/// Media stay owned by Package; only their length and fingerprint enter JSON.
pub(super) fn finish(
    package: &mut Package,
    source: &mut document_watermark::Source,
) -> Result<Finish, ExportError> {
    match capture(package, source) {
        Ok(xml) => {
            package.rewrite_xml(proof::PART_NAME, |_| Ok(xml))?;
            Ok(Finish::Written)
        }
        Err(error)
            if error
                .message
                .starts_with(&format!("{}:", proof::LIMIT_CODE)) =>
        {
            package.remove_reserved_xml_leaf(
                OWNER,
                RELATIONSHIP_ID,
                document_custom_xml::CUSTOM_XML_RELATIONSHIP,
                proof::PART_NAME,
                &reserved_xml(),
            )?;
            refresh_graph_dependencies(package, source)?;
            let xml = source.to_xml().map_err(ExportError::invalid)?;
            package.rewrite_xml(document_watermark::PART_NAME, |_| Ok(xml))?;
            Ok(Finish::ExceedsBudget {
                detail: error.message,
            })
        }
        Err(error) => Err(error),
    }
}

fn capture(package: &Package, source: &document_watermark::Source) -> Result<String, ExportError> {
    // Validate authored controls before allowing a bounded auxiliary omission.
    source.validate().map_err(ExportError::invalid)?;
    let mut capture = Capture {
        parts: Vec::new(),
        xml_bytes: 0,
    };
    for (name, content_type, bytes) in package.proof_parts() {
        if name == proof::PART_NAME {
            continue;
        }
        if capture.parts.len() == proof::MAX_PARTS {
            return Err(limit("package part count"));
        }
        let part = if content_type.eq_ignore_ascii_case("application/xml")
            || content_type.eq_ignore_ascii_case("text/xml")
            || content_type.to_ascii_lowercase().ends_with("+xml")
        {
            if bytes.len() > proof::MAX_XML_BYTES {
                return Err(limit("native XML part byte budget"));
            }
            let (xml, _, _) = document_custom_xml::decode_xml_text(bytes, proof::MAX_XML_BYTES)
                .map_err(ExportError::invalid)?;
            Part::from_xml(name.into(), content_type.into(), xml)
        } else {
            if bytes.len() > 256 * 1024 * 1024 {
                return Err(limit("binary resource budget"));
            }
            Part::from_media(name.into(), content_type.into(), bytes)
        };
        capture.push(part)?;
    }
    for entry in package.proof_relationships() {
        let (name, xml) = entry?;
        capture.push(Part::from_xml(
            name,
            document_custom_xml::RELATIONSHIP_CONTENT_TYPE.into(),
            xml,
        ))?;
    }
    capture.push(Part::from_xml(
        "[Content_Types].xml".into(),
        "application/xml".into(),
        package.content_types(),
    ))?;
    let evidence = PackageProof::new(
        source,
        OWNER.into(),
        document_watermark::PART_NAME.into(),
        capture.parts,
    )
    .map_err(ExportError::invalid)?;
    evidence.to_xml().map_err(ExportError::invalid)
}

fn refresh_graph_dependencies(
    package: &Package,
    source: &mut document_watermark::Source,
) -> Result<(), ExportError> {
    // Removing this leaf changes only these two package guards. Native styles,
    // geometry, replacement paths and bound store bytes remain authoritative.
    for path in ["word/_rels/document.xml.rels", "[Content_Types].xml"] {
        let Some(signature) = source.page_flow_dependencies.get_mut(path) else {
            continue;
        };
        let xml = if path == "[Content_Types].xml" {
            package.content_types()
        } else {
            package.relationships_xml(OWNER)?.ok_or_else(|| {
                ExportError::invalid("Native document relationship graph disappeared")
            })?
        };
        *signature = document_watermark_page_flow::signature(
            &conditional_format_xml::parse(&xml).map_err(ExportError::invalid)?,
        );
    }
    Ok(())
}

#[cfg(test)]
#[path = "docx_watermark_package_proof_tests.rs"]
mod tests;
