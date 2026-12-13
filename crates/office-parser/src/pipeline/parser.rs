use std::collections::BTreeMap;

use crate::conditional_format_sidecar::ConditionalFormatSidecar;
use crate::model::{
    AnchorCellPayload, BorderPayload, CellPayload, ChartCachedPointPayload, ChartDrawingPayload,
    ChartPayload, ChartSeriesCachePayload, ChartSeriesPayload, ChartSeriesStylePayload,
    DataValidationPayload, DataValidationRangePayload, DimensionPayload, DocumentCommentPayload,
    DocumentCommentTargetPayload, DocumentDormantStoryOwnerPayload, DocumentModel, DocumentPayload,
    DocumentSectionGeometryPayload, DocumentSectionLayoutPayload, DocumentStoryReferencePayload,
    FontPayload, FreezePanePayload, HyperlinkPayload, LocalDefinedNamePayload, ParseEnvelope,
    ParseFailure, ParserDiagnostics, ProtectionPayload, RangePayload, RichTextRunPayload,
    SCHEMA_VERSION, SheetPayload, StyleLossPayload, StylePayload, WorkbookPayload,
    WorkbookPropertiesPayload,
};
use crate::pivot_sidecar::PivotSidecar;
use crate::sparkline_sidecar::SparklineSidecar;
use crate::validation_sidecar::ValidationSidecar;
use duke_pages::{
    BlockDetails, BlockType, DocNode, DocumentBlock, StructuredDocument, build_doc_model,
    extract_document_review, parse_doc, parse_document_model,
};
use quick_xml::events::Event;
use quick_xml::{Reader, XmlVersion};
use rxls::Cell;
use serde_json::{Value, json};

#[path = "../document/review/document_revisions.rs"]
pub(crate) mod document_revisions;
#[path = "../document/document_section_geometry.rs"]
pub(crate) mod section_geometry;
#[path = "../document/document_section_scope.rs"]
mod section_scope;

#[cfg(test)]
#[path = "../document/formatting/document_manual_break_tests.rs"]
mod document_manual_break_tests;

/// Detects and parses a supported Office file into the common model envelope.
///
/// ```
/// let parsed = office_parser::parse_office_bytes(b"Name,Score\nA,10\n", "scores.csv")?;
/// assert_eq!(parsed.format, "csv");
/// # Ok::<(), office_parser::ParseFailure>(())
/// ```
pub fn parse_office_bytes(bytes: &[u8], file_name: &str) -> Result<ParseEnvelope, ParseFailure> {
    validate_input(bytes, file_name)?;
    let format = detect_format(file_name, bytes);
    match format.as_str() {
        "doc" | "docx" | "odt" => parse_document_impl(
            bytes,
            file_name,
            format,
            &mut crate::document_native_embeds::Budget::default(),
        ),
        "xls" | "xlsx" | "xlsb" | "ods" => parse_workbook(
            bytes,
            file_name,
            format,
            &mut crate::document_native_embeds::Budget::default(),
        ),
        "csv" | "tsv" => crate::delimited::parse(bytes, file_name, format),
        "xml" => crate::xml_data::parse(bytes, file_name),
        _ => Err(ParseFailure::unsupported(
            "Supported formats are .doc, .docx, .odt, .xls, .xlsx, .xlsb, .ods, .csv, .tsv and XML data",
        )),
    }
}

/// Parses a spreadsheet or delimited text file; rejects document formats.
pub fn parse_excel_bytes(bytes: &[u8], file_name: &str) -> Result<ParseEnvelope, ParseFailure> {
    validate_input(bytes, file_name)?;
    let format = detect_format(file_name, bytes);
    if format == "xml" {
        return crate::xml_data::parse(bytes, file_name);
    }
    if matches!(format.as_str(), "csv" | "tsv") {
        return crate::delimited::parse(bytes, file_name, format);
    }
    if !matches!(format.as_str(), "xls" | "xlsx" | "xlsb" | "ods") {
        return Err(ParseFailure::unsupported(
            "Expected a workbook (.xls, .xlsx, .xlsb, .ods, .csv or .tsv)",
        ));
    }
    parse_workbook(
        bytes,
        file_name,
        format,
        &mut crate::document_native_embeds::Budget::default(),
    )
}

/// Parses a supported word-processing file; rejects spreadsheet formats.
pub fn parse_document_bytes(bytes: &[u8], file_name: &str) -> Result<ParseEnvelope, ParseFailure> {
    validate_input(bytes, file_name)?;
    let format = detect_format(file_name, bytes);
    if !matches!(format.as_str(), "doc" | "docx" | "odt") {
        return Err(ParseFailure::unsupported(
            "Expected a Word document (.doc, .docx or .odt)",
        ));
    }
    parse_document_impl(
        bytes,
        file_name,
        format,
        &mut crate::document_native_embeds::Budget::default(),
    )
}

pub(crate) fn parse_embedded_office(
    bytes: &[u8],
    format: &str,
    budget: &mut crate::document_native_embeds::Budget,
) -> Result<ParseEnvelope, String> {
    let name = format!("Embedded Office.{format}");
    validate_input(bytes, &name).map_err(|error| format!("{error:?}"))?;
    match format {
        "doc" | "docx" => parse_document_impl(bytes, &name, format.into(), budget),
        "xls" | "xlsx" => parse_workbook(bytes, &name, format.into(), budget),
        _ => {
            return Err(
                "OFFICE_NATIVE_EMBED_INVALID: unsupported declared Office child format".into(),
            );
        }
    }
    .map_err(|error| format!("{error:?}"))
}

fn parse_document_impl(
    bytes: &[u8],
    file_name: &str,
    format: String,
    budget: &mut crate::document_native_embeds::Budget,
) -> Result<ParseEnvelope, ParseFailure> {
    let is_docx = format == "docx";
    let mut watermark_restoration = if is_docx {
        let mut original = zip::ZipArchive::new(std::io::Cursor::new(bytes))
            .map_err(|error| ParseFailure::office_file(error.to_string()))?;
        crate::document_watermark::restore(&mut original).map_err(|details| {
            ParseFailure::new(
                crate::model::ParseErrorCode::InvalidOfficeFile,
                "Could not preserve the current DOCX author watermark",
                Some(details),
            )
        })?
    } else {
        crate::document_watermark::DocumentWatermarkRestoration::default()
    };
    // Proven project drawings are removed once from a detached package before
    // the one Duke parse. Every later story reader sees exactly the same input.
    let watermark_input = watermark_restoration
        .sanitized_package
        .as_deref()
        .unwrap_or(bytes);
    let mut native_embeds = if is_docx {
        crate::document_native_embeds::prepare(watermark_input, budget).map_err(|details| {
            if details.starts_with("OFFICE_NATIVE_EMBED_LIMIT:")
                || details.starts_with("DOCX_CUSTOM_XML_RESOURCE_LIMIT:")
            {
                ParseFailure::new(
                    crate::model::ParseErrorCode::ParserFailure,
                    "Embedded objects exceed the document parser resource limit",
                    Some(details),
                )
            } else {
                ParseFailure::office_file(details)
            }
        })?
    } else {
        crate::document_native_embeds::Restoration::default()
    };
    let native_embed_package = native_embeds.sanitized_package.take();
    let native_input = native_embed_package.as_deref().unwrap_or(watermark_input);
    let mut shape_restoration = if is_docx {
        crate::document_shapes::prepare(native_input).map_err(ParseFailure::office_file)?
    } else {
        crate::document_shapes::Restoration::default()
    };
    // The package owns bytes borrowed by Duke and the ZIP readers. Detach it
    // from the restoration state, which later receives reconstructed text.
    let shape_package = shape_restoration.sanitized_package.take();
    shape_restoration.markers.append(&mut native_embeds.markers);
    let document_input = shape_package.as_deref().unwrap_or(native_input);
    if is_docx {
        crate::document_media_budget::preflight(document_input)
            .map_err(ParseFailure::office_file)?;
    }
    // DOC defaults and content share one complete conversion. Reading defaults
    // must not call parse_doc/parse_document_model a second time.
    let doc_package = if format == "doc" {
        Some(parse_doc(bytes).map_err(ParseFailure::office_file)?)
    } else {
        None
    };
    // Keep the one native DOCX package through SDT projection, so nested runs
    // resolve the owning story's links/media without parsing the file twice.
    let docx_package = if is_docx {
        Some(duke_pages::parse_docx(document_input).map_err(ParseFailure::office_file)?)
    } else {
        None
    };
    if let Some(package) = doc_package.as_ref().or(docx_package.as_ref()) {
        crate::document_media_budget::validate_assets(package)
            .map_err(ParseFailure::office_file)?;
    }
    let mut source_model = match doc_package.as_ref().or(docx_package.as_ref()) {
        Some(package) => build_doc_model(package),
        None => parse_document_model(bytes).map_err(ParseFailure::office_file)?,
    };
    // Reuse Duke's already-open package after authored page-flow restoration.
    // Capturing the native subtree also preserves flags not yet used by layout.
    let document_compatibility = doc_package
        .as_ref()
        .or(docx_package.as_ref())
        .map(|package| {
            office_io_common::document_compatibility::from_settings(
                duke_pages::package::related_document_part(package, "settings")
                    .map(|part| part.content.as_str()),
            )
        })
        .transpose()
        .map_err(ParseFailure::office_file)?;
    let mut archive = if matches!(format.as_str(), "docx" | "odt") {
        Some(
            zip::ZipArchive::new(std::io::Cursor::new(document_input))
                .map_err(|error| ParseFailure::office_file(error.to_string()))?,
        )
    } else {
        None
    };
    let mut format_warnings = std::mem::take(&mut watermark_restoration.warnings);
    let document_mail_merge_connection =
        if let (Some(package), Some(archive)) = (docx_package.as_ref(), archive.as_mut()) {
            let name = duke_pages::related_document_part_name(package, "settings");
            package
                .parts
                .get(&name)
                .map(|part| crate::document_mail_merge::read(archive, &name, &part.content))
                .transpose()
                .map_err(ParseFailure::office_file)?
                .flatten()
        } else {
            None
        };
    format_warnings.append(&mut native_embeds.warnings);
    format_warnings.append(&mut shape_restoration.warnings);
    let native_embedding_anchors = archive
        .as_mut()
        .filter(|_| is_docx)
        .map(crate::document_embeds::read)
        .transpose()
        .map_err(ParseFailure::office_file)?
        .unwrap_or_default();
    let custom_xml_parts = archive
        .as_mut()
        .filter(|_| is_docx)
        .map(crate::document_custom_xml::read)
        .transpose()
        .map_err(ParseFailure::office_file)?
        .flatten();
    let mut office_source = archive.as_mut().filter(|_| is_docx).and_then(|zip| {
        let (resources, warnings) = crate::document_format_sidecar::read_office_source(zip);
        format_warnings.extend(warnings);
        resources
    });
    let (story_style_sheet, story_style_error) = if is_docx {
        match crate::document_format_sidecar::read_document_style_sheet(office_source.as_ref()) {
            Ok(sheet) => (sheet, None),
            Err(error) => {
                format_warnings.push(format!("DOCX story styles could not be resolved: {error}"));
                (duke_pages::parse::ParsedStyleSheet::empty(), Some(error))
            }
        }
    } else {
        (duke_pages::parse::ParsedStyleSheet::empty(), None)
    };
    let mut numbering_restoration = if let Some(zip) = archive.as_mut().filter(|_| is_docx) {
        crate::document_format_sidecar::restore_numbering_with_extensions(
            &mut source_model,
            zip,
            &story_style_sheet,
        )
    } else {
        let mut restoration = crate::document_format_sidecar::NumberingRestoration::default();
        restoration.definitions = source_model
            .metadata
            .numbering_definitions
            .as_ref()
            .map(serde_json::to_value)
            .transpose()
            .map_err(|error| ParseFailure::office_file(error.to_string()))?;
        restoration
    };
    format_warnings.append(&mut numbering_restoration.warnings);
    let mut paragraph_wrap = if let Some(zip) = archive.as_mut().filter(|_| is_docx) {
        match crate::document_format_sidecar::read_word_wrap(zip) {
            Ok(wrap) => wrap,
            Err(error) => {
                format_warnings.push(format!(
                    "DOCX paragraph style properties could not be restored: {error}"
                ));
                crate::document_format_sidecar::ParagraphWordWrap::default()
            }
        }
    } else {
        crate::document_format_sidecar::ParagraphWordWrap::default()
    };
    if let Some(zip) = archive.as_mut().filter(|_| is_docx) {
        let legacy_origins =
            crate::document_format_sidecar::read_legacy_origins(zip).map_err(|error| {
                ParseFailure::office_file(format!(
                    "DOCX declared legacy source could not be retained: {error}"
                ))
            })?;
        for origin in &legacy_origins {
            for error in &origin.resource_errors {
                format_warnings.push(format!(
                    "Historical {:?} source resource: {error}",
                    origin.format
                ));
            }
        }
        if let Some(source) = &mut office_source {
            source.legacy_origins = legacy_origins;
        }
    }
    let mut default_style = if is_docx {
        match crate::document_format_sidecar::read_document_default_style(
            office_source.as_ref(),
            &paragraph_wrap,
        ) {
            Ok(style) => Some(style),
            Err(error) => {
                format_warnings.push(format!(
                    "DOCX document defaults could not be resolved: {error}"
                ));
                None
            }
        }
    } else {
        None
    };
    if let Some(package) = doc_package.as_ref() {
        let defaults = crate::document_format_sidecar::read_doc_default_style(bytes, &package);
        office_source = Some(defaults.source);
        default_style = defaults.default_style;
        paragraph_wrap = defaults.paragraph_wrap;
        format_warnings.extend(defaults.warnings);
    } else if format == "odt" {
        if let Some(zip) = archive.as_mut() {
            let defaults =
                crate::document_format_sidecar::read_odt_default_style(&source_model, zip);
            office_source = Some(defaults.source);
            default_style = defaults.default_style;
            format_warnings.extend(defaults.warnings);
        }
    }
    let document_toc_style_source = if let Some(error) = story_style_error {
        Some(crate::document_format_sidecar::DocumentTocStyleSource {
            version: 1,
            unresolved: Some(error),
            ..Default::default()
        })
    } else if is_docx {
        match crate::document_format_sidecar::read_document_toc_style_source(
            office_source.as_ref(),
            &story_style_sheet,
        ) {
            Ok(source) => source,
            Err(error) => {
                format_warnings.push(format!(
                    "DOCX directory font source could not be resolved: {error}"
                ));
                Some(crate::document_format_sidecar::DocumentTocStyleSource {
                    version: 1,
                    unresolved: Some(error),
                    ..Default::default()
                })
            }
        }
    } else {
        None
    };
    if let Some(origin) = office_source
        .as_ref()
        .and_then(|source| source.origin.as_ref())
    {
        office_io_common::document_legacy_source::validate_origin(origin).map_err(|error| {
            ParseFailure::office_file(format!(
                "Original Office source exceeds its contract: {error}"
            ))
        })?;
    }
    let story_owners = if let (Some(package), Some(zip)) =
        (docx_package.as_ref(), archive.as_mut().filter(|_| is_docx))
    {
        crate::document_story_owners::restore(&mut source_model, package, zip, &story_style_sheet)
            .map_err(ParseFailure::office_file)?
    } else {
        crate::document_story_owners::Restoration::default()
    };
    format_warnings.extend(story_owners.warnings);
    let native_story_owner_source = (!story_owners.retained.is_empty())
        .then(|| serde_json::json!({"version":1,"unmapped":story_owners.retained}));
    let mut native_notes = crate::document_notes::read(
        docx_package.as_ref().or(doc_package.as_ref()),
        &mut source_model,
        &story_style_sheet,
    )
    .map_err(|error| {
        ParseFailure::office_file(format!(
            "Native note settings and special stories could not be retained: {error}"
        ))
    })?;
    let mut document = crate::document_block_extraction::extract_with_resources(
        &mut source_model,
        docx_package.as_ref().or(doc_package.as_ref()),
        &story_style_sheet,
    );
    if let Some(package) = docx_package.as_ref() {
        crate::document_shapes::restore_text_documents(
            &mut shape_restoration,
            &mut source_model,
            package,
            &story_style_sheet,
        )
        .map_err(ParseFailure::office_file)?;
        format_warnings.append(&mut shape_restoration.warnings);
    }
    let field_identities = archive
        .as_mut()
        .filter(|_| is_docx)
        .map(crate::document_text_fields::read_identities)
        .transpose()
        .map_err(|error| {
            ParseFailure::office_file(format!(
                "DOCX native field identities could not be retained: {error}"
            ))
        })?
        .unwrap_or_default();
    let (native_glossary, glossary) = archive
        .as_mut()
        .zip(docx_package.as_ref())
        .map(|(zip, docx)| {
            crate::document_glossary::read(zip, docx, &field_identities, &mut document.warnings)
        })
        .transpose()
        .map_err(|error| {
            ParseFailure::office_file(format!("DOCX glossary could not be retained: {error}"))
        })?
        .flatten()
        .map_or_else(
            || (None, Default::default()),
            |(source, projection)| (Some(source), projection),
        );
    let mut review = extract_document_review(&source_model);
    let revision_settings = docx_package
        .as_ref()
        .or(doc_package.as_ref())
        .and_then(|package| duke_pages::package::related_document_part(package, "settings"))
        .map(|part| part.content.as_str());
    let mut document_revisions =
        document_revisions::read(std::mem::take(&mut review.revisions), revision_settings)
            .map_err(ParseFailure::office_file)?;
    let document_author_properties = docx_package
        .as_ref()
        .and_then(document_revisions::author_properties);
    let body_part = source_model
        .metadata
        .source_part_names
        .as_ref()
        .and_then(|names| names.get("document"))
        .map(String::as_str)
        .unwrap_or("word/document.xml");
    let native_sections = docx_package
        .as_ref()
        .and_then(|package| package.parts.get(body_part))
        .map(|part| {
            let fragments = source_model.metadata.sections.iter().flatten()
                .filter_map(|section| section.section_properties_xml.as_deref());
            section_scope::from_body(&part.content, fragments)
        })
        .transpose()
        .map_err(ParseFailure::office_file)?
        .flatten();
    let closing_section_types = !is_docx
        || (!watermark_restoration.main_page_flow_changed
            && docx_package.as_ref().is_some_and(|package| {
                package
                    .parts
                    .get(body_part)
                    .and_then(|part| {
                        crate::document_native_xml::opening_namespaces(&part.content).ok()
                    })
                    .is_some_and(|scope| uses_legacy_project_layout(&scope))
            }));
    drop(docx_package);
    drop(doc_package);
    if is_docx || format == "doc" {
        let table_warnings = crate::document_table_sidecar::restore(
            &mut document,
            &source_model,
            archive.as_mut().filter(|_| is_docx),
            is_docx.then_some(&story_style_sheet),
        )
        .map_err(|error| {
            ParseFailure::office_file(format!(
                "Native document tables could not be retained: {error}"
            ))
        })?;
        document.warnings.extend(table_warnings);
    }
    let mut native_field_source = None;
    if is_docx || format == "doc" {
        let warnings = crate::document_paragraph_source::restore(
            &mut document,
            &source_model,
            archive.as_mut().filter(|_| is_docx),
            is_docx.then_some(&story_style_sheet),
        )
        .map_err(|error| {
            ParseFailure::office_file(format!(
                "Native paragraph provenance could not be retained: {error}"
            ))
        })?;
        document.warnings.extend(warnings);
        crate::document_format_sidecar::restore_paragraphs(
            &mut document,
            &source_model,
            &paragraph_wrap,
        );
    }
    if is_docx {
        crate::document_format_sidecar::restore_numbering_details(
            &mut document,
            &numbering_restoration,
        );
        let restoration =
            crate::document_text_fields::restore(&mut document, &source_model, &field_identities);
        document.warnings.extend(restoration.warnings);
        native_field_source = restoration.source;
    }
    native_notes
        .restore_references(&mut document, &source_model, &story_style_sheet)
        .map_err(|error| {
            ParseFailure::office_file(format!(
                "Native note references could not be retained: {error}"
            ))
        })?;
    document_revisions::annotate_boundaries(
        &mut document_revisions,
        &source_model,
        &document,
        &native_notes,
    )
    .map_err(ParseFailure::office_file)?;
    crate::document_shapes::restore_markers(&mut document, &source_model, &shape_restoration)
        .map_err(ParseFailure::office_file)?;
    let bookmark_restoration = if let Some(zip) = archive.as_mut().filter(|_| is_docx) {
        crate::document_bookmarks::restore(
            &document,
            &source_model,
            zip,
            native_embedding_anchors.keys(),
        )
        .map_err(ParseFailure::office_file)?
    } else {
        crate::document_bookmarks::Restoration::default()
    };
    document.warnings.extend(bookmark_restoration.warnings);
    let native_bookmark_source = (!bookmark_restoration.unmapped.is_empty())
        .then(|| serde_json::json!({"version":1,"unmapped":bookmark_restoration.unmapped}));
    let (native_content_controls, native_oform_source) = if let Some(zip) =
        archive.as_mut().filter(|_| is_docx)
    {
        let restoration = crate::document_content_controls::restore(&document, &source_model, zip)
            .map_err(|error| {
                ParseFailure::office_file(format!(
                    "Native content controls could not be retained: {error}"
                ))
            })?;
        document.warnings.extend(restoration.warnings);
        crate::document_content_controls::retain_control_anchors(
            &mut document,
            &restoration.controls,
        );
        (
            (!restoration.controls.is_empty()).then_some(restoration.controls),
            restoration.oform_source,
        )
    } else {
        (None, None)
    };
    let note_scope = crate::document_paragraph_source::canonical_scope(&source_model)
        .map_err(ParseFailure::office_file)?;
    let document_note_columns = native_notes
        .settings
        .footnote
        .as_ref()
        .and_then(|settings| settings.properties.column_count);
    let sections = source_model.metadata.sections.as_deref().unwrap_or_default();
    let mut matched = native_sections.map(Vec::into_iter);
    let mut remaining = office_io_common::chart_xml::MAX_XML_BYTES;
    let section_sources = sections.iter().map(|section| {
        let Some(xml) = section.section_properties_xml.as_deref().filter(|xml| !xml.trim().is_empty()) else {
            return Ok(None);
        };
        let scoped = matched.as_mut().map(|fragments| fragments.next()
            .ok_or("DOCX_SECTION_LAYOUT: missing matched section")).transpose()?.flatten();
        let retained = match scoped {
            Some(fragment) => fragment,
            None => section_scope::retain(xml, &note_scope, remaining)?,
        };
        remaining = remaining.checked_sub(retained.len()).ok_or("DOCX_SECTION_LAYOUT: section budget exceeded")?;
        Ok(Some(retained))
    }).collect::<Result<Vec<_>, String>>().map_err(ParseFailure::office_file)?;
    let mut section_notes = section_sources.iter()
        .map(|xml| crate::document_notes::read_section(xml.as_deref(), &BTreeMap::new(), body_part, document_note_columns))
        .collect::<Result<Vec<_>, _>>()
        .map_err(ParseFailure::office_file)?;
    let section_geometries = section_sources.iter()
        .map(|xml| section_geometry::read(xml.as_deref(), &BTreeMap::new()))
        .collect::<Result<Vec<_>, _>>()
        .map_err(ParseFailure::office_file)?;
    for (_, _, warnings) in &mut section_notes {
        document.warnings.append(warnings);
    }
    document.warnings.append(&mut native_notes.warnings);
    document.warnings.extend(format_warnings);
    insert_section_breaks(
        &mut document,
        &source_model,
        &section_geometries,
        closing_section_types,
    );
    insert_paragraph_breaks(&mut document, &source_model);
    let comment_warnings = crate::document_format_sidecar::restore_sdt_comment_targets(
        &source_model,
        &mut review.comments,
        &document,
    );
    document.warnings.extend(comment_warnings);
    let mut diagnostics = ParserDiagnostics::document(&document);
    diagnostics.capabilities.extend([
        "pageBreaks".into(),
        "columnBreaks".into(),
        "sectionBreaks".into(),
    ]);
    if default_style.is_some() {
        diagnostics.capabilities.push("documentDefaultStyle".into());
    }
    let mut stories = std::collections::HashMap::new();
    let mut story_reference = |part: &str, kind: &Option<String>, header| {
        let story = stories.entry(part.to_owned()).or_insert_with(|| {
            archive.as_mut().filter(|_| is_docx).and_then(|zip| {
                match crate::story_fields::read_story(zip, part, &story_style_sheet) {
                    Ok(story) => story,
                    Err(error) => {
                        diagnostics
                            .warnings
                            .push(format!("DOCX story {part} could not be restored: {error}"));
                        None
                    }
                }
            })
        });
        DocumentStoryReferencePayload {
            part_name: part.into(),
            reference_type: kind.clone(),
            page_fields: story
                .as_ref()
                .map(|s| s.fields.iter().map(|f| f.field.clone()).collect())
                .unwrap_or_else(|| page_fields_for_story_nodes(&source_model, part, header)),
            story_text: story.clone(),
        }
    };
    let section_layout = sections
        .iter()
        .zip(section_notes)
        .zip(section_geometries)
        .zip(section_sources)
        .map(|(((section, notes), geometry), section_properties_xml)| {
            let (note_properties, suppress_endnotes, _) = notes;
            let (margin_header, margin_footer) = story_distances(section_properties_xml.as_deref().unwrap_or_default());
            let different_first_page = section_title_page(section_properties_xml.as_deref())?;
            Ok(DocumentSectionLayoutPayload {
                margin_header,
                margin_footer,
                start_node_index: section.start_node_index,
                section_properties_xml,
                different_first_page,
                header_sections: section
                    .header_sections
                    .iter()
                    .map(|r| story_reference(&r.part_name, &r.reference_type, true))
                    .collect(),
                footer_sections: section
                    .footer_sections
                    .iter()
                    .map(|r| story_reference(&r.part_name, &r.reference_type, false))
                    .collect(),
                note_properties,
                suppress_endnotes,
                geometry,
            })
        })
        .collect::<Result<Vec<_>, String>>()
        .map_err(ParseFailure::office_file)?;
    let dormant_story_owners = story_owners
        .owners
        .into_iter()
        .map(|owner| {
            let header =
                !(owner.source.story == "footer" || owner.source.story.ends_with("Footer"));
            DocumentDormantStoryOwnerPayload {
                section_index: owner.section_index,
                story: owner.source.story.clone(),
                reference: story_reference(
                    &owner.source.part_name,
                    &Some("default".into()),
                    header,
                ),
                source: owner.source,
            }
        })
        .collect();
    let even_and_odd_headers = source_model
        .metadata
        .compatibility
        .as_ref()
        .and_then(|settings| settings.even_and_odd_headers)
        .unwrap_or(false);
    let footnotes = source_model.metadata.footnotes.as_ref().map(|notes| {
        notes
            .iter()
            .filter(|note| {
                !native_notes.is_decoration(
                    office_io_common::document_note_source::DocumentNoteKind::Footnote,
                    note.id,
                )
            })
            .map(|note| {
                native_notes.payload(
                    office_io_common::document_note_source::DocumentNoteKind::Footnote,
                    note,
                )
            })
            .collect()
    });
    let endnotes = source_model.metadata.endnotes.as_ref().map(|notes| {
        notes
            .iter()
            .filter(|note| {
                !native_notes.is_decoration(
                    office_io_common::document_note_source::DocumentNoteKind::Endnote,
                    note.id,
                )
            })
            .map(|note| {
                native_notes.payload(
                    office_io_common::document_note_source::DocumentNoteKind::Endnote,
                    note,
                )
            })
            .collect()
    });
    let note_settings = native_notes.into_settings();
    let mut comments = review
        .comments
        .into_iter()
        .map(|comment| {
            let mut targets = comment
                .targets
                .into_iter()
                .filter(|target| target.source.story == "body")
                .map(|target| DocumentCommentTargetPayload {
                    node_id: target.source.node_id,
                    part_name: target.source.part_name,
                    story: target.source.story,
                    start: target.source.start,
                    end: target.source.end,
                    start_note_reference_count: None,
                    end_note_reference_count: None,
                    offset_encoding: target.source.offset_encoding,
                })
                .collect::<Vec<_>>();
            // A point comment has no text children for Duke to collect, but its
            // reference still identifies the paragraph and exact UTF-16 position.
            if targets.is_empty() {
                if let Some(reference) = comment.reference.filter(|reference| {
                    reference.story == "body"
                        && reference.start.is_some()
                        && reference.start == reference.end
                }) {
                    targets.push(DocumentCommentTargetPayload {
                        node_id: reference.node_id,
                        part_name: reference.part_name,
                        story: reference.story,
                        start: reference.start,
                        end: reference.end,
                        start_note_reference_count: None,
                        end_note_reference_count: None,
                        offset_encoding: reference.offset_encoding,
                    });
                }
            }
            DocumentCommentPayload {
                id: comment.id.to_string(),
                author: comment.author,
                date: comment.date,
                text: comment.text,
                parent_id: comment.parent_id.map(|id| id.to_string()),
                resolved: comment.resolved,
                targets,
            }
        })
        .collect::<Vec<_>>();
    let comment_note_warnings = crate::document_comment_notes::restore(
        &source_model,
        &document,
        &mut comments,
        &note_scope,
    )
    .map_err(ParseFailure::office_file)?;
    diagnostics.warnings.extend(comment_note_warnings);
    let comments = (!comments.is_empty()).then_some(comments);
    Ok(ParseEnvelope {
        native_signatures: crate::native_signature_source::read(bytes, &format)
            .map_err(ParseFailure::office_file)?,
        schema_version: SCHEMA_VERSION,
        parser_version: env!("CARGO_PKG_VERSION").to_owned(),
        format,
        file_name: file_name.to_owned(),
        size: bytes.len(),
        model: "document".into(),
        payload: DocumentModel::Document(DocumentPayload {
            document_compatibility,
            document_mail_merge_connection,
            document_revisions,
            document_author_properties,
            document_drawing_carrier_sources: std::mem::take(
                &mut shape_restoration.carrier_sources,
            ),
            native_embedding_anchors,
            document_shapes: std::mem::take(&mut shape_restoration.shapes),
            document_charts: std::mem::take(&mut shape_restoration.charts),
            document_drawing_state: shape_restoration.drawing_state.take(),
            native_document_drawings: std::mem::take(&mut shape_restoration.retained_native),
            document_watermark: watermark_restoration.watermark.take(),
            document,
            default_tab_stop_twips: source_model.metadata.default_tab_stop_twips,
            numbering_definitions: numbering_restoration.definitions,
            section_layout,
            even_and_odd_headers,
            footnotes,
            endnotes,
            note_settings,
            comments,
            office_source,
            default_style,
            document_toc_style_source,
            native_field_source,
            custom_xml_parts,
            native_content_controls,
            native_oform_source,
            native_glossary,
            glossary_entries: glossary.entries,
            glossary_numbering_definitions: glossary.numbering,
            native_bookmarks: bookmark_restoration.bookmarks,
            dormant_story_owners,
            native_story_owner_source,
            native_bookmark_source,
        }),
        diagnostics,
    })
}

/// CT_SectPr/titlePg is a current-section switch. Old values in sectPrChange
/// and similarly named extension nodes do not select the first-page story.
fn section_title_page(xml: Option<&str>) -> Result<bool, String> {
    use office_io_common::chart_xml;
    use office_io_common::document_content_controls::{word, word_attribute};

    let Some(xml) = xml.filter(|xml| xml.contains("titlePg")) else {
        return Ok(false);
    };
    let root = chart_xml::parse(xml)?;
    if !word(&root, "sectPr") {
        return Err("DOCX_SECTION_LAYOUT: invalid section root".into());
    }
    let mut switches = root.children.iter().filter(|node| word(node, "titlePg"));
    let Some(switch) = switches.next() else {
        return Ok(false);
    };
    if switches.next().is_some() {
        return Err("DOCX_SECTION_LAYOUT: duplicate titlePg".into());
    }
    match word_attribute(switch, "val").map(str::trim) {
        None | Some("1" | "true" | "on") => Ok(true),
        Some("0" | "false" | "off") => Ok(false),
        _ => Err("DOCX_SECTION_LAYOUT: invalid titlePg value".into()),
    }
}

#[test]
fn title_page_uses_only_the_current_word_switch() {
    use office_io_common::document_content_controls::{STRICT_WORD_NAMESPACE, WORD_NAMESPACE};

    for namespace in [WORD_NAMESPACE, STRICT_WORD_NAMESPACE] {
        let read = |body: &str| {
            let xml = format!(r#"<d:sectPr xmlns:d="{namespace}" xmlns:e="urn:other">
                <e:titlePg/>{body}<d:sectPrChange><d:sectPr><d:titlePg/></d:sectPr></d:sectPrChange>
            </d:sectPr>"#);
            section_title_page(Some(&xml))
        };
        assert!(!read("").unwrap());
        assert!(read("<d:titlePg/>").unwrap());
        assert!(read(r#"<d:titlePg e:val="false"/>"#).unwrap());
        for value in ["0", "false", "off"] {
            assert!(!read(&format!(r#"<d:titlePg d:val="{value}"/>"#)).unwrap());
        }
        assert!(read("<d:titlePg/><d:titlePg/>").is_err());
        assert!(read(r#"<d:titlePg d:val="unknown"/>"#).is_err());
    }
}

#[test]
fn retained_section_binds_inherited_aliases_without_overwriting_local_names() {
    fn retained_section_xml(xml: &str, scope: &BTreeMap<String, String>) -> Result<String,String> {
        section_scope::retain(xml, scope, office_io_common::chart_xml::MAX_XML_BYTES)
    }
    let word = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    let scope = BTreeMap::from([
        ("doc".into(), word.into()),
        ("ext".into(), "urn:ancestor".into()),
        ("unused".into(), "urn:unrelated".into()),
    ]);
    let xml = r#"<doc:sectPr xmlns:ext="urn:local"><doc:docGrid doc:linePitch="240"/><ext:docGrid/></doc:sectPr>"#;
    let retained = retained_section_xml(xml, &scope).unwrap();
    let namespaces = crate::document_native_xml::opening_namespaces(&retained).unwrap();
    assert_eq!(namespaces["doc"], word);
    assert_eq!(namespaces["ext"], "urn:local");
    assert!(!namespaces.contains_key("unused"));
    assert_eq!(retained_section_xml(&retained, &scope).unwrap(), retained);
    let empty = retained_section_xml("<sectPr/>", &BTreeMap::from([(String::new(), word.into())])).unwrap();
    assert_eq!(crate::document_native_xml::opening_namespaces(&empty).unwrap()[""], word);
}

fn page_fields_for_story_nodes(
    source_model: &duke_pages::DocModel,
    part_name: &str,
    header: bool,
) -> Vec<String> {
    let metadata = serde_json::to_value(&source_model.metadata).unwrap_or(Value::Null);
    let story_key = if header {
        "headerSections"
    } else {
        "footerSections"
    };
    let mut fields = Vec::new();
    let mut references = Vec::new();
    references.extend(metadata[story_key].as_array().into_iter().flatten());
    references.extend(
        metadata["sections"]
            .as_array()
            .into_iter()
            .flatten()
            .flat_map(|section| section[story_key].as_array().into_iter().flatten()),
    );
    for reference in references {
        if reference["partName"].as_str() != Some(part_name) {
            continue;
        }
        collect_page_fields(&reference["nodes"], &mut fields);
    }
    fields
}

fn collect_page_fields(value: &Value, output: &mut Vec<String>) {
    match value {
        Value::String(xml) if xml.contains("instrText") || xml.contains("fldSimple") => {
            for instruction in page_field_instructions(xml) {
                if !output.contains(&instruction) {
                    output.push(instruction);
                }
            }
        }
        Value::Array(values) => values
            .iter()
            .for_each(|value| collect_page_fields(value, output)),
        Value::Object(values) => values
            .values()
            .for_each(|value| collect_page_fields(value, output)),
        _ => {}
    }
}

fn page_field_instructions(xml: &str) -> Vec<String> {
    let mut result = Vec::new();
    let mut remaining = xml;
    while let Some(index) = remaining.find("w:fldSimple") {
        remaining = &remaining[index..];
        let Some(tag_end) = remaining.find('>') else {
            break;
        };
        let tag = &remaining[..tag_end];
        if let Some(attribute) = tag.find("w:instr=") {
            let value = remaining[attribute + "w:instr=".len()..].trim_start();
            if let Some(quote) = value.chars().next() {
                if let Some(end) = value[1..].find(quote) {
                    push_page_field(&value[1..1 + end], &mut result);
                }
            }
        }
        remaining = &remaining[tag_end + 1..];
    }
    remaining = xml;
    while let Some(index) = remaining.find("<w:instrText") {
        remaining = &remaining[index..];
        let Some(start) = remaining.find('>').map(|offset| offset + 1) else {
            break;
        };
        let Some(end) = remaining[start..].find("</w:instrText>") else {
            break;
        };
        push_page_field(&remaining[start..start + end], &mut result);
        remaining = &remaining[start + end + "</w:instrText>".len()..];
    }
    result
}

fn push_page_field(instruction: &str, output: &mut Vec<String>) {
    let name = instruction
        .split_whitespace()
        .next()
        .unwrap_or_default()
        .to_ascii_uppercase();
    if matches!(name.as_str(), "PAGE" | "NUMPAGES") && !output.contains(&name) {
        output.push(name);
    }
}

fn story_distances(xml: &str) -> (Option<f64>, Option<f64>) {
    use office_io_common::document_content_controls::{word, word_attribute};
    let Ok(root) = office_io_common::chart_xml::parse(xml) else { return (None, None); };
    let Some(margins) = root.children.iter().find(|node| word(node, "pgMar")) else {
        return (None, None);
    };
    let distance = |name| word_attribute(margins, name)
        .and_then(|value| value.parse::<u32>().ok())
        .map(|twips| f64::from(twips) / 15.0);
    (distance("header"), distance("footer"))
}

fn uses_legacy_project_layout(scope: &BTreeMap<String, String>) -> bool {
    use office_io_common::document_note_source::NOTE_EXTENSION_NAMESPACE;
    use office_io_common::document_table_source::TABLE_SOURCE_NAMESPACE;

    // The old project's document root always declares this vocabulary and
    // its dedicated compatibility prefix, even when no tables or notes exist.
    // An ordinary native document's section type belongs to its own sectPr.
    scope.get("ov").map(String::as_str) == Some(TABLE_SOURCE_NAMESPACE)
        && scope.get("officeNote").map(String::as_str) == Some(NOTE_EXTENSION_NAMESPACE)
        && scope.get("officeNoteMc").map(String::as_str)
            == Some("http://schemas.openxmlformats.org/markup-compatibility/2006")
}

fn insert_section_breaks(
    document: &mut StructuredDocument,
    source_model: &duke_pages::DocModel,
    geometries: &[Option<DocumentSectionGeometryPayload>],
    closing_section_types: bool,
) {
    let Some(sections) = source_model.metadata.sections.as_ref() else {
        return;
    };
    let mut insertions = Vec::new();
    for (section_index, section) in sections.iter().enumerate().skip(1) {
        let Ok(node_index) = usize::try_from(section.start_node_index) else {
            continue;
        };
        if node_index == 0 || node_index >= source_model.nodes.len() {
            continue;
        }
        let type_index = section_index - usize::from(closing_section_types);
        let break_type = geometries[type_index]
            .as_ref()
            .and_then(|geometry| geometry.section_start.as_deref())
            .unwrap_or("nextPage");
        let replace_empty_boundary = matches!(
            source_model.nodes.get(node_index - 1),
            Some(DocNode::Paragraph(_))
        )
        .then(|| body_block_position(document, node_index - 1))
        .flatten()
        .filter(|position| document.blocks[*position].content.trim().is_empty());
        let target_position =
            replace_empty_boundary.or_else(|| body_block_position(document, node_index));
        let Some(position) = target_position else {
            document.warnings.push(format!(
                "Section starting at body node {node_index} could not be attached to an extracted block."
            ));
            continue;
        };
        let marker = DocumentBlock {
            object: "block".into(),
            id: format!("{}-section-break-{node_index}", document.document_id),
            r#type: BlockType::Text,
            content: String::new(),
            details: BlockDetails::Raw(serde_json::json!({
                "type": "section_break_details",
                "sectionBreak": { "type": break_type }
            })),
            note_id: None,
            source_refs: Vec::new(),
            parent_block_id: None,
            children: Vec::new(),
            words: None,
        };
        insertions.push((position, replace_empty_boundary.is_some(), marker));
    }
    insertions.sort_by(|left, right| right.0.cmp(&left.0));
    for (position, replace, marker) in insertions {
        if replace {
            document.blocks[position] = marker;
        } else {
            document.blocks.insert(position, marker);
        }
    }
}

fn paragraph_break_target<'a>(
    blocks: &'a mut [DocumentBlock],
    address: &crate::document_story_source::SourceAddress,
) -> Option<&'a mut DocumentBlock> {
    for block in blocks {
        if block.r#type == BlockType::Text
            && block.note_id == address.note_id
            && block.source_refs.iter().any(|source| {
                source.part_name == address.part
                    && source.story == address.story
                    && source.node_id == address.node_id
            })
        {
            return Some(block);
        }
        if let Some(found) = paragraph_break_target(&mut block.children, address) {
            return Some(found);
        }
    }
    None
}

#[path = "../document/formatting/document_positioned_tab.rs"]
pub(crate) mod positioned_tab;

fn insert_paragraph_breaks(document: &mut StructuredDocument, source_model: &duke_pages::DocModel) {
    for story in crate::document_story_source::stories(source_model) {
        for (address, paragraph) in crate::document_story_source::collect(&story).paragraphs {
            let Some(xml) = paragraph.source_xml.as_deref() else {
                continue;
            };
            let breaks = match word_breaks(xml) {
                Ok(breaks) if breaks.requires_native_semantics || breaks.positioned_tabs != 0 => breaks,
                Ok(_) => continue,
                Err(()) => {
                    document.warnings.push(format!(
                        "Could not read a manual break in {} paragraph {}.",
                        address.story, address.node_id
                    ));
                    continue;
                }
            };
            if let Some(block) = paragraph_break_target(&mut document.blocks, &address) {
                let Ok(mut details) = serde_json::to_value(&block.details) else {
                    continue;
                };
                let Some(properties) = details.as_object_mut() else {
                    continue;
                };
                if !breaks.requires_native_semantics && properties.get("inlines")
                    .and_then(serde_json::Value::as_array).into_iter().flatten()
                    .filter(|run| run["text"] == "\t" && run["sourceFormat"]["positionedTab"].is_object())
                    .count() == breaks.positioned_tabs
                { continue; }
                // Duke projects all run break types to LF. Keep them out of
                // operations that would reserialize their text as an ordinary break.
                properties.insert("nativeComplexInlineBreak".into(), json!(true));
                if let Some(break_type) = breaks.visible_structure {
                    if breaks.positioned_tabs == 0 && block.content.trim().is_empty() {
                        properties.insert(break_type.into(), json!(true));
                        block.content.clear();
                        block.words = None;
                    } else {
                        document.warnings.push(format!("Manual break in {} paragraph {} shares a paragraph with text and was retained as a line break.", address.story, address.node_id));
                    }
                }
                block.details = BlockDetails::Raw(details);
                continue;
            }
            let Some(break_type) = breaks.visible_structure else {
                continue;
            };
            // Retain the existing recovery for an omitted top-level body leaf.
            let node_index = (address.story == "body")
                .then(|| {
                    source_model.nodes.iter().position(|node|
                matches!(node, DocNode::Paragraph(source) if std::ptr::eq(source, paragraph)))
                })
                .flatten();
            if let Some(position) =
                node_index.and_then(|index| body_block_position(document, index + 1))
            {
                document.blocks.insert(
                    position,
                    DocumentBlock {
                        object: "block".into(),
                        id: address.node_id.clone(),
                        r#type: BlockType::Text,
                        content: String::new(),
                        details: BlockDetails::Raw(json!({ break_type: true })),
                        note_id: address.note_id,
                        source_refs: vec![duke_pages::SourceRef {
                            document_id: document.document_id.clone(),
                            node_id: address.node_id,
                            part_name: address.part,
                            story: address.story,
                            start: Some(0),
                            end: Some(0),
                            offset_encoding: "utf16".into(),
                        }],
                        parent_block_id: story.parent.clone(),
                        children: Vec::new(),
                        words: None,
                    },
                );
            } else {
                document.warnings.push(format!(
                    "Manual break in {} paragraph {} could not be attached to an extracted block.",
                    address.story, address.node_id
                ));
            }
        }
    }
}

fn body_block_position(document: &StructuredDocument, node_index: usize) -> Option<usize> {
    let suffix = format!("/body/{node_index}");
    document.blocks.iter().position(|block| {
        block.parent_block_id.is_none()
            && block
                .source_refs
                .iter()
                .any(|source| source.story == "body" && source.node_id.ends_with(&suffix))
    })
}

#[derive(Default)]
struct WordBreaks {
    visible_structure: Option<&'static str>,
    requires_native_semantics: bool,
    positioned_tabs: usize,
}

// ONLYOFFICE core 17bd0351, Logic/RunContent.cpp CBr and BinaryWriterD.cpp:
// the default textWrapping/none differs from page, column and wrapping clears.
fn word_breaks(xml: &str) -> Result<WordBreaks, ()> {
    let mut breaks = WordBreaks::default();
    if !xml.contains("br") && !xml.contains("ptab") {
        return Ok(breaks);
    }
    let mut reader = Reader::from_str(xml);
    let mut removed_depth = 0usize;
    loop {
        let event = reader.read_event().map_err(|_| ())?;
        match event {
            Event::Start(ref element)
                if matches!(element.name().as_ref().as_bytes(), b"w:del" | b"w:moveFrom") =>
            {
                removed_depth += 1;
            }
            Event::End(element)
                if matches!(element.name().as_ref().as_bytes(), b"w:del" | b"w:moveFrom") =>
            {
                removed_depth = removed_depth.saturating_sub(1);
            }
            Event::Start(element) | Event::Empty(element) => {
                match element.name().as_ref().as_bytes() {
                    b"w:ptab" if removed_depth == 0 => breaks.positioned_tabs += 1,
                    b"w:ptab" => breaks.requires_native_semantics = true,
                    b"w:br" => {
                        for attribute in element.attributes() {
                            let attribute = attribute.map_err(|_| ())?;
                            let name = attribute.key.as_ref().as_bytes();
                            if !matches!(name, b"w:type" | b"w:clear" | b"type" | b"clear") {
                                if !name.starts_with(b"xmlns") {
                                    breaks.requires_native_semantics = true;
                                }
                                continue;
                            }
                            let value = attribute
                                .normalized_value_with(
                                    XmlVersion::Implicit1_0,
                                    1,
                                    quick_xml::escape::resolve_xml_entity,
                                )
                                .map_err(|_| ())?;
                            let structure = match (local_name(name), value.as_ref()) {
                                (b"type", "page") => Some("pageBreak"),
                                (b"type", "column") => Some("columnBreak"),
                                (b"type", "textWrapping") | (b"clear", "none") => continue,
                                _ => None,
                            };
                            if removed_depth == 0 && breaks.visible_structure.is_none() {
                                breaks.visible_structure = structure;
                            }
                            breaks.requires_native_semantics = true;
                        }
                    }
                    _ => {}
                }
            }
            Event::Eof => return Ok(breaks),
            _ => {}
        }
    }
}

fn local_name(qualified_name: &[u8]) -> &[u8] {
    qualified_name
        .rsplit(|byte| *byte == b':')
        .next()
        .unwrap_or(qualified_name)
}

fn parse_workbook(
    bytes: &[u8],
    file_name: &str,
    format: String,
    budget: &mut crate::document_native_embeds::Budget,
) -> Result<ParseEnvelope, ParseFailure> {
    let workbook = crate::workbook_reader::open(bytes)?;
    let metadata = workbook.metadata();
    let mut validation_sidecar = if format == "xlsx" {
        ValidationSidecar::read(bytes)
    } else {
        ValidationSidecar::default()
    };
    if let Some(details) = validation_sidecar.failure.as_deref() {
        let resource_limit = details.starts_with("DV_SOURCE_MODEL_LIMIT")
            || details.starts_with("DV_SOURCE_FRAGMENT_LIMIT")
            || details.starts_with("DV_SOURCE_TOTAL_LIMIT");
        return Err(ParseFailure::new(
            if resource_limit {
                crate::model::ParseErrorCode::ParserFailure
            } else {
                crate::model::ParseErrorCode::InvalidOfficeFile
            },
            if resource_limit {
                "Data validation exceeds the parser resource limit"
            } else {
                "Could not preserve data validation from the XLSX file"
            },
            Some(details.to_owned()),
        ));
    }
    let mut sparkline_sidecar = if format == "xlsx" {
        SparklineSidecar::read(bytes)
    } else {
        SparklineSidecar::default()
    };
    if let Some(details) = sparkline_sidecar.failure.as_deref() {
        let resource_limit = details.starts_with("SPARKLINE_SOURCE_LIMIT");
        return Err(ParseFailure::new(
            if resource_limit {
                crate::model::ParseErrorCode::ParserFailure
            } else {
                crate::model::ParseErrorCode::InvalidOfficeFile
            },
            if resource_limit {
                "Sparkline metadata exceeds the parser resource limit"
            } else {
                "Could not preserve sparklines from the XLSX file"
            },
            Some(details.to_owned()),
        ));
    }
    let mut pivot_sidecar = if format == "xlsx" {
        PivotSidecar::read(bytes)
    } else {
        PivotSidecar::default()
    };
    let mut table_sidecar = if format == "xlsx" {
        crate::table_sidecar::TableSidecar::read(bytes)
    } else {
        crate::table_sidecar::TableSidecar::default()
    };
    if let Some(details) = table_sidecar.failure.as_deref() {
        return Err(ParseFailure::new(
            if details.contains("LIMIT") || details.contains("limit") {
                crate::model::ParseErrorCode::ParserFailure
            } else {
                crate::model::ParseErrorCode::InvalidOfficeFile
            },
            "Could not preserve structured tables from the XLSX file",
            Some(details.to_owned()),
        ));
    }
    let mut conditional_format_sidecar = if format == "xlsx" {
        ConditionalFormatSidecar::read(bytes)
    } else {
        ConditionalFormatSidecar::default()
    };
    if let Some(details) = conditional_format_sidecar.failure.as_deref() {
        let resource_limit = details.starts_with("CF_SOURCE_FRAGMENT_LIMIT")
            || details.starts_with("CF_SOURCE_TOTAL_LIMIT");
        return Err(ParseFailure::new(
            if resource_limit {
                crate::model::ParseErrorCode::ParserFailure
            } else {
                crate::model::ParseErrorCode::InvalidOfficeFile
            },
            if resource_limit {
                "Conditional formatting exceeds the parser resource limit"
            } else {
                "Could not preserve conditional formatting from the XLSX file"
            },
            Some(details.to_owned()),
        ));
    }
    let mut dimension_sidecar = if format == "xlsx" {
        crate::sheet_dimension_sidecar::SheetDimensionSidecar::read(bytes)
    } else {
        crate::sheet_dimension_sidecar::SheetDimensionSidecar::default()
    };
    let mut formula_source = if format == "xlsx" {
        crate::sheet_formula_source::SheetFormulaSource::read(bytes).map_err(|details| {
            ParseFailure::new(
                if details.contains("LIMIT") {
                    crate::model::ParseErrorCode::ParserFailure
                } else {
                    crate::model::ParseErrorCode::InvalidOfficeFile
                },
                "Could not preserve native array formulas from the XLSX file",
                Some(details),
            )
        })?
    } else {
        crate::sheet_formula_source::SheetFormulaSource::default()
    };
    let mut outline_sidecar = if format == "xlsx" {
        crate::sheet_outline_sidecar::SheetOutlineSidecar::read(bytes)
    } else {
        crate::sheet_outline_sidecar::SheetOutlineSidecar::default()
    };
    if let Some(details) = outline_sidecar.failure.as_deref() {
        return Err(outline_import_failure(details));
    }
    let mut sheets = workbook
        .sheets
        .iter()
        .enumerate()
        .map(|(index, sheet)| {
            sheet_payload(
                sheet,
                index,
                format == "xlsx",
                &mut validation_sidecar,
                &mut sparkline_sidecar,
                &mut conditional_format_sidecar,
                &table_sidecar,
            )
        })
        .collect::<Vec<_>>();
    if format == "xlsx" {
        crate::xlsx_blank_styles::restore(bytes, &mut sheets).map_err(ParseFailure::office_file)?;
    }
    let native_active_sheet = if format == "xlsx" {
        crate::chart_sheet_sidecar::restore(bytes, &mut sheets).map_err(|details| {
            ParseFailure::new(
                crate::model::ParseErrorCode::InvalidOfficeFile,
                "Could not restore native chart-sheet hosts",
                Some(details),
            )
        })?
    } else {
        None
    };
    let native_filter_hidden_rows = sheets
        .iter()
        .map(|sheet| (sheet.name.clone(), sheet.hidden_rows.clone()))
        .collect::<std::collections::BTreeMap<_, _>>();
    let (spreadsheet_ml_source, native_thread_people) = if format == "xlsx" {
        let source = crate::sheet_xml_data_source::restore(bytes, &mut sheets)
            .map_err(ParseFailure::office_file)?;
        crate::sheet_native_protection::restore(bytes, &mut sheets)
            .map_err(ParseFailure::office_file)?;
        let people = crate::sheet_cell_notes::restore(bytes, &mut sheets)
            .map_err(ParseFailure::office_file)?;
        (source, people)
    } else {
        (None, Vec::new())
    };
    for sheet in &mut sheets {
        validation_sidecar.restore(sheet);
        formula_source.restore(sheet);
        dimension_sidecar.restore(sheet, workbook.date1904);
        outline_sidecar.restore(sheet);
        if let Some(details) = outline_sidecar.failure.as_deref() {
            return Err(outline_import_failure(details));
        }
        if let Some(mut native_charts) = pivot_sidecar.native_charts.remove(&sheet.name) {
            let mut previous = std::mem::take(&mut sheet.charts);
            for native in &mut native_charts {
                if let Some(previous) = previous.iter_mut().find(|previous| {
                    previous.index == native.index
                        && previous.series.len() == native.series.len()
                        && previous
                            .series
                            .iter()
                            .zip(&native.series)
                            .all(|(old, new)| {
                                old.values == new.values && old.categories == new.categories
                            })
                }) {
                    if let Some(mut old) = previous.drawing.take() {
                        // rxls contributes cache/style metadata, while the native
                        // drawing reader owns the actual anchor and offsets.
                        if let Some(anchor) = native.drawing.take() {
                            old.from_cell = anchor.from_cell;
                            old.to_cell = anchor.to_cell;
                            old.from_offset_emu = anchor.from_offset_emu;
                            old.to_offset_emu = anchor.to_offset_emu;
                            old.absolute_size_emu =
                                anchor.absolute_size_emu.or(old.absolute_size_emu);
                            old.name = anchor.name.or(old.name);
                            old.alt_text = anchor.alt_text.or(old.alt_text);
                            old.behavior = anchor.behavior;
                        }
                        native.drawing = Some(old);
                    }
                }
            }
            sheet.charts = native_charts;
        }
        for chart in &mut sheet.charts {
            let chart_key = (sheet.name.clone(), chart.index);
            chart.pivot_table_id = pivot_sidecar.chart_pivot_ids.get(&chart_key).cloned();
        }
    }
    validation_sidecar.warn_unmatched_rules();
    table_sidecar.restore_styles(&mut sheets);
    table_sidecar.restore_filters(&mut sheets, &native_filter_hidden_rows, workbook.date1904);
    let (external_links, name_attributes) = if format == "xlsx" {
        crate::sheet_external_links::read(bytes).map_err(ParseFailure::office_file)?
    } else {
        Default::default()
    };
    let (native_slicers, unbound_slicer_sources) = if format == "xlsx" {
        crate::native_slicer_source::read(bytes).map_err(|details| {
            ParseFailure::new(
                crate::model::ParseErrorCode::InvalidOfficeFile,
                "Could not preserve the XLSX slicer and timeline parts",
                Some(details),
            )
        })?
    } else {
        Default::default()
    };
    let mut payload = WorkbookPayload {
        native_slicers,
        unbound_slicer_sources,
        native_thread_people,
        native_cell_metadata: formula_source.native_cell_metadata.take(),
        native_workbook_views: if format == "xlsx" {
            crate::sheet_native_protection::workbook_views(bytes, &sheets)
                .map_err(ParseFailure::office_file)?
        } else {
            None
        },
        native_workbook_revisions: if format == "xlsx" {
            crate::workbook_revisions::read(bytes).map_err(ParseFailure::office_file)?
        } else {
            None
        },
        external_links,
        native_protection: if format == "xlsx" {
            crate::sheet_native_protection::workbook(bytes).map_err(ParseFailure::office_file)?
        } else {
            None
        },
        native_embedding_anchors: if format == "xlsx" {
            crate::document_embeds::read_workbook(bytes).map_err(|details| {
                ParseFailure::new(
                    crate::model::ParseErrorCode::InvalidOfficeFile,
                    "Could not preserve workbook embed snapshots",
                    Some(details),
                )
            })?
        } else {
            std::collections::BTreeMap::new()
        },
        print_settings: None,
        watermark: None,
        default_font: table_sidecar.default_font,
        default_style: None,
        native_workbook_default_style: if format == "xlsx" {
            workbook
                .sheets
                .iter()
                .filter(|sheet| sheet.is_worksheet)
                .find_map(|sheet| sheet.default_cell_style())
                .map(style_payload)
        } else {
            None
        },
        spreadsheet_ml_source,
        range_themes: table_sidecar.range_themes,
        range_theme_order: table_sidecar.range_theme_order,
        native_table_themes: table_sidecar.native_table_themes,
        formula_calendar_source: None,
        sheets,
        pivot_tables: pivot_sidecar.pivot_tables,
        tables: table_sidecar.tables,
        date1904: workbook.date1904,
        active_sheet: native_active_sheet.or(metadata.active_sheet),
        defined_names: workbook
            .defined_names
            .iter()
            .map(|(name, refers_to)| crate::model::DefinedNamePayload {
                name: name.clone(),
                refers_to: refers_to.clone(),
                hidden: None,
                comment: None,
            })
            .collect(),
        local_defined_names: metadata
            .local_defined_names
            .iter()
            .map(|name| LocalDefinedNamePayload {
                sheet: name.sheet.clone(),
                name: name.name.clone(),
                refers_to: name.refers_to.clone(),
                hidden: None,
                comment: None,
            })
            .collect(),
        properties: WorkbookPropertiesPayload {
            title: metadata.properties.title.clone(),
            subject: metadata.properties.subject.clone(),
            creator: metadata.properties.creator.clone(),
            keywords: metadata.properties.keywords.clone(),
            description: metadata.properties.description.clone(),
            last_modified_by: metadata.properties.last_modified_by.clone(),
            company: metadata.properties.company.clone(),
            created: metadata.properties.created.clone(),
        },
        structure_protected: metadata.structure_protected,
        text_truncated: metadata.text_truncated,
    };
    name_attributes.restore(&mut payload);
    let mut warnings = validation_sidecar.warnings;
    warnings.extend(formula_source.metadata_warning);
    warnings.extend(sparkline_sidecar.warnings);
    warnings.extend(pivot_sidecar.warnings);
    warnings.extend(conditional_format_sidecar.warnings);
    warnings.extend(table_sidecar.warnings);
    warnings.extend(dimension_sidecar.warnings);
    warnings.extend(outline_sidecar.warnings);
    if format == "xlsx" {
        crate::sheet_rich_links::restore_font_marks(bytes, &mut payload.sheets).map_err(
            |details| {
                ParseFailure::new(
                    crate::model::ParseErrorCode::InvalidOfficeFile,
                    "Could not preserve native worksheet rich font marks",
                    Some(details),
                )
            },
        )?;
        match crate::sheet_rich_links::restore(bytes, &mut payload.sheets) {
            Ok(link_warnings) => warnings.extend(link_warnings),
            Err(details) => warnings.push(format!(
                "Could not restore worksheet rich hyperlinks: {details}"
            )),
        }
        crate::sheet_watermark_sidecar::restore(bytes, &mut payload).map_err(|details| {
            ParseFailure::new(
                crate::model::ParseErrorCode::InvalidOfficeFile,
                "Could not preserve the current XLSX watermark",
                Some(details),
            )
        })?;
        warnings.extend(
            crate::formula_calendar_sidecar::restore(bytes, &mut payload).map_err(|details| {
                ParseFailure::new(
                    if details.contains("LIMIT") || details.contains("limit") {
                        crate::model::ParseErrorCode::ParserFailure
                    } else {
                        crate::model::ParseErrorCode::InvalidOfficeFile
                    },
                    "Could not preserve imported formula calendars from the XLSX file",
                    Some(details),
                )
            })?,
        );
        warnings.extend(
            crate::sheet_print_sidecar::restore(bytes, &mut payload).map_err(|details| {
                ParseFailure::new(
                    crate::model::ParseErrorCode::InvalidOfficeFile,
                    "Could not preserve the current XLSX print settings",
                    Some(details),
                )
            })?,
        );
        warnings.extend(
            crate::sheet_images::restore(bytes, &mut payload).map_err(|details| {
                ParseFailure::new(
                    crate::model::ParseErrorCode::InvalidOfficeFile,
                    "Could not preserve the current XLSX pictures",
                    Some(details),
                )
            })?,
        );
        warnings.extend(
            crate::sheet_shapes::restore(bytes, &mut payload).map_err(|details| {
                ParseFailure::new(
                    crate::model::ParseErrorCode::InvalidOfficeFile,
                    "Could not preserve the current XLSX shapes",
                    Some(details),
                )
            })?,
        );
        warnings.extend(
            crate::sheet_native_embeds::restore(bytes, &mut payload, budget).map_err(
                |details| {
                    ParseFailure::new(
                        crate::model::ParseErrorCode::InvalidOfficeFile,
                        "Could not preserve native worksheet Office objects",
                        Some(details),
                    )
                },
            )?,
        );
        warnings.extend(
            crate::sheet_smart_art::restore(bytes, &mut payload).map_err(|details| {
                ParseFailure::new(
                    crate::model::ParseErrorCode::InvalidOfficeFile,
                    "Could not preserve the current XLSX SmartArt",
                    Some(details),
                )
            })?,
        );
        warnings.extend(
            crate::sheet_chart_source::restore_with_workbook(bytes, &mut payload, &workbook)
                .map_err(|details| {
                    ParseFailure::new(
                        crate::model::ParseErrorCode::InvalidOfficeFile,
                        "Could not preserve the current XLSX chart resources",
                        Some(details),
                    )
                })?,
        );
        crate::validation_sidecar::restore_native_list_sources(bytes, &mut payload, &mut warnings);
    }
    let diagnostics = ParserDiagnostics::spreadsheet(&payload, warnings);
    Ok(ParseEnvelope {
        native_signatures: crate::native_signature_source::read(bytes, &format)
            .map_err(ParseFailure::office_file)?,
        schema_version: SCHEMA_VERSION,
        parser_version: env!("CARGO_PKG_VERSION").to_owned(),
        format,
        file_name: file_name.to_owned(),
        size: bytes.len(),
        model: "spreadsheet".into(),
        payload: DocumentModel::Spreadsheet(payload),
        diagnostics,
    })
}

fn outline_import_failure(details: &str) -> ParseFailure {
    let resource_limit = details.to_ascii_lowercase().contains("budget");
    ParseFailure::new(
        if resource_limit {
            crate::model::ParseErrorCode::ParserFailure
        } else {
            crate::model::ParseErrorCode::InvalidOfficeFile
        },
        if resource_limit {
            "Worksheet outlines exceed the parser resource limit"
        } else {
            "Could not preserve worksheet outlines from the XLSX file"
        },
        Some(details.to_owned()),
    )
}

fn sheet_payload(
    sheet: &rxls::Sheet,
    index: usize,
    has_native_notes: bool,
    validation_sidecar: &mut ValidationSidecar,
    sparkline_sidecar: &mut SparklineSidecar,
    conditional_format_sidecar: &mut ConditionalFormatSidecar,
    table_sidecar: &crate::table_sidecar::TableSidecar,
) -> SheetPayload {
    let metadata = sheet.metadata();
    let mut cells: Vec<CellPayload> = sheet
        .display_cells()
        .map(|cell| {
            let (value, formula) = cell_value(cell.value);
            CellPayload {
                image: None,
                metadata: None,
                row: cell.row,
                col: cell.col,
                value,
                data_type: cell_type(cell.value).into(),
                cached_data_type: match cell.value {
                    Cell::Formula { cached, .. } => Some(cell_type(cached).into()),
                    _ => None,
                },
                display: cell.formatted.to_owned(),
                formula,
                native_formula: None,
                direct_style_properties: None,
                authored_style: None,
                style: sheet
                    .resolved_cell_style(cell.row, cell.col)
                    .as_ref()
                    .map(style_payload),
                rich_text: cell
                    .rich_text
                    .map(|runs| {
                        runs.iter()
                            .map(|run| RichTextRunPayload {
                                text: run.text.clone(),
                                font: font_payload(&run.font),
                                hyperlink: None,
                                hyperlink_id: None,
                                hyperlink_tooltip: None,
                            })
                            .collect()
                    })
                    .unwrap_or_default(),
                hyperlink: cell.hyperlink.map(str::to_owned),
                hyperlink_tooltip: None,
                sparkline: sparkline_sidecar.take(
                    sheet.name.as_str(),
                    &format!("{}{}", column_label(cell.col), cell.row + 1),
                ),
            }
        })
        .collect();
    let mut known = cells
        .iter()
        .map(|cell: &CellPayload| (cell.row, cell.col))
        .collect::<std::collections::HashSet<_>>();
    // The reader stores format-only blanks separately from display cells.
    // Retain those sparse authored positions without expanding row/column styles.
    for (&(row, col), style) in sheet.blank_cell_styles() {
        if known.insert((row, col)) {
            cells.push(CellPayload {
                row,
                col,
                value: Value::Null,
                data_type: "blank".into(),
                cached_data_type: None,
                image: None,
                metadata: None,
                display: String::new(),
                formula: None,
                native_formula: None,
                style: Some(style_payload(
                    &sheet
                        .resolved_cell_style(row, col)
                        .unwrap_or_else(|| style.clone()),
                )),
                rich_text: Vec::new(),
                hyperlink: None,
                hyperlink_tooltip: None,
                sparkline: sparkline_sidecar.take(
                    sheet.name.as_str(),
                    &format!("{}{}", column_label(col), row + 1),
                ),
                direct_style_properties: None,
                authored_style: None,
            });
        }
    }
    for (row, col) in table_sidecar.authored_style_positions(&sheet.name) {
        if known.insert((row, col)) {
            cells.push(CellPayload {
                row,
                col,
                value: Value::Null,
                data_type: "blank".into(),
                cached_data_type: None,
                image: None,
                metadata: None,
                display: String::new(),
                formula: None,
                native_formula: None,
                style: sheet
                    .resolved_cell_style(row, col)
                    .as_ref()
                    .map(style_payload),
                rich_text: Vec::new(),
                hyperlink: None,
                hyperlink_tooltip: None,
                sparkline: None,
                direct_style_properties: None,
                authored_style: None,
            });
        }
    }
    for (target, sparkline) in sparkline_sidecar.take_sheet(sheet.name.as_str()) {
        let Some((row, col)) = parse_cell_address(&target) else {
            continue;
        };
        if known.insert((row, col)) {
            cells.push(CellPayload {
                row,
                col,
                image: None,
                metadata: None,
                value: Value::Null,
                data_type: "blank".into(),
                cached_data_type: None,
                display: String::new(),
                formula: None,
                native_formula: None,
                style: None,
                rich_text: Vec::new(),
                hyperlink: None,
                hyperlink_tooltip: None,
                sparkline: Some(sparkline),
                direct_style_properties: None,
                authored_style: None,
            });
        }
    }
    cells.sort_by_key(|cell| (cell.row, cell.col));
    let dimensions =
        metadata.dimensions.map(
            |(first_row, first_col, last_row, last_col)| DimensionPayload {
                first_row,
                first_col,
                last_row,
                last_col,
            },
        );
    let merged_ranges = metadata
        .merged_ranges
        .iter()
        .map(|&(first_row, first_col, last_row, last_col)| RangePayload {
            first_row,
            first_col,
            last_row,
            last_col,
        })
        .collect();
    let mut axis = crate::sheet_dimensions::sheet_dimensions(sheet);
    if !sheet.row_styles().is_empty() || !sheet.column_styles().is_empty() {
        axis.source["nativeAxisStyles"] = json!({
            "rowStyles": native_axis_styles(sheet.row_styles().iter().map(|(&row, style)| (row, style))),
            "columnStyles": native_axis_styles(sheet.column_styles().iter().map(|(&col, style)| (u32::from(col), style))),
        });
    }
    let view = metadata.sheet_view;
    SheetPayload {
        sort_info: None,
        legacy_sort_hint: None,
        legacy_query_tables: Vec::new(),
        cell_threads: Vec::new(),
        cell_notes: if has_native_notes {
            Vec::new()
        } else {
            sheet
                .comments()
                .iter()
                .map(|note| office_io_common::sheet_cell_notes::CellNote {
                    row: note.row,
                    col: note.col,
                    text: note.text.clone(),
                    author: note.author.clone().unwrap_or_default(),
                    ..Default::default()
                })
                .collect()
        },
        native_editable_ranges: Vec::new(),
        native_protection: None,
        shapes: Vec::new(),
        images: Vec::new(),
        background_image: None,
        native_drawing_anchors: Vec::new(),
        drawing_state: None,
        name: sheet.name.clone(),
        is_worksheet: sheet.is_worksheet,
        chart_sheet: None,
        visible: format!("{:?}", metadata.visible).to_ascii_lowercase(),
        tab_color: None,
        native_tab_color: None,
        cells,
        dimensions,
        merged_ranges,
        column_widths: axis.columns,
        row_heights: axis.rows,
        axis_unit: "cssPixel".into(),
        column_width_spans: axis.column_spans,
        row_height_spans: axis.row_spans,
        row_auto_height_spans: axis.row_modes,
        row_auto_heights: axis.automatic_rows,
        default_row_auto_height: Some(axis.default_row_automatic),
        row_count: None,
        column_count: None,
        source_axis_dimensions: axis.source,
        default_column_width: axis.default_column,
        default_row_height: axis.default_row,
        gridlines: Some(!view.hide_gridlines),
        gridlines_color: None,
        freeze_panes: view.freeze.map(|(rows, columns)| FreezePanePayload {
            rows,
            columns,
            first_row: None,
            first_column: None,
        }),
        zoom: view.zoom,
        show_headers: view.show_headers,
        right_to_left: view.right_to_left,
        hidden_rows: sheet.hidden_rows().iter().copied().collect(),
        hidden_columns: sheet.hidden_columns().iter().copied().collect(),
        row_hidden_spans: Vec::new(),
        column_hidden_spans: Vec::new(),
        outline: None,
        source_outline: serde_json::Value::Null,
        auto_filter: None,
        source_auto_filter: None,
        hyperlinks: metadata
            .hyperlinks
            .iter()
            .map(|&(row, col, ref target)| HyperlinkPayload {
                row,
                col,
                target: target.clone(),
            })
            .collect(),
        conditional_formats: conditional_format_sidecar.take(index),
        data_validations: sheet
            .data_validations()
            .iter()
            .enumerate()
            .map(|(index, validation)| {
                data_validation_payload(index, validation, sheet.name.as_str(), validation_sidecar)
            })
            .collect(),
        style_fidelity: format!("{:?}", sheet.style_fidelity()).to_ascii_lowercase(),
        style_losses: sheet
            .style_losses()
            .iter()
            .map(|loss| StyleLossPayload {
                kind: format!("{:?}", loss.kind).to_ascii_lowercase(),
                occurrences: loss.occurrences,
            })
            .collect(),
        charts: sheet
            .charts()
            .iter()
            .enumerate()
            .map(|(index, chart)| chart_payload(index, chart, sheet.drawing_metadata()))
            .collect(),
    }
}

pub(crate) fn parse_cell_address(value: &str) -> Option<(u32, u16)> {
    let split = value.find(|character: char| character.is_ascii_digit())?;
    let (letters, digits) = value.split_at(split);
    let mut column = 0u32;
    for character in letters.bytes() {
        if !character.is_ascii_alphabetic() {
            return None;
        }
        column = column
            .checked_mul(26)?
            .checked_add(u32::from(character.to_ascii_uppercase() - b'A' + 1))?;
    }
    let row = digits.parse::<u32>().ok()?.checked_sub(1)?;
    Some((row, u16::try_from(column.checked_sub(1)?).ok()?))
}

fn column_label(index: u16) -> String {
    let mut current = u32::from(index);
    let mut label = String::new();
    loop {
        label.insert(0, char::from_u32(current % 26 + 65).unwrap());
        if current < 26 {
            break;
        }
        current = current / 26 - 1;
    }
    label
}

fn data_validation_payload(
    index: usize,
    validation: &rxls::DataValidation,
    sheet_name: &str,
    validation_sidecar: &mut ValidationSidecar,
) -> DataValidationPayload {
    let (start_row, start_col, end_row, end_col) = validation.sqref;
    let supplement = validation_sidecar.take(sheet_name, (start_row, start_col, end_row, end_col));
    let (prompt_title, prompt) = validation
        .prompt
        .as_ref()
        .map(|(title, message)| (Some(title.clone()), Some(message.clone())))
        .unwrap_or((None, None));
    let (error_title, error) = validation
        .error
        .as_ref()
        .map(|(title, message)| (Some(title.clone()), Some(message.clone())))
        .unwrap_or((None, None));
    DataValidationPayload {
        id: format!("validation-{}", index + 1),
        validation_type: match validation.kind {
            rxls::DvKind::List => "list",
            rxls::DvKind::Whole => "whole",
            rxls::DvKind::Decimal => "decimal",
            rxls::DvKind::Date => "date",
            rxls::DvKind::Time => "time",
            rxls::DvKind::TextLength => "textLength",
            rxls::DvKind::Custom => "custom",
        }
        .into(),
        ranges: vec![DataValidationRangePayload {
            start_row,
            start_col: u32::from(start_col),
            end_row,
            end_col: u32::from(end_col),
        }],
        formula_anchor: supplement
            .as_ref()
            .and_then(|value| value.formula_anchor)
            .map(
                |(row, col)| crate::model::DataValidationFormulaAnchorPayload {
                    row,
                    col: u32::from(col),
                },
            ),
        operator: match validation.operator {
            rxls::DvOp::Between => "between",
            rxls::DvOp::NotBetween => "notBetween",
            rxls::DvOp::Equal => "equal",
            rxls::DvOp::NotEqual => "notEqual",
            rxls::DvOp::GreaterThan => "greaterThan",
            rxls::DvOp::LessThan => "lessThan",
            rxls::DvOp::GreaterThanOrEqual => "greaterThanOrEqual",
            rxls::DvOp::LessThanOrEqual => "lessThanOrEqual",
        }
        .into(),
        formula1: validation.formula1.clone(),
        formula2: validation.formula2.clone(),
        allow_blank: validation.allow_blank,
        show_drop_down: supplement.as_ref().and_then(|value| value.show_drop_down),
        show_error_message: validation.show_error_message,
        error_style: supplement.and_then(|value| value.error_style),
        error_title,
        error,
        show_input_message: validation.show_input_message,
        prompt_title,
        prompt,
        extensions: serde_json::Map::new(),
    }
}

fn chart_payload(
    index: usize,
    chart: &rxls::Chart,
    drawings: &[rxls::DrawingMetadata],
) -> ChartPayload {
    let drawing = drawings
        .iter()
        .find(|item| item.kind == rxls::DrawingObjectKind::Chart && item.object_index == index)
        .map(chart_drawing_payload);
    ChartPayload {
        office_chart_source: None,
        drawing_geometry: None,
        index,
        kind: format!("{:?}", chart.kind).to_ascii_lowercase(),
        title: chart.title.clone(),
        subtitle: None,
        series: chart
            .series
            .iter()
            .map(|series| ChartSeriesPayload {
                name: series.name.clone(),
                categories: series.categories.clone(),
                values: series.values.clone(),
                bubble_sizes: series.bubble_sizes.clone(),
                native_kind: None,
                options: None,
                trendlines: Vec::new(),
                error_bars: Vec::new(),
            })
            .collect(),
        legend: chart.legend,
        legend_position: None,
        legend_font: None,
        options: None,
        authored: None,
        unsupported_reasons: Vec::new(),
        office_source: None,
        data_labels: chart.data_labels,
        x_axis_title: chart.x_axis_title.clone(),
        y_axis_title: chart.y_axis_title.clone(),
        x_axis: None,
        y_axis: None,
        from: AnchorCellPayload {
            row: chart.from.0,
            col: chart.from.1,
        },
        to: AnchorCellPayload {
            row: chart.to.0,
            col: chart.to.1,
        },
        drawing,
        pivot_table_id: None,
    }
}

fn chart_drawing_payload(metadata: &rxls::DrawingMetadata) -> ChartDrawingPayload {
    let anchor = |value: Option<(u32, u16)>| value.map(|(row, col)| AnchorCellPayload { row, col });
    let offsets = |value: Option<(i64, i64)>| value.map(|(x, y)| [x, y]);
    let size = |value: Option<(u64, u64)>| value.map(|(width, height)| [width, height]);
    let crop = metadata.crop.map(|value| {
        [
            value.left_ppm,
            value.top_ppm,
            value.right_ppm,
            value.bottom_ppm,
        ]
    });
    let cached_points = |points: &[rxls::ChartCachedPoint]| {
        points
            .iter()
            .map(|point| ChartCachedPointPayload {
                index: point.index,
                value: point.value.clone(),
            })
            .collect()
    };
    let caches = metadata
        .chart_series_caches
        .iter()
        .map(|cache| ChartSeriesCachePayload {
            name: cached_points(&cache.name),
            categories: cached_points(&cache.categories),
            values: cached_points(&cache.values),
            bubble_sizes: cached_points(&cache.bubble_sizes),
        })
        .collect();
    let styles = metadata
        .chart_series_styles
        .iter()
        .map(|style| ChartSeriesStylePayload {
            marker: format!("{:?}", style.marker).to_ascii_lowercase(),
            marker_size: style.marker_size,
            line_visible: style.line_visible,
            line_color: style.line_color.map(color_hex),
            line_width_emu: style.line_width_emu,
            losses: style
                .losses
                .iter()
                .map(|loss| format!("{:?}", loss).to_ascii_lowercase())
                .collect(),
        })
        .collect();
    ChartDrawingPayload {
        object_index: metadata.object_index,
        from_cell: anchor(metadata.from_cell),
        to_cell: anchor(metadata.to_cell),
        from_offset_emu: offsets(metadata.from_offset_emu),
        to_offset_emu: offsets(metadata.to_offset_emu),
        absolute_size_emu: size(metadata.absolute_size_emu),
        crop,
        rotation_mdeg: metadata.rotation_mdeg,
        z_order: metadata.z_order,
        alt_text: metadata.alt_text.clone(),
        name: metadata.name.clone(),
        behavior: format!("{:?}", metadata.behavior).to_ascii_lowercase(),
        chart_palette: metadata
            .chart_palette
            .iter()
            .copied()
            .map(color_hex)
            .collect(),
        chart_default_latin_font_family: metadata.chart_default_latin_font_family.clone(),
        chart_category_axis_visible: metadata.chart_category_axis_visible,
        chart_category_axis_shifted: metadata.chart_category_axis_shifted,
        chart_value_axis_visible: metadata.chart_value_axis_visible,
        chart_category_major_gridlines: metadata.chart_category_major_gridlines,
        chart_value_major_gridlines: metadata.chart_value_major_gridlines,
        chart_bar_direction: format!("{:?}", metadata.chart_bar_direction).to_ascii_lowercase(),
        chart_frame_fill: format!("{:?}", metadata.chart_frame_fill).to_ascii_lowercase(),
        chart_frame_style_losses: metadata
            .chart_frame_style_losses
            .iter()
            .map(|loss| format!("{:?}", loss).to_ascii_lowercase())
            .collect(),
        chart_unsupported_reasons: metadata
            .chart_unsupported_reasons
            .iter()
            .map(|reason| format!("{:?}", reason).to_ascii_lowercase())
            .collect(),
        chart_series_caches: caches,
        chart_series_styles: styles,
        chart_text_styles: json!({
            "chartTitle": chart_text_style(metadata.chart_text_styles.chart_title.as_ref()),
            "categoryAxisTitle": chart_text_style(metadata.chart_text_styles.category_axis_title.as_ref()),
            "valueAxisTitle": chart_text_style(metadata.chart_text_styles.value_axis_title.as_ref()),
            "legend": chart_text_style(metadata.chart_text_styles.legend.as_ref()),
            "categoryAxisLabels": chart_text_style(metadata.chart_text_styles.category_axis_labels.as_ref()),
            "valueAxisLabels": chart_text_style(metadata.chart_text_styles.value_axis_labels.as_ref()),
            "dataLabels": chart_text_style(metadata.chart_text_styles.data_labels.as_ref()),
        }),
    }
}

fn chart_text_style(style: Option<&rxls::ChartTextStyle>) -> Value {
    let Some(style) = style else {
        return Value::Null;
    };
    json!({
        "latinFontFamily": style.latin_font_family,
        "sizeHundredthsOfPoint": style.size_hundredths_of_point,
        "color": color_hex(style.color),
        "bold": style.bold,
        "italic": style.italic,
        "underline": style.underline,
        "strikethrough": style.strikethrough,
        "kerningMinimumHundredthsOfPoint": style.kerning_minimum_hundredths_of_point,
        "rotationDegrees": style.rotation_degrees,
    })
}

fn cell_value(cell: &Cell) -> (Value, Option<String>) {
    match cell {
        Cell::Text(value) => (Value::String(value.clone()), None),
        Cell::Number(value) | Cell::Date(value) => (json!(value), None),
        Cell::Bool(value) => (json!(value), None),
        Cell::Error(value) => (json!({ "error": value }), None),
        Cell::Formula { formula, cached } => {
            let (value, _) = cell_value(cached);
            (value, Some(formula.clone()))
        }
    }
}

fn cell_type(cell: &Cell) -> &'static str {
    match cell {
        Cell::Text(_) => "text",
        Cell::Number(_) => "number",
        Cell::Date(_) => "date",
        Cell::Bool(_) => "boolean",
        Cell::Error(_) => "error",
        Cell::Formula { .. } => "formula",
    }
}

fn native_axis_styles<'a>(
    entries: impl IntoIterator<Item = (u32, &'a rxls::CellStyle)>,
) -> Vec<crate::model::AxisSpanPayload<StylePayload>> {
    let mut spans = Vec::<crate::model::AxisSpanPayload<StylePayload>>::new();
    let mut previous = None;
    for (index, style) in entries {
        if let Some(span) = spans.last_mut()
            && span.end + 1 == index
            && previous == Some(style)
        {
            span.end = index;
        } else {
            spans.push(crate::model::AxisSpanPayload {
                start: index,
                end: index,
                value: style_payload(style),
            });
            previous = Some(style);
        }
    }
    spans
}

pub(crate) fn style_payload(style: &rxls::CellStyle) -> StylePayload {
    let font = style.font.as_ref().map(font_payload);
    let fill = style
        .pattern_fill
        .as_ref()
        .and_then(|fill| fill.foreground.or(fill.background))
        .map(color_hex)
        .or_else(|| style.fill.map(color_hex));
    let (fill_background, fill_foreground) = style
        .pattern_fill
        .as_ref()
        .map(|fill| {
            (
                fill.background.map(color_hex),
                fill.foreground.map(color_hex),
            )
        })
        .unwrap_or((None, None));
    let fill_pattern = style
        .pattern_fill
        .as_ref()
        .map(|fill| format!("{:?}", fill.pattern).to_ascii_lowercase());
    let border = style.border.as_ref().map(border_payload);
    let protection = style
        .protection
        .as_ref()
        .map(|protection| ProtectionPayload {
            locked: protection.locked,
            hidden: protection.hidden,
        });
    let (rotation, rotation_vertical, indent, shrink_to_fit) = style
        .align
        .as_ref()
        .map(|align| {
            let (rotation, rotation_vertical) = normalize_rotation(align.rotation);
            (
                rotation,
                rotation_vertical,
                align.indent,
                align.shrink_to_fit,
            )
        })
        .unwrap_or((0, false, 0, false));
    StylePayload {
        font,
        fill,
        number_format: style.num_fmt.clone(),
        horizontal: style.align.as_ref().and_then(|align| {
            align
                .horizontal
                .map(|value| format!("{:?}", value).to_ascii_lowercase())
        }),
        vertical: style.align.as_ref().and_then(|align| {
            align
                .vertical
                .map(|value| format!("{:?}", value).to_ascii_lowercase())
        }),
        wrap: style
            .align
            .as_ref()
            .map(|align| align.wrap)
            .unwrap_or(false),
        rotation,
        rotation_vertical,
        indent,
        shrink_to_fit,
        fill_pattern,
        fill_background,
        fill_foreground,
        border,
        protection,
    }
}

fn normalize_rotation(rotation: i16) -> (i16, bool) {
    if rotation == 255 {
        (0, true)
    } else {
        (rotation, false)
    }
}

fn font_payload(font: &rxls::Font) -> FontPayload {
    FontPayload {
        name: font.name.clone(),
        size_pt: font.size_pt,
        bold: font.bold,
        italic: font.italic,
        underline: font.underline,
        strikethrough: font.strikethrough,
        color: font.color.map(color_hex),
        script: match font.script {
            // FontPayload is a resolved font. An explicit normal rich run must
            // cancel a superscript/subscript cell font after native reopening.
            rxls::FormatScript::None => Some("baseline".to_owned()),
            script => Some(format!("{:?}", script).to_ascii_lowercase()),
        },
    }
}

fn border_payload(border: &rxls::Border) -> BorderPayload {
    BorderPayload {
        left: format!("{:?}", border.left).to_ascii_lowercase(),
        right: format!("{:?}", border.right).to_ascii_lowercase(),
        top: format!("{:?}", border.top).to_ascii_lowercase(),
        bottom: format!("{:?}", border.bottom).to_ascii_lowercase(),
        color: border.color.map(color_hex),
        left_color: border.left_color.map(color_hex),
        right_color: border.right_color.map(color_hex),
        top_color: border.top_color.map(color_hex),
        bottom_color: border.bottom_color.map(color_hex),
    }
}

fn color_hex(color: rxls::Color) -> String {
    let [red, green, blue] = color.as_rgb();
    format!("#{red:02X}{green:02X}{blue:02X}")
}

pub fn detect_format(file_name: &str, bytes: &[u8]) -> String {
    let file_name = file_name.to_ascii_lowercase();
    if file_name.ends_with(".docx") {
        "docx".into()
    } else if file_name.ends_with(".doc") {
        "doc".into()
    } else if file_name.ends_with(".odt") {
        "odt".into()
    } else if file_name.ends_with(".xlsx") {
        "xlsx".into()
    } else if file_name.ends_with(".xlsb") {
        "xlsb".into()
    } else if file_name.ends_with(".xls") {
        if crate::xml_data::has_spreadsheetml_signature(bytes) {
            "xml".into()
        } else {
            "xls".into()
        }
    } else if file_name.ends_with(".ods") {
        "ods".into()
    } else if file_name.ends_with(".csv") {
        "csv".into()
    } else if file_name.ends_with(".tsv") {
        "tsv".into()
    } else if file_name.ends_with(".xml") {
        "xml".into()
    } else if bytes.starts_with(b"PK") {
        "xlsx".into()
    } else {
        "unknown".into()
    }
}

fn validate_input(bytes: &[u8], file_name: &str) -> Result<(), ParseFailure> {
    if bytes.is_empty() {
        return Err(ParseFailure::invalid_input("The selected file is empty"));
    }
    if file_name.trim().is_empty() {
        return Err(ParseFailure::invalid_input(
            "A file name is required for format detection",
        ));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{detect_format, normalize_rotation, parse_office_bytes};
    use duke_pages::{create_minimal_docx_package, package_to_bytes};
    use rxls::{Chart, ChartKind, DataValidation, DvKind, DvOp, Series, Workbook};
    use serde_json::{Value, json};
    use std::io::{Read, Write};
    use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

    #[test]
    fn reads_current_section_story_distances_not_historical_properties() {
        let xml = r#"<w:sectPr xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:e="urn:foreign"><e:pgMar w:header="300"/><w:sectPrChange><w:sectPr><w:pgMar w:header="720"/></w:sectPr></w:sectPrChange><w:pgMar w:header="375" w:footer="0" e:header="150"/></w:sectPr>"#;
        assert_eq!(super::story_distances(xml), (Some(25.0), Some(0.0)));
        assert_eq!(super::story_distances("<w:sectPr/>"), (None, None));
    }

    #[test]
    fn detects_supported_extensions() {
        assert_eq!(detect_format("report.docx", &[]), "docx");
        assert_eq!(detect_format("sheet.xlsx", &[]), "xlsx");
        assert_eq!(detect_format("unknown", b"PK\x03\x04"), "xlsx");
    }

    #[test]
    fn maps_the_ooxml_vertical_text_sentinel_to_a_vertical_style() {
        assert_eq!(normalize_rotation(255), (0, true));
        assert_eq!(normalize_rotation(-45), (-45, false));
    }

    #[test]
    fn docx_section_break_is_inserted_before_its_body_start_block() {
        // Word 16.0.20625 resaves the floating-table/notes sample with the
        // first type omitted and continuous on the properties of section two.
        let document_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
            <w:p><w:pPr><w:sectPr><w:cols w:num="2"/></w:sectPr></w:pPr><w:r><w:t>First section</w:t></w:r></w:p>
            <w:p><w:pPr><w:sectPr><w:type w:val="continuous"/><w:cols/></w:sectPr></w:pPr><w:r><w:t>Second section</w:t></w:r></w:p>
            <w:p><w:r><w:t>Third section</w:t></w:r></w:p>
            <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>"#;
        let package = create_minimal_docx_package(Some(document_xml));
        let bytes = package_to_bytes(&package).expect("the DOCX fixture must serialize");
        let envelope = parse_office_bytes(&bytes, "section-break.docx")
            .expect("the section break fixture must parse");
        let payload = serde_json::to_value(envelope).expect("parse envelope must serialize");
        let blocks = payload["payload"]["data"]["blocks"]
            .as_array()
            .expect("the document blocks must reach the payload");
        let marker_index = blocks
            .iter()
            .position(|block| block["details"]["sectionBreak"]["type"] == "continuous");
        assert!(
            marker_index.is_some(),
            "the section marker must be represented as a body block: {payload:#}"
        );
        let marker_index = marker_index.unwrap();

        assert_eq!(blocks[marker_index - 1]["content"], "First section");
        assert_eq!(blocks[marker_index + 1]["content"], "Second section");
        assert_eq!(
            blocks[marker_index + 2]["details"]["sectionBreak"]["type"],
            "nextPage",
            "omitting the type on section three uses the native default"
        );
        assert_eq!(blocks[marker_index + 3]["content"], "Third section");
        assert!(
            payload["diagnostics"]["capabilities"]
                .as_array()
                .unwrap()
                .iter()
                .any(|capability| capability == "sectionBreaks")
        );
    }

    #[test]
    fn docx_standalone_page_and_column_breaks_reach_the_document_payload() {
        for (word_type, detail_key) in [("page", "pageBreak"), ("column", "columnBreak")] {
            let document_xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p><w:p><w:r><w:br w:type="{word_type}"/></w:r></w:p><w:p><w:r><w:t>After</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
            );
            let package = create_minimal_docx_package(Some(&document_xml));
            let bytes = package_to_bytes(&package).expect("the DOCX fixture must serialize");
            let envelope = parse_office_bytes(&bytes, "manual-break.docx")
                .expect("the manual break fixture must parse");
            let payload = serde_json::to_value(envelope).expect("parse envelope must serialize");
            let blocks = payload["payload"]["data"]["blocks"]
                .as_array()
                .expect("document blocks must reach the payload");

            assert_eq!(blocks[0]["content"], "Before");
            assert_eq!(blocks[1]["type"], "text");
            assert_eq!(blocks[1]["details"][detail_key], true, "{payload:#}");
            assert_eq!(blocks[2]["content"], "After");
        }
    }

    #[test]
    fn docx_roundtrip_tags_for_code_blocks_and_latex_reach_structured_payload() {
        let document_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
            <w:p><w:pPr><w:pStyle w:val="OfficeCodeBlock"/></w:pPr><w:bookmarkStart w:id="1" w:name="office_code_v1_typescript_1"/><w:r><w:t>const x = 1</w:t><w:br/><w:t>return x</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>
            <w:p><w:sdt><w:sdtPr><w:tag w:val="office-latex:v1:inline"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>x^2</w:t></w:r></w:sdtContent></w:sdt></w:p>
            <w:sectPr/></w:body></w:document>"#;
        let package = create_minimal_docx_package(Some(document_xml));
        let bytes = package_to_bytes(&package).expect("DOCX fixture should serialize");
        let envelope =
            parse_office_bytes(&bytes, "special-content.docx").expect("DOCX should parse");
        let payload = serde_json::to_value(envelope).expect("parse envelope should serialize");
        let blocks = payload["payload"]["data"]["blocks"].as_array().unwrap();
        assert_eq!(blocks.len(), 2, "{payload:#}");
        assert_eq!(
            blocks[0]["details"]["bookmarks"][0]["name"], "office_code_v1_typescript_1",
            "{payload:#}"
        );
        assert_eq!(blocks[0]["content"], "const x = 1\nreturn x");
        assert_eq!(
            blocks[1]["children"][0]["details"]["field"]["tag"], "office-latex:v1:inline",
            "{payload:#}"
        );
        assert_eq!(blocks[1]["content"], "x^2");
    }

    #[test]
    fn native_break_semantics_are_not_confused_with_the_plain_word_line_break() {
        let document_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
            <w:p><w:r><w:t>Text before</w:t><w:tab/><w:br w:type="textWrapping" w:clear="none"/><w:t>ordinary</w:t></w:r></w:p>
            <w:p><w:r><w:t>Text before</w:t><w:br w:type="page"/><w:t>physical</w:t></w:r></w:p>
            <w:p><w:r><w:t>Text before</w:t><w:br w:clear="right"/><w:t>cleared</w:t></w:r></w:p>
            <w:p><w:r><w:t>Positioned</w:t><w:ptab w:alignment="center" w:relativeTo="margin"/><w:t>tab</w:t></w:r></w:p>
            <w:p><w:del w:id="1" w:author="Word"><w:r><w:br w:type="column"/></w:r></w:del></w:p>
            <w:sectPr/></w:body></w:document>"#;
        let package = create_minimal_docx_package(Some(document_xml));
        let bytes = package_to_bytes(&package).expect("DOCX fixture should serialize");
        let envelope = parse_office_bytes(&bytes, "native-run-breaks.docx")
            .expect("the Word run types should reopen");
        let payload = serde_json::to_value(envelope).expect("parse envelope should serialize");
        let blocks = payload["payload"]["data"]["blocks"]
            .as_array()
            .expect("body paragraphs");
        assert_eq!(blocks[0]["content"], "Text before\t\nordinary");
        assert_eq!(
            blocks[0]["details"]["nativeComplexInlineBreak"],
            Value::Null
        );
        for block in &blocks[1..4] {
            assert_eq!(block["details"]["nativeComplexInlineBreak"], true);
        }
        assert!(
            !blocks
                .iter()
                .any(|block| block["details"]["columnBreak"] == true),
            "a removed column break must not create a live structural break"
        );
    }

    #[test]
    fn writer_docx_section_headers_and_footers_reopen_with_references_and_settings() {
        let model = serde_json::json!({
            "kind": "document",
            "name": "section headers",
            "sectionSetup": { "marginHeader": 25.5, "marginFooter": 30 },
            "page": { "width": 794, "height": 1123, "marginTop": 72, "marginBottom": 72, "marginLeft": 72, "marginRight": 72 },
            "blocks": [
                { "id": "body-1", "type": "paragraph", "runs": [{ "text": "First section" }] },
                { "id": "section-2", "type": "sectionBreak", "sectionBreak": { "type": "nextPage" }, "runs": [] },
                { "id": "body-2", "type": "paragraph", "runs": [{ "text": "Second section" }] },
                { "id": "section-3", "type": "sectionBreak", "sectionBreak": { "type": "continuous", "setup": { "marginHeader": 0, "marginFooter": 200 } }, "runs": [] },
                { "id": "body-3", "type": "paragraph", "runs": [{ "text": "Third section" }] }
            ],
            "sectionHeaderFooters": {
                "first": {
                    "header": "Main & header",
                    "footer": "Main footer",
                    "firstPageHeader": "Dormant cover header",
                    "firstPageFooter": "Dormant cover footer",
                    "evenPageHeader": "Dormant even header",
                    "evenPageFooter": "Dormant even footer",
                    "pageFields": [
                        { "story": "footer", "field": "PAGE" },
                        { "story": "footer", "field": "NUMPAGES" },
                        { "story": "header", "field": "DATE", "offset": 4, "instruction": "DATE \\@ \"yyyy\"", "cachedResult": "2026" },
                        { "story": "header", "field": "PAGE", "offset": 4 },
                        { "story": "header", "field": "PAGE", "offset": 4 }
                    ]
                },
                "section-2": {
                    "header": "Section header",
                    "footer": "Section footer",
                    "firstPageHeader": "Cover header",
                    "firstPageFooter": "Cover footer",
                    "evenPageHeader": "Even header",
                    "evenPageFooter": "Even footer",
                    "differentFirstPage": true,
                    "differentOddEven": true,
                    "linkToPrevious": false
                },
                "section-3": { "linkToPrevious": true }
            }
        });
        let (bytes, warnings) = office_writer::export_docx_bytes(&model.to_string())
            .expect("writer should create a DOCX with section stories");
        assert!(warnings.is_empty(), "{warnings:?}");

        let envelope = parse_office_bytes(&bytes, "section-headers.docx")
            .expect("writer output should parse through the DOCX parser");
        let value = serde_json::to_value(envelope).expect("parser envelope serializes");
        let data = &value["payload"]["data"];
        let sections = data["sectionLayout"]
            .as_array()
            .expect("section layout is exposed");
        assert_eq!(sections.len(), 3);
        assert_eq!(sections[0]["differentFirstPage"], false);
        assert_eq!(sections[1]["differentFirstPage"], true);
        assert_eq!(sections[0]["marginHeader"].as_f64(), Some(383.0 / 15.0));
        assert_eq!(sections[0]["marginFooter"].as_f64(), Some(30.0));
        assert_eq!(sections[1]["marginHeader"].as_f64(), Some(48.0));
        assert_eq!(sections[2]["marginHeader"].as_f64(), Some(0.0));
        assert_eq!(sections[2]["marginFooter"].as_f64(), Some(200.0));
        assert_eq!(sections[0]["headerSections"][0]["referenceType"], "default");
        assert_eq!(sections[0]["headerSections"].as_array().unwrap().len(), 3);
        assert_eq!(sections[0]["footerSections"].as_array().unwrap().len(), 3);
        assert_eq!(sections[0]["headerSections"][1]["referenceType"], "first");
        assert_eq!(
            sections[0]["headerSections"][1]["storyText"]["text"],
            "Dormant cover header"
        );
        assert_eq!(sections[0]["headerSections"][2]["referenceType"], "even");
        assert_eq!(
            sections[0]["headerSections"][2]["storyText"]["text"],
            "Dormant even header"
        );
        assert!(
            !sections[0]["sectionPropertiesXml"]
                .as_str()
                .unwrap()
                .contains("titlePg")
        );
        let header = &sections[0]["headerSections"][0]["storyText"];
        assert_eq!(header["text"], "Main & header");
        let date = &header["fields"][0];
        assert_eq!(date["field"], "DATE");
        assert_eq!(date["offset"], 4);
        assert_eq!(date["instruction"], "DATE \\@ \"yyyy\"");
        assert_eq!(date["cachedResult"], "2026");
        assert_eq!(date["textStyle"]["fontSizePt"].as_f64(), Some(9.0));
        assert_eq!(header["fields"][1]["offset"], 4);
        assert_eq!(header["fields"][2]["field"], "PAGE");
        assert_eq!(
            sections[0]["footerSections"][0]["pageFields"],
            serde_json::json!(["PAGE", "NUMPAGES"])
        );
        assert_eq!(sections[1]["headerSections"][1]["referenceType"], "first");
        assert_eq!(sections[1]["headerSections"][2]["referenceType"], "even");
        assert!(
            sections[1]["sectionPropertiesXml"]
                .as_str()
                .unwrap()
                .contains("titlePg")
        );
        assert!(sections[2]["headerSections"].as_array().unwrap().is_empty());
        assert!(sections[2]["footerSections"].as_array().unwrap().is_empty());
        assert_eq!(data["evenAndOddHeaders"], true);

        let stories = data["blocks"].as_array().unwrap();
        let section_types = stories
            .iter()
            .filter_map(|block| block["details"]["sectionBreak"]["type"].as_str())
            .collect::<Vec<_>>();
        assert_eq!(
            section_types,
            ["nextPage", "continuous"],
            "the earlier project writer's closing-section encoding retains its editable breaks"
        );
        assert!(stories.iter().any(|block| {
            block["type"] == "header"
                && block["content"]
                    .as_str()
                    .is_some_and(|text| text.contains("Main") && text.contains("& header"))
        }));
        assert!(
            stories
                .iter()
                .any(|block| { block["type"] == "footer" && block["content"] == "Even footer" })
        );
    }

    #[test]
    fn writer_title_subtitle_and_east_asian_font_reopen_as_independent_properties() {
        let model = json!({ "kind": "document", "name": "font-slots.docx", "blocks": [
            { "id": "p1", "type": "paragraph", "metadata": {"namedStyleType": "title"}, "runs": [{"text": "A中", "fontFamily": "Arial", "eastAsiaFontFamily": "SimSun"}] },
            { "id": "p2", "type": "paragraph", "metadata": {"namedStyleType": "subtitle"}, "runs": [{"text": "Subtitle"}] }
        ] });
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string()).expect("write DOCX");
        let parsed = parse_office_bytes(&bytes, "font-slots.docx").expect("parse DOCX");
        let payload = serde_json::to_value(parsed).unwrap();
        let blocks = &payload["payload"]["data"]["blocks"];
        assert_eq!(blocks[0]["details"]["styleId"], "Title");
        assert_eq!(blocks[1]["details"]["styleId"], "Subtitle");
        let style = &blocks[0]["details"]["inlines"][0]["style"];
        assert_eq!(style["fontFamilyAscii"], "Arial");
        assert_eq!(style["fontFamilyEastAsia"], "SimSun");
    }

    #[test]
    fn docx_notes_are_exposed_with_inline_reference_metadata() {
        let model = json!({
            "kind": "document",
            "name": "notes.docx",
            "page": { "width": 794, "height": 1123, "marginTop": 72, "marginBottom": 72, "marginLeft": 72, "marginRight": 72 },
            "blocks": [{ "id": "p1", "type": "paragraph", "runs": [
                { "text": "Claim" },
                { "text": "1", "metadata": { "note": { "type": "footnote", "noteId": "12" } } },
                { "text": " and " },
                { "text": "1", "metadata": { "note": { "type": "endnote", "noteId": "14" } } }
            ] }],
            "footnotes": { "12": { "id": "12", "text": "Footnote body" } },
            "endnotes": { "14": { "id": "14", "text": "Endnote body" } }
        });
        let (bytes, warnings) =
            office_writer::export_docx_bytes(&model.to_string()).expect("writer emits note parts");
        assert!(warnings.is_empty(), "{warnings:?}");

        let envelope = parse_office_bytes(&bytes, "notes.docx").expect("DOCX with notes parses");
        let value = serde_json::to_value(envelope).expect("parser envelope serializes");
        let data = &value["payload"]["data"];
        assert_eq!(data["footnotes"][0]["id"], "1");
        assert_eq!(data["footnotes"][0]["text"], "Footnote body");
        assert_eq!(data["endnotes"][0]["id"], "1");
        let inlines = data["blocks"][0]["details"]["inlines"]
            .as_array()
            .expect("inline runs");
        assert!(
            inlines
                .iter()
                .any(|inline| inline["noteReference"]["kind"] == "footnote"
                    && inline["noteReference"]["id"] == 1)
        );
        assert!(
            inlines
                .iter()
                .any(|inline| inline["noteReference"]["kind"] == "endnote"
                    && inline["noteReference"]["id"] == 1)
        );
    }

    #[test]
    fn docx_comment_threads_and_range_anchors_roundtrip_through_the_writer() {
        let model = json!({
            "kind": "document",
            "name": "comments.docx",
            "page": { "width": 794, "height": 1123, "marginTop": 72, "marginBottom": 72, "marginLeft": 72, "marginRight": 72 },
            "blocks": [{ "id": "commented-paragraph", "type": "paragraph", "runs": [{ "text": "Hello World" }] }],
            "comments": {
                "thread-1": {
                    "id": "thread-1",
                    "anchor": [{ "blockId": "commented-paragraph", "startOffset": 6, "endOffset": 11, "text": "World" }],
                    "referenceText": "World",
                    "messages": [
                        { "id": "message-1", "authorId": "alice", "authorName": "Alice", "text": "Please review this word.", "createdAt": "2026-01-01T00:00:00Z" },
                        { "id": "message-2", "authorId": "bob", "authorName": "Bob", "text": "Updated.", "createdAt": "2026-01-02T00:00:00Z" }
                    ],
                    "resolved": true
                }
            }
        });
        let (bytes, warnings) = office_writer::export_docx_bytes(&model.to_string())
            .expect("writer exports DOCX comment parts");
        assert!(warnings.is_empty(), "{warnings:?}");

        let envelope = parse_office_bytes(&bytes, "comments.docx").expect("writer output parses");
        let value = serde_json::to_value(envelope).expect("parser envelope serializes");
        let comments = value["payload"]["data"]["comments"]
            .as_array()
            .expect("comment payload is included");
        assert_eq!(comments.len(), 2);
        assert_eq!(comments[0]["text"], "Please review this word.");
        assert_eq!(comments[0]["resolved"], true);
        assert!(
            !comments[0]["targets"][0]["nodeId"]
                .as_str()
                .unwrap_or_default()
                .is_empty()
        );
        assert_eq!(comments[0]["targets"][0]["start"], 6);
        assert_eq!(comments[0]["targets"][0]["end"], 11);
        assert_eq!(comments[1]["parentId"], comments[0]["id"]);
        assert_eq!(comments[1]["text"], "Updated.");
    }

    #[test]
    fn xlsx_chart_series_titles_anchors_and_drawing_sidecar_reach_parse_payload() {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_sheet("Data");
        sheet.write(0, 0, "Month");
        sheet.write(0, 1, "Revenue");
        sheet.write(1, 0, "Jan");
        sheet.write(1, 1, 120.0);
        sheet.write(2, 0, "Feb");
        sheet.write(2, 1, 180.0);
        sheet.add_chart(
            Chart::new(ChartKind::Bar, (4, 3), (18, 12))
                .with_title("Monthly revenue")
                .with_x_axis_title("Month")
                .with_y_axis_title("Revenue")
                .with_legend(true)
                .with_data_labels(true)
                .with_series([Series::new("Data!$B$2:$B$3")
                    .with_name("Data!$B$1")
                    .with_categories("Data!$A$2:$A$3")]),
        );

        let bytes = workbook.to_xlsx();
        let envelope = parse_office_bytes(&bytes, "chart-fixture.xlsx")
            .expect("the generated xlsx fixture must parse");
        let payload = serde_json::to_value(envelope).expect("parse envelope must serialize");
        let chart = &payload["payload"]["data"]["sheets"][0]["charts"][0];

        assert_eq!(chart["kind"], "bar");
        assert_eq!(chart["title"], "Monthly revenue");
        assert_eq!(chart["legend"], true);
        assert_eq!(chart["dataLabels"], true);
        assert_eq!(chart["xAxisTitle"], "Month");
        assert_eq!(chart["yAxisTitle"], "Revenue");
        assert_eq!(chart["from"], serde_json::json!({ "row": 4, "col": 3 }));
        assert_eq!(chart["to"], serde_json::json!({ "row": 18, "col": 12 }));
        assert_eq!(chart["series"][0]["name"], "Data!$B$1");
        assert_eq!(chart["series"][0]["categories"], "Data!$A$2:$A$3");
        assert_eq!(chart["series"][0]["values"], "Data!$B$2:$B$3");
        assert!(chart["drawing"].is_object());
        assert_eq!(payload["diagnostics"]["stats"]["chartCount"], 1);
        assert!(
            payload["diagnostics"]["capabilities"]
                .as_array()
                .unwrap()
                .iter()
                .any(|capability| capability == "charts")
        );
    }

    #[test]
    fn xlsx_data_validation_rule_reaches_normalizer_contract_shape() {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_sheet("Data");
        sheet.add_data_validation(
            DataValidation::new((1, 0, 3, 0), DvKind::Whole, DvOp::Between, "2")
                .with_formula2("8")
                .with_allow_blank(false)
                .with_prompt("Enter quantity", "Use a whole number")
                .with_error("Invalid quantity", "Enter a value from 2 to 8"),
        );

        let bytes = workbook.to_xlsx();
        let envelope = parse_office_bytes(&bytes, "validation-fixture.xlsx")
            .expect("the generated xlsx fixture must parse");
        let payload = serde_json::to_value(envelope).expect("parse envelope must serialize");
        let validation = &payload["payload"]["data"]["sheets"][0]["dataValidations"][0];

        assert_eq!(validation["id"], "validation-1");
        assert_eq!(validation["type"], "whole");
        assert_eq!(validation["operator"], "between");
        assert_eq!(validation["formula1"], "2");
        assert_eq!(validation["formula2"], "8");
        assert_eq!(validation["allowBlank"], false);
        assert_eq!(validation["showInputMessage"], true);
        assert_eq!(validation["showErrorMessage"], true);
        assert_eq!(validation["promptTitle"], "Enter quantity");
        assert_eq!(validation["prompt"], "Use a whole number");
        assert_eq!(validation["errorTitle"], "Invalid quantity");
        assert_eq!(validation["error"], "Enter a value from 2 to 8");
        assert_eq!(
            validation["ranges"][0],
            serde_json::json!({ "startRow": 1, "startCol": 0, "endRow": 3, "endCol": 0 })
        );
        assert!(
            payload["diagnostics"]["capabilities"]
                .as_array()
                .unwrap()
                .iter()
                .any(|capability| capability == "dataValidations")
        );
    }

    #[test]
    fn xlsx_multi_range_list_validation_retains_dropdown_and_error_style() {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_sheet("Lists");
        sheet.add_data_validation(
            DataValidation::list((1, 1, 3, 1), "\"Red,Green\"")
                .with_prompt("Choose a color", "Select a listed value")
                .with_error("Invalid color", "Choose Red or Green"),
        );
        let bytes = add_xlsx_validation_attributes(&workbook.to_xlsx());

        let envelope = parse_office_bytes(&bytes, "validation-list-fixture.xlsx")
            .expect("the modified xlsx fixture must parse");
        let payload = serde_json::to_value(envelope).expect("parse envelope must serialize");
        let validations = payload["payload"]["data"]["sheets"][0]["dataValidations"]
            .as_array()
            .expect("the list validation must reach the payload");

        assert_eq!(validations.len(), 2);
        for validation in validations {
            assert_eq!(validation["type"], "list");
            assert_eq!(validation["formula1"], "\"Red,Green\"");
            assert_eq!(validation["showDropDown"], false);
            assert_eq!(validation["errorStyle"], "info");
            assert_eq!(validation["showInputMessage"], true);
            assert_eq!(validation["showErrorMessage"], true);
            assert_eq!(validation["promptTitle"], "Choose a color");
            assert_eq!(validation["errorTitle"], "Invalid color");
        }
        assert_eq!(validations[0]["ranges"][0]["startCol"], 1);
        assert_eq!(validations[0]["ranges"][0]["endRow"], 3);
        assert_eq!(validations[1]["ranges"][0]["startCol"], 3);
        assert_eq!(validations[1]["ranges"][0]["endRow"], 3);
    }

    #[test]
    fn xlsx_sparkline_extension_reaches_the_canonical_cell_payload() {
        let mut workbook = Workbook::new();
        workbook.add_sheet("Data");
        let bytes = add_xlsx_sparkline_extension(&workbook.to_xlsx());
        let envelope = parse_office_bytes(&bytes, "sparkline-fixture.xlsx")
            .expect("sparkline workbook parses");
        let payload = serde_json::to_value(envelope).expect("payload serializes");
        let cell = &payload["payload"]["data"]["sheets"][0]["cells"];
        let sparkline = cell
            .as_array()
            .unwrap()
            .iter()
            .find(|value| value["row"] == 0 && value["col"] == 5)
            .expect("blank sparkline target is included as a cell");
        assert_eq!(sparkline["sparkline"]["type"], "column");
        assert_eq!(sparkline["sparkline"]["sourceRange"], "'Data'!B1:E1");
        assert_eq!(sparkline["sparkline"]["color"], "#167A55");
        assert_eq!(sparkline["sparkline"]["negativeColor"], "#C43B3B");
        assert_eq!(sparkline["sparkline"]["highPointColor"], "#F0A000");
        assert_eq!(sparkline["sparkline"]["lowPointColor"], "#2B579A");
        assert_eq!(sparkline["sparkline"]["emptyCells"], "zero");
        assert_eq!(sparkline["sparkline"]["axis"], "custom");
        assert_eq!(sparkline["sparkline"]["min"], -5.0);
        assert_eq!(sparkline["sparkline"]["max"], 20.0);
        assert!(
            payload["diagnostics"]["capabilities"]
                .as_array()
                .unwrap()
                .iter()
                .any(|value| value == "sparklines")
        );
    }

    #[test]
    fn writer_conditional_format_xlsx_reopens_with_canonical_rules_and_styles() {
        let model = json!({
            "kind": "workbook", "name": "Conditional", "sheets": [{
                "id": "sheet-1", "name": "Scores", "cells": {},
                "conditionalFormats": [{
                    "id": "high-score", "type": "cellIs",
                    "ranges": [
                        { "startRow": 0, "startCol": 0, "endRow": 4, "endCol": 0 },
                        { "startRow": 0, "startCol": 2, "endRow": 4, "endCol": 2 }
                    ],
                    "operator": "between", "formula1": "80", "formula2": "100",
                    "style": { "fill": "#00AA55", "fontColor": "#FFFFFF", "bold": true },
                    "priority": 1, "stopIfTrue": true
                }]
            }]
        });
        let (bytes, warnings) = office_writer::export_xlsx_bytes(&model.to_string())
            .expect("writer exports conditional formatting");
        assert!(warnings.is_empty(), "{warnings:?}");
        let envelope = parse_office_bytes(&bytes, "conditional-format.xlsx")
            .expect("writer output with conditional formatting parses");
        let payload = serde_json::to_value(envelope).expect("parse envelope serializes");
        let sheet = &payload["payload"]["data"]["sheets"][0];
        let rule = &sheet["conditionalFormats"][0];
        assert_eq!(rule["id"], "high-score");
        assert_eq!(rule["type"], "cellIs");
        assert_eq!(rule["operator"], "between");
        assert_eq!(rule["formula1"], "80");
        assert_eq!(rule["formula2"], "100");
        assert_eq!(rule["priority"], 1);
        assert_eq!(rule["stopIfTrue"], true);
        assert_eq!(
            rule["style"],
            json!({ "fill": "#00AA55", "fontColor": "#FFFFFF", "bold": true })
        );
        assert_eq!(rule["ranges"].as_array().unwrap().len(), 2);
        assert!(
            payload["diagnostics"]["capabilities"]
                .as_array()
                .unwrap()
                .iter()
                .any(|value| value == "conditionalFormatting")
        );
    }

    #[test]
    fn writer_sparkline_xlsx_reopens_with_canonical_options() {
        let model = serde_json::json!({
            "kind": "workbook", "name": "Sparklines", "sheets": [{ "id": "sheet-1", "name": "Data", "cells": {
                "F1": { "id": "0:5", "row": 0, "col": 5, "value": null, "formula": null, "display": "", "sparkline": {
                    "type": "line", "sourceRange": "B1:E1", "color": "#167A55", "negativeColor": "#C43B3B",
                    "highPointColor": "#F0A000", "lowPointColor": "#2B579A", "emptyCells": "connect", "axis": "custom", "min": -5.0, "max": 20.0
                } }
            } }]
        });
        let (bytes, warnings) =
            office_writer::export_xlsx_bytes(&model.to_string()).expect("writer produces XLSX");
        assert!(warnings.is_empty(), "{warnings:?}");
        let envelope = parse_office_bytes(&bytes, "writer-sparkline.xlsx")
            .expect("writer XLSX reopens in parser");
        let payload = serde_json::to_value(envelope).expect("payload serializes");
        let cells = payload["payload"]["data"]["sheets"][0]["cells"]
            .as_array()
            .unwrap();
        let target = cells
            .iter()
            .find(|cell| cell["row"] == 0 && cell["col"] == 5)
            .expect("target sparkline cell is retained");
        assert_eq!(target["sparkline"]["type"], "line");
        assert_eq!(target["sparkline"]["sourceRange"], "B1:E1");
        assert_eq!(target["sparkline"]["emptyCells"], "connect");
        assert_eq!(target["sparkline"]["axis"], "custom");
        assert_eq!(target["sparkline"]["min"], -5.0);
        assert_eq!(target["sparkline"]["max"], 20.0);
        assert!(
            payload["diagnostics"]["capabilities"]
                .as_array()
                .unwrap()
                .iter()
                .any(|value| value == "sparklines")
        );
    }

    #[test]
    fn writer_xlsx_tables_reopen_with_stable_names_ranges_columns_and_options() {
        let model = serde_json::json!({
            "kind":"workbook","name":"Tables","sheets":[{"id":"sheet-1","name":"Data","cells":{}}],
            "tables":[{"id":"table-stable-id","name":"Orders","sheetId":"sheet-1","range":{"startRow":0,"startCol":0,"endRow":4,"endCol":1},"columns":[{"id":"c1","name":"Product"},{"id":"c2","name":"Amount"}],"showHeaderRow":true,"showTotalsRow":true,"styleName":"TableStyleMedium4"}]
        });
        let (bytes, warnings) =
            office_writer::export_xlsx_bytes(&model.to_string()).expect("writer emits table XLSX");
        assert!(warnings.is_empty(), "{warnings:?}");
        let envelope = parse_office_bytes(&bytes, "tables.xlsx").expect("table XLSX parses");
        let payload = serde_json::to_value(envelope).expect("payload serializes");
        let tables = payload["payload"]["data"]["tables"]
            .as_array()
            .expect("table definitions are present");
        assert_eq!(tables.len(), 1);
        assert_eq!(tables[0]["name"], "Orders");
        assert_eq!(tables[0]["sheetName"], "Data");
        assert_eq!(
            tables[0]["range"],
            json!({"startRow":0,"startCol":0,"endRow":4,"endCol":1})
        );
        assert_eq!(tables[0]["columns"][1]["name"], "Amount");
        assert_eq!(tables[0]["showTotalsRow"], true);
        assert_eq!(tables[0]["styleName"], "TableStyleMedium4");
    }

    #[test]
    fn writer_worksheet_visibility_reopens_numeric_and_legacy_hidden_states() {
        let workbook = serde_json::json!({
            "kind":"workbook","name":"Visibility","activeSheetId":"visible","sheets":[
                {"id":"visible","name":"Visible","metadata":{"hiddenState":0},"tabColor":"#3f83f8","cells":{"A1":{"value":0}}},
                {"id":"hidden","name":"Hidden","visible":false,"metadata":{"hiddenState":1},"cells":{"A1":{"value":1}}},
                {"id":"deep","name":"Very hidden","visible":false,"metadata":{"hiddenState":2},"cells":{"A1":{"value":2}}},
                {"id":"legacy","name":"Legacy","visible":false,"metadata":{"hiddenState":"veryHidden","nativeTabColor":{"indexed":"10","tint":"0.5"}},"cells":{"A1":{"value":3}}},
                {"id":"flag","name":"Boolean only","visible":false,"cells":{"A1":{"value":4}}}
            ]
        });
        let (bytes, warnings) = office_writer::export_xlsx_bytes(&workbook.to_string())
            .expect("worksheet visibility must be representable in XLSX");
        assert!(
            warnings.is_empty(),
            "visibility cases are native: {warnings:?}"
        );
        let reopened = parse_office_bytes(&bytes, "visibility.xlsx")
            .expect("visible and hidden worksheets reopen");
        let payload =
            serde_json::to_value(reopened).expect("worksheet visibility payload serializes");
        let sheets = payload["payload"]["data"]["sheets"]
            .as_array()
            .expect("worksheet output");
        assert_eq!(sheets.len(), 5, "both hidden states retain the worksheet");
        for (sheet, expected) in
            sheets
                .iter()
                .zip(["visible", "hidden", "veryhidden", "veryhidden", "hidden"])
        {
            let state = sheet["visible"].as_str().expect("native visibility string");
            assert!(
                state.eq_ignore_ascii_case(expected),
                "{} reopened as {state}",
                sheet["name"]
            );
        }
        assert_eq!(sheets[0]["tabColor"], "#3F83F8");
        assert_eq!(sheets[0]["nativeTabColor"]["rgb"], "FF3F83F8");
        assert_eq!(sheets[3]["tabColor"], "#FF8080");
        assert_eq!(sheets[3]["nativeTabColor"]["indexed"], "10");
        assert!(
            sheets[4]["tabColor"].is_null(),
            "no tab color is not an explicit black tab"
        );
    }

    #[test]
    fn writer_pivot_chart_xlsx_reopens_with_canonical_pivot_model_and_link() {
        let model = serde_json::json!({
            "kind":"workbook", "name":"Pivot", "sheets":[
                {"id":"data","name":"Data","cells":{
                    "A1":{"value":"Region"},"B1":{"value":"Sales"},
                    "A2":{"value":"East"},"B2":{"value":10},
                    "A3":{"value":"West"},"B3":{"value":20}
                }},
                {"id":"pivot","name":"Pivot View","cells":{
                    "A1":{"value":"Region"},"B1":{"value":"Sales"},
                    "A2":{"value":"East"},"B2":{"value":10},
                    "A3":{"value":"West"},"B3":{"value":20}
                }}
            ],
            "pivotTables":[{"id":"pivot-source-id",
                "source":{"unitId":"workbook","subUnitId":"data","sheetName":"Data","range":{"startRow":0,"startCol":0,"endRow":2,"endCol":1}},
                "anchor":{"unitId":"workbook","subUnitId":"pivot","row":0,"col":0},
                "outputRange":{"startRow":0,"startCol":0,"endRow":2,"endCol":1},
                "fields":[{"id":"0","sourceColumn":0,"name":"Region","area":"row","position":0},{"id":"1","sourceColumn":1,"name":"Sales","area":"value","position":0,"aggregation":"sum","displayName":"Revenue"}],
                "options":{"repeatRowLabels":true,"showRowGrandTotal":true,"showColGrandTotal":true,"showRowSubtotals":true,"showColSubtotals":true,"valuePosition":"column"},"revision":1
            }],
            "charts":[{"id":"chart-1","sheetId":"pivot","type":"bar","source":{"range":{"startRow":0,"startCol":0,"endRow":2,"endCol":1},"orientation":"columns"},"position":{"x":20,"y":20},"size":{"width":400,"height":240},"categoryField":0,"valueFields":[1],"pivotTableId":"pivot-source-id","legend":{"visible":true,"position":"bottom"},"xAxis":{"scaleType":"linear"},"yAxis":{"scaleType":"linear"}}]
        });
        let (bytes, warnings) = office_writer::export_xlsx_bytes(&model.to_string())
            .expect("writer exports pivot parts");
        assert!(warnings.is_empty(), "{warnings:?}");
        let envelope = parse_office_bytes(&bytes, "pivot.xlsx").expect("writer pivot XLSX reopens");
        let payload = serde_json::to_value(envelope).expect("parse payload serializes");
        let pivots = payload["payload"]["data"]["pivotTables"]
            .as_array()
            .expect("pivot models are restored");
        assert_eq!(
            pivots.len(),
            1,
            "pivot warnings: {}",
            payload["diagnostics"]["warnings"]
        );
        let pivot = &pivots[0];
        assert_eq!(pivot["source"]["sheetName"], "Data");
        assert_eq!(
            pivot["source"]["range"],
            serde_json::json!({"startRow":0,"startCol":0,"endRow":2,"endCol":1})
        );
        assert_eq!(pivot["anchor"]["subUnitId"], "Pivot View");
        assert_eq!(pivot["outputRange"]["endCol"], 1);
        assert_eq!(pivot["fields"][0]["area"], "row");
        assert_eq!(pivot["fields"][1]["aggregation"], "sum");
        let chart = &payload["payload"]["data"]["sheets"][1]["charts"][0];
        assert_eq!(chart["pivotTableId"], pivot["id"], "chart payload: {chart}");
    }

    #[test]
    fn writer_scatter_chart_xlsx_reopens_with_independent_x_fields_and_log_axes() {
        let model = serde_json::json!({
            "kind": "workbook", "name": "Scatter", "sheets": [{ "id": "data", "name": "Data", "cells": {
                "A1": { "value": "Shared X" }, "B1": { "value": "First Y" }, "C1": { "value": "Other X" }, "D1": { "value": "Second Y" },
                "A2": { "value": 1 }, "B2": { "value": 10 }, "C2": { "value": 5 }, "D2": { "value": 30 },
                "A3": { "value": 2 }, "B3": { "value": 20 }, "C3": { "value": 9 }, "D3": { "value": 40 }
            }}], "charts": [{
                "id": "scatter-1", "sheetId": "data", "type": "scatter",
                "source": { "range": { "startRow": 0, "startCol": 0, "endRow": 2, "endCol": 3 }, "orientation": "columns" },
                "position": { "x": 20, "y": 20 }, "size": { "width": 400, "height": 240 },
                "categoryField": 0, "valueFields": [1, 3], "seriesToCategory": { "3": [2] },
                "xAxis": { "scaleType": "log", "logBase": 2 }, "yAxis": { "scaleType": "linear" }
            }]
        });
        let (bytes, warnings) =
            office_writer::export_xlsx_bytes(&model.to_string()).expect("scatter chart exports");
        assert!(warnings.is_empty(), "{warnings:?}");
        let envelope = parse_office_bytes(&bytes, "scatter.xlsx").expect("scatter chart reopens");
        let payload = serde_json::to_value(envelope).expect("parse payload serializes");
        let chart = &payload["payload"]["data"]["sheets"][0]["charts"][0];
        assert_eq!(chart["kind"], "scatter");
        assert_eq!(chart["series"][0]["categories"], "'Data'!$A$2:$A$3");
        assert_eq!(chart["series"][1]["categories"], "'Data'!$C$2:$C$3");
        assert_eq!(chart["series"][1]["values"], "'Data'!$D$2:$D$3");
        assert_eq!(chart["xAxis"]["scaleType"], "log");
        assert_eq!(chart["xAxis"]["logBase"], 2.0);
        assert_eq!(chart["yAxis"]["scaleType"], "linear");
    }

    #[test]
    fn writer_radar_chart_xlsx_reopens_with_series_layout_axes_and_legend() {
        let model = serde_json::json!({
            "kind": "workbook", "name": "Radar", "sheets": [{"id": "data", "name": "Team's Survey", "cells": {
                "A1": {"value": "Metric"}, "B1": {"value": "Team A"}, "C1": {"value": "Team B"},
                "A2": {"value": "Quality"}, "B2": {"value": 8}, "C2": {"value": 7},
                "A3": {"value": "Speed"}, "B3": {"value": 9}, "C3": {"value": 6},
                "A4": {"value": "Cost"}, "B4": {"value": 3}, "C4": {"value": 5}
            }}], "charts": [{
                "id": "radar-1", "sheetId": "data", "type": "radar",
                "source": {"range": {"startRow": 0, "startCol": 0, "endRow": 3, "endCol": 2}, "orientation": "columns"},
                "position": {"x": 24, "y": 48}, "size": {"width": 480, "height": 320},
                "title": "Team scores", "legend": {"visible": true, "position": "right"},
                "categoryField": 0, "valueFields": [1, 2],
                "xAxis": {"title": "Metrics", "scaleType": "linear"},
                "yAxis": {"title": "Score", "scaleType": "linear"}
            }]
        });
        let (bytes, warnings) =
            office_writer::export_xlsx_bytes(&model.to_string()).expect("radar chart exports");
        assert!(warnings.is_empty(), "{warnings:?}");
        let envelope = parse_office_bytes(&bytes, "radar.xlsx").expect("radar chart reopens");
        let payload = serde_json::to_value(envelope).expect("parse payload serializes");
        let chart = &payload["payload"]["data"]["sheets"][0]["charts"][0];
        assert_eq!(chart["kind"], "radar");
        assert_eq!(chart["title"], "Team scores");
        assert_eq!(chart["series"].as_array().unwrap().len(), 2);
        assert_eq!(
            chart["series"][0]["categories"],
            "'Team''s Survey'!$A$2:$A$4"
        );
        assert_eq!(chart["series"][0]["values"], "'Team''s Survey'!$B$2:$B$4");
        assert_eq!(
            chart["series"][1]["categories"],
            "'Team''s Survey'!$A$2:$A$4"
        );
        assert_eq!(chart["series"][1]["values"], "'Team''s Survey'!$C$2:$C$4");
        assert_eq!(chart["drawing"]["behavior"], "absolute");
        assert_eq!(chart["drawing"]["fromOffsetEmu"], json!([228_600, 457_200]));
        assert_eq!(
            chart["drawing"]["absoluteSizeEmu"],
            json!([4_572_000, 3_048_000])
        );
        assert_eq!(chart["xAxisTitle"], "Metrics");
        assert_eq!(chart["yAxisTitle"], "Score");
        assert_eq!(chart["xAxis"]["scaleType"], "linear");
        assert_eq!(chart["yAxis"]["scaleType"], "linear");
        assert_eq!(chart["legend"], true);
        assert_eq!(chart["legendPosition"], "right");
    }

    fn add_xlsx_validation_attributes(bytes: &[u8]) -> Vec<u8> {
        let mut archive = ZipArchive::new(std::io::Cursor::new(bytes)).expect("valid XLSX ZIP");
        let mut output = ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index).expect("XLSX package entry");
            let name = entry.name().unwrap().into_owned();
            let mut contents = Vec::new();
            entry
                .read_to_end(&mut contents)
                .expect("XLSX package entry contents");
            if name == "xl/worksheets/sheet1.xml" {
                let xml = String::from_utf8(contents).expect("worksheet XML is UTF-8");
                let start = xml
                    .find("<dataValidation ")
                    .expect("worksheet contains a validation element");
                let end = start + xml[start..].find('>').expect("validation element tag") + 1;
                let mut tag = xml[start..end].to_owned();
                tag = tag.replace("B2:B4", "B2:B4 D2:D4");
                tag.insert_str(
                    tag.len() - 1,
                    " showDropDown=\"1\" errorStyle=\"information\"",
                );
                let mut modified = xml;
                modified.replace_range(start..end, &tag);
                contents = modified.into_bytes();
            }
            output
                .start_file(name, SimpleFileOptions::default())
                .expect("write XLSX package entry");
            output
                .write_all(&contents)
                .expect("write XLSX package contents");
        }
        output.finish().expect("finish XLSX ZIP").into_inner()
    }

    fn add_xlsx_sparkline_extension(bytes: &[u8]) -> Vec<u8> {
        let mut archive = ZipArchive::new(std::io::Cursor::new(bytes)).expect("valid XLSX ZIP");
        let mut output = ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for index in 0..archive.len() {
            let mut entry = archive.by_index(index).expect("XLSX package entry");
            let name = entry.name().unwrap().into_owned();
            let mut contents = Vec::new();
            entry
                .read_to_end(&mut contents)
                .expect("XLSX package entry contents");
            if name == "xl/worksheets/sheet1.xml" {
                let mut xml = String::from_utf8(contents).expect("worksheet XML is UTF-8");
                let ext = "<extLst><ext uri=\"{05C60535-1F16-4fd2-B633-F4F36F0B64E0}\"><x14:sparklineGroups xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:sparklineGroup type=\"column\" displayEmptyCellsAs=\"zero\" minAxisType=\"custom\" maxAxisType=\"custom\" manualMin=\"-5\" manualMax=\"20\" negative=\"1\" high=\"1\" low=\"1\"><x14:colorSeries rgb=\"FF167A55\"/><x14:colorNegative rgb=\"FFC43B3B\"/><x14:colorHigh rgb=\"FFF0A000\"/><x14:colorLow rgb=\"FF2B579A\"/><x14:sparklines><x14:sparkline><xm:f>'Data'!B1:E1</xm:f><xm:sqref>F1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>";
                xml.insert_str(xml.rfind("</worksheet>").expect("worksheet close"), ext);
                contents = xml.into_bytes();
            }
            output
                .start_file(name, SimpleFileOptions::default())
                .expect("write XLSX package entry");
            output
                .write_all(&contents)
                .expect("write XLSX package contents");
        }
        output.finish().expect("finish XLSX ZIP").into_inner()
    }

    #[test]
    fn chart_payload_retains_unsupported_constructs_as_structured_diagnostics() {
        let mut metadata = rxls::DrawingMetadata::default();
        metadata.kind = rxls::DrawingObjectKind::Chart;
        metadata.chart_unsupported_reasons = vec![rxls::ChartUnsupportedReason::Combo];
        metadata.from_cell = Some((1, 2));
        metadata.absolute_size_emu = Some((914_400, 457_200));
        let chart = Chart::new(ChartKind::Bar, (1, 2), (8, 8));
        let payload = super::chart_payload(0, &chart, &[metadata]);
        let json: Value = serde_json::to_value(payload).expect("chart payload must serialize");

        assert_eq!(json["drawing"]["chartUnsupportedReasons"][0], "combo");
        assert_eq!(
            json["drawing"]["fromCell"],
            serde_json::json!({ "row": 1, "col": 2 })
        );
        assert_eq!(
            json["drawing"]["absoluteSizeEmu"],
            serde_json::json!([914_400, 457_200])
        );
    }
}
