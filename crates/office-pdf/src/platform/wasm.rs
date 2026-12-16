use js_sys::{Array, Reflect, Uint8Array};
use office_wasm_bridge::{
    self as bridge, BoundaryCopyStats, BridgeError, RetainedBuffer, TaskControl, TaskKind,
};
use pdf_oxide::PdfDocument;
use pdf_oxide::fonts::bundled;
use serde::{Deserialize, Serialize};
use std::cell::RefCell;
use std::collections::BTreeSet;
use wasm_bindgen::prelude::wasm_bindgen;
use wasm_bindgen::{JsCast, JsValue};
use zeroize::Zeroizing;

use crate::annotations::annotation::PdfNativeAnnotation;
use crate::content::content_images::{self, PdfContentImageAssetSpec, PdfContentImageFormat};
use crate::content::content_objects::{self, PdfNativeContentObject};
use crate::content::ocr::{self, PdfOcrPage};
use crate::content::search::{PdfSearch, PdfSearchOutcome, PdfSearchPage};
use crate::content::structured_layout::{self, PdfContentAutoFitRequest, PdfContentRecordLayout};
use crate::content::text_edit::{self, PageTextEditRequest, PageTextEditResult};
use crate::content::text_layer::{self, PdfTextSpan};
use crate::document::document_info::{self, PdfDocumentInfo};
use crate::document::merge;
use crate::document::page_boxes::{self, PdfPageFrameEdit};
use crate::document::page_copy;
use crate::document::page_tree::{self, PdfError, PdfImageInputs, PdfPageGeometry, PdfPageSpec};
use crate::export::docx::PdfDocxExtract;
use crate::export::download::{
    self, PdfImageArchive, PdfImageDownloadFormat, PdfImageDownloadOptions, PdfImageDownloadPage,
    PdfTextDownload,
};
use crate::export::pdfa::{PdfArchiveDownload, PdfArchiveTags};
use crate::export::rtf::PdfRtfDownload;
use crate::forms::form::PdfNativeFormField;
use crate::forms::form_action::PdfNativeFormSubmission;
use crate::forms::form_design::{self, PdfFormDesignPlan};
use crate::navigation::links::PdfNativeLink;
use crate::navigation::outline::{self, PdfOutlineItem};
use crate::navigation::outline_edit::PdfOutlineEdit;
use crate::rendering::render;
use crate::security::protection::{self, PdfAccess, PdfPermissionSettings, UnlockedPdf};
use crate::security::redaction::{self, PdfRedactionPage};
use crate::security::sanitize::{self, PdfMetadataPatch, PdfSanitizeOptions};
use crate::security::signatures::{self, PdfSignatureRecord};

/// Workers have no system font directories. Register the writer's bundled
/// faces before pdf_oxide caches its first font database for this instance.
#[wasm_bindgen(start)]
pub fn register_render_fonts() {
    fontdb::register_wasm_fonts(&[bundled::DEJAVU_SANS, bundled::DEJAVU_SANS_BOLD]);
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct InspectedPage<'a> {
    width: f64,
    height: f64,
    rotation: i32,
    #[serde(skip_serializing_if = "Option::is_none")]
    element_stack: Option<&'a str>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeResult<'a> {
    context: &'a TaskControl,
    pages: Option<&'a [InspectedPage<'a>]>,
    information: Option<&'a PdfDocumentInfo>,
    outline: Option<&'a [PdfOutlineItem]>,
    links: Option<&'a [PdfNativeLink]>,
    annotations: Option<&'a [PdfNativeAnnotation]>,
    fields: Option<&'a [PdfNativeFormField]>,
    form_submission: Option<&'a PdfNativeFormSubmission>,
    content_objects: Option<&'a [PdfNativeContentObject]>,
    transfer: &'a BoundaryCopyStats,
}

fn pdf_error(error: PdfError) -> JsValue {
    let code = match &error {
        PdfError::Invalid(_) | PdfError::Native(_) | PdfError::Render(_) => "PDF_INVALID",
        PdfError::Protected => "PDF_PROTECTED",
        PdfError::PasswordRequired => "PDF_PASSWORD_REQUIRED",
        PdfError::PasswordIncorrect => "PDF_PASSWORD_INCORRECT",
        PdfError::PermissionDenied => "PDF_PERMISSION_DENIED",
        PdfError::Signed => "PDF_SIGNED",
        PdfError::Limit => "WASM_MEMORY_LIMIT",
    };
    bridge::error_to_js(BridgeError::new(code, error.to_string()))
}

fn validate_control(control: JsValue, kind: TaskKind) -> Result<TaskControl, JsValue> {
    let context: TaskControl = bridge::from_control(control)?;
    context.validate(kind).map_err(bridge::error_to_js)?;
    Ok(context)
}

fn input_limit(context: &TaskControl) -> u32 {
    context
        .budget
        .max_input_bytes
        .min(context.budget.max_working_bytes / 6)
}

#[derive(Default)]
struct ImageBuffers {
    assets: Vec<PdfContentImageAssetSpec>,
    bytes: Option<RetainedBuffer<u8>>,
}

impl ImageBuffers {
    fn copy_in(
        bytes: Option<Uint8Array>,
        manifest: JsValue,
        maximum: u32,
        stats: &mut BoundaryCopyStats,
    ) -> Result<Self, JsValue> {
        let Some(bytes) = bytes else {
            if manifest.is_undefined() || manifest.is_null() {
                return Ok(Self::default());
            }
            return Err(pdf_error(PdfError::Invalid("Missing PDF image resources")));
        };
        let assets: Vec<PdfContentImageAssetSpec> = bridge::from_control(manifest)?;
        if assets.is_empty() || assets.len() > 8192 {
            return Err(pdf_error(PdfError::Invalid("Invalid PDF image manifest")));
        }
        let bytes = bridge::copy_bytes_in(&bytes, maximum.min(16 * 1024 * 1024), stats)?;
        stats.control_dto_conversions += 1;
        Ok(Self {
            assets,
            bytes: Some(bytes),
        })
    }

    fn as_inputs(&self) -> PdfImageInputs<'_> {
        PdfImageInputs {
            assets: &self.assets,
            bytes: self.bytes.as_ref().map_or(&[], |bytes| bytes.as_slice()),
        }
    }

    fn len(&self) -> usize {
        self.bytes
            .as_ref()
            .map_or(0, |bytes| bytes.as_slice().len())
    }
}

fn remaining_input(context: &TaskControl, source: Option<&Uint8Array>) -> Result<u32, JsValue> {
    input_limit(context)
        .checked_sub(source.map_or(0, Uint8Array::length))
        .ok_or_else(|| pdf_error(PdfError::Limit))
}

fn copy_password(
    input: Option<Uint8Array>,
    stats: &mut BoundaryCopyStats,
) -> Result<Option<Zeroizing<Vec<u8>>>, JsValue> {
    input
        .map(|bytes| {
            let input =
                bridge::copy_bytes_in(&bytes, protection::MAX_PASSWORD_BYTES as u32, stats)?;
            Ok(Zeroizing::new(input.into_vec()))
        })
        .transpose()
}

fn password_text(password: &[u8]) -> Result<&str, JsValue> {
    std::str::from_utf8(password)
        .map_err(|_| pdf_error(PdfError::Invalid("Invalid PDF password encoding")))
}

fn processing_input(
    source: Option<RetainedBuffer<u8>>,
    password: Option<Zeroizing<Vec<u8>>>,
    working_bytes: usize,
    access: PdfAccess,
    plan: Option<&[PdfPageSpec]>,
) -> Result<Option<UnlockedPdf>, JsValue> {
    source
        .map(|source| {
            if let Some(password) = password {
                protection::unlock_pdf(
                    source.into_vec(),
                    password_text(&password)?,
                    working_bytes,
                    access,
                    plan,
                )
                .map_err(pdf_error)
            } else {
                Ok(UnlockedPdf {
                    bytes: source.into_vec(),
                    protection: None,
                    original: None,
                })
            }
        })
        .transpose()
}

fn preserve_protection(
    output: Vec<u8>,
    input: Option<UnlockedPdf>,
    working: usize,
    limit: usize,
) -> Result<Vec<u8>, JsValue> {
    let Some(UnlockedPdf {
        bytes,
        protection,
        original,
    }) = input
    else {
        return Ok(output);
    };
    if let Some(original) = original
        && output == bytes
    {
        if original.len() > limit {
            return Err(pdf_error(PdfError::Limit));
        }
        return Ok(original);
    }
    drop(bytes);
    protection::restore_pdf_protection(output, protection.as_ref(), working, limit)
        .map_err(pdf_error)
}

#[wasm_bindgen]
pub async fn inspect_native_pdf(
    control: JsValue,
    source: Uint8Array,
    password: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Parse)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 2,
        ..Default::default()
    };
    let source = bridge::copy_bytes_in(&source, input_limit(&context), &mut stats)?;
    let password = copy_password(password, &mut stats)?;
    bridge::yield_to_browser().await?;
    let inspection = document_info::inspect_pdf_document_with_password(
        source.as_slice(),
        password
            .as_deref()
            .map(|password| password_text(password))
            .transpose()?,
        context.budget.max_working_bytes as usize,
    )
    .map_err(pdf_error)?;
    let pages: Vec<_> = inspection.pages.iter().zip(&inspection.element_stacks)
        .map(|(PdfPageGeometry { width, height, rotation, .. }, stack)| InspectedPage {
            width: *width, height: *height, rotation: *rotation, element_stack: stack.as_deref(),
        }).collect();
    bridge::to_control(&NativeResult {
        context: &context,
        pages: Some(&pages),
        information: Some(&inspection.information),
        outline: Some(&inspection.outline),
        links: Some(&inspection.links),
        annotations: Some(&inspection.annotations),
        fields: Some(&inspection.fields),
        form_submission: Some(&inspection.form_submission),
        content_objects: Some(&inspection.content_objects),
        transfer: &stats,
    })
}

#[wasm_bindgen]
pub async fn inspect_native_pdf_signatures(
    control: JsValue,
    source: Uint8Array,
    password: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    signature_inspection(control, source, password, false, None).await
}

#[wasm_bindgen]
pub async fn inspect_native_pdf_signature_paths(
    control: JsValue,
    source: Uint8Array,
    password: Option<Uint8Array>,
    supplemental: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    signature_inspection(control, source, password, true, supplemental).await
}

async fn signature_inspection(
    control: JsValue,
    source: Uint8Array,
    password: Option<Uint8Array>,
    include_paths: bool,
    supplemental: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    #[derive(Serialize)]
    struct SignatureResult<'a> {
        context: &'a TaskControl,
        signatures: &'a [PdfSignatureRecord],
        transfer: &'a BoundaryCopyStats,
    }

    let context = validate_control(control, TaskKind::Parse)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 2,
        ..Default::default()
    };
    let limit = remaining_input(&context, Some(&source))?
        .min(office_io_common::opc_signature_certificate::CERTIFICATE_BYTE_LIMIT as u32);
    let supplemental = supplemental
        .map(|bytes| bridge::copy_bytes_in(&bytes, limit, &mut stats))
        .transpose()?;
    let source = bridge::copy_bytes_in(&source, input_limit(&context), &mut stats)?;
    let password = copy_password(password, &mut stats)?;
    bridge::yield_to_browser().await?;
    let result = signatures::inspect_pdf_signature_paths(
        source.as_slice(),
        password
            .as_deref()
            .map(|password| password_text(password))
            .transpose()?,
        context.budget.max_working_bytes as usize,
        context.budget.max_output_bytes as usize,
        include_paths,
        supplemental.as_ref().map(|bytes| bytes.as_slice()),
    )
    .map_err(pdf_error)?;
    let bytes = if result.bytes.is_empty() {
        None
    } else {
        Some(bridge::copy_bytes_out(&result.bytes, &mut stats)?)
    };
    let value = bridge::to_control(&SignatureResult {
        context: &context,
        signatures: &result.signatures,
        transfer: &stats,
    })?;
    if let Some(bytes) = bytes {
        Reflect::set(&value, &JsValue::from_str("bytes"), bytes.as_ref())?;
    }
    Ok(value)
}

#[wasm_bindgen]
pub async fn write_native_pdf(
    control: JsValue,
    source: Option<Uint8Array>,
    plan: JsValue,
    images: Option<Uint8Array>,
    manifest: JsValue,
    password: Option<Uint8Array>,
    extraction: Option<bool>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Export)?;
    let plan: Vec<PdfPageSpec> = bridge::from_control(plan)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    let maximum = remaining_input(&context, source.as_ref())?;
    let images = ImageBuffers::copy_in(images, manifest, maximum, &mut stats)?;
    let source = source
        .map(|bytes| bridge::copy_bytes_in(&bytes, input_limit(&context), &mut stats))
        .transpose()?;
    let password = copy_password(password, &mut stats)?;
    bridge::yield_to_browser().await?;
    let working = context.budget.max_working_bytes as usize;
    let output_limit = context.budget.max_output_bytes as usize;
    let access = if extraction == Some(true) {
        PdfAccess::Export
    } else {
        PdfAccess::Save
    };
    let source = processing_input(source, password, working, access, Some(&plan))?;
    let output = page_tree::write_pdf_with_images(
        source.as_ref().map(|source| source.bytes.as_slice()),
        &plan,
        images.as_inputs(),
        working,
        output_limit,
    )
    .map_err(pdf_error)?;
    let output = preserve_protection(output, source, working, output_limit)?;
    let bytes = bridge::copy_bytes_out(&output, &mut stats)?;
    let result = bridge::to_control(&NativeResult {
        context: &context,
        pages: None,
        information: None,
        outline: None,
        links: None,
        annotations: None,
        fields: None,
        form_submission: None,
        content_objects: None,
        transfer: &stats,
    })?;
    Reflect::set(&result, &JsValue::from_str("bytes"), bytes.as_ref())?;
    Ok(result)
}

#[derive(Deserialize)]
#[serde(tag = "type", rename_all = "camelCase", deny_unknown_fields)]
enum PdfNativeTransform {
    PrepareSignature,
    Sanitize {
        flags: PdfSanitizeOptions,
    },
    Frame {
        edit: PdfPageFrameEdit,
    },
    Metadata {
        patch: PdfMetadataPatch,
    },
    FormDesign {
        design: PdfFormDesignPlan,
    },
    Outline {
        edits: Vec<PdfOutlineEdit>,
    },
    Redact {
        pages: Vec<PdfRedactionPage>,
    },
    Ocr {
        pages: Vec<PdfOcrPage>,
    },
    Protection {
        permissions: PdfPermissionSettings,
        remove: bool,
    },
}

#[derive(Serialize)]
struct TransformedPdf<'a> {
    context: &'a TaskControl,
    transfer: &'a BoundaryCopyStats,
}

#[wasm_bindgen]
pub async fn transform_native_pdf(
    control: JsValue,
    source: Option<Uint8Array>,
    plan: JsValue,
    operation: JsValue,
    images: Option<Uint8Array>,
    manifest: JsValue,
    password: Option<Uint8Array>,
    opening_credential: Option<Uint8Array>,
    owner_credential: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Export)?;
    let plan: Vec<PdfPageSpec> = bridge::from_control(plan)?;
    let operation: PdfNativeTransform = bridge::from_control(operation)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 4,
        ..Default::default()
    };
    let maximum = remaining_input(&context, source.as_ref())?;
    let images = ImageBuffers::copy_in(images, manifest, maximum, &mut stats)?;
    let source = source
        .map(|input| bridge::copy_bytes_in(&input, input_limit(&context), &mut stats))
        .transpose()?;
    let password = copy_password(password, &mut stats)?;
    let opening_credential = copy_password(opening_credential, &mut stats)?;
    let owner_credential = copy_password(owner_credential, &mut stats)?;
    bridge::yield_to_browser().await?;
    let working = context.budget.max_working_bytes as usize;
    let output_limit = context.budget.max_output_bytes as usize;
    let access = match operation {
        PdfNativeTransform::Sanitize { .. } => PdfAccess::Copy,
        PdfNativeTransform::Protection { .. } => PdfAccess::Owner,
        PdfNativeTransform::Outline { .. } => PdfAccess::Assemble,
        PdfNativeTransform::Redact { ref pages }
            if pages.iter().any(|page| page.remove_covered_annotations) => {
                PdfAccess::EditAndAnnotate
            }
        _ => PdfAccess::Edit,
    };
    let source = processing_input(source, password, working, access, Some(&plan))?;
    let base = page_tree::write_pdf_with_images(
        source.as_ref().map(|input| input.bytes.as_slice()),
        &plan,
        images.as_inputs(),
        working,
        working / 6,
    )
    .map_err(pdf_error)?;
    drop(images);
    let changing_protection = matches!(operation, PdfNativeTransform::Protection { .. });
    let mut signature_start = None;
    let output = match operation {
        PdfNativeTransform::PrepareSignature => {
            if source.as_ref().is_some_and(|input| input.protection.is_some()) {
                return Err(pdf_error(PdfError::Protected));
            }
            crate::security::signing::prepare(&base, working, output_limit).map(|(bytes, start)| {
                signature_start = Some(start);
                bytes
            })
        }
        PdfNativeTransform::Sanitize { flags } => {
            sanitize::sanitize_pdf(&base, flags, working, output_limit)
        }
        PdfNativeTransform::Frame { edit } => {
            page_boxes::edit_pdf_page_frame(&base, &edit, working, output_limit)
        }
        PdfNativeTransform::Metadata { patch } => {
            sanitize::edit_pdf_metadata(&base, &patch, working, output_limit)
        }
        PdfNativeTransform::FormDesign { design } => {
            form_design::edit_pdf_form_design(&base, &design, working, output_limit)
        }
        PdfNativeTransform::Outline { edits } => {
            outline::edit_pdf_outline(&base, &edits, working, output_limit)
        }
        PdfNativeTransform::Redact { pages } => {
            redaction::redact_pdf(&base, &pages, working, output_limit)
        }
        PdfNativeTransform::Ocr { pages } => {
            ocr::apply_pdf_ocr(&base, &pages, working, output_limit)
        }
        PdfNativeTransform::Protection {
            permissions,
            remove,
        } => {
            let document = page_tree::load_pdf(&base, working).map_err(pdf_error)?;
            if page_tree::has_signatures(&document) {
                return Err(pdf_error(PdfError::Signed));
            }
            drop(document);
            if remove {
                if source
                    .as_ref()
                    .is_none_or(|source| source.protection.is_none())
                {
                    return Err(pdf_error(PdfError::Invalid(
                        "PDF does not have a security handler",
                    )));
                }
                if base.len() > output_limit {
                    return Err(pdf_error(PdfError::Limit));
                }
                Ok(base)
            } else {
                let opening = opening_credential
                    .as_deref()
                    .map(|bytes| password_text(bytes))
                    .transpose()?
                    .unwrap_or("");
                let owner = owner_credential
                    .as_deref()
                    .map(|bytes| password_text(bytes))
                    .transpose()?
                    .unwrap_or("");
                protection::protect_pdf(base, opening, owner, permissions, working, output_limit)
            }
        }
    }
    .map_err(pdf_error)?;
    let output = if changing_protection {
        output
    } else {
        preserve_protection(output, source, working, output_limit)?
    };
    let bytes = bridge::copy_bytes_out(&output, &mut stats)?;
    let result = bridge::to_control(&TransformedPdf {
        context: &context,
        transfer: &stats,
    })?;
    if let Some(start) = signature_start {
        Reflect::set(&result, &JsValue::from_str("signatureStart"), &JsValue::from_f64(start as f64))?;
    }
    Reflect::set(&result, &JsValue::from_str("bytes"), bytes.as_ref())?;
    Ok(result)
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
enum PdfDownloadFormat {
    Txt,
    Rtf,
    Docx,
    Pdfa,
    Png,
    Jpg,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct DownloadPage {
    source_index: usize,
    page_number: usize,
    width: f64,
    height: f64,
    rotation: i32,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct DownloadRequest {
    archive_tags: Option<PdfArchiveTags>,
    format: PdfDownloadFormat,
    pages: Vec<DownloadPage>,
    dpi: u32,
    include_annotations: bool,
    quality: Option<u8>,
    title: Option<String>,
}

#[wasm_bindgen]
pub async fn download_native_pdf(
    control: JsValue,
    source: Option<Uint8Array>,
    plan: JsValue,
    output: JsValue,
    images: Option<Uint8Array>,
    manifest: JsValue,
    password: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Export)?;
    let plan: Vec<PdfPageSpec> = bridge::from_control(plan)?;
    let request: DownloadRequest = bridge::from_control(output)?;
    if request.archive_tags.as_ref().is_some_and(|tags| {
        !matches!(&request.format, PdfDownloadFormat::Pdfa) || tags.descriptions.len() != request.pages.len()
    }) {
        return Err(pdf_error(PdfError::Invalid("Invalid tagged PDF archive request")));
    }
    if request.pages.is_empty() || request.pages.len() > plan.len() || plan.len() > 4_000 {
        return Err(pdf_error(PdfError::Invalid(
            "Invalid PDF download page selection",
        )));
    }
    let mut selected = BTreeSet::new();
    for page in &request.pages {
        if !selected.insert(page.source_index)
            || page.source_index.checked_add(1) != Some(page.page_number)
            || plan.get(page.source_index).is_none_or(|source| {
                source.width != page.width
                    || source.height != page.height
                    || source.rotation != page.rotation
            })
        {
            return Err(pdf_error(PdfError::Invalid(
                "PDF download geometry does not match the page plan",
            )));
        }
    }
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 4,
        ..Default::default()
    };
    let maximum = remaining_input(&context, source.as_ref())?;
    let images = ImageBuffers::copy_in(images, manifest, maximum, &mut stats)?;
    let source = source
        .map(|input| bridge::copy_bytes_in(&input, input_limit(&context), &mut stats))
        .transpose()?;
    let password = copy_password(password, &mut stats)?;
    bridge::yield_to_browser().await?;
    let working = context.budget.max_working_bytes as usize;
    let output_limit = context.budget.max_output_bytes as usize;
    let source = processing_input(source, password, working, PdfAccess::Copy, Some(&plan))?;
    let base = page_tree::write_pdf_with_images(
        source.as_ref().map(|input| input.bytes.as_slice()),
        &plan,
        images.as_inputs(),
        working,
        working / 6,
    )
    .map_err(pdf_error)?;
    drop(source);
    drop(images);
    let output = match request.format {
        PdfDownloadFormat::Txt => {
            let mut download =
                PdfTextDownload::new(base, working, output_limit).map_err(pdf_error)?;
            for page in request.pages {
                download
                    .append_page(PdfSearchPage::new(page.source_index, page.rotation))
                    .map_err(pdf_error)?;
                bridge::yield_to_browser().await?;
            }
            download.finish()
        }
        PdfDownloadFormat::Rtf => {
            let mut download =
                PdfRtfDownload::new(base, working, output_limit).map_err(pdf_error)?;
            for page in request.pages {
                download
                    .append_page(PdfSearchPage {
                        source_index: page.source_index,
                        rotation: page.rotation,
                    })
                    .map_err(pdf_error)?;
                bridge::yield_to_browser().await?;
            }
            download.finish().map_err(pdf_error)?
        }
        PdfDownloadFormat::Docx => {
            let title = request
                .title
                .ok_or_else(|| pdf_error(PdfError::Invalid("Missing PDF conversion title")))?;
            let limit = output_limit.min(working / 6);
            let mut extract =
                PdfDocxExtract::new(base, title, working, limit).map_err(pdf_error)?;
            for page in request.pages {
                extract
                    .append_page(PdfSearchPage {
                        source_index: page.source_index,
                        rotation: page.rotation,
                    })
                    .map_err(pdf_error)?;
                bridge::yield_to_browser().await?;
            }
            let mut output = download::DownloadOutput::new(limit);
            serde_json::to_writer(&mut output, &extract.finish().map_err(pdf_error)?).map_err(
                |error| {
                    if error.io_error_kind() == Some(std::io::ErrorKind::OutOfMemory) {
                        pdf_error(PdfError::Limit)
                    } else {
                        pdf_error(PdfError::Invalid(
                            "Could not encode the PDF conversion model",
                        ))
                    }
                },
            )?;
            output.into_bytes()
        }
        PdfDownloadFormat::Pdfa => {
            let title = request
                .title
                .ok_or_else(|| pdf_error(PdfError::Invalid("Missing PDF archive title")))?;
            let mut archive = PdfArchiveDownload::with_tags(
                base,
                title,
                request.dpi,
                request.include_annotations,
                working,
                output_limit,
                request.archive_tags,
            )
            .map_err(pdf_error)?;
            for page in request.pages {
                archive
                    .append_page(PdfSearchPage {
                        source_index: page.source_index,
                        rotation: page.rotation,
                    })
                    .map_err(pdf_error)?;
                bridge::yield_to_browser().await?;
            }
            archive.finish().map_err(pdf_error)?
        }
        format => {
            let format = if matches!(format, PdfDownloadFormat::Png) {
                PdfImageDownloadFormat::Png
            } else {
                PdfImageDownloadFormat::Jpg
            };
            let options = PdfImageDownloadOptions {
                format,
                dpi: request.dpi,
                include_annotations: request.include_annotations,
                quality: request.quality,
            };
            let mut pages = request.pages.into_iter().map(|page| PdfImageDownloadPage {
                page: PdfPageSpec::new(
                    Some(page.source_index),
                    page.width,
                    page.height,
                    page.rotation,
                ),
                page_number: page.page_number,
            });
            let first = pages
                .next()
                .ok_or_else(|| pdf_error(PdfError::Invalid("Missing PDF download page")))?;
            if pages.len() == 0 {
                download::download_pdf_image(
                    Some(base),
                    &first.page,
                    options,
                    working,
                    output_limit,
                )
                .map_err(pdf_error)?
            } else {
                let mut archive = PdfImageArchive::new(base, options, working, output_limit)
                    .map_err(pdf_error)?;
                archive.append_page(&first).map_err(pdf_error)?;
                for page in pages {
                    bridge::yield_to_browser().await?;
                    archive.append_page(&page).map_err(pdf_error)?;
                }
                archive.finish().map_err(pdf_error)?
            }
        }
    };
    let bytes = bridge::copy_bytes_out(&output, &mut stats)?;
    let result = bridge::to_control(&TransformedPdf {
        context: &context,
        transfer: &stats,
    })?;
    Reflect::set(&result, &JsValue::from_str("bytes"), bytes.as_ref())?;
    Ok(result)
}

#[derive(Serialize)]
struct MergeResult<'a> {
    context: &'a TaskControl,
    transfer: &'a BoundaryCopyStats,
    warnings: &'a [String],
}

/// Materialize the current authoring plan and copy one complete native page.
/// Both copy and assembly permissions are checked before cloning its graph.
#[wasm_bindgen]
pub async fn copy_native_pdf(
    control: JsValue,
    source: Option<Uint8Array>,
    plan: JsValue,
    index: u32,
    images: Option<Uint8Array>,
    manifest: JsValue,
    password: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Export)?;
    let plan: Vec<PdfPageSpec> = bridge::from_control(plan)?;
    if plan.is_empty() || plan.len() >= 4_000 || index as usize >= plan.len() {
        return Err(pdf_error(PdfError::Invalid("Invalid PDF copy page")));
    }
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    let remaining = remaining_input(&context, source.as_ref())?;
    let images = ImageBuffers::copy_in(images, manifest, remaining, &mut stats)?;
    let source = source
        .map(|bytes| bridge::copy_bytes_in(&bytes, input_limit(&context), &mut stats))
        .transpose()?;
    let password = copy_password(password, &mut stats)?;
    bridge::yield_to_browser().await?;
    let working = context.budget.max_working_bytes as usize;
    let source = processing_input(source, password, working, PdfAccess::CopyPage, Some(&plan))?;
    let base = page_tree::write_pdf_with_images(
        source.as_ref().map(|source| source.bytes.as_slice()),
        &plan,
        images.as_inputs(),
        working,
        working / 6,
    )
    .map_err(pdf_error)?;
    drop(images);
    let copied = page_copy::copy_pdf_page(
        &base,
        index as usize,
        working,
        context.budget.max_output_bytes as usize,
    )
    .map_err(pdf_error)?;
    drop(base);
    let output = preserve_protection(
        copied.bytes,
        source,
        working,
        context.budget.max_output_bytes as usize,
    )?;
    let bytes = bridge::copy_bytes_out(&output, &mut stats)?;
    let result = bridge::to_control(&MergeResult {
        context: &context,
        transfer: &stats,
        warnings: &copied.warnings,
    })?;
    Reflect::set(&result, &JsValue::from_str("bytes"), bytes.as_ref())?;
    Ok(result)
}

#[wasm_bindgen]
pub async fn merge_native_pdf(
    control: JsValue,
    source: Option<Uint8Array>,
    plan: JsValue,
    additions: Array,
    index: u32,
    images: Option<Uint8Array>,
    manifest: JsValue,
    password: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Export)?;
    let plan: Vec<PdfPageSpec> = bridge::from_control(plan)?;
    if additions.length() == 0 || additions.length() > 32 {
        return Err(pdf_error(PdfError::Invalid("Invalid PDF merge inputs")));
    }
    let limit = input_limit(&context);
    let mut remaining = limit
        .checked_sub(source.as_ref().map_or(0, Uint8Array::length))
        .ok_or_else(|| pdf_error(PdfError::Limit))?;
    let mut arrays = Vec::with_capacity(additions.length() as usize);
    for value in additions.iter() {
        let bytes = value
            .dyn_into::<Uint8Array>()
            .map_err(|_| pdf_error(PdfError::Invalid("Expected PDF input bytes")))?;
        if bytes.length() == 0 {
            return Err(pdf_error(PdfError::Invalid("Empty PDF input")));
        }
        remaining = remaining
            .checked_sub(bytes.length())
            .ok_or_else(|| pdf_error(PdfError::Limit))?;
        arrays.push(bytes);
    }
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    let images = ImageBuffers::copy_in(images, manifest, remaining, &mut stats)?;
    let source = source
        .map(|bytes| bridge::copy_bytes_in(&bytes, limit, &mut stats))
        .transpose()?;
    let mut inputs = Vec::with_capacity(arrays.len());
    for bytes in arrays {
        inputs.push(bridge::copy_bytes_in(&bytes, limit, &mut stats)?);
    }
    let password = copy_password(password, &mut stats)?;
    bridge::yield_to_browser().await?;
    let working = context.budget.max_working_bytes as usize;
    let source = processing_input(source, password, working, PdfAccess::Assemble, Some(&plan))?;
    let base = page_tree::write_pdf_with_images(
        source.as_ref().map(|source| source.bytes.as_slice()),
        &plan,
        images.as_inputs(),
        working,
        working / 6,
    )
    .map_err(pdf_error)?;
    drop(images);
    let additions: Vec<&[u8]> = inputs.iter().map(|bytes| bytes.as_slice()).collect();
    let merged = merge::merge_pdf(
        &base,
        &additions,
        index as usize,
        working,
        context.budget.max_output_bytes as usize,
    )
    .map_err(pdf_error)?;
    let output = preserve_protection(
        merged.bytes,
        source,
        working,
        context.budget.max_output_bytes as usize,
    )?;
    let bytes = bridge::copy_bytes_out(&output, &mut stats)?;
    let result = bridge::to_control(&MergeResult {
        context: &context,
        transfer: &stats,
        warnings: &merged.warnings,
    })?;
    Reflect::set(&result, &JsValue::from_str("bytes"), bytes.as_ref())?;
    Ok(result)
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct RenderPage {
    #[serde(default)]
    bounds_only: bool,
    #[serde(default)]
    native_paint_edges: Option<[f64; 4]>,
    page: PdfPageSpec,
    dpi: u32,
    include_annotations: bool,
}

#[derive(Serialize)]
struct RasterResult<'a> {
    context: &'a TaskControl,
    transfer: &'a BoundaryCopyStats,
    width: u32,
    height: u32,
}

#[wasm_bindgen]
pub async fn render_native_pdf_page(
    control: JsValue,
    source: Option<Uint8Array>,
    input: JsValue,
    images: Option<Uint8Array>,
    manifest: JsValue,
    password: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Layout)?;
    let request: RenderPage = bridge::from_control(input)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    let maximum = remaining_input(&context, source.as_ref())?;
    let images = ImageBuffers::copy_in(images, manifest, maximum, &mut stats)?;
    let source = source
        .map(|bytes| bridge::copy_bytes_in(&bytes, input_limit(&context), &mut stats))
        .transpose()?;
    let password = copy_password(password, &mut stats)?;
    bridge::yield_to_browser().await?;
    let working = (context.budget.max_working_bytes as usize).saturating_sub(images.len());
    let source = processing_input(source, password, working, PdfAccess::View, None)?;
    let image = render::render_pdf_page_with_images_mode(
        source.map(|input| input.bytes),
        &request.page,
        request.dpi,
        request.include_annotations,
        images.as_inputs(),
        working,
        context.budget.max_output_bytes as usize,
        request.bounds_only,
    )
    .map_err(pdf_error)?;
    if request.bounds_only {
        return painted_result(&context, &request, &image, &stats);
    }
    raster_result(&context, image, &mut stats)
}

fn painted_result(
    context: &TaskControl,
    request: &RenderPage,
    image: &render::PdfRaster,
    stats: &BoundaryCopyStats,
) -> Result<JsValue, JsValue> {
    #[derive(Serialize)]
    #[serde(rename_all = "camelCase")]
    struct BoundsResult<'a> {
        context: &'a TaskControl,
        transfer: &'a BoundaryCopyStats,
        painted_bounds: Vec<f64>,
    }
    let painted_bounds = if request.include_annotations {
        image.painted_bounds()
    } else {
        let page = &request.page;
        let use_native = page.source_index.is_some() && page.text_edits.is_empty() && page.content_objects.is_none();
        render::vector_painted_bounds(page).or_else(|| {
            let edges = if use_native { request.native_paint_edges } else { None };
            image.native_painted_bounds(edges, page.rotation)
        })
    }
    .map(Vec::from)
    .unwrap_or_default();
    bridge::to_control(&BoundsResult { context, transfer: stats, painted_bounds })
}

fn raster_result(
    context: &TaskControl,
    image: render::PdfRaster,
    stats: &mut BoundaryCopyStats,
) -> Result<JsValue, JsValue> {
    let pixels = bridge::copy_bytes_out(&image.pixels, stats)?;
    let result = bridge::to_control(&RasterResult {
        context,
        transfer: stats,
        width: image.width,
        height: image.height,
    })?;
    Reflect::set(&result, &JsValue::from_str("bytes"), pixels.as_ref())?;
    Ok(result)
}

struct RetainedPdfSource {
    unit_id: String,
    key: String,
    bytes: usize,
    document: PdfDocument,
}

thread_local! {
    static PDF_SOURCE: RefCell<Option<RetainedPdfSource>> = const { RefCell::new(None) };
}

#[wasm_bindgen]
pub fn clear_native_pdf_source() {
    PDF_SOURCE.with(|slot| *slot.borrow_mut() = None);
}

fn with_retained_pdf_source<T>(
    context: &TaskControl,
    source: Option<Uint8Array>,
    key: &str,
    byte_length: u32,
    stats: &mut BoundaryCopyStats,
    visit: impl FnOnce(&PdfDocument, usize) -> Result<T, PdfError>,
) -> Result<T, JsValue> {
    if key.is_empty() || key.len() > 64 {
        return Err(pdf_error(PdfError::Invalid(
            "Invalid retained PDF source key",
        )));
    }
    if byte_length == 0 || byte_length > input_limit(context) {
        return Err(pdf_error(PdfError::Limit));
    }
    let byte_length = byte_length as usize;
    let available = (context.budget.max_working_bytes as usize).saturating_sub(byte_length * 6);
    // The parser is borrowed only across this synchronous operation. Protected
    // sources always take the existing credential-checked task entry point.
    PDF_SOURCE.with(|slot| {
        let mut slot = slot.borrow_mut();
        if let Some(source) = source {
            *slot = None;
            if source.length() as usize != byte_length {
                return Err(pdf_error(PdfError::Invalid(
                    "Retained PDF source size changed",
                )));
            }
            let bytes = bridge::copy_bytes_in(&source, input_limit(context), stats)?;
            let document = PdfDocument::from_bytes(bytes.into_vec())
                .map_err(|error| pdf_error(PdfError::Render(error)))?;
            if document.is_encrypted() {
                return Err(pdf_error(PdfError::Protected));
            }
            *slot = Some(RetainedPdfSource {
                unit_id: context.unit_id.clone(),
                key: key.to_owned(),
                bytes: byte_length,
                document,
            });
        }
        let retained = slot
            .as_ref()
            .filter(|source| {
                source.unit_id == context.unit_id
                    && source.key == key
                    && source.bytes == byte_length
            })
            .ok_or_else(|| pdf_error(PdfError::Invalid("Retained PDF source is unavailable")))?;
        visit(&retained.document, available).map_err(pdf_error)
    })
}

/// Render successive unmodified pages from one owned parser in this Worker.
/// A warm call borrows the parser only during synchronous rendering.
#[wasm_bindgen]
pub async fn render_retained_native_pdf_page(
    control: JsValue,
    source: Option<Uint8Array>,
    input: JsValue,
    key: String,
    byte_length: u32,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Layout)?;
    let request: RenderPage = bridge::from_control(input)?;
    let page = &request.page;
    let index = page
        .source_index
        .ok_or_else(|| pdf_error(PdfError::Invalid("Missing retained PDF source page")))?;
    if render::needs_page_appearance(page, request.include_annotations) {
        return Err(pdf_error(PdfError::Invalid(
            "Invalid retained PDF render plan",
        )));
    }
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    bridge::yield_to_browser().await?;
    let image = with_retained_pdf_source(
        &context,
        source,
        &key,
        byte_length,
        &mut stats,
        |document, available| {
            render::render_pdf_page_from_document_mode(
                document,
                index,
                page,
                request.dpi,
                request.include_annotations,
                available,
                context.budget.max_output_bytes as usize,
                request.bounds_only,
            )
        },
    )?;
    if request.bounds_only {
        return painted_result(&context, &request, &image, &stats);
    }
    raster_result(&context, image, &mut stats)
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SearchRequest {
    query: String,
    match_case: bool,
    whole_word: bool,
    pages: Vec<PdfSearchPage>,
    #[serde(default)]
    plan: Option<Vec<PdfPageSpec>>,
}

#[derive(Serialize)]
struct SearchResult<'a> {
    context: &'a TaskControl,
    transfer: &'a BoundaryCopyStats,
    search: &'a PdfSearchOutcome,
}

#[wasm_bindgen]
pub async fn search_native_pdf(
    control: JsValue,
    source: Option<Uint8Array>,
    input: JsValue,
    images: Option<Uint8Array>,
    manifest: JsValue,
    password: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::DocumentSearch)?;
    let request: SearchRequest = bridge::from_control(input)?;
    if request.pages.len() > 4000 {
        return Err(pdf_error(PdfError::Limit));
    }
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    let maximum = remaining_input(&context, source.as_ref())?;
    let images = ImageBuffers::copy_in(images, manifest, maximum, &mut stats)?;
    let source = source
        .map(|bytes| bridge::copy_bytes_in(&bytes, input_limit(&context), &mut stats))
        .transpose()?;
    let password = copy_password(password, &mut stats)?;
    bridge::yield_to_browser().await?;
    let source = processing_input(
        source,
        password,
        context.budget.max_working_bytes as usize,
        PdfAccess::View,
        None,
    )?;
    let source = match request.plan {
        Some(plan) => page_tree::write_pdf_with_images(
            source.as_ref().map(|source| source.bytes.as_slice()),
            &plan,
            images.as_inputs(),
            context.budget.max_working_bytes as usize,
            context.budget.max_working_bytes as usize / 6,
        )
        .map_err(pdf_error)?,
        None => {
            source
                .ok_or_else(|| pdf_error(PdfError::Invalid("PDF search requires a source")))?
                .bytes
        }
    };
    drop(images);
    let mut search = PdfSearch::new(
        source,
        &request.query,
        request.match_case,
        request.whole_word,
        context.budget.max_working_bytes as usize,
        context.budget.max_output_bytes as usize,
    )
    .map_err(pdf_error)?;
    for (index, page) in request.pages.into_iter().enumerate() {
        if index != 0 && index % 8 == 0 {
            bridge::yield_to_browser().await?;
        }
        if !search.scan_page(page).map_err(pdf_error)? {
            break;
        }
    }
    bridge::to_control(&SearchResult {
        context: &context,
        transfer: &stats,
        search: &search.finish(),
    })
}

#[derive(Serialize)]
struct TextLayerResult<'a> {
    context: &'a TaskControl,
    transfer: &'a BoundaryCopyStats,
    spans: &'a [PdfTextSpan],
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct TextLayerRequest {
    source_index: usize,
    rotation: i32,
    #[serde(default)]
    plan: Option<Vec<PdfPageSpec>>,
}

#[derive(Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ContentLayoutRequest {
    object: content_objects::PdfContentObjectSpec,
    width: f64,
    height: f64,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    auto_fit: Option<PdfContentAutoFitRequest>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct ContentAutoFitMetrics {
    required_height: f64,
    applied_height: f64,
    overflow: bool,
}

#[derive(Serialize)]
struct ContentLayoutResult<'a> {
    context: &'a TaskControl,
    transfer: &'a BoundaryCopyStats,
    records: &'a [PdfContentRecordLayout],
    #[serde(rename = "autoFit", skip_serializing_if = "Option::is_none")]
    auto_fit: Option<ContentAutoFitMetrics>,
}

#[wasm_bindgen]
pub async fn layout_native_pdf_content(
    control: JsValue,
    input: JsValue,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Layout)?;
    let request: ContentLayoutRequest = bridge::from_control(input)?;
    let input_bytes = serde_json::to_vec(&request)
        .map_err(|_| pdf_error(PdfError::Invalid("Invalid PDF layout request")))?
        .len();
    if input_bytes > context.budget.max_input_bytes as usize
        || input_bytes.saturating_mul(32) > context.budget.max_working_bytes as usize
    {
        return Err(pdf_error(PdfError::Limit));
    }
    bridge::yield_to_browser().await?;
    let auto_fit = request
        .auto_fit
        .as_ref()
        .map(|fit| {
            structured_layout::layout_content_auto_fit(
                &request.object,
                request.width,
                request.height,
                fit,
            )
        })
        .transpose()
        .map_err(pdf_error)?;
    let ordinary: Vec<PdfContentRecordLayout>;
    let records: &[PdfContentRecordLayout] = if let Some(fit) = &auto_fit {
        &fit.records
    } else {
        ordinary = structured_layout::layout_content_records(
            &request.object,
            request.width,
            request.height,
        )
        .map_err(pdf_error)?;
        &ordinary
    };
    let output_bytes = records.iter().fold(0usize, |bytes, record| {
        let style_bytes = record.cell_style.as_ref().map_or(0, |style| {
            512usize.saturating_add(style.font_family.as_ref().map_or(0, String::len))
        });
        bytes.saturating_add(384).saturating_add(style_bytes)
    });
    if output_bytes > context.budget.max_output_bytes as usize {
        return Err(pdf_error(PdfError::Limit));
    }
    let stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        json_conversions: 1,
        ..Default::default()
    };
    bridge::to_control(&ContentLayoutResult {
        context: &context,
        transfer: &stats,
        records,
        auto_fit: auto_fit.as_ref().map(|fit| ContentAutoFitMetrics {
            required_height: fit.required_height,
            applied_height: fit.applied_height,
            overflow: fit.overflow,
        }),
    })
}

#[wasm_bindgen]
pub async fn read_native_pdf_text(
    control: JsValue,
    source: Option<Uint8Array>,
    page: JsValue,
    images: Option<Uint8Array>,
    manifest: JsValue,
    password: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::DocumentSearch)?;
    let request: TextLayerRequest = bridge::from_control(page)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    let maximum = remaining_input(&context, source.as_ref())?;
    let images = ImageBuffers::copy_in(images, manifest, maximum, &mut stats)?;
    let source = source
        .map(|bytes| bridge::copy_bytes_in(&bytes, input_limit(&context), &mut stats))
        .transpose()?;
    let password = copy_password(password, &mut stats)?;
    bridge::yield_to_browser().await?;
    let source = processing_input(
        source,
        password,
        context.budget.max_working_bytes as usize,
        PdfAccess::Copy,
        None,
    )?;
    let source = match request.plan {
        Some(plan) => page_tree::write_pdf_with_images(
            source.as_ref().map(|source| source.bytes.as_slice()),
            &plan,
            images.as_inputs(),
            context.budget.max_working_bytes as usize,
            context.budget.max_working_bytes as usize / 6,
        )
        .map_err(pdf_error)?,
        None => {
            source
                .ok_or_else(|| pdf_error(PdfError::Invalid("PDF text requires a source")))?
                .bytes
        }
    };
    drop(images);
    let spans = text_layer::read_pdf_text(
        source,
        PdfSearchPage::new(request.source_index, request.rotation),
        context.budget.max_working_bytes as usize,
        context.budget.max_output_bytes as usize,
    )
    .map_err(pdf_error)?;
    bridge::to_control(&TextLayerResult {
        context: &context,
        transfer: &stats,
        spans: &spans,
    })
}

/// Read one unchanged page's text from the same parser used for its raster.
#[wasm_bindgen]
pub async fn read_retained_native_pdf_text(
    control: JsValue,
    source: Option<Uint8Array>,
    page: JsValue,
    key: String,
    byte_length: u32,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::DocumentSearch)?;
    let request: TextLayerRequest = bridge::from_control(page)?;
    if request.plan.is_some() {
        return Err(pdf_error(PdfError::Invalid(
            "Retained PDF text requires an unchanged page",
        )));
    }
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    bridge::yield_to_browser().await?;
    let spans = with_retained_pdf_source(
        &context,
        source,
        &key,
        byte_length,
        &mut stats,
        |document, _| {
            text_layer::read_pdf_text_page(
                document,
                PdfSearchPage::new(request.source_index, request.rotation),
                context.budget.max_output_bytes as usize,
            )
        },
    )?;
    bridge::to_control(&TextLayerResult {
        context: &context,
        transfer: &stats,
        spans: &spans,
    })
}

#[wasm_bindgen]
pub async fn inspect_native_pdf_image(
    control: JsValue,
    source: Uint8Array,
    format: JsValue,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Parse)?;
    let format: PdfContentImageFormat = bridge::from_control(format)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    let source = bridge::copy_bytes_in(
        &source,
        input_limit(&context).min(16 * 1024 * 1024),
        &mut stats,
    )?;
    bridge::yield_to_browser().await?;
    let image = content_images::inspect_content_image(
        format,
        source.as_slice(),
        context.budget.max_working_bytes as usize,
    )
    .map_err(pdf_error)?;
    bridge::to_control(&RasterResult {
        context: &context,
        transfer: &stats,
        width: image.width,
        height: image.height,
    })
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct NativeObjectImageRequest {
    source_index: usize,
    object_id: String,
}

#[derive(Serialize)]
struct NativeObjectImageResult<'a> {
    context: &'a TaskControl,
    transfer: &'a BoundaryCopyStats,
    format: PdfContentImageFormat,
}

#[wasm_bindgen]
pub async fn read_native_pdf_object_image(
    control: JsValue,
    source: Uint8Array,
    request: JsValue,
    password: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::Parse)?;
    let request: NativeObjectImageRequest = bridge::from_control(request)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    let source = bridge::copy_bytes_in(&source, input_limit(&context), &mut stats)?;
    let password = copy_password(password, &mut stats)?;
    let password = password
        .as_ref()
        .map(|bytes| password_text(bytes))
        .transpose()?;
    bridge::yield_to_browser().await?;
    let image = content_objects::read_authored_pdf_image(
        source.as_slice(),
        request.source_index,
        &request.object_id,
        password,
        context.budget.max_working_bytes as usize,
        context.budget.max_output_bytes as usize,
    )
    .map_err(pdf_error)?;
    let bytes = bridge::copy_bytes_out(&image.bytes, &mut stats)?;
    let result = bridge::to_control(&NativeObjectImageResult {
        context: &context,
        transfer: &stats,
        format: image.format,
    })?;
    Reflect::set(&result, &JsValue::from_str("bytes"), bytes.as_ref())?;
    Ok(result)
}

#[derive(Serialize)]
struct TextEditResult<'a> {
    context: &'a TaskControl,
    transfer: &'a BoundaryCopyStats,
    replacements: &'a [PageTextEditResult],
}

/// Validate native font encoding and the expected replacement count without
/// returning a complete temporary PDF across the Worker boundary.
#[wasm_bindgen]
pub async fn validate_native_pdf_text_edits(
    control: JsValue,
    source: Option<Uint8Array>,
    pages: JsValue,
    password: Option<Uint8Array>,
) -> Result<JsValue, JsValue> {
    let context = validate_control(control, TaskKind::DocumentSearch)?;
    let pages: Vec<PageTextEditRequest> = bridge::from_control(pages)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 3,
        ..Default::default()
    };
    let source = source
        .map(|bytes| bridge::copy_bytes_in(&bytes, input_limit(&context), &mut stats))
        .transpose()?;
    let password = copy_password(password, &mut stats)?;
    bridge::yield_to_browser().await?;
    let source = processing_input(
        source,
        password,
        context.budget.max_working_bytes as usize,
        PdfAccess::Edit,
        None,
    )?;
    let replacements = text_edit::validate_text_edits(
        source.as_ref().map(|source| source.bytes.as_slice()),
        &pages,
        context.budget.max_working_bytes as usize,
    )
    .map_err(pdf_error)?;
    bridge::to_control(&TextEditResult {
        context: &context,
        transfer: &stats,
        replacements: &replacements,
    })
}

#[cfg(test)]
mod tests {
    use super::{
        clear_native_pdf_source, inspect_native_pdf, layout_native_pdf_content,
        read_retained_native_pdf_text, render_native_pdf_page, render_retained_native_pdf_page,
        write_native_pdf,
    };
    use js_sys::{Reflect, Uint8Array};
    use office_wasm_bridge::{self as bridge, CONTROL_VERSION, TaskBudget, TaskControl, TaskKind};
    use serde::Serialize;
    use wasm_bindgen::{JsCast, JsValue};
    use wasm_bindgen_test::{wasm_bindgen_test, wasm_bindgen_test_configure};

    wasm_bindgen_test_configure!(run_in_browser);

    #[wasm_bindgen_test]
    async fn retained_pdf_raster_reuses_the_source_and_rejects_other_owners() {
        let mut control = TaskControl {
            protocol_version: CONTROL_VERSION,
            request_id: "retained-raster".into(),
            unit_id: "raster-owner".into(),
            base_revision: 4,
            kind: TaskKind::Layout,
            budget: TaskBudget {
                max_input_bytes: 65_536,
                max_output_bytes: 512 * 1024,
                max_working_bytes: 32 * 1024 * 1024,
            },
        };
        let source = include_bytes!(
            "../../../../tests/fixtures/pdf-native-import-editing/native-import.pdf"
        );
        let bytes = Uint8Array::from(source.as_slice());
        let input = serde_json::json!({"page":{"sourceIndex":1,"width":360,"height":540,"rotation":90},
            "dpi":36,"includeAnnotations":true});
        let request = bridge::to_control(&input).expect("raster DTO");
        let task = bridge::to_control(&control).expect("raster control");
        let normal = render_native_pdf_page(
            task.clone(),
            Some(bytes.clone()),
            request.clone(),
            None,
            JsValue::UNDEFINED,
            None,
        )
        .await
        .expect("direct raster");
        let cold = render_retained_native_pdf_page(
            task.clone(),
            Some(bytes.clone()),
            request.clone(),
            "source-1".into(),
            bytes.length(),
        )
        .await
        .expect("first retained raster");
        control.base_revision += 1;
        let next_task = bridge::to_control(&control).expect("view revision control");
        let warm = render_retained_native_pdf_page(
            next_task,
            None,
            request.clone(),
            "source-1".into(),
            bytes.length(),
        )
        .await
        .expect("repeated raster of an unchanged source");
        control.kind = TaskKind::DocumentSearch;
        let text = read_retained_native_pdf_text(
            bridge::to_control(&control).expect("native text control"),
            None,
            bridge::to_control(&serde_json::json!({"sourceIndex":1,"rotation":90}))
                .expect("native text DTO"),
            "source-1".into(),
            bytes.length(),
        )
        .await
        .expect("text shares the retained parser");
        assert!(
            js_sys::Array::from(
                &Reflect::get(&text, &JsValue::from_str("spans")).expect("text spans")
            )
            .length()
                > 0,
            "the rotated page's existing text is still selectable"
        );
        control.kind = TaskKind::Layout;
        let pixels = |value| {
            Uint8Array::new(
                &Reflect::get(value, &JsValue::from_str("bytes")).expect("raster bytes"),
            )
            .to_vec()
        };
        assert_eq!(
            pixels(&cold),
            pixels(&normal),
            "first retained frame matches normal rendering"
        );
        assert_eq!(
            pixels(&warm),
            pixels(&normal),
            "retained parser preserves a rotated page's raster"
        );
        let transfer =
            Reflect::get(&warm, &JsValue::from_str("transfer")).expect("warm transfer stats");
        assert_eq!(
            Reflect::get(&transfer, &JsValue::from_str("inputBytes"))
                .expect("bulk input bytes")
                .as_f64(),
            Some(0.0)
        );
        control.unit_id = "other-owner".into();
        let other_task = bridge::to_control(&control).expect("other document control");
        assert!(
            render_retained_native_pdf_page(
                other_task,
                None,
                request.clone(),
                "source-1".into(),
                bytes.length()
            )
            .await
            .is_err(),
            "another document cannot access a retained parser"
        );
        clear_native_pdf_source();
        assert!(
            render_retained_native_pdf_page(task, None, request, "source-1".into(), bytes.length())
                .await
                .is_err(),
            "clearing an idle parser releases its source"
        );
    }

    #[wasm_bindgen_test]
    async fn native_record_layout_uses_typed_control_and_rejects_invalid_geometry() {
        let control = TaskControl {
            protocol_version: CONTROL_VERSION,
            request_id: "record-layout".into(),
            unit_id: "record-fixture".into(),
            base_revision: 7,
            kind: TaskKind::Layout,
            budget: TaskBudget {
                max_input_bytes: 65_536,
                max_output_bytes: 65_536,
                max_working_bytes: 4 * 1024 * 1024,
            },
        };
        let mut input = serde_json::json!({ "width": 200, "height": 120, "object": {
            "id":"object", "kind":"paragraph", "bounds":[0,0,1,1], "angle":0,
            "fill":null, "stroke":null, "lineWidth":1, "text":"", "fontName":"Helvetica",
            "fontSize":12, "bold":false, "italic":false, "textColor":[0,0,0],
            "alignment":"left", "wrap":true, "direction":"ltr",
            "body":{"kind":"paragraph","blocks":[{"id":"p","text":"A"}]}
        }});
        let result = layout_native_pdf_content(
            bridge::to_control(&control).expect("control DTO"),
            bridge::to_control(&input).expect("layout DTO"),
        )
        .await
        .expect("typed native record layout");
        let records = Reflect::get(&result, &JsValue::from_str("records")).expect("record list");
        let first = Reflect::get_u32(&records, 0).expect("first record");
        assert_eq!(
            Reflect::get(&first, &JsValue::from_str("id"))
                .expect("record identity")
                .as_string(),
            Some("p".into()),
            "native record identity survives serde binding"
        );
        let transfer =
            Reflect::get(&result, &JsValue::from_str("transfer")).expect("boundary metrics");
        assert_eq!(
            Reflect::get(&transfer, &JsValue::from_str("inputCopies"))
                .expect("input copies")
                .as_f64(),
            Some(0.0),
            "control object conversion is not a bulk buffer copy"
        );
        input["width"] = serde_json::json!(0);
        assert!(
            layout_native_pdf_content(
                bridge::to_control(&control).expect("control DTO"),
                bridge::to_control(&input).expect("invalid layout DTO")
            )
            .await
            .is_err(),
            "invalid geometry rejects the promise"
        );
    }

    #[wasm_bindgen_test]
    async fn native_auto_fit_returns_typed_metrics_without_serializing_records_twice() {
        let control = TaskControl {
            protocol_version: CONTROL_VERSION,
            request_id: "paragraph-auto-fit".into(),
            unit_id: "record-fixture".into(),
            base_revision: 7,
            kind: TaskKind::Layout,
            budget: TaskBudget {
                max_input_bytes: 65_536,
                max_output_bytes: 65_536,
                max_working_bytes: 4 * 1024 * 1024,
            },
        };
        let input = serde_json::json!({ "width": 200, "height": 54,
        "autoFit": { "maximumHeight": 300, "zoom": 1 }, "object": {
            "id":"object", "kind":"paragraph", "bounds":[0,0,1,1], "angle":0,
            "fill":null, "stroke":null, "lineWidth":1, "text":"", "fontName":"Helvetica",
            "fontSize":12, "bold":false, "italic":false, "textColor":[0,0,0],
            "alignment":"left", "wrap":true, "direction":"ltr",
            "autoFit":"resizeShape", "autoFitMinHeight":54,
            "body":{"kind":"paragraph","blocks":[{"id":"p","text":"A\nB\nC\nD\nE"}]}
        }});
        let result = layout_native_pdf_content(
            bridge::to_control(&control).expect("control DTO"),
            bridge::to_control(&input).expect("auto-fit DTO"),
        )
        .await
        .expect("native auto-fit result");
        let fit = Reflect::get(&result, &JsValue::from_str("autoFit")).expect("fit metrics object");
        let height = Reflect::get(&fit, &JsValue::from_str("appliedHeight"))
            .expect("applied height")
            .as_f64()
            .expect("numeric applied height");
        assert!(
            height > 54.0,
            "the measured paragraph grows beyond its original minimum"
        );
        assert!(
            Reflect::get(&fit, &JsValue::from_str("records"))
                .expect("duplicate record key")
                .is_undefined(),
            "record arrays cross the serde boundary only once"
        );
        let records =
            Reflect::get(&result, &JsValue::from_str("records")).expect("top-level records");
        assert_eq!(
            Reflect::get(&records, &JsValue::from_str("length"))
                .expect("record count")
                .as_f64(),
            Some(1.0),
            "the native story has one logical record"
        );
        let transfer =
            Reflect::get(&result, &JsValue::from_str("transfer")).expect("boundary metrics");
        assert_eq!(
            Reflect::get(&transfer, &JsValue::from_str("outputCopies"))
                .expect("output copy count")
                .as_f64(),
            Some(0.0),
            "structured control conversion does not claim a bulk buffer copy"
        );
    }

    #[derive(Serialize)]
    #[serde(rename_all = "camelCase")]
    struct Blank {
        source_index: Option<usize>,
        width: f64,
        height: f64,
        rotation: i32,
    }

    #[wasm_bindgen_test]
    async fn native_pdf_worker_boundary_reopens_written_page_and_reports_copy_counts() {
        let control = TaskControl {
            protocol_version: CONTROL_VERSION,
            request_id: "pdf-boundary".into(),
            unit_id: "pdf-fixture".into(),
            base_revision: 0,
            kind: TaskKind::Export,
            budget: TaskBudget {
                max_input_bytes: 65_536,
                max_output_bytes: 65_536,
                max_working_bytes: 1024 * 1024,
            },
        };
        let plan = bridge::to_control(&[Blank {
            source_index: None,
            width: 360.0,
            height: 540.0,
            rotation: 90,
        }])
        .unwrap();
        let wrote = write_native_pdf(
            bridge::to_control(&control).unwrap(),
            None,
            plan,
            None,
            JsValue::UNDEFINED,
            None,
            None,
        )
        .await
        .unwrap();
        let bytes = Reflect::get(&wrote, &JsValue::from_str("bytes"))
            .unwrap()
            .dyn_into::<Uint8Array>()
            .unwrap();
        let output_length = bytes.length();
        let read = inspect_native_pdf(
            bridge::to_control(&TaskControl {
                kind: TaskKind::Parse,
                ..control
            })
            .unwrap(),
            bytes,
            None,
        )
        .await
        .unwrap();
        let pages = Reflect::get(&read, &JsValue::from_str("pages")).unwrap();
        let page = Reflect::get_u32(&pages, 0).unwrap();
        assert_eq!(
            Reflect::get(&page, &JsValue::from_str("width"))
                .unwrap()
                .as_f64(),
            Some(360.0)
        );
        assert_eq!(
            Reflect::get(&page, &JsValue::from_str("rotation"))
                .unwrap()
                .as_f64(),
            Some(90.0)
        );
        let transfer = Reflect::get(&read, &JsValue::from_str("transfer")).unwrap();
        let input_bytes = Reflect::get(&transfer, &JsValue::from_str("inputBytes")).unwrap();
        assert_eq!(input_bytes.as_f64(), Some(f64::from(output_length)));
    }
}
