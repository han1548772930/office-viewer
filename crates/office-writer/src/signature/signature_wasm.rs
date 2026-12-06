//! Retained OPC signature owners in the existing writer WASM module.
//!
//! The signing key remains an opaque WebCrypto key in the I/O Worker. Public
//! cryptographic inputs use a single independently owned material buffer; no
//! WASM memory view survives a Promise, reentry, growth or owner release.

use std::collections::BTreeSet;

use office_io_common::opc_signature;
use office_io_common::opc_signature::{
    ArchiveEvidence, ArchiveEvidenceKind, ExternalReferences, SignatureReport, TimestampKind,
};
use office_io_common::opc_signature_certificate;
use office_io_common::opc_signature_certificate::{CertificateInfo, CertificateMetadata};
use office_io_common::opc_signature_signing::SignatureCreationOptions;
use office_io_common::opc_signature_timestamp::{TIMESTAMP_NONCE_BYTES, TIMESTAMP_RESPONSE_LIMIT};
use office_wasm_bridge;
use office_wasm_bridge::{BoundaryCopyStats, RetainedBuffer, TaskControl, TaskKind};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::wasm_bindgen;
use wasm_bindgen::{JsCast, JsValue};

use crate::package_signature;
use crate::package_signature::{
    PreparedPackageArchiveTimestamp, PreparedPackageSignature, SignaturePackage,
};
use crate::wasm_api::ExportResult;

#[derive(Debug, Clone, Copy, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct ByteSpan {
    byte_offset: usize,
    byte_length: usize,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct EcdsaSignatureSpan {
    pub(crate) coordinate_bytes: usize,
    pub(crate) bytes: ByteSpan,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct CertificateMaterial {
    info: CertificateMetadata,
    der: ByteSpan,
    public_key: ByteSpan,
    signed_certificate: ByteSpan,
    certificate_signature: ByteSpan,
    subject_name: ByteSpan,
    issuer_name: ByteSpan,
    ecdsa_signatures: Vec<EcdsaSignatureSpan>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct SignatureMaterial {
    signed_info: ByteSpan,
    signature_value: ByteSpan,
    certificates: Vec<CertificateMaterial>,
    signer_indexes: Option<Vec<usize>>,
    revocation_lists: Vec<ByteSpan>,
    ocsp_responses: Vec<ByteSpan>,
    revocation_problems: Vec<String>,
    timestamps: Vec<EmbeddedTimestamp>,
    timestamp_problems: Vec<String>,
    validation_timestamps: Vec<EmbeddedTimestamp>,
    validation_timestamp_problems: Vec<String>,
    timestamp_validation_values: Option<TimestampValidationValues>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct TimestampValidationValues {
    certificates: Vec<ByteSpan>,
    revocation_lists: Vec<ByteSpan>,
    ocsp_responses: Vec<ByteSpan>,
    problems: Vec<String>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct EmbeddedTimestamp {
    token: ByteSpan,
    signed_xml: ByteSpan,
    kind: TimestampKind,
    property_index: usize,
    detached: bool,
    preceding_validation_indexes: Vec<usize>,
}

#[derive(Debug, Default, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct MaterialAssemblyStats {
    copies: usize,
    bytes: usize,
}

#[derive(Default)]
pub(crate) struct MaterialBuffer {
    pub(crate) bytes: Vec<u8>,
    pub(crate) assembly: MaterialAssemblyStats,
}

impl MaterialBuffer {
    pub(crate) fn append(&mut self, bytes: &[u8], maximum: usize) -> Result<ByteSpan, JsValue> {
        let offset = self.bytes.len();
        let end = offset
            .checked_add(bytes.len())
            .ok_or_else(|| failure("SIGNATURE_MEMORY_LIMIT: material size overflow"))?;
        if end > maximum {
            return Err(failure(
                "SIGNATURE_MEMORY_LIMIT: public cryptographic material exceeds its budget",
            ));
        }
        self.bytes
            .try_reserve(bytes.len())
            .map_err(|error| failure(&format!("SIGNATURE_MEMORY_LIMIT: {error}")))?;
        self.bytes.extend_from_slice(bytes);
        if !bytes.is_empty() {
            self.assembly.copies += 1;
            self.assembly.bytes += bytes.len();
        }
        Ok(ByteSpan {
            byte_offset: offset,
            byte_length: bytes.len(),
        })
    }

    pub(crate) fn certificate(
        &mut self,
        certificate: &CertificateInfo,
        maximum: usize,
    ) -> Result<CertificateMaterial, JsValue> {
        let mut ecdsa_signatures = Vec::new();
        if certificate
            .certificate_signature_algorithm
            .starts_with("1.2.840.10045.4.")
        {
            for coordinate_bytes in [32, 48, 66] {
                if let Ok(raw) = opc_signature_certificate::ecdsa_der_to_raw(
                    &certificate.certificate_signature,
                    coordinate_bytes,
                ) {
                    ecdsa_signatures.push(EcdsaSignatureSpan {
                        coordinate_bytes,
                        bytes: self.append(&raw, maximum)?,
                    });
                }
            }
            if ecdsa_signatures.is_empty() {
                return Err(failure(
                    "SIGNATURE_INVALID_CERTIFICATE: invalid DER ECDSA signature",
                ));
            }
        }
        Ok(CertificateMaterial {
            info: certificate.metadata().map_err(|error| failure(&error))?,
            der: self.append(&certificate.der, maximum)?,
            public_key: self.append(&certificate.subject_public_key_info, maximum)?,
            signed_certificate: self.append(&certificate.tbs_certificate, maximum)?,
            certificate_signature: self.append(&certificate.certificate_signature, maximum)?,
            subject_name: self.append(&certificate.subject_der, maximum)?,
            issuer_name: self.append(&certificate.issuer_der, maximum)?,
            ecdsa_signatures,
        })
    }
}

pub(crate) fn failure(message: &str) -> JsValue {
    let (code, message) = message
        .split_once(':')
        .unwrap_or(("SIGNATURE_ERROR", message));
    office_wasm_bridge::error_to_js(office_wasm_bridge::BridgeError::new(code, message.trim()))
}

pub(crate) async fn input_bytes(
    input: &js_sys::Uint8Array,
    context: &TaskControl,
    transfer: &mut BoundaryCopyStats,
) -> Result<RetainedBuffer<u8>, JsValue> {
    context
        .validate(TaskKind::OfficeSignature)
        .map_err(office_wasm_bridge::error_to_js)?;
    context
        .budget
        .check_input(input.length() as usize)
        .map_err(office_wasm_bridge::error_to_js)?;
    context
        .budget
        .check_working((input.length() as usize).saturating_mul(2))
        .map_err(office_wasm_bridge::error_to_js)?;
    office_wasm_bridge::yield_to_browser().await?;
    office_wasm_bridge::copy_bytes_in(
        input,
        context
            .budget
            .max_input_bytes
            .min(context.budget.max_working_bytes / 2),
        transfer,
    )
}

struct ExternalReferenceInputs {
    sources: Vec<(String, js_sys::Uint8Array)>,
    bytes: usize,
}

struct RetainedExternalReference {
    uri: String,
    bytes: RetainedBuffer<u8>,
}

impl ExternalReferenceInputs {
    fn read(uris: Option<js_sys::Array>, sources: Option<js_sys::Array>) -> Result<Self, JsValue> {
        let uris = uris.unwrap_or_default();
        let sources = sources.unwrap_or_default();
        if uris.length() != sources.length()
            || uris.length() as usize > opc_signature::EXTERNAL_REFERENCE_COUNT_LIMIT
        {
            return Err(failure(
                "SIGNATURE_INVALID_INPUT: external reference descriptors do not match",
            ));
        }
        let mut input = Self {
            sources: Vec::with_capacity(uris.length() as usize),
            bytes: 0,
        };
        let mut seen = BTreeSet::new();
        for (uri, source) in uris.iter().zip(sources.iter()) {
            let uri: js_sys::JsString = uri.dyn_into().map_err(|_| {
                failure("SIGNATURE_INVALID_INPUT: external reference URI must be a string")
            })?;
            if uri.length() as usize > opc_signature::EXTERNAL_REFERENCE_URI_LIMIT {
                return Err(failure(
                    "SIGNATURE_INVALID_INPUT: external reference URI exceeds its budget",
                ));
            }
            let uri = String::from(uri);
            if !opc_signature::valid_external_reference_uri(&uri) || !seen.insert(uri.clone()) {
                return Err(failure(
                    "SIGNATURE_INVALID_INPUT: invalid or duplicate external reference URI",
                ));
            }
            let source: js_sys::Uint8Array = source.dyn_into().map_err(|_| {
                failure("SIGNATURE_INVALID_INPUT: external reference must contain a byte array")
            })?;
            input.bytes = input.bytes.saturating_add(source.length() as usize);
            if input.bytes > opc_signature::EXTERNAL_REFERENCE_BYTE_LIMIT {
                return Err(failure(
                    "SIGNATURE_MEMORY_LIMIT: external references exceed their byte budget",
                ));
            }
            input.sources.push((uri, source));
        }
        Ok(input)
    }

    fn copy(
        self,
        transfer: &mut BoundaryCopyStats,
    ) -> Result<Vec<RetainedExternalReference>, JsValue> {
        if !self.sources.is_empty() {
            transfer.control_dto_conversions += 1;
        }
        self.sources
            .into_iter()
            .map(|(uri, source)| {
                let bytes = office_wasm_bridge::copy_bytes_in(
                    &source,
                    opc_signature::EXTERNAL_REFERENCE_BYTE_LIMIT as u32,
                    transfer,
                )?;
                Ok(RetainedExternalReference { uri, bytes })
            })
            .collect()
    }
}

fn external_bindings(
    values: &[RetainedExternalReference],
) -> Result<ExternalReferences<'_>, JsValue> {
    ExternalReferences::new(
        values
            .iter()
            .map(|value| (value.uri.as_str(), value.bytes.as_slice())),
    )
    .map_err(|error| failure(&error))
}

#[wasm_bindgen]
pub struct SignatureInspection {
    context: TaskControl,
    reports: Vec<SignatureReport>,
    signatures: Vec<SignatureMaterial>,
    certificates: Vec<CertificateMaterial>,
    material: MaterialBuffer,
    transfer: BoundaryCopyStats,
}

#[wasm_bindgen]
impl SignatureInspection {
    /// One safe outbound copy. The independent buffer is WebCrypto-owned across
    /// await and transferable; it is never WebAssembly.Memory.buffer.
    pub fn copy_material(&mut self) -> Result<js_sys::Uint8Array, JsValue> {
        self.context
            .budget
            .check_output(self.material.bytes.len())
            .map_err(office_wasm_bridge::error_to_js)?;
        self.context
            .budget
            .check_working(
                self.material
                    .bytes
                    .capacity()
                    .saturating_add(self.material.bytes.len()),
            )
            .map_err(office_wasm_bridge::error_to_js)?;
        office_wasm_bridge::copy_bytes_out(&self.material.bytes, &mut self.transfer)
    }

    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            reports: &'a [SignatureReport],
            signatures: &'a [SignatureMaterial],
            certificates: &'a [CertificateMaterial],
            byte_length: usize,
            material_assembly: &'a MaterialAssemblyStats,
            transfer: &'a BoundaryCopyStats,
        }
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&Metadata {
            context: &self.context,
            reports: &self.reports,
            signatures: &self.signatures,
            certificates: &self.certificates,
            byte_length: self.material.bytes.len(),
            material_assembly: &self.material.assembly,
            transfer: &self.transfer,
        })
    }
}

#[wasm_bindgen]
pub async fn inspect_package_signatures_with_references(
    input: js_sys::Uint8Array,
    control: JsValue,
    reference_uris: Option<js_sys::Array>,
    reference_sources: Option<js_sys::Array>,
) -> Result<SignatureInspection, JsValue> {
    let context: TaskControl = office_wasm_bridge::from_control(control)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let references = ExternalReferenceInputs::read(reference_uris, reference_sources)?;
    let total_input = (input.length() as usize).saturating_add(references.bytes);
    context
        .budget
        .check_input(total_input)
        .map_err(office_wasm_bridge::error_to_js)?;
    context
        .budget
        .check_working(total_input.saturating_mul(2))
        .map_err(office_wasm_bridge::error_to_js)?;
    let bytes = input_bytes(&input, &context, &mut transfer).await?;
    let working = (context.budget.max_working_bytes as usize).saturating_sub(references.bytes);
    let package = SignaturePackage::read(&bytes, working, context.budget.max_output_bytes as usize)
        .map_err(|error| failure(&error))?;
    let external = references.copy(&mut transfer)?;
    let bindings = external_bindings(&external)?;
    let plans = package
        .inspect_with_external_references(&bindings)
        .map_err(|error| failure(&error))?;
    let maximum = working
        .saturating_sub(package.retained_bytes())
        .saturating_sub(bindings.retained_bytes())
        / 2;
    drop(bindings);
    drop(external);
    let mut material = MaterialBuffer::default();
    let mut reports = Vec::new();
    let mut signatures = Vec::new();
    for plan in plans {
        let mut certificates = Vec::new();
        for certificate in &plan.certificates {
            certificates.push(material.certificate(certificate, maximum)?);
        }
        let mut revocation_lists = Vec::with_capacity(plan.revocation_lists.len());
        for list in &plan.revocation_lists {
            revocation_lists.push(material.append(list, maximum)?);
        }
        let mut ocsp_responses = Vec::with_capacity(plan.ocsp_responses.len());
        for response in &plan.ocsp_responses {
            ocsp_responses.push(material.append(response, maximum)?);
        }
        let mut timestamps = Vec::with_capacity(plan.timestamps.len());
        for timestamp in &plan.timestamps {
            timestamps.push(EmbeddedTimestamp {
                token: material.append(&timestamp.token, maximum)?,
                signed_xml: material.append(&timestamp.signed_xml, maximum)?,
                kind: timestamp.kind,
                property_index: timestamp.property_index,
                detached: timestamp.detached,
                preceding_validation_indexes: Vec::new(),
            });
        }
        let mut validation_timestamps = Vec::with_capacity(plan.validation_timestamps.len());
        for (index, timestamp) in plan.validation_timestamps.iter().enumerate() {
            validation_timestamps.push(EmbeddedTimestamp {
                token: material.append(&timestamp.token, maximum)?,
                signed_xml: material.append(&timestamp.signed_xml, maximum)?,
                kind: timestamp.kind,
                property_index: timestamp.property_index,
                detached: timestamp.detached,
                preceding_validation_indexes: timestamp
                    .preceding_validation_indexes(&plan.validation_timestamps[..index]),
            });
        }
        let values = plan.timestamp_validation_values;
        let timestamp_validation_values = if values.certificates.is_empty()
            && values.revocation_lists.is_empty()
            && values.ocsp_responses.is_empty()
            && values.problems.is_empty()
        {
            None
        } else {
            let mut append = |items: Vec<Vec<u8>>| {
                items
                    .iter()
                    .map(|bytes| material.append(bytes, maximum))
                    .collect::<Result<Vec<_>, _>>()
            };
            Some(TimestampValidationValues {
                certificates: append(
                    values
                        .certificates
                        .into_iter()
                        .map(|certificate| certificate.der)
                        .collect(),
                )?,
                revocation_lists: append(values.revocation_lists)?,
                ocsp_responses: append(values.ocsp_responses)?,
                problems: values.problems,
            })
        };
        signatures.push(SignatureMaterial {
            signed_info: material.append(&plan.signed_info, maximum)?,
            signature_value: material.append(&plan.signature_value, maximum)?,
            certificates,
            signer_indexes: plan.signer_indexes,
            revocation_lists,
            ocsp_responses,
            revocation_problems: plan.revocation_problems,
            timestamps,
            timestamp_problems: plan.timestamp_problems,
            validation_timestamps,
            validation_timestamp_problems: plan.validation_timestamp_problems,
            timestamp_validation_values,
        });
        reports.push(plan.report);
    }
    Ok(SignatureInspection {
        context,
        reports,
        signatures,
        certificates: Vec::new(),
        material,
        transfer,
    })
}

#[wasm_bindgen]
pub async fn inspect_signature_certificates(
    input: js_sys::Uint8Array,
    control: JsValue,
) -> Result<SignatureInspection, JsValue> {
    let context: TaskControl = office_wasm_bridge::from_control(control)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let bytes = input_bytes(&input, &context, &mut transfer).await?;
    let parsed = opc_signature_certificate::parse_certificate_chain(&bytes)
        .map_err(|error| failure(&error))?;
    let mut material = MaterialBuffer::default();
    let mut certificates = Vec::new();
    for certificate in &parsed {
        certificates.push(
            material.certificate(certificate, context.budget.max_working_bytes as usize / 2)?,
        );
    }
    Ok(SignatureInspection {
        context,
        reports: Vec::new(),
        signatures: Vec::new(),
        certificates,
        material,
        transfer,
    })
}

#[wasm_bindgen]
pub struct PackageSignaturePreparation {
    context: TaskControl,
    prepared: Option<PreparedPackageSignature>,
    material: MaterialBuffer,
    signing_material: SignatureMaterial,
    transfer: BoundaryCopyStats,
    timestamp_nonce: Option<[u8; TIMESTAMP_NONCE_BYTES]>,
}

#[wasm_bindgen]
impl PackageSignaturePreparation {
    pub fn copy_material(&mut self) -> Result<js_sys::Uint8Array, JsValue> {
        if self.prepared.is_none() {
            return Err(failure(
                "SIGNATURE_INVALID_OWNER: signature owner was consumed",
            ));
        }
        let retained = self
            .prepared
            .as_ref()
            .map_or(0, |prepared| prepared.package.retained_bytes());
        self.context
            .budget
            .check_output(self.material.bytes.len())
            .map_err(office_wasm_bridge::error_to_js)?;
        self.context
            .budget
            .check_working(
                retained
                    .saturating_add(self.material.bytes.capacity())
                    .saturating_add(self.material.bytes.len()),
            )
            .map_err(office_wasm_bridge::error_to_js)?;
        office_wasm_bridge::copy_bytes_out(&self.material.bytes, &mut self.transfer)
    }

    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'a> {
            context: &'a TaskControl,
            signature_part: &'a str,
            signature_algorithm: &'a office_io_common::opc_signature::SignatureAlgorithm,
            signing_material: &'a SignatureMaterial,
            byte_length: usize,
            material_assembly: &'a MaterialAssemblyStats,
            transfer: &'a BoundaryCopyStats,
        }
        let prepared = self
            .prepared
            .as_ref()
            .ok_or_else(|| failure("SIGNATURE_INVALID_OWNER: signature owner was consumed"))?;
        let template = prepared
            .template
            .as_ref()
            .ok_or_else(|| failure("SIGNATURE_INVALID_OWNER: missing signature template"))?;
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&Metadata {
            context: &self.context,
            signature_part: &prepared.signature_part,
            signature_algorithm: &template.algorithm,
            signing_material: &self.signing_material,
            byte_length: self.material.bytes.len(),
            material_assembly: &self.material.assembly,
            transfer: &self.transfer,
        })
    }

    /// Consume the preparation once. Errors also release all retained package
    /// state. The Worker verifies key/certificate matching before this call.
    pub fn finish_signature(&mut self, input: js_sys::Uint8Array) -> Result<ExportResult, JsValue> {
        if self.timestamp_nonce.is_some() {
            return Err(failure(
                "SIGNATURE_INVALID_OWNER: a timestamp response is outstanding",
            ));
        }
        let prepared = self
            .prepared
            .take()
            .ok_or_else(|| failure("SIGNATURE_INVALID_OWNER: signature owner was consumed"))?;
        let signature = office_wasm_bridge::copy_bytes_in(&input, 16 * 1024, &mut self.transfer)?;
        let bytes = prepared
            .finish(&signature)
            .map_err(|error| failure(&error))?;
        self.context
            .budget
            .check_output(bytes.len())
            .map_err(office_wasm_bridge::error_to_js)?;
        Ok(ExportResult::from_parts(
            bytes,
            Vec::new(),
            self.context.clone(),
            self.transfer.clone(),
        ))
    }

    /// Create one independent DER TSP request from the original signature.
    pub fn create_timestamp_request(
        &mut self,
        value: js_sys::Uint8Array,
        nonce: js_sys::Uint8Array,
    ) -> Result<js_sys::Uint8Array, JsValue> {
        if self.timestamp_nonce.is_some() || nonce.length() != TIMESTAMP_NONCE_BYTES as u32 {
            return Err(failure(
                "SIGNATURE_INVALID_INPUT: invalid timestamp request or nonce",
            ));
        }
        let template = self
            .prepared
            .as_mut()
            .and_then(|prepared| prepared.template.as_mut())
            .ok_or_else(|| failure("SIGNATURE_INVALID_OWNER: signature owner was consumed"))?;
        let value = office_wasm_bridge::copy_bytes_in(&value, 16 * 1024, &mut self.transfer)?;
        let nonce = office_wasm_bridge::copy_bytes_in(
            &nonce,
            TIMESTAMP_NONCE_BYTES as u32,
            &mut self.transfer,
        )?;
        let nonce: [u8; TIMESTAMP_NONCE_BYTES] = nonce
            .as_slice()
            .try_into()
            .map_err(|_| failure("SIGNATURE_INVALID_INPUT: invalid timestamp nonce size"))?;
        let request = template
            .timestamp_request(&value, &nonce)
            .map_err(|error| failure(&error))?;
        let bytes = office_wasm_bridge::copy_bytes_out(&request, &mut self.transfer)?;
        self.timestamp_nonce = Some(nonce);
        Ok(bytes)
    }

    /// Consume the pending timestamp request and its retained native template.
    pub fn finish_timestamped_signature(
        &mut self,
        reply: js_sys::Uint8Array,
    ) -> Result<ExportResult, JsValue> {
        let nonce = self
            .timestamp_nonce
            .take()
            .ok_or_else(|| failure("SIGNATURE_INVALID_OWNER: missing timestamp request"))?;
        let prepared = self
            .prepared
            .take()
            .ok_or_else(|| failure("SIGNATURE_INVALID_OWNER: signature owner was consumed"))?;
        let response = office_wasm_bridge::copy_bytes_in(
            &reply,
            TIMESTAMP_RESPONSE_LIMIT as u32,
            &mut self.transfer,
        )?;
        let output = prepared
            .finish_timestamped(&response, &nonce)
            .map_err(|error| failure(&error))?;
        self.context
            .budget
            .check_output(output.len())
            .map_err(office_wasm_bridge::error_to_js)?;
        Ok(ExportResult::from_parts(
            output,
            Vec::new(),
            self.context.clone(),
            self.transfer.clone(),
        ))
    }
}

#[wasm_bindgen]
pub async fn prepare_package_signature(
    input: js_sys::Uint8Array,
    certificates: js_sys::Uint8Array,
    control: JsValue,
    options: JsValue,
) -> Result<PackageSignaturePreparation, JsValue> {
    let context: TaskControl = office_wasm_bridge::from_control(control)?;
    let options: SignatureCreationOptions = office_wasm_bridge::from_control(options)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 2,
        ..Default::default()
    };
    context
        .budget
        .check_input((input.length() as usize).saturating_add(certificates.length() as usize))
        .map_err(office_wasm_bridge::error_to_js)?;
    let bytes = input_bytes(&input, &context, &mut transfer).await?;
    let certificates = office_wasm_bridge::copy_bytes_in(
        &certificates,
        opc_signature_certificate::CERTIFICATE_BYTE_LIMIT as u32,
        &mut transfer,
    )?;
    context
        .budget
        .check_input(bytes.len().saturating_add(certificates.len()))
        .map_err(office_wasm_bridge::error_to_js)?;
    let package = SignaturePackage::read(
        &bytes,
        context.budget.max_working_bytes as usize,
        context.budget.max_output_bytes as usize,
    )
    .map_err(|error| failure(&error))?;
    let prepared = package
        .prepare(&certificates, &options)
        .map_err(|error| failure(&error))?;
    let template = prepared
        .template
        .as_ref()
        .ok_or_else(|| failure("SIGNATURE_INVALID_OWNER: missing signature template"))?;
    let maximum = (context.budget.max_working_bytes as usize)
        .saturating_sub(prepared.package.retained_bytes())
        / 2;
    let mut material = MaterialBuffer::default();
    let mut certificates = Vec::new();
    for certificate in &template.certificates {
        certificates.push(material.certificate(certificate, maximum)?);
    }
    let signing_material = SignatureMaterial {
        signed_info: material.append(&template.signed_info, maximum)?,
        signature_value: material.append(&[], maximum)?,
        certificates,
        signer_indexes: None,
        revocation_lists: Vec::new(),
        ocsp_responses: Vec::new(),
        revocation_problems: Vec::new(),
        timestamps: Vec::new(),
        timestamp_problems: Vec::new(),
        validation_timestamps: Vec::new(),
        validation_timestamp_problems: Vec::new(),
        timestamp_validation_values: None,
    };
    Ok(PackageSignaturePreparation {
        context,
        prepared: Some(prepared),
        material,
        signing_material,
        transfer,
        timestamp_nonce: None,
    })
}

#[wasm_bindgen]
pub struct PackageArchiveTimestampPreparation {
    context: TaskControl,
    prepared: Option<PreparedPackageArchiveTimestamp>,
    nonce: [u8; TIMESTAMP_NONCE_BYTES],
    request: Vec<u8>,
    transfer: BoundaryCopyStats,
    external: Vec<RetainedExternalReference>,
}

#[wasm_bindgen]
impl PackageArchiveTimestampPreparation {
    /// The retained size lets the Worker bound the network response while this owner lives.
    pub fn retained_bytes(&self) -> usize {
        self.prepared.as_ref().map_or(0, |prepared| {
            self.external
                .iter()
                .fold(prepared.retained_bytes(), |bytes, reference| {
                    bytes.saturating_add(reference.bytes.len())
                })
        })
    }

    pub fn copy_request(&mut self) -> Result<js_sys::Uint8Array, JsValue> {
        if self.prepared.is_none() {
            return Err(failure(
                "SIGNATURE_INVALID_OWNER: archive preparation was consumed",
            ));
        }
        office_wasm_bridge::copy_bytes_out(&self.request, &mut self.transfer)
    }

    /// Consume the package once, including when the TSA returns an invalid response.
    pub fn finish_archive_timestamp(
        &mut self,
        reply: js_sys::Uint8Array,
    ) -> Result<ExportResult, JsValue> {
        let retained = self.retained_bytes();
        let prepared = self
            .prepared
            .take()
            .ok_or_else(|| failure("SIGNATURE_INVALID_OWNER: archive preparation was consumed"))?;
        let external = std::mem::take(&mut self.external);
        self.context
            .budget
            .check_input(reply.length() as usize)
            .map_err(office_wasm_bridge::error_to_js)?;
        self.context
            .budget
            .check_working(retained.saturating_add(reply.length() as usize))
            .map_err(office_wasm_bridge::error_to_js)?;
        let response = office_wasm_bridge::copy_bytes_in(
            &reply,
            TIMESTAMP_RESPONSE_LIMIT as u32,
            &mut self.transfer,
        )?;
        let output = prepared
            .finish_with_external_references(&response, &self.nonce, &external_bindings(&external)?)
            .map_err(|error| failure(&error))?;
        Ok(ExportResult::from_parts(
            output,
            Vec::new(),
            self.context.clone(),
            self.transfer.clone(),
        ))
    }
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ArchiveOptions {
    part_name: String,
    #[serde(default)]
    evidence: Vec<ArchiveEvidenceDescriptor>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct ArchiveEvidenceDescriptor {
    kind: ArchiveEvidenceKind,
    timestamp_index: Option<usize>,
}

#[wasm_bindgen]
pub async fn prepare_package_archive_timestamp_with_references(
    input: js_sys::Uint8Array,
    nonce: js_sys::Uint8Array,
    control: JsValue,
    options: JsValue,
    sources: Option<js_sys::Array>,
    reference_uris: Option<js_sys::Array>,
    reference_sources: Option<js_sys::Array>,
) -> Result<PackageArchiveTimestampPreparation, JsValue> {
    let context: TaskControl = office_wasm_bridge::from_control(control)?;
    let options: ArchiveOptions = office_wasm_bridge::from_control(options)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 2,
        ..Default::default()
    };
    let sources = sources.unwrap_or_default();
    if sources.length() as usize != options.evidence.len() || sources.length() > 512 {
        return Err(failure(
            "SIGNATURE_INVALID_INPUT: archive evidence descriptors and buffers do not match",
        ));
    }
    let mut inputs = Vec::with_capacity(options.evidence.len());
    let mut evidence_bytes = 0_usize;
    for (index, value) in sources.iter().enumerate() {
        let source: js_sys::Uint8Array = value
            .dyn_into()
            .map_err(|_| failure("SIGNATURE_INVALID_INPUT: invalid archive evidence buffer"))?;
        if source.length() == 0
            || source.length() as usize > options.evidence[index].kind.input_limit()
        {
            return Err(failure(
                "SIGNATURE_TIMESTAMP_BUDGET: archive evidence buffer size",
            ));
        }
        evidence_bytes = evidence_bytes.saturating_add(source.length() as usize);
        inputs.push(source);
    }
    let references = ExternalReferenceInputs::read(reference_uris, reference_sources)?;
    let total_input = (input.length() as usize)
        .saturating_add(nonce.length() as usize)
        .saturating_add(evidence_bytes)
        .saturating_add(references.bytes);
    context
        .budget
        .check_input(total_input)
        .map_err(office_wasm_bridge::error_to_js)?;
    context
        .budget
        .check_working(total_input.saturating_mul(2))
        .map_err(office_wasm_bridge::error_to_js)?;
    let nonce =
        office_wasm_bridge::copy_bytes_in(&nonce, TIMESTAMP_NONCE_BYTES as u32, &mut transfer)?;
    let nonce: [u8; TIMESTAMP_NONCE_BYTES] = nonce
        .as_slice()
        .try_into()
        .map_err(|_| failure("SIGNATURE_INVALID_INPUT: invalid archive timestamp nonce size"))?;
    let bytes = input_bytes(&input, &context, &mut transfer).await?;
    let package = SignaturePackage::read(
        &bytes,
        context.budget.max_working_bytes as usize,
        context.budget.max_output_bytes as usize,
    )
    .map_err(|error| failure(&error))?;
    context
        .budget
        .check_working(
            package
                .retained_bytes()
                .saturating_add(evidence_bytes.saturating_mul(2))
                .saturating_add(references.bytes),
        )
        .map_err(office_wasm_bridge::error_to_js)?;
    let raw = inputs
        .iter()
        .zip(&options.evidence)
        .map(|(input, entry)| {
            office_wasm_bridge::copy_bytes_in(input, entry.kind.input_limit() as u32, &mut transfer)
        })
        .collect::<Result<Vec<_>, _>>()?;
    let evidence = raw
        .iter()
        .zip(&options.evidence)
        .map(|(bytes, entry)| ArchiveEvidence::new(entry.timestamp_index, entry.kind, bytes))
        .collect::<Vec<_>>();
    let external = references.copy(&mut transfer)?;
    let prepared = package
        .prepare_archive_with_inputs(
            options.part_name,
            &evidence,
            evidence_bytes,
            &external_bindings(&external)?,
        )
        .map_err(|error| failure(&error))?;
    let request = prepared.request(&nonce).map_err(|error| failure(&error))?;
    Ok(PackageArchiveTimestampPreparation {
        context,
        prepared: Some(prepared),
        nonce,
        request,
        transfer,
        external,
    })
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct RemovalOptions {
    part_names: Option<Vec<String>>,
}

#[wasm_bindgen]
pub async fn remove_package_signatures(
    input: js_sys::Uint8Array,
    control: JsValue,
    options: JsValue,
) -> Result<ExportResult, JsValue> {
    let context: TaskControl = office_wasm_bridge::from_control(control)?;
    let options: RemovalOptions = office_wasm_bridge::from_control(options)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 2,
        ..Default::default()
    };
    let bytes = input_bytes(&input, &context, &mut transfer).await?;
    let package = SignaturePackage::read(
        &bytes,
        context.budget.max_working_bytes as usize,
        context.budget.max_output_bytes as usize,
    )
    .map_err(|error| failure(&error))?;
    let selected = options
        .part_names
        .map(|names| names.into_iter().collect::<BTreeSet<_>>());
    let bytes = package
        .remove(selected.as_ref())
        .map_err(|error| failure(&error))?;
    Ok(ExportResult::from_parts(
        bytes,
        Vec::new(),
        context,
        transfer,
    ))
}

#[cfg(test)]
#[path = "signature_wasm_tests.rs"]
mod tests;
