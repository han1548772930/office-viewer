//! Bounded public evidence for Office certificate path verification.

use office_io_common::opc_signature_certificate;
use office_io_common::opc_signature_certificate::CertificateSignatureAlgorithm;
use office_io_common::opc_signature_crl;
use office_io_common::opc_signature_crl::CrlMetadata;
use office_io_common::opc_signature_ocsp;
use office_io_common::opc_signature_ocsp::OcspMetadata;
use office_io_common::opc_signature_timestamp;
use office_wasm_bridge;
use office_wasm_bridge::{BoundaryCopyStats, TaskControl, TaskKind};
use serde::Serialize;
use wasm_bindgen::prelude::wasm_bindgen;
use wasm_bindgen::{JsCast, JsValue};

use crate::signature_wasm;
use crate::signature_wasm::{
    ByteSpan, CertificateMaterial, EcdsaSignatureSpan, MaterialAssemblyStats, MaterialBuffer,
};

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct RevocationList {
    info: CrlMetadata,
    signed_list: ByteSpan,
    issuer_name: ByteSpan,
    signature_value: ByteSpan,
    ecdsa_signatures: Vec<EcdsaSignatureSpan>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Timestamp {
    generated_at_ms: u64,
    algorithm: CertificateSignatureAlgorithm,
    signed_attributes: ByteSpan,
    signature_value: ByteSpan,
    ecdsa_signatures: Vec<EcdsaSignatureSpan>,
    signer_index: usize,
    certificates: Vec<CertificateMaterial>,
    embedded_certificate_count: usize,
    revocation_lists: Vec<ByteSpan>,
    ocsp_responses: Vec<ByteSpan>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct OcspResponse {
    info: OcspMetadata,
    signed_response: ByteSpan,
    signature_value: ByteSpan,
    ecdsa_signatures: Vec<EcdsaSignatureSpan>,
    certificates: Vec<CertificateMaterial>,
}

#[wasm_bindgen]
pub struct SignatureEvidence {
    context: TaskControl,
    material: MaterialBuffer,
    revocation_list: Option<RevocationList>,
    timestamp: Option<Timestamp>,
    ocsp_response: Option<OcspResponse>,
    ocsp_query: bool,
    problem: Option<String>,
    transfer: BoundaryCopyStats,
}

#[wasm_bindgen]
impl SignatureEvidence {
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
            byte_length: usize,
            material_assembly: &'a MaterialAssemblyStats,
            transfer: &'a BoundaryCopyStats,
            revocation_list: &'a Option<RevocationList>,
            timestamp: &'a Option<Timestamp>,
            ocsp_response: &'a Option<OcspResponse>,
            ocsp_query: bool,
            problem: &'a Option<String>,
        }
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&Metadata {
            context: &self.context,
            byte_length: self.material.bytes.len(),
            material_assembly: &self.material.assembly,
            transfer: &self.transfer,
            revocation_list: &self.revocation_list,
            timestamp: &self.timestamp,
            ocsp_response: &self.ocsp_response,
            ocsp_query: self.ocsp_query,
            problem: &self.problem,
        })
    }
}

impl SignatureEvidence {
    fn invalid(context: TaskControl, transfer: BoundaryCopyStats, problem: String) -> Self {
        Self {
            context,
            material: MaterialBuffer::default(),
            revocation_list: None,
            timestamp: None,
            ocsp_response: None,
            ocsp_query: false,
            problem: Some(problem),
            transfer,
        }
    }
}

#[wasm_bindgen]
pub async fn inspect_signature_crl(
    input: js_sys::Uint8Array,
    control: JsValue,
    serials: JsValue,
) -> Result<SignatureEvidence, JsValue> {
    let context: TaskControl = office_wasm_bridge::from_control(control)?;
    let serials: Vec<String> = office_wasm_bridge::from_control(serials)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 2,
        ..Default::default()
    };
    if input.length() as usize > opc_signature_crl::CRL_FILE_BYTE_LIMIT {
        return Err(signature_wasm::failure(
            "SIGNATURE_CRL_BUDGET: CRL file size",
        ));
    }
    let bytes = signature_wasm::input_bytes(&input, &context, &mut transfer).await?;
    let available =
        (context.budget.max_working_bytes as usize).saturating_sub(bytes.len().saturating_mul(2));
    let parsed = opc_signature_crl::decode_file(&bytes).and_then(|decoded| {
        let working = available.saturating_sub(decoded.len());
        opc_signature_crl::inspect(&decoded, &serials, working)
    });
    let list = match parsed {
        Ok(list) => list,
        Err(problem) => {
            return Ok(SignatureEvidence::invalid(context, transfer, problem));
        }
    };
    let maximum = available / 3;
    let mut material = MaterialBuffer::default();
    let mut ecdsa_signatures = Vec::new();
    for (coordinate_bytes, signature) in list.ecdsa_signatures {
        ecdsa_signatures.push(EcdsaSignatureSpan {
            coordinate_bytes,
            bytes: material.append(&signature, maximum)?,
        });
    }
    let revocation_list = RevocationList {
        info: list.metadata,
        signed_list: material.append(&list.tbs, maximum)?,
        issuer_name: material.append(&list.issuer_name, maximum)?,
        signature_value: material.append(&list.signature, maximum)?,
        ecdsa_signatures,
    };
    Ok(SignatureEvidence {
        context,
        material,
        revocation_list: Some(revocation_list),
        timestamp: None,
        ocsp_response: None,
        ocsp_query: false,
        problem: None,
        transfer,
    })
}

#[wasm_bindgen]
pub async fn inspect_signature_timestamp(
    input: js_sys::Uint8Array,
    signed_xml: js_sys::Uint8Array,
    control: JsValue,
    prehashed: Option<bool>,
    certificate_inputs: Option<js_sys::Array>,
) -> Result<SignatureEvidence, JsValue> {
    let context: TaskControl = office_wasm_bridge::from_control(control)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let mut input_bytes = (input.length() as usize).saturating_add(signed_xml.length() as usize);
    let mut candidates = Vec::new();
    let mut certificate_bytes = 0_usize;
    if let Some(certificate_inputs) = certificate_inputs {
        if certificate_inputs.length() > 32 {
            return Err(signature_wasm::failure(
                "SIGNATURE_TIMESTAMP_BUDGET: too many timestamp certificates",
            ));
        }
        for value in certificate_inputs.iter() {
            let bytes = value.dyn_into::<js_sys::Uint8Array>().map_err(|_| {
                signature_wasm::failure(
                    "SIGNATURE_INVALID_CERTIFICATE: invalid timestamp certificate bytes",
                )
            })?;
            let length = bytes.length() as usize;
            if length == 0 || length > opc_signature_certificate::CERTIFICATE_BYTE_LIMIT {
                return Err(signature_wasm::failure(
                    "SIGNATURE_TIMESTAMP_BUDGET: timestamp certificate size",
                ));
            }
            certificate_bytes = certificate_bytes.saturating_add(length);
            candidates.push(bytes);
        }
        input_bytes = input_bytes.saturating_add(certificate_bytes);
    }
    if input.length() as usize > opc_signature_timestamp::TIMESTAMP_BYTE_LIMIT
        || signed_xml.length() as usize > opc_signature_timestamp::TIMESTAMP_INPUT_LIMIT
    {
        return Err(signature_wasm::failure(
            "SIGNATURE_TIMESTAMP_BUDGET: evidence input size",
        ));
    }
    context
        .budget
        .check_input(input_bytes)
        .map_err(office_wasm_bridge::error_to_js)?;
    context
        .budget
        .check_working(input_bytes.saturating_mul(2))
        .map_err(office_wasm_bridge::error_to_js)?;
    let token = signature_wasm::input_bytes(&input, &context, &mut transfer).await?;
    let signed_xml = office_wasm_bridge::copy_bytes_in(
        &signed_xml,
        opc_signature_timestamp::TIMESTAMP_INPUT_LIMIT as u32,
        &mut transfer,
    )?;
    let available =
        (context.budget.max_working_bytes as usize).saturating_sub(input_bytes.saturating_mul(2));
    let supplemental_budget = certificate_bytes.saturating_mul(16);
    if supplemental_budget > available {
        return Ok(SignatureEvidence::invalid(
            context,
            transfer,
            "SIGNATURE_TIMESTAMP_BUDGET: supplemental certificates exceed working memory".into(),
        ));
    }
    let mut certificates = Vec::new();
    for certificate in candidates {
        let der = office_wasm_bridge::copy_bytes_in(
            &certificate,
            opc_signature_certificate::CERTIFICATE_BYTE_LIMIT as u32,
            &mut transfer,
        )?;
        certificates.push(
            opc_signature_certificate::parse_certificate(&der)
                .map_err(|error| signature_wasm::failure(&error))?,
        );
    }
    let expected = if prehashed == Some(true) {
        opc_signature_timestamp::TimestampInput::Imprint(&signed_xml)
    } else {
        opc_signature_timestamp::TimestampInput::Bytes(&signed_xml)
    };
    let timestamp = opc_signature_timestamp::inspect_with_certificates(
        &token,
        expected,
        certificates,
        available - supplemental_budget,
    );
    let timestamp = match timestamp {
        Ok(timestamp) => timestamp,
        Err(problem) => return Ok(SignatureEvidence::invalid(context, transfer, problem)),
    };
    let maximum = available / 3;
    let mut material = MaterialBuffer::default();
    let mut certificates = Vec::with_capacity(timestamp.certificates.len());
    for certificate in &timestamp.certificates {
        certificates.push(material.certificate(certificate, maximum)?);
    }
    let mut revocation_lists = Vec::with_capacity(timestamp.revocation_lists.len());
    for list in &timestamp.revocation_lists {
        revocation_lists.push(material.append(list, maximum)?);
    }
    let mut ocsp_responses = Vec::with_capacity(timestamp.ocsp_responses.len());
    for response in &timestamp.ocsp_responses {
        ocsp_responses.push(material.append(response, maximum)?);
    }
    let mut ecdsa_signatures = Vec::new();
    if timestamp.algorithm.name == "ECDSA" {
        for coordinate_bytes in [32, 48, 66] {
            if let Ok(signature) =
                opc_signature_certificate::ecdsa_der_to_raw(&timestamp.signature, coordinate_bytes)
            {
                ecdsa_signatures.push(EcdsaSignatureSpan {
                    coordinate_bytes,
                    bytes: material.append(&signature, maximum)?,
                });
            }
        }
        if ecdsa_signatures.is_empty() {
            return Ok(SignatureEvidence::invalid(
                context,
                transfer,
                "SIGNATURE_INVALID_TIMESTAMP: malformed ECDSA signature".into(),
            ));
        }
    }
    let timestamp = Timestamp {
        generated_at_ms: timestamp.generated_at_ms,
        algorithm: timestamp.algorithm,
        signed_attributes: material.append(&timestamp.signed_attributes, maximum)?,
        signature_value: material.append(&timestamp.signature, maximum)?,
        ecdsa_signatures,
        signer_index: timestamp.signer_index,
        certificates,
        embedded_certificate_count: timestamp.embedded_certificate_count,
        revocation_lists,
        ocsp_responses,
    };
    Ok(SignatureEvidence {
        context,
        material,
        revocation_list: None,
        timestamp: Some(timestamp),
        ocsp_response: None,
        ocsp_query: false,
        problem: None,
        transfer,
    })
}

#[wasm_bindgen]
pub async fn inspect_signature_ocsp(
    input: js_sys::Uint8Array,
    control: JsValue,
) -> Result<SignatureEvidence, JsValue> {
    let context: TaskControl = office_wasm_bridge::from_control(control)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    if input.length() as usize > opc_signature_ocsp::RESPONSE_BYTE_LIMIT {
        return Err(signature_wasm::failure(
            "SIGNATURE_OCSP_BUDGET: response size",
        ));
    }
    let bytes = signature_wasm::input_bytes(&input, &context, &mut transfer).await?;
    let available =
        (context.budget.max_working_bytes as usize).saturating_sub(bytes.len().saturating_mul(2));
    let response = match opc_signature_ocsp::inspect(&bytes, available) {
        Ok(response) => response,
        Err(problem) => return Ok(SignatureEvidence::invalid(context, transfer, problem)),
    };
    let maximum = available / 3;
    let mut material = MaterialBuffer::default();
    let certificates = response
        .certificates
        .iter()
        .map(|certificate| material.certificate(certificate, maximum))
        .collect::<Result<Vec<_>, _>>()?;
    let mut ecdsa_signatures = Vec::new();
    for coordinate_bytes in [32, 48, 66] {
        if let Ok(signature) =
            opc_signature_certificate::ecdsa_der_to_raw(&response.signature, coordinate_bytes)
        {
            ecdsa_signatures.push(EcdsaSignatureSpan {
                coordinate_bytes,
                bytes: material.append(&signature, maximum)?,
            });
        }
    }
    let ocsp_response = OcspResponse {
        info: response.info,
        signed_response: material.append(&response.tbs, maximum)?,
        signature_value: material.append(&response.signature, maximum)?,
        ecdsa_signatures,
        certificates,
    };
    Ok(SignatureEvidence {
        context,
        material,
        revocation_list: None,
        timestamp: None,
        ocsp_response: Some(ocsp_response),
        ocsp_query: false,
        problem: None,
        transfer,
    })
}

#[wasm_bindgen]
pub fn create_signature_ocsp_query(
    control: JsValue,
    query: JsValue,
) -> Result<SignatureEvidence, JsValue> {
    let context: TaskControl = office_wasm_bridge::from_control(control)?;
    context
        .validate(TaskKind::OfficeSignature)
        .map_err(office_wasm_bridge::error_to_js)?;
    let query: opc_signature_ocsp::OcspQuery = office_wasm_bridge::from_control(query)?;
    let bytes =
        opc_signature_ocsp::request(&query).map_err(|error| signature_wasm::failure(&error))?;
    context
        .budget
        .check_output(bytes.len())
        .map_err(office_wasm_bridge::error_to_js)?;
    Ok(SignatureEvidence {
        context,
        material: MaterialBuffer {
            bytes,
            assembly: Default::default(),
        },
        revocation_list: None,
        timestamp: None,
        ocsp_response: None,
        ocsp_query: true,
        problem: None,
        transfer: BoundaryCopyStats {
            control_dto_conversions: 2,
            ..Default::default()
        },
    })
}
