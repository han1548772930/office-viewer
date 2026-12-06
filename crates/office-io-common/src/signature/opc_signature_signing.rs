//! Office-compatible package/Office signature objects and SignedInfo.
//!
//! Adapted from ONLYOFFICE OOXMLSigner.cpp (GeneratePackageObject,
//! GenerateOfficeObject, GetRelsReference) at
//! 17bd0351dd86be42e98382086938e18969a4e7ab. Private keys never enter Rust.

use std::collections::{BTreeMap, BTreeSet};

use base64::prelude::{BASE64_STANDARD, Engine};
use serde::Deserialize;

use crate::conditional_format_xml::Element;
use crate::opc_signature;
use crate::opc_signature::{SignatureAlgorithm, XMLDSIG_NAMESPACE};
use crate::opc_signature_certificate::{CertificateInfo, DigestAlgorithm};
use crate::opc_signature_parts;
use crate::opc_signature_parts::ContentTypes;
use crate::opc_signature_timestamp;
use crate::opc_signature_xades;
use crate::opc_signature_xml;
use crate::opc_signature_xml::CanonicalContext;

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct SignatureCreationOptions {
    pub signing_time: String,
    #[serde(default)]
    pub purpose: String,
    #[serde(default)]
    pub setup_id: String,
    #[serde(default)]
    pub signature_algorithm: Option<String>,
    #[serde(default)]
    pub timestamped: bool,
}

/// A parsed, retained template survives the asynchronous private-key operation.
/// Completion inserts SignatureValue into that exact template without rebuilding
/// any signed objects or borrowing a WASM view across a Promise.
#[derive(Debug)]
#[non_exhaustive]
pub struct SignatureTemplate {
    pub root: Element,
    pub signed_info: Vec<u8>,
    pub algorithm: SignatureAlgorithm,
    pub certificates: Vec<CertificateInfo>,
}

fn ds(name: &str) -> Element {
    Element::new(XMLDSIG_NAMESPACE, name)
}

fn digest_nodes(reference: &mut Element, bytes: &[u8]) {
    let mut method = ds("DigestMethod");
    method.set_attr("Algorithm", opc_signature::SHA256_URI);
    reference.push(method);
    let mut value = ds("DigestValue");
    value.set_text(BASE64_STANDARD.encode(DigestAlgorithm::Sha256.digest(bytes)));
    reference.push(value);
}

fn c14n_transform(reference: &mut Element) {
    let mut transforms = ds("Transforms");
    let mut transform = ds("Transform");
    transform.set_attr("Algorithm", opc_signature_xml::C14N);
    transforms.push(transform);
    reference.push(transforms);
}

fn canonical(node: &Element, maximum: usize) -> Result<Vec<u8>, String> {
    let mut context = CanonicalContext::default();
    context
        .namespaces
        .insert(String::new(), XMLDSIG_NAMESPACE.into());
    opc_signature_xml::canonicalize_element(
        node,
        &context,
        opc_signature_xml::C14N,
        &BTreeSet::new(),
        maximum,
    )
}

fn manifest(
    parts: &BTreeMap<String, Vec<u8>>,
    content: &ContentTypes,
    maximum: usize,
) -> Result<Element, String> {
    let mut manifest = ds("Manifest");
    for (name, bytes) in parts {
        if opc_signature_parts::excluded_from_content_signature(name, content)? {
            continue;
        }
        let content_type = content.for_part(name)?;
        let mut reference = ds("Reference");
        reference.set_attr(
            "URI",
            format!(
                "{}?ContentType={content_type}",
                opc_signature_parts::encode_part_uri(name)?
            ),
        );
        if content_type == opc_signature_parts::RELATIONSHIPS_CONTENT_TYPE {
            opc_signature_parts::relationship_source(name)?;
            let entries =
                opc_signature_parts::relationships(opc_signature_parts::part_xml(parts, name)?)?;
            let selected: BTreeSet<String> = entries
                .iter()
                .filter(|entry| opc_signature_parts::relationship_needs_signature(entry))
                .map(|entry| entry.id.clone())
                .collect();
            if selected.is_empty() {
                continue;
            }
            let mut transforms = ds("Transforms");
            let mut relationship = ds("Transform");
            relationship.set_attr("Algorithm", opc_signature_parts::RELATIONSHIP_TRANSFORM);
            for id in &selected {
                let mut selector = Element::prefixed(
                    opc_signature_parts::SIGNATURE_NAMESPACE,
                    "mdssi",
                    "RelationshipReference",
                );
                selector.set_attr("xmlns:mdssi", opc_signature_parts::SIGNATURE_NAMESPACE);
                selector.set_attr("SourceId", id);
                relationship.push(selector);
            }
            transforms.push(relationship);
            let mut canonical = ds("Transform");
            canonical.set_attr("Algorithm", opc_signature_xml::C14N);
            transforms.push(canonical);
            reference.push(transforms);
            let (bytes, _) = opc_signature_parts::relationship_transform(
                opc_signature_parts::part_xml(parts, name)?,
                &selected,
                &BTreeSet::new(),
                opc_signature_xml::C14N,
                maximum,
            )?;
            digest_nodes(&mut reference, &bytes);
        } else {
            digest_nodes(&mut reference, bytes);
        }
        manifest.push(reference);
        if manifest.children.len() > opc_signature_parts::MAXIMUM_REFERENCES {
            return Err("SIGNATURE_MEMORY_LIMIT: Manifest exceeds its reference budget".into());
        }
    }
    if manifest.children.is_empty() {
        return Err("SIGNATURE_INVALID_PACKAGE: no content parts to sign".into());
    }
    Ok(manifest)
}

fn package_object(
    parts: &BTreeMap<String, Vec<u8>>,
    content: &ContentTypes,
    options: &SignatureCreationOptions,
    maximum: usize,
) -> Result<Element, String> {
    let mut object = ds("Object");
    object.set_attr("Id", "idPackageObject");
    object.push(manifest(parts, content, maximum)?);
    let mut properties = ds("SignatureProperties");
    let mut property = ds("SignatureProperty");
    property.set_attr("Id", "idSignatureTime");
    property.set_attr("Target", "#idPackageSignature");
    let mut time = Element::prefixed(
        opc_signature_parts::SIGNATURE_NAMESPACE,
        "mdssi",
        "SignatureTime",
    );
    time.set_attr("xmlns:mdssi", opc_signature_parts::SIGNATURE_NAMESPACE);
    let mut format = Element::prefixed(opc_signature_parts::SIGNATURE_NAMESPACE, "mdssi", "Format");
    format.set_text("YYYY-MM-DDThh:mm:ssTZD");
    time.push(format);
    let mut value = Element::prefixed(opc_signature_parts::SIGNATURE_NAMESPACE, "mdssi", "Value");
    value.set_text(&options.signing_time);
    time.push(value);
    property.push(time);
    properties.push(property);
    object.push(properties);
    Ok(object)
}

fn office_object(options: &SignatureCreationOptions) -> Element {
    let mut object = ds("Object");
    object.set_attr("Id", "idOfficeObject");
    let mut properties = ds("SignatureProperties");
    let mut property = ds("SignatureProperty");
    property.set_attr("Id", "idOfficeV1Details");
    property.set_attr("Target", "#idPackageSignature");
    let namespace = opc_signature::OFFICE_SIGNATURE_NAMESPACE;
    let mut details = Element::new(namespace, "SignatureInfoV1");
    details.set_attr("xmlns", namespace);
    // Only real product metadata is written; desktop device/OS details from the
    // upstream implementation are intentionally not fabricated for a browser.
    for (name, value) in [
        ("SetupID", options.setup_id.as_str()),
        ("SignatureText", ""),
        ("SignatureImage", ""),
        ("SignatureComments", options.purpose.as_str()),
        ("ApplicationVersion", "OfficeStudio 1.0"),
        (
            "SignatureProviderId",
            "{00000000-0000-0000-0000-000000000000}",
        ),
        ("SignatureProviderUrl", ""),
        ("SignatureProviderDetails", "9"),
        ("SignatureType", "2"),
    ] {
        let mut child = Element::new(namespace, name);
        child.set_text(value);
        details.push(child);
    }
    property.push(details);
    properties.push(property);
    object.push(properties);
    object
}

fn creation_algorithm(
    certificate: &CertificateInfo,
    requested: Option<&str>,
) -> Result<SignatureAlgorithm, String> {
    let uri = requested.unwrap_or(match certificate.public_key_algorithm.as_str() {
        "1.2.840.113549.1.1.1" => opc_signature::RSA_SHA256_URI,
        "1.2.840.10045.2.1" => match certificate.named_curve.as_deref() {
            Some("1.2.840.10045.3.1.7") => "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha256",
            Some("1.3.132.0.34") => "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha384",
            Some("1.3.132.0.35") => "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha512",
            _ => return Err("SIGNATURE_UNSUPPORTED_ALGORITHM: unsupported signing curve".into()),
        },
        _ => return Err("SIGNATURE_UNSUPPORTED_ALGORITHM: unsupported signing public key".into()),
    });
    let algorithm = SignatureAlgorithm::parse(uri)?;
    if matches!(algorithm.hash.as_str(), "SHA-1" | "SHA-224") {
        return Err(
            "SIGNATURE_UNSUPPORTED_ALGORITHM: new signatures require SHA-256 or stronger".into(),
        );
    }
    let compatible = match certificate.public_key_algorithm.as_str() {
        "1.2.840.113549.1.1.1" => algorithm.name != "ECDSA",
        "1.2.840.10045.2.1" => algorithm.name == "ECDSA",
        _ => false,
    };
    if !compatible {
        return Err(
            "SIGNATURE_KEY_MISMATCH: algorithm does not match certificate public key".into(),
        );
    }
    if !certificate.digital_signature_allowed {
        return Err(
            "SIGNATURE_INVALID_CERTIFICATE: key usage does not permit a document signature".into(),
        );
    }
    Ok(algorithm)
}

/// Prepare real OPC SignedInfo and X509Data. XML/package bytes are immutable
/// through signing, and the caller must prove key/certificate matching before
/// accepting completion. No certificate trust success is assumed here.
pub fn prepare_template(
    parts: &BTreeMap<String, Vec<u8>>,
    certificates: Vec<CertificateInfo>,
    options: &SignatureCreationOptions,
    maximum: usize,
) -> Result<SignatureTemplate, String> {
    if options.signing_time.is_empty()
        || options.signing_time.len() > 64
        || !options.signing_time.is_ascii()
        || options.purpose.len() > 4096
        || options.setup_id.len() > 1024
    {
        return Err("SIGNATURE_INVALID_INPUT: signature metadata exceeds its budget".into());
    }
    let signer = certificates
        .first()
        .ok_or("SIGNATURE_INVALID_CERTIFICATE: missing signing certificate")?;
    let algorithm = creation_algorithm(signer, options.signature_algorithm.as_deref())?;
    let content =
        ContentTypes::parse(opc_signature_parts::part_xml(parts, "[Content_Types].xml")?)?;
    let package = package_object(parts, &content, options, maximum)?;
    let office = office_object(options);
    let xades = options
        .timestamped
        .then(|| opc_signature_xades::create_properties(signer, &options.signing_time, maximum))
        .transpose()?;
    let mut signed_info = ds("SignedInfo");
    let mut canonicalization = ds("CanonicalizationMethod");
    canonicalization.set_attr("Algorithm", opc_signature_xml::C14N);
    signed_info.push(canonicalization);
    let mut method = ds("SignatureMethod");
    method.set_attr("Algorithm", &algorithm.uri);
    signed_info.push(method);
    for object in [&package, &office] {
        let mut reference = ds("Reference");
        reference.set_attr("Type", "http://www.w3.org/2000/09/xmldsig#Object");
        reference.set_attr(
            "URI",
            format!(
                "#{}",
                opc_signature_parts::required_attribute(object, "Id")?
            ),
        );
        c14n_transform(&mut reference);
        digest_nodes(&mut reference, &canonical(object, maximum)?);
        signed_info.push(reference);
    }
    if let Some((_, canonical)) = &xades {
        let mut reference = ds("Reference");
        reference.set_attr("Type", opc_signature_xades::PROPERTIES_TYPE);
        reference.set_attr("URI", opc_signature_xades::PROPERTIES_REFERENCE);
        c14n_transform(&mut reference);
        digest_nodes(&mut reference, canonical);
        signed_info.push(reference);
    }
    let bytes = canonical(&signed_info, maximum)?;
    let mut root = ds("Signature");
    root.set_attr("xmlns", XMLDSIG_NAMESPACE);
    root.set_attr("Id", "idPackageSignature");
    root.push(signed_info);
    root.push(ds("SignatureValue"));
    let mut key_info = ds("KeyInfo");
    let mut data = ds("X509Data");
    for certificate in &certificates {
        let mut node = ds("X509Certificate");
        node.set_text(BASE64_STANDARD.encode(&certificate.der));
        data.push(node);
    }
    key_info.push(data);
    root.push(key_info);
    root.push(package);
    root.push(office);
    if let Some((object, _)) = xades {
        root.push(object);
    }
    root.validate_fragment()?;
    if root.rendered_size() > maximum {
        return Err("SIGNATURE_MEMORY_LIMIT: XML signature exceeds its byte budget".into());
    }
    Ok(SignatureTemplate {
        root,
        signed_info: bytes,
        algorithm,
        certificates,
    })
}

impl SignatureTemplate {
    /// Consume the one retained template. RSA/ECDSA XMLDSIG values have bounded
    /// binary lengths; their cryptographic validity is verified in the Worker.
    pub fn finish(mut self, value: &[u8], maximum: usize) -> Result<Vec<u8>, String> {
        self.set_value(value)?;
        self.render(maximum)
    }

    /// Bind a fresh TSA request to the retained Office SignatureValue.
    pub fn timestamp_request(
        &mut self,
        value: &[u8],
        nonce: &[u8; opc_signature_timestamp::TIMESTAMP_NONCE_BYTES],
    ) -> Result<Vec<u8>, String> {
        self.set_value(value)?;
        opc_signature_timestamp::request(
            &opc_signature_xades::canonical_signature_value(&self.root)?,
            nonce,
        )
    }

    /// Finish the template only after the nonce and SignatureValue match the response.
    pub fn finish_timestamped(
        mut self,
        response: &[u8],
        nonce: &[u8; opc_signature_timestamp::TIMESTAMP_NONCE_BYTES],
        maximum: usize,
    ) -> Result<Vec<u8>, String> {
        let signature = opc_signature_xades::canonical_signature_value(&self.root)?;
        let token =
            opc_signature_timestamp::checked_response(response, &signature, nonce, maximum)?;
        opc_signature_xades::attach_timestamp(&mut self.root, token)?;
        self.render(maximum)
    }

    fn set_value(&mut self, value: &[u8]) -> Result<(), String> {
        if value.is_empty() || value.len() > 16 * 1024 {
            return Err("SIGNATURE_INVALID_INPUT: invalid SignatureValue size".into());
        }
        if self.algorithm.name == "ECDSA" {
            let coordinate = match self.certificates[0].named_curve.as_deref() {
                Some("1.2.840.10045.3.1.7") => 32,
                Some("1.3.132.0.34") => 48,
                Some("1.3.132.0.35") => 66,
                _ => return Err("SIGNATURE_UNSUPPORTED_ALGORITHM: unsupported curve".into()),
            };
            if value.len() != coordinate * 2 {
                return Err(
                    "SIGNATURE_INVALID_INPUT: ECDSA SignatureValue is not fixed-width r || s"
                        .into(),
                );
            }
        }
        let index = self
            .root
            .children
            .iter()
            .position(|node| node.is(XMLDSIG_NAMESPACE, "SignatureValue"))
            .ok_or("SIGNATURE_INVALID_XML: template lacks SignatureValue")?;
        self.root.children[index].set_text(BASE64_STANDARD.encode(value));
        Ok(())
    }

    fn render(self, maximum: usize) -> Result<Vec<u8>, String> {
        if self.root.rendered_size() > maximum {
            return Err(
                "SIGNATURE_MEMORY_LIMIT: completed signature exceeds its byte budget".into(),
            );
        }
        Ok(self.root.render().into_bytes())
    }
}
