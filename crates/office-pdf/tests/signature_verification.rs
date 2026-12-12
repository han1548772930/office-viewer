use office_pdf::{PdfSignatureStatus, inspect_pdf_signature_paths, inspect_pdf_signatures};

// A single native AcroForm signature with RSA SHA-256 detached CMS and a
// self-signed test certificate. The Contents reservation has zero padding.
const SIGNED: &[u8] = include_bytes!("fixtures/signed-detached.pdf");
const WORKING: usize = 16 * 1024 * 1024;
const OUTPUT: usize = 2 * 1024 * 1024;

#[test]
fn detached_signature_binds_the_exact_document_ranges_and_issuer_identity() {
    let result = inspect_pdf_signatures(SIGNED, None, WORKING, OUTPUT)
        .expect("inspect the self-signed native fixture");
    let [signature] = result.signatures.as_slice() else {
        panic!("expected one active AcroForm signature");
    };
    assert!(
        matches!(signature.status, PdfSignatureStatus::Pending),
        "the Worker must validate the key proof"
    );
    assert_eq!(signature.id, "pdf-signature-6-0");
    assert_eq!(signature.field_name.as_deref(), Some("Approval"));
    assert_eq!(
        signature.cert_subject.as_deref(),
        Some("CN=Office PDF Signature Fixture")
    );
    assert_eq!(signature.digest_valid, Some(true));
    assert!(
        signature.current_revision,
        "the signature covers the current PDF revision"
    );
    let proof = signature
        .proof
        .as_ref()
        .expect("return the CMS public key proof");
    assert_eq!(proof.algorithm.hash, "SHA-256");
    assert_eq!(proof.signature.byte_length, 256);
    assert_eq!(
        result.bytes.get(proof.signed_attributes.byte_offset),
        Some(&0x31)
    );
}

#[test]
fn changed_signed_bytes_and_invalid_range_have_separate_results() {
    let mut edited = SIGNED.to_vec();
    let offset = edited
        .windows(14)
        .position(|window| window == b"Signed fixture")
        .expect("locate the fixture's signed page content");
    edited[offset..offset + 6].copy_from_slice(b"Edited");
    let changed = inspect_pdf_signatures(&edited, None, WORKING, OUTPUT)
        .expect("the edited content is still a PDF");
    assert!(
        matches!(changed.signatures[0].status, PdfSignatureStatus::Modified),
        "digest mismatch marks an edit"
    );
    assert_eq!(changed.signatures[0].digest_valid, Some(false));
    assert!(
        changed.bytes.is_empty(),
        "changed signed bytes never produce a success-candidate proof"
    );

    let mut bad_range = SIGNED.to_vec();
    let marker = b"/ByteRange [0 ";
    let offset = bad_range
        .windows(marker.len())
        .position(|window| window == marker)
        .expect("read the native byte range");
    bad_range[offset + marker.len() - 2] = b'1';
    let malformed = inspect_pdf_signatures(&bad_range, None, WORKING, OUTPUT)
        .expect("keep invalid coverage as a signature report");
    assert!(
        matches!(malformed.signatures[0].status, PdfSignatureStatus::Invalid),
        "incomplete prefix coverage is invalid"
    );
    assert_eq!(malformed.signatures[0].digest_valid, None);
}

#[test]
fn a_later_incremental_revision_preserves_proof_only_for_the_earlier_revision() {
    let text = std::str::from_utf8(SIGNED).expect("read ASCII fixture");
    let prior_xref = text
        .rsplit_once("startxref\n")
        .expect("source xref cue")
        .1
        .lines()
        .next()
        .expect("original xref offset");
    let update = "7 0 obj\n<< /Subject (Later metadata) >>\nendobj\n";
    let mut updated = SIGNED.to_vec();
    let offset = updated.len();
    updated.extend_from_slice(update.as_bytes());
    let xref = updated.len();
    let trailer = format!(
        "xref\n7 1\n{offset:010} 00000 n \ntrailer\n<< /Size 8 /Root 1 0 R /Info 7 0 R /Prev {prior_xref} >>\nstartxref\n{xref}\n%%EOF\n"
    );
    updated.extend_from_slice(trailer.as_bytes());
    let report = inspect_pdf_signatures(&updated, None, WORKING, OUTPUT)
        .expect("read an incrementally updated PDF");
    let signature = &report.signatures[0];
    assert!(
        matches!(signature.status, PdfSignatureStatus::Pending),
        "the old digest still matches"
    );
    assert_eq!(signature.digest_valid, Some(true));
    assert!(
        !signature.current_revision,
        "the appended revision lies outside the signed bytes"
    );
}

#[test]
fn issuer_material_is_optional_and_never_truncates_the_signer_proof() {
    let basic = inspect_pdf_signatures(SIGNED, None, WORKING, OUTPUT).unwrap();
    let full = inspect_pdf_signature_paths(SIGNED, None, WORKING, OUTPUT, true, None).unwrap();
    assert!(full.bytes.starts_with(&basic.bytes));
    assert!(full.bytes.len() > basic.bytes.len());
    assert_eq!(full.signatures[0].proof.as_ref().unwrap().certificates.len(), 1);
    let limited = inspect_pdf_signature_paths(SIGNED, None, WORKING, full.bytes.len() - 1, true, None).unwrap();
    assert_eq!(limited.bytes, basic.bytes);
    assert!(limited.signatures[0].proof.as_ref().unwrap().certificates.is_empty());
}

#[test]
fn supplemental_der_is_an_issuer_candidate_and_never_an_implicit_anchor() {
    let root = include_bytes!("../../office-io-common/tests/fixtures/office-signatures/root.der");
    let result = inspect_pdf_signature_paths(SIGNED, None, WORKING, OUTPUT, true, Some(root)).unwrap();
    let signed = &result.signatures[0];
    assert!(matches!(signed.status, PdfSignatureStatus::Pending));
    assert_eq!(signed.proof.as_ref().unwrap().certificates.len(), 2);
    assert!(inspect_pdf_signature_paths(SIGNED, None, WORKING, OUTPUT, true, Some(&root[..8])).is_err());
    assert!(inspect_pdf_signature_paths(SIGNED, None, WORKING, OUTPUT, false, Some(root)).is_err());
}
