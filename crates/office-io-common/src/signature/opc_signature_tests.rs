use std::cell::Cell;
use std::collections::{BTreeMap, BTreeSet};

use crate::conditional_format_xml;
use crate::opc_signature;
use crate::opc_signature::{
    ArchiveReferences, ExternalReferences, TimestampKind, XMLDSIG_NAMESPACE,
};
use crate::opc_signature_certificate::DigestAlgorithm;
use crate::opc_signature_parts;
use crate::opc_signature_parts::ContentTypes;
use crate::opc_signature_xml;
use base64::prelude::{BASE64_STANDARD, Engine};

fn package() -> BTreeMap<String, Vec<u8>> {
    BTreeMap::from([
        ("[Content_Types].xml".into(), format!(
            r#"<Types xmlns="{}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="{}"/><Override PartName="/signatures/origin.sigs" ContentType="{}"/><Override PartName="/signatures/sig.xml" ContentType="{}"/></Types>"#,
            opc_signature_parts::CONTENT_TYPES_NAMESPACE, opc_signature_parts::RELATIONSHIPS_CONTENT_TYPE,
            opc_signature_parts::ORIGIN_CONTENT_TYPE, opc_signature_parts::SIGNATURE_CONTENT_TYPE).into_bytes()),
        ("signatures/origin.sigs".into(), Vec::new()),
        ("signatures/sig.xml".into(), b"<not-a-signature/>".to_vec()),
        ("docProps/author.xml".into(), b"<author>retained</author>".to_vec()),
    ])
}

fn reference(uri: &str, transforms: &[&str], expected: &[u8]) -> String {
    let transforms = if transforms.is_empty() {
        String::new()
    } else {
        format!(
            "<Transforms>{}</Transforms>",
            transforms
                .iter()
                .map(|algorithm| format!(r#"<Transform Algorithm="{algorithm}"/>"#))
                .collect::<String>()
        )
    };
    let digest = BASE64_STANDARD.encode(DigestAlgorithm::Sha256.digest(expected));
    format!(
        r#"<Reference URI="{uri}">{transforms}<DigestMethod Algorithm="{}"/><DigestValue>{digest}</DigestValue></Reference>"#,
        opc_signature::SHA256_URI
    )
}

#[test]
fn xpointer_comments_and_enveloped_document_processing_instructions() {
    const COMMENTS: &[&str] = &[opc_signature_xml::C14N_COMMENTS];
    const ENVELOPED: &str = "http://www.w3.org/2000/09/xmldsig#enveloped-signature";
    let without_comments =
        format!(r#"<Object xmlns="{XMLDSIG_NAMESPACE}" Id="payload"><data></data></Object>"#);
    let with_comments = format!(
        r#"<Object xmlns="{XMLDSIG_NAMESPACE}" Id="payload"><!--kept--><data></data></Object>"#
    );
    let references = [
        reference("#payload", COMMENTS, without_comments.as_bytes()),
        reference(
            "#xpointer(id('payload'))",
            COMMENTS,
            with_comments.as_bytes(),
        ),
        reference("#element(/1/2)", COMMENTS, with_comments.as_bytes()),
        reference(
            "#element(payload%2f1)",
            COMMENTS,
            format!(r#"<data xmlns="{XMLDSIG_NAMESPACE}"></data>"#).as_bytes(),
        ),
        reference("", &[ENVELOPED], b"<?before hold?>\n\n<?after hold?>"),
        reference(
            "#xpointer(/)",
            &[ENVELOPED, opc_signature_xml::C14N_COMMENTS],
            b"<!--before-->\n<?before hold?>\n\n<?after hold?>\n<!--after-->",
        ),
    ]
    .concat();
    let xml = format!(
        r#"<!--before--><?before hold?><Signature xmlns="{XMLDSIG_NAMESPACE}"><SignedInfo>{references}</SignedInfo><Object Id="payload"><!--kept--><data/></Object></Signature><?after hold?><!--after-->"#
    );
    let parts = package();
    let content = ContentTypes::parse(
        opc_signature_parts::part_xml(&parts, "[Content_Types].xml").expect("fixture types"),
    )
    .expect("valid content types");
    for (source, expected) in [
        (xml.clone(), true),
        (xml.replace("<!--kept-->", "<!--changed-->"), false),
    ] {
        let root = conditional_format_xml::parse(&source).expect("whole-document fixture XML");
        let ids = super::id_nodes(&root).expect("unique Ids");
        let archive = ArchiveReferences {
            parts: &parts,
            content: &content,
            ids: &ids,
            maximum: 4096,
            signature_part: "signatures/sig.xml",
            document: (&root, &source),
            bases: &super::XmlBaseIndex::default(),
            external: &ExternalReferences::default(),
            external_work: &Cell::new(4096),
            distributed: None,
        };
        let mut report = super::blank_report(archive.signature_part());
        super::verify_references(&root, &archive, &mut report).expect("references inspected");
        assert_eq!(
            report.integrity_valid, expected,
            "scheme-based references retain comments within their target"
        );
        assert_eq!(
            report
                .references
                .iter()
                .filter(|reference| !reference.digest_valid)
                .map(|reference| reference.uri.as_str())
                .collect::<Vec<_>>(),
            if expected {
                Vec::new()
            } else {
                vec!["#element(/1/2)", "#xpointer(id('payload'))"]
            },
            "enveloped selections must remove the signature but retain permitted document nodes"
        );
    }
}

#[test]
fn package_fragment_checks_target_digest_without_marking_the_part_covered() {
    const URI: &str = "/docProps/author.xml?ContentType=application/xml#element(author/2)";
    const FRAGMENT: &str = r#"<name xmlns:p="urn:person"><!--inside-->A</name>"#;
    const SOURCE: &str = r#"<author Id="author" xmlns:p="urn:person"><!--ignored--><title/><?skip item?><name><!--inside-->A</name><role>R</role></author>"#;
    let payload = reference(
        URI,
        &[opc_signature_xml::C14N_COMMENTS],
        FRAGMENT.as_bytes(),
    );
    let xml = format!(
        r#"<Signature xmlns="{XMLDSIG_NAMESPACE}"><SignedInfo>{payload}</SignedInfo></Signature>"#
    );
    let inspect = |signature: &str, part: &str| {
        let root = conditional_format_xml::parse(signature).expect("package fragment XML");
        let ids = super::id_nodes(&root).expect("unique signature IDs");
        let mut parts = package();
        parts.insert("docProps/author.xml".into(), part.as_bytes().to_vec());
        let content = ContentTypes::parse(
            opc_signature_parts::part_xml(&parts, "[Content_Types].xml").expect("fixture types"),
        )
        .expect("valid content types");
        let archive = ArchiveReferences {
            parts: &parts,
            content: &content,
            ids: &ids,
            maximum: 4096,
            signature_part: "signatures/sig.xml",
            document: (&root, signature),
            bases: &super::XmlBaseIndex::default(),
            external: &ExternalReferences::default(),
            external_work: &Cell::new(4096),
            distributed: None,
        };
        let mut report = super::blank_report(archive.signature_part());
        super::verify_references(&root, &archive, &mut report).expect("references inspected");
        report
    };
    let report = inspect(&xml, &SOURCE.replace("<role>R", "<role>Editor"));
    assert!(
        report.integrity_valid,
        "the sibling is outside the selected XML fragment"
    );
    assert!(
        !report.coverage_complete && report.unsigned_parts == ["docProps/author.xml"],
        "a signed fragment leaves the containing OPC part unsigned"
    );
    assert!(
        !inspect(&xml, &SOURCE.replace("<!--inside-->", "<!--changed-->")).integrity_valid,
        "the full pointer and WithComments transform cover selected comments"
    );
    for (path, diagnostic) in [
        ("author/0", "SIGNATURE_UNSUPPORTED_TRANSFORM:"),
        ("author/02", "SIGNATURE_UNSUPPORTED_TRANSFORM:"),
        ("author/", "SIGNATURE_UNSUPPORTED_TRANSFORM:"),
        ("/1/5", "SIGNATURE_MISSING_REFERENCE:"),
        ("/2", "SIGNATURE_MISSING_REFERENCE:"),
    ] {
        let report = inspect(&xml.replace("author/2", path), SOURCE);
        assert!(
            report.references[0]
                .error
                .as_deref()
                .is_some_and(|error| error.starts_with(diagnostic)),
            "the element pointer {path} must return {diagnostic}"
        );
    }
}

#[test]
fn external_reference_uses_explicit_bytes_and_ordered_transforms_without_package_coverage() {
    const URI: &str = "https://assets.example.invalid/proof.xml.b64";
    const BASE64: &str = "http://www.w3.org/2000/09/xmldsig#base64";
    let canonical = br#"<proof a="1" z="2"></proof>"#;
    let favorable = BASE64_STANDARD.encode(br#"<proof z="2" a="1"/>"#);
    let unexpected = BASE64_STANDARD.encode(br#"<proof z="3" a="1"/>"#);
    let payload = reference(URI, &[BASE64, opc_signature_xml::C14N], canonical);
    let xml = format!(
        r#"<Signature xmlns="{XMLDSIG_NAMESPACE}"><SignedInfo>{payload}</SignedInfo></Signature>"#
    );
    let root = conditional_format_xml::parse(&xml).expect("external digest fixture parses");
    let ids = super::id_nodes(&root).expect("unique fixture Ids");
    let parts = package();
    let content = ContentTypes::parse(
        opc_signature_parts::part_xml(&parts, "[Content_Types].xml").expect("fixture types"),
    )
    .expect("valid content types");
    let inspect = |external: &ExternalReferences<'_>| {
        let archive = ArchiveReferences {
            parts: &parts,
            content: &content,
            ids: &ids,
            maximum: 4096,
            signature_part: "signatures/sig.xml",
            document: (&root, &xml),
            bases: &super::XmlBaseIndex::default(),
            external,
            external_work: &Cell::new(4096),
            distributed: None,
        };
        let mut report = super::blank_report(archive.signature_part());
        super::verify_references(&root, &archive, &mut report).expect("references inspected");
        report
    };
    let absent = inspect(&ExternalReferences::default());
    assert!(
        absent.references[0]
            .error
            .as_ref()
            .is_some_and(|error| error.starts_with("SIGNATURE_EXTERNAL_REFERENCE:")),
        "the caller must explicitly supply bytes for the authored URI"
    );
    let supplied =
        ExternalReferences::new([(URI, favorable.as_bytes())]).expect("explicit binding");
    let report = inspect(&supplied);
    assert!(
        report.integrity_valid,
        "base64 bytes must decode before XML canonicalization"
    );
    assert!(
        !report.coverage_complete && report.unsigned_parts == ["docProps/author.xml"],
        "supplemental detached references never count as signed OPC parts"
    );
    let modified =
        ExternalReferences::new([(URI, unexpected.as_bytes())]).expect("explicit binding");
    let report = inspect(&modified);
    assert!(
        !report.integrity_valid
            && report.references[0]
                .error
                .as_ref()
                .is_some_and(|error| error.starts_with("SIGNATURE_DIGEST_MISMATCH:")),
        "tampering with detached bytes is detected independently of OPC bytes"
    );
    assert!(
        ExternalReferences::new([(URI, favorable.as_bytes()), (URI, unexpected.as_bytes())])
            .is_err(),
        "ambiguous URI bindings must fail before signature evaluation"
    );
}

#[test]
fn detached_xml_respects_base_and_xpath_without_authenticating_unselected_nodes() {
    const DOCUMENT: &str = "https://files.example.invalid/sets/proof.xml?revision=7";
    const XPATH: &str = "http://www.w3.org/TR/1999/REC-xpath-19991116";
    const FILTER: &str = "http://www.w3.org/2002/06/xmldsig-filter2";
    const COMMENTS: &str = opc_signature_xml::C14N_COMMENTS;
    let fixture = format!(
        r#"<r xmlns="urn:fixture"><section xml:id="proof"><!--retained--><ds:Signature xmlns:ds="{XMLDSIG_NAMESPACE}"><value>omitted</value></ds:Signature><Signature>retained</Signature></section><unsigned>outside</unsigned></r>"#
    );
    let expected = br#"<section xmlns="urn:fixture" xml:id="proof"><!--retained--><Signature>retained</Signature></section>"#;
    let expected_without_comments =
        br#"<section xmlns="urn:fixture" xml:id="proof"><Signature>retained</Signature></section>"#;
    let source = |algorithm: &str, predicate: &str, fragment: &str, expected: &[u8]| {
        let digest = BASE64_STANDARD.encode(DigestAlgorithm::Sha256.digest(expected));
        format!(
            r##"<Signature xmlns="{XMLDSIG_NAMESPACE}" xmlns:d="{XMLDSIG_NAMESPACE}" xml:base="https://files.example.invalid/sets/base.xml"><SignedInfo xml:base="sections/"><Reference URI="../proof.xml?revision=7#{fragment}"><Transforms><Transform Algorithm="{algorithm}">{predicate}</Transform><Transform Algorithm="{COMMENTS}"/></Transforms><DigestMethod Algorithm="{}"/><DigestValue>{digest}</DigestValue></Reference></SignedInfo></Signature>"##,
            opc_signature::SHA256_URI
        )
    };
    let parts = package();
    let content = ContentTypes::parse(
        opc_signature_parts::part_xml(&parts, "[Content_Types].xml").expect("fixture types"),
    )
    .expect("content types parse");
    let inspect = |source: &str, file: Option<&str>| {
        let root = conditional_format_xml::parse(source).expect("reference XML parses");
        let ids = super::id_nodes(&root).expect("unique signature IDs");
        let bases = super::XmlBaseIndex::read(&root, 8192).expect("authored XML bases resolve");
        let external = ExternalReferences::new(file.map(|file| (DOCUMENT, file.as_bytes())))
            .expect("explicit detached XML binding");
        let archive = ArchiveReferences {
            parts: &parts,
            content: &content,
            ids: &ids,
            maximum: 8192,
            signature_part: "signatures/sig.xml",
            document: (&root, source),
            bases: &bases,
            external: &external,
            external_work: &Cell::new(8192),
            distributed: None,
        };
        let mut report = super::blank_report(archive.signature_part());
        super::verify_references(&root, &archive, &mut report).expect("reference inspection");
        report
    };
    for (algorithm, predicate, fragment, bytes) in [
        (
            XPATH,
            "<XPath>not(ancestor-or-self::d:Signature)</XPath>".to_owned(),
            "element(pro%6ff)",
            expected.as_slice(),
        ),
        (
            FILTER,
            format!(r#"<XPath xmlns="{FILTER}" Filter="subtract">//d:Signature</XPath>"#),
            "element(/1/1)",
            expected.as_slice(),
        ),
        (
            XPATH,
            "<XPath>not ( ancestor-or-self :: d:Signature )</XPath>".to_owned(),
            "proof",
            expected_without_comments.as_slice(),
        ),
    ] {
        let xml = source(algorithm, &predicate, fragment, bytes);
        let missing = inspect(&xml, None);
        assert_eq!(
            missing.references[0]
                .error
                .as_deref()
                .and_then(super::missing_external_location),
            Some(DOCUMENT),
            "the chooser should request the resolved file URI without the fragment"
        );
        assert!(
            inspect(&xml, Some(&fixture)).integrity_valid,
            "the exact selected subtree matches its digest"
        );
        assert!(
            inspect(
                &xml,
                Some(
                    &fixture
                        .replace("omitted", "changed")
                        .replace("outside", "unselected")
                )
            )
            .integrity_valid,
            "the filter excludes only the XMLDSIG signature and the locator excludes sibling content"
        );
        assert!(
            !inspect(
                &xml,
                Some(&fixture.replace("<Signature>retained", "<Signature>changed"))
            )
            .integrity_valid,
            "a same-name element in the author namespace stays signed"
        );
        if !fragment.starts_with("element(/") {
            assert!(
                !inspect(
                    &xml,
                    Some(&fixture.replace("<unsigned>", "<unsigned Id=\"proof\">"))
                )
                .integrity_valid,
                "a duplicate XML ID makes an ID-based fragment ambiguous"
            );
        }
    }
    let unsupported = source(
        XPATH,
        "<XPath>not(ancestor::d:Signature)</XPath>",
        "proof",
        expected_without_comments,
    );
    assert!(
        inspect(&unsupported, Some(&fixture)).references[0]
            .error
            .as_ref()
            .is_some_and(|error| error.starts_with("SIGNATURE_UNSUPPORTED_TRANSFORM:")),
        "a predicate with different XPath semantics must surface an unsupported diagnostic"
    );
}

#[test]
fn xpath_filter_combines_element_paths_in_order_with_canonical_xml_base() {
    const URI: &str = "https://example.invalid/proof.xml";
    const FILTER: &str = "http://www.w3.org/2002/06/xmldsig-filter2";
    const SOURCE: &str = r#"<?before ignored?><r xmlns:p="urn:proof" xml:base="https://example.invalid/a/"><p:proof Id="primary"><p:branch xml:base="omitted/"><p:kept xml:base="../next"><!--sealed-->yes</p:kept><p:excluded>outside</p:excluded></p:branch><p:item>first</p:item><p:item>second</p:item></p:proof></r><?after ignored?>"#;
    const EXPECTED: &[u8] = br#"<p:proof xmlns:p="urn:proof" Id="primary" xml:base="https://example.invalid/a/"><p:kept xml:base="next"><!--sealed-->yes</p:kept><p:item>first</p:item></p:proof>"#;
    let subtract =
        format!(r#"<XPath xmlns="{FILTER}" Filter="subtract">/r/p:proof/p:branch</XPath>"#);
    let union = format!(r#"<XPath xmlns="{FILTER}" Filter="union">//p:branch/p:kept</XPath>"#);
    let digest = BASE64_STANDARD.encode(DigestAlgorithm::Sha256.digest(EXPECTED));
    let signature = |first: &str, second: &str| {
        format!(
            r#"<Signature xmlns="{XMLDSIG_NAMESPACE}" xmlns:p="urn:proof"><SignedInfo><Reference URI="{URI}"><Transforms><Transform Algorithm="{FILTER}"><XPath xmlns="{FILTER}" Filter="intersect">id('primary')</XPath>{first}{second}<XPath xmlns="{FILTER}" Filter="subtract">/r/p:proof/p:item[2]</XPath></Transform><Transform Algorithm="{}"/></Transforms><DigestMethod Algorithm="{}"/><DigestValue>{digest}</DigestValue></Reference></SignedInfo></Signature>"#,
            opc_signature_xml::C14N_11_COMMENTS,
            opc_signature::SHA256_URI,
        )
    };
    let parts = package();
    let content = ContentTypes::parse(
        opc_signature_parts::part_xml(&parts, "[Content_Types].xml").expect("fixture types"),
    )
    .expect("valid content types");
    let verify = |signature: &str, source: &str| {
        let root = conditional_format_xml::parse(signature).expect("fixture signature XML");
        let ids = super::id_nodes(&root).expect("unique IDs");
        let external = ExternalReferences::new([(URI, source.as_bytes())]).expect("external XML");
        let archive = ArchiveReferences {
            parts: &parts,
            content: &content,
            ids: &ids,
            maximum: 8192,
            signature_part: "signatures/sig.xml",
            document: (&root, signature),
            bases: &super::XmlBaseIndex::default(),
            external: &external,
            external_work: &Cell::new(8192),
            distributed: None,
        };
        let mut report = super::blank_report(archive.signature_part());
        super::verify_references(&root, &archive, &mut report).expect("references inspected");
        report
    };
    let xml = signature(&subtract, &union);
    assert!(
        verify(&xml, SOURCE).integrity_valid,
        "subtree filtering preserves namespace bindings and fixes up only omitted xml:base values"
    );
    assert!(
        verify(
            &xml,
            &SOURCE
                .replace("outside", "edited")
                .replace("second", "updated")
        )
        .integrity_valid,
        "subtraction omits the sibling and the second item"
    );
    assert!(
        !verify(&xml, &SOURCE.replace("<!--sealed-->", "<!--edited-->")).integrity_valid,
        "union restores the selected descendant and its signed comment"
    );
    assert!(
        !verify(&signature(&union, &subtract), SOURCE).integrity_valid,
        "subtract after union must remove the restored descendant"
    );
    let detached_here =
        format!(r#"<XPath xmlns="{FILTER}" Filter="subtract">here()/ancestor::p:proof[1]</XPath>"#);
    let report = verify(&signature(&detached_here, ""), SOURCE);
    assert!(
        report.references[0]
            .error
            .as_deref()
            .is_some_and(|error| error.starts_with("SIGNATURE_UNSUPPORTED_TRANSFORM:")),
        "here() cannot select an ancestor in a separate XML document"
    );
}

#[test]
fn same_document_filter_here_selects_the_nearest_signature() {
    const FILTER: &str = "http://www.w3.org/2002/06/xmldsig-filter2";
    let expected = format!(
        r#"<Signature xmlns="{XMLDSIG_NAMESPACE}" xmlns:d="{XMLDSIG_NAMESPACE}"><Object Id="outer"></Object></Signature>"#
    );
    let digest = BASE64_STANDARD.encode(DigestAlgorithm::Sha256.digest(expected.as_bytes()));
    let xml = format!(
        r#"<Signature xmlns="{XMLDSIG_NAMESPACE}" xmlns:d="{XMLDSIG_NAMESPACE}"><Object Id="outer"><Signature><SignedInfo><Reference URI=""><Transforms><Transform Algorithm="{FILTER}"><XPath xmlns="{FILTER}" Filter="subtract">here()/ancestor::d:Signature[1]</XPath></Transform></Transforms><DigestMethod Algorithm="{}"/><DigestValue>{digest}</DigestValue></Reference></SignedInfo></Signature></Object></Signature>"#,
        opc_signature::SHA256_URI,
    );
    let root = conditional_format_xml::parse(&xml).expect("nested signature XML");
    let reference = &root.children[0].children[0].children[0].children[0];
    let parts = package();
    let content = ContentTypes::parse(
        opc_signature_parts::part_xml(&parts, "[Content_Types].xml").expect("fixture types"),
    )
    .expect("valid content types");
    let ids = super::id_nodes(&root).expect("unique signature IDs");
    let archive = ArchiveReferences {
        parts: &parts,
        content: &content,
        ids: &ids,
        maximum: 8192,
        signature_part: "signatures/sig.xml",
        document: (&root, &xml),
        bases: &super::XmlBaseIndex::default(),
        external: &ExternalReferences::default(),
        external_work: &Cell::new(8192),
        distributed: None,
    };
    let payload = archive
        .checked_reference_payload(reference)
        .expect("computed reference bytes");
    assert_eq!(
        payload.bytes,
        expected.as_bytes(),
        "the outer signature stays in the selected document"
    );
    assert!(
        payload.authenticated_node.is_none(),
        "XPath output cannot authenticate an entire signature object"
    );
}

#[test]
fn xades_archive_verifies_package_reference_and_preceding_unsigned_properties() {
    const TOKEN: &[u8] = include_bytes!("../../tests/fixtures/office-signatures/archive.der");
    let token = BASE64_STANDARD.encode(TOKEN);
    let xml = format!(
        r##"<Signature xmlns="{XMLDSIG_NAMESPACE}" Id="s"><SignedInfo><Reference URI="/custom.xml?ContentType=application/xml"/></SignedInfo><SignatureValue>YWJj</SignatureValue><KeyInfo/><Object Id="sealed"><note>archive</note></Object><Object><x:QualifyingProperties xmlns:x="http://uri.etsi.org/01903/v1.3.2#" xmlns:xa="http://uri.etsi.org/01903/v1.4.1#" Target="#s"><x:UnsignedProperties><x:UnsignedSignatureProperties><x:RevocationValues/><xa:ArchiveTimeStamp><x:EncapsulatedTimeStamp>{token}</x:EncapsulatedTimeStamp></xa:ArchiveTimeStamp></x:UnsignedSignatureProperties></x:UnsignedProperties></x:QualifyingProperties></Object></Signature>"##
    );
    let root = conditional_format_xml::parse(&xml).expect("archive timestamp fixture XML");
    let ids = super::id_nodes(&root).expect("fixture has distinct XML identifiers");
    let value = opc_signature::one_child(&root, XMLDSIG_NAMESPACE, "SignatureValue")
        .expect("fixture signature value");
    let content = ContentTypes::parse(&format!(
        r#"<Types xmlns="{}"><Default Extension="xml" ContentType="application/xml"/></Types>"#,
        opc_signature_parts::CONTENT_TYPES_NAMESPACE,
    ))
    .expect("fixture package content declaration");
    let mut parts = BTreeMap::from([("custom.xml".into(), b"<doc>archived</doc>".to_vec())]);
    let archive = ArchiveReferences {
        parts: &parts,
        content: &content,
        ids: &ids,
        maximum: 1_000_000,
        signature_part: "signatures/sig.xml",
        document: (&root, &xml),
        bases: &super::XmlBaseIndex::default(),
        external: &ExternalReferences::default(),
        external_work: &Cell::new(1_000_000),
        distributed: None,
    };
    let verified = crate::opc_signature_xades::read(&root, value, 1_000_000, Some(&archive));
    assert_eq!(
        verified.validation_timestamps.len(),
        1,
        "the OpenSSL token must cover the prescribed archive byte sequence"
    );
    assert_eq!(
        verified.validation_timestamps[0].kind,
        TimestampKind::Archive
    );
    assert_eq!(
        verified.validation_timestamps[0].signed_xml.len(),
        32,
        "only the verified SHA-256 imprint leaves the OPC reader"
    );

    parts.insert("custom.xml".into(), b"<doc>modified</doc>".to_vec());
    let archive = ArchiveReferences {
        parts: &parts,
        content: &content,
        ids: &ids,
        maximum: 1_000_000,
        signature_part: "signatures/sig.xml",
        document: (&root, &xml),
        bases: &super::XmlBaseIndex::default(),
        external: &ExternalReferences::default(),
        external_work: &Cell::new(1_000_000),
        distributed: None,
    };
    let modified = crate::opc_signature_xades::read(&root, value, 1_000_000, Some(&archive));
    assert!(
        modified.validation_timestamps.is_empty(),
        "the unchanged archive token must reject the replaced OPC payload"
    );
    assert!(
        !modified.validation_timestamp_problems.is_empty(),
        "imprint mismatch is surfaced"
    );
}

#[test]
fn legacy_archive_omits_referenced_objects_and_only_covers_the_defined_unsigned_properties() {
    let token = BASE64_STANDARD.encode(include_bytes!(
        "../../tests/fixtures/office-signatures/archive-legacy.der"
    ));
    let xml = format!(
        r##"<Signature xmlns="{XMLDSIG_NAMESPACE}" Id="s"><SignedInfo><Reference URI="#already"/></SignedInfo><SignatureValue>YWJj</SignatureValue><Object Id="already"><already/></Object><Object Id="remains"><remains/></Object><Object><x:QualifyingProperties xmlns:x="http://uri.etsi.org/01903/v1.3.2#" Target="#s"><x:UnsignedProperties><x:UnsignedSignatureProperties><x:CertificateValues/><x:RevocationValues/><extension xmlns="urn:fixture"/><x:ArchiveTimeStamp><x:EncapsulatedTimeStamp>{token}</x:EncapsulatedTimeStamp></x:ArchiveTimeStamp></x:UnsignedSignatureProperties></x:UnsignedProperties></x:QualifyingProperties></Object></Signature>"##
    );
    let parts = BTreeMap::new();
    let content = ContentTypes::parse(&format!(
        r#"<Types xmlns="{}"/>"#,
        opc_signature_parts::CONTENT_TYPES_NAMESPACE,
    ))
    .expect("fixture types");
    let read = |source: &str| {
        let root = conditional_format_xml::parse(source).expect("fixture XML");
        let ids = super::id_nodes(&root).expect("fixture Ids are unique");
        let value = opc_signature::one_child(&root, XMLDSIG_NAMESPACE, "SignatureValue")
            .expect("signature has a value");
        let archive = ArchiveReferences {
            parts: &parts,
            content: &content,
            ids: &ids,
            maximum: 1_000_000,
            signature_part: "signatures/sig.xml",
            document: (&root, source),
            bases: &super::XmlBaseIndex::default(),
            external: &ExternalReferences::default(),
            external_work: &Cell::new(1_000_000),
            distributed: None,
        };
        crate::opc_signature_xades::read(&root, value, 1_000_000, Some(&archive))
    };
    assert_eq!(
        read(&xml).validation_timestamps.len(),
        1,
        "the independent legacy imprint matches"
    );
    assert_eq!(
        read(&xml.replace("<extension ", "<anotherExtension "))
            .validation_timestamps
            .len(),
        1,
        "an extension outside the v1.3.2 list does not enter the legacy imprint"
    );
    for modified in [
        xml.replace("<already/>", "<changed/>"),
        xml.replace("<remains/>", "<changed/>"),
    ] {
        let verification = read(&modified);
        assert!(
            verification.validation_timestamps.is_empty()
                && !verification.validation_timestamp_problems.is_empty(),
            "changes in either directly referenced or supplemental objects invalidate the legacy imprint"
        );
    }
}

#[test]
fn hash_data_info_archive_matches_opc_payload_and_signed_info_transforms() {
    const XADES: &str = "http://uri.etsi.org/01903/v1.1.1#";
    const C14N: &str = opc_signature_xml::C14N;
    const PAYLOAD: &str = "/doc.xml?ContentType=application/xml";
    let token = BASE64_STANDARD.encode(include_bytes!(
        "../../tests/fixtures/office-signatures/archive-hash-data.der"
    ));
    let references = [
        PAYLOAD, "#info", "#sign-props", "#data-props", "#value",
        "#certificate-refs", "#revocation-refs", "#certificate-values", "#revocation-values",
    ].map(|uri| {
        if uri == "#value" {
            format!(r#"<x:HashDataInfo uri="{uri}"><Transforms><Transform Algorithm="{XMLDSIG_NAMESPACE}base64"/></Transforms></x:HashDataInfo>"#)
        } else {
            format!(r#"<x:HashDataInfo uri="{uri}"/>"#)
        }
    }).concat();
    let xml = format!(
        r##"<Signature xmlns="{XMLDSIG_NAMESPACE}" Id="s"><SignedInfo Id="info"><CanonicalizationMethod Algorithm="{C14N}"/><SignatureMethod Algorithm="http://www.w3.org/2001/04/xmldsig-more#rsa-sha256"/><Reference URI="{PAYLOAD}"/></SignedInfo><SignatureValue Id="value">YWJj</SignatureValue><Object><x:QualifyingProperties xmlns:x="{XADES}" Target="#s"><x:SignedProperties><x:SignedSignatureProperties Id="sign-props"/><x:SignedDataObjectProperties Id="data-props"/></x:SignedProperties><x:UnsignedProperties><x:UnsignedSignatureProperties><x:CompleteCertificateRefs Id="certificate-refs"/><x:CompleteRevocationRefs Id="revocation-refs"/><x:CertificateValues Id="certificate-values"/><x:RevocationValues Id="revocation-values"/><x:ArchiveTimeStamp>{references}<x:EncapsulatedTimeStamp>{token}</x:EncapsulatedTimeStamp></x:ArchiveTimeStamp></x:UnsignedSignatureProperties></x:UnsignedProperties></x:QualifyingProperties></Object></Signature>"##
    );
    let content = ContentTypes::parse(&format!(
        r#"<Types xmlns="{}"><Default Extension="xml" ContentType="application/xml"/></Types>"#,
        opc_signature_parts::CONTENT_TYPES_NAMESPACE,
    ))
    .expect("fixture content types");
    let read = |source: &str, data: &[u8]| {
        let root = conditional_format_xml::parse(source).expect("fixture XML");
        let ids = super::id_nodes(&root).expect("distinct fixture Ids");
        let value = opc_signature::one_child(&root, XMLDSIG_NAMESPACE, "SignatureValue")
            .expect("fixture signature value");
        let parts = BTreeMap::from([("doc.xml".into(), data.to_vec())]);
        let archive = ArchiveReferences {
            parts: &parts,
            content: &content,
            ids: &ids,
            maximum: 1_000_000,
            signature_part: "_xmlsignatures/fixture.xml",
            document: (&root, source),
            bases: &super::XmlBaseIndex::default(),
            external: &ExternalReferences::default(),
            external_work: &Cell::new(1_000_000),
            distributed: None,
        };
        crate::opc_signature_xades::read(&root, value, 1_000_000, Some(&archive))
    };
    let verified = read(&xml, b"<doc/>");
    assert_eq!(
        verified.validation_timestamps.len(),
        1,
        "the independent early profile imprint matches"
    );
    assert!(
        verified.validation_timestamp_problems.is_empty(),
        "all listed signed and unsigned targets are present"
    );
    for modified in [
        xml.replace("uri=\"#info\"/", "uri=\"#value\"/"),
        xml.replace("uri=\"#certificate-values\"/", "uri=\"#revocation-values\"/"),
        xml.replace(&format!("{XMLDSIG_NAMESPACE}base64"), C14N),
        xml.replace(r#"<x:HashDataInfo uri="/doc.xml?ContentType=application/xml"/>"#,
            &format!(r#"<x:HashDataInfo uri="{PAYLOAD}"><Transforms><Transform Algorithm="{C14N}"/></Transforms></x:HashDataInfo>"#)),
    ] {
        let result = read(&modified, b"<doc/>");
        assert!(result.validation_timestamps.is_empty() && !result.validation_timestamp_problems.is_empty(),
            "modified transform, duplicated target or mismatched SignedInfo cannot validate");
    }
    assert!(
        read(&xml, b"<changed/>").validation_timestamps.is_empty(),
        "the archive also covers OPC document octets"
    );
}

#[test]
fn discovers_orphan_signatures_and_origins_without_trusting_directory_names() {
    let parts = package();
    let content = ContentTypes::parse(
        opc_signature_parts::part_xml(&parts, "[Content_Types].xml")
            .expect("fixture types must exist"),
    )
    .expect("fixture types must parse");
    let (names, errors) = opc_signature_parts::signature_parts(&parts, &content)
        .expect("orphan graph must remain inspectable");
    assert_eq!(
        names,
        ["signatures/sig.xml"],
        "typed signatures outside the conventional directory must be discovered"
    );
    assert!(
        errors
            .iter()
            .any(|error| error.contains("orphan signature origin")),
        "an unlinked origin must not be silently excluded from coverage"
    );
    assert!(
        !opc_signature_parts::excluded_from_content_signature("docProps/author.xml", &content)
            .expect("ordinary XML is typed"),
        "ordinary author data under docProps must remain signed"
    );
    let reports = opc_signature::inspect_package(&parts, 4096)
        .expect("malformed signature XML must produce an invalid report");
    assert!(
        !reports[0].report.integrity_valid,
        "malformed XML must not imply valid cryptography"
    );
    assert!(
        !reports[0].report.errors.is_empty(),
        "invalid signatures must explain their failed checks"
    );
}

#[test]
fn relationships_transform_filters_sorts_and_adds_internal_mode() {
    let xml = format!(
        r#"<Relationships xmlns="{}"><Relationship Id="z" Type="urn:a" Target="z.xml"/><Relationship Id="a" Type="urn:b" Target="a.xml"/><Relationship Id="outside" Type="urn:c" Target="https://example.test" TargetMode="External"/></Relationships>"#,
        opc_signature_parts::RELATIONSHIPS_NAMESPACE
    );
    let ids = BTreeSet::from(["z".into(), "a".into()]);
    let (bytes, found) = opc_signature_parts::relationship_transform(
        &xml,
        &ids,
        &BTreeSet::new(),
        opc_signature_xml::C14N,
        4096,
    )
    .expect("selected relationships must canonicalize");
    let text = String::from_utf8(bytes).expect("canonical XML is UTF-8");
    assert_eq!(found, ids, "every requested ID must have been resolved");
    assert!(
        text.find("Id=\"a\"") < text.find("Id=\"z\""),
        "OPC relationship order is sorted by Id"
    );
    assert_eq!(
        text.matches("TargetMode=\"Internal\"").count(),
        2,
        "implicit Internal must become explicit before hashing"
    );
    assert!(
        !text.contains("outside"),
        "unselected external links must not enter the signed node set"
    );
    assert!(
        opc_signature_parts::relationship_transform(
            &xml,
            &BTreeSet::from(["missing".into()]),
            &BTreeSet::new(),
            opc_signature_xml::C14N,
            4096
        )
        .is_err(),
        "a missing selected relationship cannot be treated as an empty success"
    );
}

#[test]
fn uri_resolution_rejects_encoded_aliases_and_root_escape() {
    assert_eq!(
        opc_signature_parts::resolve_relationship_target(
            "xl/workbook.xml",
            "../data/%E4%B8%AD.xml"
        )
        .expect("safe UTF-8 part"),
        "data/中.xml"
    );
    for target in [
        "../../outside.xml",
        "%2foutside.xml",
        "%252foutside.xml",
        "file:///x",
        "../a//b",
    ] {
        assert!(
            opc_signature_parts::resolve_relationship_target("xl/workbook.xml", target).is_err(),
            "ambiguous target must be rejected: {target}"
        );
    }
}

#[test]
fn unknown_digest_or_signature_algorithm_never_falls_back() {
    assert!(
        DigestAlgorithm::from_uri("urn:unknown").is_err(),
        "unknown digest must not silently use SHA-256"
    );
    assert!(
        opc_signature::SignatureAlgorithm::parse("urn:unknown").is_err(),
        "unknown XMLDSIG algorithm must remain unsupported"
    );
    assert_eq!(
        DigestAlgorithm::Sha256.digest(b"abc"),
        [
            0xba, 0x78, 0x16, 0xbf, 0x8f, 0x01, 0xcf, 0xea, 0x41, 0x41, 0x40, 0xde, 0x5d, 0xae,
            0x22, 0x23, 0xb0, 0x03, 0x61, 0xa3, 0x96, 0x17, 0x7a, 0x9c, 0xb4, 0x10, 0xff, 0x61,
            0xf2, 0x00, 0x15, 0xad
        ],
        "digest must match the published SHA-256 vector"
    );
}
