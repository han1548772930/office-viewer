use std::collections::BTreeSet;

use super::{C14N, C14N_11, C14N_COMMENTS, CanonicalContext, EXCLUSIVE_C14N};
use crate::conditional_format_xml;
use crate::opc_signature_xml;

#[test]
fn retains_prefixes_and_sorts_namespace_then_expanded_attributes() {
    let source =
        "<r xmlns:z=\"urn:z\" xmlns:a=\"urn:a\" z:b=\"2\" a:c=\"3\" b=\"4\" a:a=\"1\"><x/></r>";
    let bytes = opc_signature_xml::canonicalize_xml(source, C14N, &BTreeSet::new(), 4096)
        .expect("well formed signature XML must canonicalize");
    assert_eq!(
        String::from_utf8(bytes).expect("canonical XML must be UTF-8"),
        "<r xmlns:a=\"urn:a\" xmlns:z=\"urn:z\" b=\"4\" a:a=\"1\" a:c=\"3\" z:b=\"2\"><x></x></r>",
        "attribute order must use namespace URI and local name"
    );
}

#[test]
fn preserves_xml_whitespace_entities_and_document_instructions() {
    let source = "<?before data?><r a=\"A&#xD;&#xA;&#x9;&quot;&amp;\">A&#xD;&lt;&gt;&amp;<![CDATA[B]]><!--inside--></r><?after data?>";
    let bytes = opc_signature_xml::canonicalize_xml(source, C14N_COMMENTS, &BTreeSet::new(), 4096)
        .expect("character references must retain their values");
    assert_eq!(
        String::from_utf8(bytes).expect("canonical XML must be UTF-8"),
        "<?before data?>\n<r a=\"A&#xD;&#xA;&#x9;&quot;&amp;\">A&#xD;&lt;&gt;&amp;B<!--inside--></r>\n<?after data?>",
        "mixed content and document PI order are signed bytes"
    );
}

#[test]
fn detaches_signed_info_with_actual_ancestor_context() {
    let root = conditional_format_xml::parse("<Signature xmlns=\"urn:ds\" xmlns:unused=\"urn:unused\" xml:lang=\"zh\"><SignedInfo><A/></SignedInfo></Signature>").expect("signature tree must parse");
    let context = CanonicalContext::default()
        .descend(&root)
        .expect("ancestor context must resolve");
    let node = &root.children[0];
    let inclusive =
        opc_signature_xml::canonicalize_element(node, &context, C14N, &BTreeSet::new(), 4096)
            .expect("inclusive canonicalization must retain ancestor declarations");
    let exclusive = opc_signature_xml::canonicalize_element(
        node,
        &context,
        EXCLUSIVE_C14N,
        &BTreeSet::new(),
        4096,
    )
    .expect("exclusive canonicalization must retain only visible prefixes");
    assert_eq!(
        String::from_utf8(inclusive).expect("UTF-8 result"),
        "<SignedInfo xmlns=\"urn:ds\" xmlns:unused=\"urn:unused\" xml:lang=\"zh\"><A></A></SignedInfo>",
        "inclusive C14N inherits XML language and namespace context"
    );
    assert_eq!(
        String::from_utf8(exclusive).expect("UTF-8 result"),
        "<SignedInfo xmlns=\"urn:ds\"><A></A></SignedInfo>",
        "exclusive C14N must not import unrelated context"
    );
}

#[test]
fn canonical_11_resolves_xml_base_without_inheriting_xml_id() {
    let root = conditional_format_xml::parse(
        "<r xml:base=\"https://example.test/a/b/\" xml:id=\"outer\"><x xml:base=\"../c\"/></r>",
    )
    .expect("XML base tree must parse");
    let context = CanonicalContext::default()
        .descend(&root)
        .expect("base context must resolve");
    let bytes = opc_signature_xml::canonicalize_element(
        &root.children[0],
        &context,
        C14N_11,
        &BTreeSet::new(),
        4096,
    )
    .expect("C14N 1.1 XML base must resolve");
    assert_eq!(
        String::from_utf8(bytes).expect("UTF-8 result"),
        "<x xml:base=\"https://example.test/a/c\"></x>",
        "xml:id is not inherited in C14N 1.1"
    );
}

#[test]
fn canonical_11_preserves_authored_base_on_included_root_and_retains_relative_parents() {
    let source = r#"<outer xml:base="../notes/"><inner xml:base="../../archive/"/></outer>"#;
    let root = conditional_format_xml::parse(source).expect("relative base document");
    let whole = opc_signature_xml::canonicalize_xml(source, C14N_11, &BTreeSet::new(), 4096)
        .expect("whole document canonicalizes");
    assert_eq!(
        whole, br#"<outer xml:base="../notes/"><inner xml:base="../../archive/"></inner></outer>"#,
        "included bases are serialized verbatim"
    );
    let context = CanonicalContext::default()
        .descend(&root)
        .expect("parent context");
    let bytes = opc_signature_xml::canonicalize_element(
        &root.children[0],
        &context,
        C14N_11,
        &BTreeSet::new(),
        4096,
    )
    .expect("fragment with omitted parent canonicalizes");
    assert_eq!(
        bytes, br#"<inner xml:base="../../archive/"></inner>"#,
        "joining relative bases must retain parent navigation above their own directory"
    );
}

#[test]
fn rejects_external_entities_relative_namespaces_and_output_overflow() {
    assert!(
        opc_signature_xml::canonicalize_xml(
            "<!DOCTYPE r [<!ENTITY x SYSTEM 'file:///secret'>]><r>&x;</r>",
            C14N,
            &BTreeSet::new(),
            4096
        )
        .is_err(),
        "signature XML must never resolve a DTD or external entity"
    );
    assert!(
        opc_signature_xml::canonicalize_xml(
            "<r xmlns=\"relative\"/>",
            C14N,
            &BTreeSet::new(),
            4096
        )
        .is_err(),
        "relative namespaces have no canonical representation"
    );
    assert!(
        opc_signature_xml::canonicalize_xml("<r>long</r>", C14N, &BTreeSet::new(), 4).is_err(),
        "output budget must be enforced before allocation"
    );
}
