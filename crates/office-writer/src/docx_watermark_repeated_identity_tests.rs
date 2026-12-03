//! Native copies keep local references and globally distinct drawing IDs.
use super::{Plan, WORD_NS, native};

const WP: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

#[test]
fn repeated_stories_remap_segmented_complex_simple_and_hyperlink_bookmark_references() {
    let xml = format!(
        r#"<w:footnote xmlns:w="{WORD_NS}" xmlns:wp="{WP}">
      <w:p><w:bookmarkStart w:id="12" w:name="Local_source"/><w:r><w:t>A😀</w:t></w:r><w:bookmarkEnd w:id="12"/>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF "Local_</w:instrText></w:r>
        <w:r><w:instrText xml:space="preserve">source" \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>A😀</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
        <w:fldSimple w:instr=" PAGEREF Local_source \h "><w:r><w:t>2</w:t></w:r></w:fldSimple>
        <w:hyperlink w:anchor="Local_source"><w:r><w:t>Jump</w:t></w:r></w:hyperlink>
        <w:r><w:drawing><wp:inline><wp:docPr id="99" name="Author image"/></wp:inline></w:drawing></w:r>
      </w:p></w:footnote>"#
    );
    let mut original = native::parse(&xml).expect("valid original native story");
    let mut plan = Plan::default();
    plan.reserve_native_ids(&original)
        .expect("reserve original native IDs");
    plan.reserve_drawing_ids(&original)
        .expect("reserve source drawing");
    let other = native::parse(&format!(r#"<wp:docPr xmlns:wp="{WP}" id="500"/>"#))
        .expect("another package story");
    plan.reserve_drawing_ids(&other)
        .expect("drawing IDs are global across story parts");
    plan.remap_repeated_identities(&mut original)
        .expect("remap complete native copy");
    let bookmark = original.descendants("bookmarkStart").remove(0);
    let name = bookmark
        .attribute_ns(WORD_NS, "name")
        .expect("copied bookmark name");
    assert_ne!(
        name, "Local_source",
        "the copied local range needs a distinct native name"
    );
    let instruction = original
        .descendants("instrText")
        .iter()
        .map(|node| node.text.as_str())
        .collect::<String>();
    assert_eq!(instruction, format!(" REF \"{name}\" \\h "));
    assert_eq!(
        original.descendants("fldSimple")[0].attribute_ns(WORD_NS, "instr"),
        Some(format!(" PAGEREF {name} \\h ").as_str())
    );
    assert_eq!(
        original.descendants("hyperlink")[0].attribute_ns(WORD_NS, "anchor"),
        Some(name)
    );
    assert_eq!(
        original.descendants("docPr")[0].attribute_ns("", "id"),
        Some("501")
    );
    assert_eq!(
        original
            .descendants("t")
            .iter()
            .map(|node| node.text.as_str())
            .collect::<String>(),
        "A😀A😀2Jump"
    );
    assert_eq!(
        original.descendants("instrText").len(),
        2,
        "reference replacement preserves authored run segmentation"
    );
}

#[test]
fn copied_legacy_shape_type_and_ole_identity_follow_the_same_current_drawing() {
    let xml = format!(
        r##"<w:p xmlns:w="{WORD_NS}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
      <w:r><w:object><v:shapetype id="_x0000_t75"/><v:shape id="AuthorShape" o:spid="_x0000_s1026" type="#_x0000_t75"/>
        <o:OLEObject ShapeID="AuthorShape" ProgID="Excel.Sheet.12"/></w:object></w:r></w:p>"##
    );
    let mut copy = native::parse(&xml).expect("native VML and OLE source");
    let mut plan = Plan::default();
    plan.reserve_native_ids(&copy).unwrap();
    plan.reserve_drawing_ids(&copy).unwrap();
    plan.remap_repeated_identities(&mut copy)
        .expect("copy complete legacy drawing graph");
    let shape = copy.descendants("shape").remove(0);
    let shape_type = copy.descendants("shapetype").remove(0);
    let id = shape.attribute_ns("", "id").expect("copied shape identity");
    assert_ne!(id, "AuthorShape");
    assert_ne!(
        shape.attribute_ns("urn:schemas-microsoft-com:office:office", "spid"),
        Some("_x0000_s1026")
    );
    assert_eq!(
        shape.attribute_ns("", "type"),
        Some(format!("#{}", shape_type.attribute_ns("", "id").unwrap()).as_str())
    );
    assert_eq!(
        copy.descendants("OLEObject")[0].attribute_ns("", "ShapeID"),
        Some(id)
    );
    assert_eq!(
        copy.descendants("OLEObject")[0].attribute_ns("", "ProgID"),
        Some("Excel.Sheet.12")
    );
}
