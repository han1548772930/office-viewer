//! Native formula export and independent parser roundtrip contracts.

use std::io::{Cursor, Read as _, Write as _};

use serde_json::{Value, json};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

fn authored_formula(source: &str, mode: &str, body: &str) -> Value {
    let namespace = office_io_common::document_math_source::MATHML_NAMESPACE;
    let xml = format!("<math xmlns=\"{namespace}\" display=\"{mode}\">{body}</math>");
    json!({
        "text": "\u{fffc}", "fontSize": 12, "color": "#6070a0",
        "metadata": {"latexFormula": {"version": 1, "mode": mode, "latex": source,
            "mathml": {"version": 1, "engine": "mathjax", "engineVersion": "4.1.3",
                "source": source, "mode": mode, "xml": xml}}}
    })
}

fn document(runs: &[Value]) -> Value {
    json!({"kind": "document", "id": "math", "name": "Word equations",
        "blocks": [{"type": "paragraph", "id": "body", "runs": runs}]})
}

fn model_data(bytes: &[u8]) -> Value {
    let parsed = crate::parser::parse_document_bytes(bytes, "equation.docx")
        .expect("the real Word package must open with the native parser");
    serde_json::to_value(parsed).expect("serializable parsing envelope")["payload"]["data"].clone()
}

fn equations(node: &Value) -> Vec<&Value> {
    let mut found = Vec::new();
    fn visit<'a>(node: &'a Value, found: &mut Vec<&'a Value>) {
        match node {
            Value::Object(values) => {
                if values.get("documentMathRef").is_some() {
                    found.push(node);
                }
                for child in values.values() {
                    visit(child, found);
                }
            }
            Value::Array(values) => {
                for child in values {
                    visit(child, found);
                }
            }
            _ => {}
        }
    }
    visit(node, &mut found);
    found
}

fn part_text(bytes: &[u8], part: &str) -> String {
    let mut zip = ZipArchive::new(Cursor::new(bytes)).expect("open generated ZIP");
    let mut text = String::new();
    zip.by_name(part)
        .expect("native Word part")
        .read_to_string(&mut text)
        .expect("native XML is UTF-8");
    text
}

fn replace_document_part(bytes: &[u8], edit: impl Fn(String) -> String) -> Vec<u8> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("open generated ZIP");
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut part = archive.by_index(index).expect("read ZIP entry");
        let mut content = Vec::new();
        part.read_to_end(&mut content).expect("read ZIP content");
        let name = part
            .name()
            .expect("ZIP entry has a UTF-8 name")
            .into_owned();
        if name == "word/document.xml" {
            let xml = String::from_utf8(content).expect("native XML is UTF-8");
            content = edit(xml).into_bytes();
        }
        output
            .start_file(name, SimpleFileOptions::default())
            .expect("write ZIP entry");
        output.write_all(&content).expect("write ZIP content");
    }
    output
        .finish()
        .expect("finish the external editor fixture")
        .into_inner()
}

#[test]
fn fraction_and_radical_write_as_native_nodes_and_resume_at_utf16_offsets() {
    let source = " \\frac{x}{\\sqrt{2}} \r\n";
    let formula = authored_formula(
        source,
        "inline",
        "<mfrac><mi>x</mi><msqrt><mn>2</mn></msqrt></mfrac>",
    );
    let model = document(&[json!({"text": "A😀"}), formula, json!({"text": "B"})]);
    let (bytes, warnings) =
        office_writer::export_docx_bytes(&model.to_string()).expect("export a supported fraction");
    assert!(
        warnings.is_empty(),
        "supported math must emit native structure: {warnings:?}"
    );
    let word = part_text(&bytes, "word/document.xml");
    assert!(
        word.contains("<m:f>"),
        "Word must receive the editable fraction"
    );
    assert!(
        word.contains("<m:rad>"),
        "Word must receive the editable root"
    );
    assert!(
        !word.contains("office-latex:v1"),
        "the tagged source fallback is absent"
    );
    let data = model_data(&bytes);
    let formulas = equations(&data["blocks"]);
    assert_eq!(
        formulas.len(),
        1,
        "one MathML equation becomes one editor atom"
    );
    assert_eq!(formulas[0]["text"], "\u{fffc}");
    assert_eq!(formulas[0]["start"], 3);
    assert_eq!(formulas[0]["end"], 4);
    assert_eq!(formulas[0]["documentMathRef"]["latex"], source);
    assert_eq!(formulas[0]["documentMathRef"]["native"]["mode"], "inline");
}

#[test]
fn current_word_formula_wins_over_the_original_latex_after_an_external_edit() {
    let source = "\\frac{a}{2}";
    let equation = authored_formula(source, "block", "<mfrac><mi>a</mi><mn>2</mn></mfrac>");
    let model = document(&[equation]);
    let (bytes, _) =
        office_writer::export_docx_bytes(&model.to_string()).expect("export block math");
    assert!(
        part_text(&bytes, "word/document.xml").contains("<m:oMathPara"),
        "block math has a native paragraph"
    );
    let changed = replace_document_part(&bytes, |xml| xml.replace(">2</m:t>", ">3</m:t>"));
    let parsed = model_data(&changed);
    let formulas = equations(&parsed["blocks"]);
    let math = &formulas[0]["documentMathRef"];
    let imported = math["latex"]
        .as_str()
        .expect("current native formula has editable text");
    assert!(
        imported.contains("3"),
        "external denominator applies: {imported}"
    );
    assert_ne!(
        imported, source,
        "the stale authored source cannot take precedence"
    );
    assert_eq!(math["mode"], "block");
    assert!(
        math["native"]["xml"]
            .as_str()
            .expect("native source")
            .contains(">3</m:t>"),
        "a later save can replay the current native equation"
    );
}

#[test]
fn stale_mathml_uses_the_existing_source_preserving_fallback() {
    let mut equation = authored_formula("x^2", "inline", "<msup><mi>x</mi><mn>2</mn></msup>");
    equation["metadata"]["latexFormula"]["latex"] = json!("a^3");
    let model = document(&[equation]);
    let (bytes, warnings) = office_writer::export_docx_bytes(&model.to_string())
        .expect("the source-preserving fallback remains readable");
    assert!(
        warnings
            .iter()
            .any(|warning| warning.code == "DOCX_LATEX_SOURCE_FALLBACK"),
        "low-level callers receive the exact diagnostic for the downgraded format"
    );
    let word = part_text(&bytes, "word/document.xml");
    assert!(word.contains("a^3"), "fallback retains the current TeX");
    assert!(
        !word.contains("<m:oMath"),
        "the stale MathML cannot be passed to Word"
    );
}

#[test]
fn labeled_matrix_rows_and_phantom_dimensions_are_editable_officemath() {
    let source = "\\begin{align}x&=1\\tag{A}\\end{align}\\vphantom{x}\\hphantom{y}";
    let formula = authored_formula(
        source,
        "block",
        r#"<mrow>
<mtable side="right" columnalign="right left"><mlabeledtr><mtd><mtext>(A)</mtext></mtd><mtd><mi>x</mi></mtd><mtd><mo>=</mo><mn>1</mn></mtd></mlabeledtr></mtable>
<mpadded width="0"><mphantom><mi>x</mi></mphantom></mpadded>
<mpadded height="0" depth="0"><mphantom><mi>y</mi></mphantom></mpadded></mrow>"#,
    );
    let (bytes, warnings) = office_writer::export_docx_bytes(&document(&[formula]).to_string())
        .expect("MathML with labels and phantom dimensions must export");
    assert!(
        warnings.is_empty(),
        "these shapes have native OfficeMath: {warnings:?}"
    );
    let word = part_text(&bytes, "word/document.xml");
    assert!(
        word.find(">x</m:t>").expect("data on left")
            < word.find(">(A)</m:t>").expect("label on right")
    );
    assert!(
        word.contains("<m:zeroWid m:val=\"1\"/>"),
        "vertical phantom reserves only height"
    );
    assert!(
        word.contains("<m:zeroAsc m:val=\"1\"/><m:zeroDesc m:val=\"1\"/>"),
        "horizontal phantom reserves only width"
    );
    assert_eq!(
        equations(&model_data(&bytes)["blocks"])[0]["documentMathRef"]["latex"],
        source
    );
}

#[test]
fn external_equation_array_alignment_and_partial_enclosures_have_editable_tex() {
    let (bytes, _) = office_writer::export_docx_bytes(
        &document(&[authored_formula("x", "inline", "<mi>x</mi>")]).to_string(),
    )
    .expect("base math fixture");
    let native = format!(
        r#"<m:oMath xmlns:m="{}"><m:eqArr>
<m:e><m:r><m:t>a</m:t></m:r><m:box><m:boxPr><m:opEmu/><m:aln/></m:boxPr><m:e><m:r><m:t>=</m:t></m:r></m:e></m:box><m:r><m:t>b</m:t></m:r></m:e>
<m:e><m:r><m:t>c</m:t></m:r><m:r><m:rPr><m:aln/></m:rPr><m:t>=</m:t></m:r><m:phant><m:phantPr><m:show m:val="0"/><m:zeroWid/></m:phantPr><m:e><m:r><m:t>d</m:t></m:r></m:e></m:phant></m:e>
</m:eqArr><m:borderBox><m:borderBoxPr><m:hideBot/><m:hideLeft/><m:hideRight/><m:strikeH/></m:borderBoxPr><m:e><m:r><m:t>y</m:t></m:r></m:e></m:borderBox>
</m:oMath>"#,
        office_io_common::document_math_source::OMML_NAMESPACE
    );
    let external = replace_document_part(&bytes, |mut document| {
        let start = document.find("<m:oMath ").expect("native source start");
        let end = document.find("</m:oMath>").expect("native source end") + "</m:oMath>".len();
        document.replace_range(start..end, &native);
        document
    });
    let parsed = model_data(&external);
    let formula = &equations(&parsed["blocks"])[0]["documentMathRef"];
    let source = formula["latex"]
        .as_str()
        .expect("native math has editable TeX");
    assert!(
        source.contains("\\begin{aligned}a&=b\\\\c&="),
        "alignment points must become logical columns: {source}"
    );
    assert!(
        source.contains("\\vphantom{d}"),
        "phantom dimensions must be retained: {source}"
    );
    assert!(
        source.contains("\\enclose{top,horizontalstrike}{y}"),
        "all current border properties must remain visible: {source}"
    );
}
