//! Native header font-token parity and lossless source contracts.

#[test]
fn native_header_font_tokens_preserve_styles_and_roundtrip() {
    let bytes = super::native_header_layout_fixture();
    let bytes = super::edit_text(&bytes, "xl/worksheets/sheet1.xml", |source| {
        source.replace(
            "&amp;\"Arial,Bold\"&amp;18Title &amp;A",
            "&amp;B&amp;I&amp;\"Calibri\"NameOnly&amp;\",Regular\"Reset&amp;\"-,Italic\"Default&amp;\"Arial,Italic Bold\"Both",
        )
    });
    let imported = super::payload(&bytes);
    let header = &imported["printSettings"]["sheets"][0]["nativeHeaderFooter"];
    let runs = &header["sections"]["oddHeader"][1];
    for (index, text, family, bold, italic) in [
        (0, "NameOnly", "Calibri", true, true),
        (1, "Reset", "Calibri", false, false),
        (2, "Default", "Arial", false, true),
        (3, "Both", "Arial", true, true),
    ] {
        assert_eq!(
            runs[index]["text"], text,
            "font tokens must not alter header text"
        );
        assert_eq!(
            runs[index]["fontFamily"], family,
            "empty and default families have distinct semantics"
        );
        assert_eq!(
            runs[index]["bold"], bold,
            "only an explicit font style resets bold"
        );
        assert_eq!(
            runs[index]["italic"], italic,
            "only an explicit font style resets italic"
        );
    }
    let reopened = super::payload(&super::encode(&super::model_from_print_import(&imported)));
    assert_eq!(
        reopened["printSettings"]["sheets"][0]["nativeHeaderFooter"], *header,
        "native font tokens and their derived styles survive actual XLSX reexport"
    );
}

#[test]
fn native_header_unknown_font_styles_keep_original_source_and_diagnostic() {
    let bytes = super::native_header_layout_fixture();
    let bytes = super::edit_text(&bytes, "xl/worksheets/sheet1.xml", |source| {
        source.replace("Arial,Bold", "Arial,Unsupported")
    });
    let imported = super::payload(&bytes);
    let source = &imported["printSettings"]["sheets"][0];
    assert!(
        source["nativeHeaderFooter"].is_null(),
        "unrecognized font styles must not silently lose formatting"
    );
    assert!(
        source["native"]["nodes"]["headerFooter"]
            .as_str()
            .expect("native header source")
            .contains("Unsupported"),
        "the original token remains available for lossless save"
    );
    assert!(
        source["unresolved"]
            .as_array()
            .expect("native diagnostics")
            .iter()
            .any(|code| code == "SHEET_PRINT_NATIVE_RICH_HEADER"),
        "unsupported styles keep the native print diagnostic"
    );
}
