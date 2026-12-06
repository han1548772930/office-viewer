//! Deferred real ZIP / DrawingML source contracts. Execute at the unified gate.
use super::*;
use super::super::tests::{fixture, section, reference, xml_part};
use std::io::Cursor;

fn header(contents: &str) -> String {
    format!("<w:hdr xmlns:w=\"{}\" xmlns:wp=\"{}\" xmlns:a=\"{DRAWING}\" xmlns:pic=\"{PICTURE}\" xmlns:wps=\"{WPS}\" xmlns:w14=\"{WORD14}\" xmlns:r=\"{}\"><w:p><w:r><w:t>Header stays</w:t></w:r></w:p><w:p><w:r>{contents}</w:r></w:p></w:hdr>", contract::WORD_NS, contract::WORD_DRAWING_NS, contract::REL_NS)
}
fn drawing(name: &str, object: &str, uri: &str, size: (u32, u32)) -> String {
    format!("<w:drawing><wp:anchor simplePos=\"0\" behindDoc=\"1\" relativeHeight=\"100\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"page\"><wp:align>center</wp:align></wp:positionH><wp:positionV relativeFrom=\"page\"><wp:align>center</wp:align></wp:positionV><wp:extent cx=\"{}\" cy=\"{}\"/><wp:wrapNone/><wp:docPr id=\"42\" name=\"{name}\"/><a:graphic><a:graphicData uri=\"{uri}\">{object}</a:graphicData></a:graphic></wp:anchor></w:drawing>", size.0, size.1)
}
fn image() -> String {
    let object = "<pic:pic><pic:nvPicPr><pic:cNvPr id=\"42\" name=\"Picture\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"image\"><a:alphaModFix amt=\"45000\"/></a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm rot=\"5400000\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"952500\" cy=\"381000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>";
    drawing("WordPictureWatermark42", object, PICTURE, (952500, 381000))
}
fn text() -> String {
    let object = "<wps:wsp><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm rot=\"18900000\"><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1905000\" cy=\"508000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\"/><w:sz w:val=\"72\"/><w14:textFill><w14:solidFill><w14:srgbClr w14:val=\"808080\"><w14:alpha w14:val=\"50000\"/></w14:srgbClr></w14:solidFill></w14:textFill></w:rPr><w:t>CONFIDENTIAL 中文</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr fromWordArt=\"1\"><a:prstTxWarp prst=\"textPlain\"><a:avLst/></a:prstTxWarp></wps:bodyPr></wps:wsp>";
    drawing("PowerPlusWaterMarkObjectDml", object, WPS, (1905000, 508000))
}
fn package(contents: &str, external: bool) -> Vec<u8> {
    let png = opc::decode_resource("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+j4c8AAAAASUVORK5CYII=").unwrap();
    let relationship = format!("<Relationships xmlns=\"{}\"><Relationship Id=\"image\" Type=\"{}/image\" Target=\"{}\"{}/></Relationships>", opc::RELATIONSHIP_NAMESPACE,
        contract::REL_NS, if external { "https://example.test/native.png" } else { "media/native.png" }, if external { " TargetMode=\"External\"" } else { "" });
    fixture(vec![section(&reference("h0", "default"))], vec![("word/header1.xml", header(contents))],
        vec![("word/_rels/header1.xml.rels", relationship.into_bytes()), ("word/media/native.png", png)])
}
fn import(bytes: &[u8]) -> DocumentWatermarkRestoration { super::super::restore(&mut ZipArchive::new(Cursor::new(bytes)).unwrap(), 256).unwrap() }
fn strict_package(bytes: &[u8]) -> Vec<u8> {
    use std::io::{Read, Write};
    let mut source = ZipArchive::new(Cursor::new(bytes)).unwrap(); let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..source.len() {
        let mut part = source.by_index(index).unwrap(); if part.is_dir() { continue; }
        let name = part.name().unwrap().into_owned(); let mut bytes = Vec::new(); part.read_to_end(&mut bytes).unwrap();
        if name.ends_with(".xml") || name.ends_with(".rels") {
            let mut xml = String::from_utf8(bytes).unwrap();
            for (original, strict) in [(contract::WORD_NS, "http://purl.oclc.org/ooxml/wordprocessingml/main"), (DRAWING, STRICT_DRAWING),
                (PICTURE, STRICT_PICTURE), (contract::WORD_DRAWING_NS, STRICT_WORD_DRAWING), (contract::REL_NS, STRICT_REL)] { xml = xml.replace(original, strict); }
            bytes = xml.into_bytes();
        }
        output.start_file(name, zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated)).unwrap(); output.write_all(&bytes).unwrap();
    }
    output.finish().unwrap().into_inner()
}
fn theme() -> String {
    format!("<a:theme xmlns:a=\"{DRAWING}\"><a:themeElements><a:clrScheme name=\"Native\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"101010\"/></a:dk1><a:lt1><a:srgbClr val=\"ffffff\"/></a:lt1><a:accent1><a:srgbClr val=\"204060\"/></a:accent1></a:clrScheme><a:fontScheme name=\"Native\"><a:majorFont><a:latin typeface=\"Georgia\"/><a:ea typeface=\"宋体\"/><a:cs typeface=\"Arial\"/><a:font script=\"Hans\" typeface=\"SimSun\"/></a:majorFont><a:minorFont><a:latin typeface=\"Aptos\"/><a:ea typeface=\"Microsoft YaHei\"/><a:cs typeface=\"Tahoma\"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>")
}
fn themed_package(contents: &str, theme: &str) -> Vec<u8> {
    use std::io::{Read,Write};
    let bytes = package(contents,false); let mut input = ZipArchive::new(Cursor::new(&bytes)).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..input.len() {
        let mut part = input.by_index(index).unwrap(); if part.is_dir() { continue; }
        let name = part.name().unwrap().into_owned(); let mut bytes = Vec::new(); part.read_to_end(&mut bytes).unwrap();
        if name == "word/_rels/document.xml.rels" {
            bytes = String::from_utf8(bytes).unwrap().replace("</Relationships>",&format!("<Relationship Id=\"nativeTheme\" Type=\"{}/theme\" Target=\"theme/native.xml\"/></Relationships>",contract::REL_NS)).into_bytes();
        }
        output.start_file(name,zip::write::SimpleFileOptions::default()).unwrap(); output.write_all(&bytes).unwrap();
    }
    output.start_file("word/theme/native.xml",zip::write::SimpleFileOptions::default()).unwrap(); output.write_all(theme.as_bytes()).unwrap();
    output.finish().unwrap().into_inner()
}
fn drawing_text(fonts: &str, content: &str) -> String {
    let object = format!("<a:sp><a:spPr><a:xfrm rot=\"0\"/><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></a:spPr><a:txBody><a:bodyPr fromWordArt=\"1\"/><a:lstStyle/><a:p><a:r><a:rPr sz=\"3600\" lang=\"zh-CN\">{fonts}<a:solidFill><a:schemeClr val=\"accent1\"><a:lumMod val=\"50000\"/><a:alpha val=\"50%\"/></a:schemeClr></a:solidFill></a:rPr><a:t>{content}</a:t></a:r></a:p></a:txBody></a:sp>");
    drawing("PowerPlusWaterMarkObjectTheme",&object,DRAWING,(1905000,508000))
}

#[test]
fn native_drawingml_theme_fonts_resolve_current_major_minor_and_script_families_as_editable_text() {
    for (fonts,content,expected) in [("<a:latin typeface=\"+mj-lt\"/>","CONFIDENTIAL","Georgia"),
        ("<a:latin typeface=\"+mn-lt\"/>","Confidentiel é","Aptos"),
        ("<a:latin typeface=\"+mj-lt\"/><a:ea typeface=\"+mj-ea\"/>","机密","宋体"),
        ("<a:latin typeface=\"+mn-lt\"/><a:cs typeface=\"+mn-cs\"/>","سري","Tahoma")] {
        let result = import(&themed_package(&drawing_text(fonts,content),&theme())); let payload = result.watermark.unwrap();
        let config = &payload["author"]["rules"][0]["watermark"]["config"]["text"];
        assert_eq!(config["fontFamily"],expected); assert_eq!(config["content"],content);
        assert_eq!(config["color"],"#102030"); assert_eq!(config["opacity"],0.5);
        let clean = result.sanitized_package.unwrap(); assert!(!xml_part(&clean,"word/header1.xml").contains("wp:anchor"));
        assert_eq!(xml_part(&clean,"word/theme/native.xml"),theme());
    }
}
#[test]
fn native_word_theme_font_attributes_take_precedence_over_direct_faces_and_keep_complex_direction() {
    for (fonts,content,extra,expected,direction) in [
        ("w:ascii=\"Arial\" w:asciiTheme=\"majorHAnsi\"","CONFIDENTIAL","","Georgia","ltr"),
        ("w:ascii=\"Georgia\" w:hAnsiTheme=\"minorHAnsi\"","é","","Aptos","ltr"),
        ("w:ascii=\"Georgia\" w:eastAsiaTheme=\"majorEastAsia\"","机密","","宋体","ltr"),
        ("w:ascii=\"Georgia\" w:cstheme=\"minorBidi\"","سري","<w:cs/><w:rtl/>","Tahoma","ltr")
    ] {
        let drawing = text().replace("w:ascii=\"Calibri\" w:hAnsi=\"Calibri\"",fonts).replace("CONFIDENTIAL 中文",content)
            .replace("<w:sz w:val=\"72\"/>",&format!("<w:sz w:val=\"72\"/>{extra}"));
        let payload = import(&themed_package(&drawing,&theme())).watermark.unwrap(); let config = &payload["author"]["rules"][0]["watermark"]["config"]["text"];
        assert_eq!(config["fontFamily"],expected); assert_eq!(config["direction"],direction);
        if extra.contains("w:rtl") {assert_eq!(config["richText"]["paragraphs"][0]["runs"][0]["rightToLeft"],true);}
    }
}
#[test]
fn theme_supplemental_fonts_use_the_declared_language_when_the_primary_east_asian_face_is_empty() {
    let theme = theme().replace("<a:ea typeface=\"宋体\"/>","<a:ea typeface=\"\"/>");
    let drawing = drawing_text("<a:latin typeface=\"+mj-lt\"/><a:ea typeface=\"+mj-ea\"/>","机密");
    let payload = import(&themed_package(&drawing,&theme)).watermark.unwrap();
    assert_eq!(payload["author"]["rules"][0]["watermark"]["config"]["text"]["fontFamily"],"SimSun");
    let result = import(&themed_package(&drawing.replace("lang=\"zh-CN\"","lang=\"xx-XX\""),&theme)); let payload = result.watermark.unwrap();
    assert!(result.sanitized_package.is_none()); assert!(payload["nativeSource"]["retained"][0]["reason"].as_str().unwrap().contains("SupplementalFontNeedsLanguage"));
}
#[test]
fn word_theme_color_tint_shade_and_drawingml_ordered_transforms_reach_the_editable_profile_without_replacing_source_bindings() {
    for (attributes,expected) in [("w:themeColor=\"accent1\" w:themeTint=\"80\"","#8f9faf"),
        ("w:themeColor=\"accent1\" w:themeShade=\"80\"","#102030")] {
        let start = "<w14:textFill><w14:solidFill><w14:srgbClr w14:val=\"808080\"><w14:alpha w14:val=\"50000\"/></w14:srgbClr></w14:solidFill></w14:textFill>";
        let drawing = text().replace(start,&format!("<w:color w:val=\"FF0000\" {attributes}/>"));
        let payload = import(&themed_package(&drawing,&theme())).watermark.unwrap();
        assert_eq!(payload["author"]["rules"][0]["watermark"]["config"]["text"]["color"],expected);
        assert!(payload["nativeSource"]["imported"][0]["sourceXml"].as_str().unwrap().contains(attributes));
    }
    let drawing = text().replace("<w14:srgbClr w14:val=\"808080\"><w14:alpha w14:val=\"50000\"/></w14:srgbClr>",
        "<w14:schemeClr w14:val=\"accent1\"><w14:tint w14:val=\"25000\"/><w14:shade w14:val=\"50000\"/><w14:alpha w14:val=\"50000\"/></w14:schemeClr>");
    let payload = import(&strict_package(&themed_package(&drawing,&theme()))).watermark.unwrap();
    assert_eq!(payload["author"]["rules"][0]["watermark"]["config"]["text"]["color"],"#64686c");
    assert_eq!(payload["author"]["rules"][0]["watermark"]["config"]["text"]["opacity"],0.5);
}
#[test]
fn unresolved_theme_bindings_keep_native_content_while_different_script_faces_have_real_author_runs() {
    for (drawing,theme,reason) in [(drawing_text("<a:latin typeface=\"+mj-lt\"/>","CONFIDENTIAL"),theme().replace("<a:fontScheme", "<a:unmappedScheme").replace("</a:fontScheme>","</a:unmappedScheme>"),"ThemeFontScheme"),
        (text().replace("<w14:alpha w14:val=\"50000\"/>","<w14:unsupported w14:val=\"50000\"/>"),theme(),"TextColorTransform")] {
        let bytes = themed_package(&drawing,&theme); let result = import(&bytes); let payload = result.watermark.unwrap();
        assert!(payload["author"]["rules"].as_array().unwrap().is_empty()); assert!(result.sanitized_package.is_none());
        assert!(payload["nativeSource"]["retained"][0]["reason"].as_str().unwrap().contains(reason),
            "expected {reason}, received {}", payload["nativeSource"]["retained"][0]["reason"]);
        assert!(xml_part(&bytes,"word/header1.xml").contains("wp:anchor"));
    }
    let bytes=themed_package(&drawing_text("<a:latin typeface=\"+mj-lt\"/><a:ea typeface=\"+mj-ea\"/>","CONFIDENTIAL机密"),&theme());
    let result=import(&bytes);let payload=result.watermark.unwrap();let config=&payload["author"]["rules"][0]["watermark"]["config"]["text"];
    assert_eq!(config["content"],"CONFIDENTIAL机密");
    assert_eq!(config["richText"]["paragraphs"][0]["runs"][0]["fontFamily"],"Georgia");
    assert_eq!(config["richText"]["paragraphs"][0]["runs"][1]["fontFamily"],"宋体");
    assert_eq!(config["richText"]["paragraphs"][0]["runs"][0]["opacity"],0.5);
    assert!(!xml_part(&result.sanitized_package.unwrap(),"word/header1.xml").contains("wp:anchor"));
}

#[test]
fn strict_drawingml_and_word_relationship_namespaces_use_the_same_native_media_and_wordart_contract() {
    for contents in [image(), text()] {
        let bytes = strict_package(&package(&contents, false)); let result = import(&bytes); let payload = result.watermark.unwrap();
        assert_eq!(payload["author"]["rules"].as_array().unwrap().len(), 1);
        assert!(payload["nativeSource"]["retained"].as_array().is_none_or(Vec::is_empty));
        assert!(payload["nativeSource"]["imported"][0]["sourceXml"].as_str().unwrap().contains(STRICT_WORD_DRAWING));
        let header = xml_part(&result.sanitized_package.unwrap(), "word/header1.xml");
        assert!(header.contains("Header stays")); assert!(!header.contains("wp:anchor"));
        if contents.contains("pic:pic") {
            assert_eq!(payload["author"]["rules"][0]["watermark"]["config"]["image"]["opacity"], 0.45);
            assert_eq!(payload["projections"][0]["relationshipId"], "image");
        } else {
            assert_eq!(payload["author"]["rules"][0]["watermark"]["config"]["text"]["content"], "CONFIDENTIAL 中文");
            assert_eq!(payload["author"]["rules"][0]["watermark"]["config"]["text"]["opacity"], 0.5);
        }
    }
}

#[test]
fn independent_drawingml_picture_becomes_an_editable_author_using_current_media_and_centre_rotation() {
    let bytes = package(&image(), false); let result = import(&bytes); let payload = result.watermark.unwrap();
    let rule = &payload["author"]["rules"][0]; let image = &rule["watermark"]["config"]["image"];
    assert_eq!(rule["headerStories"], json!(["header"])); assert_eq!(rule["layer"], "behindText");
    assert_eq!(image["width"], 100.0); assert_eq!(image["height"], 40.0); assert_eq!(image["rotate"], 90.0);
    assert_eq!(image["x"], 428.0); assert_eq!(image["y"], 478.0); assert_eq!(image["opacity"], 0.45);
    assert_eq!(payload["projections"][0]["drawingId"], "42"); assert_eq!(payload["projections"][0]["relationshipId"], "image");
    let sanitized = result.sanitized_package.unwrap(); let header = xml_part(&sanitized, "word/header1.xml");
    assert!(header.contains("Header stays")); assert!(!header.contains("wp:anchor"));
    assert!(xml_part(&sanitized, "word/_rels/header1.xml.rels").contains("media/native.png"));
}
#[test]
fn independent_plain_drawingml_wordart_preserves_text_font_fill_alpha_and_fitted_shape() {
    let result = import(&package(&text(), false)); let payload = result.watermark.unwrap(); let text = &payload["author"]["rules"][0]["watermark"]["config"]["text"];
    assert_eq!(text["content"], "CONFIDENTIAL 中文"); assert_eq!(text["fontFamily"], "Calibri"); assert_eq!(text["fontSize"], 48.0);
    assert_eq!(text["color"], "#808080"); assert_eq!(text["opacity"], 0.5); assert_eq!(text["fitWidth"], 200.0);
    assert_eq!(text["x"], 408.0); assert_eq!(text["y"], 528.0); assert_eq!(text["rotate"], 315.0);
    assert!(payload["nativeSource"]["imported"][0]["sourceXml"].as_str().unwrap().contains("wordprocessingShape"));
    assert!(!xml_part(&result.sanitized_package.unwrap(), "word/header1.xml").contains("CONFIDENTIAL"));
}
#[test]
fn normal_header_picture_and_a_name_without_compatible_native_geometry_are_not_removed() {
    let result = import(&package(&image().replace("WordPictureWatermark42", "HeaderLogo"), false));
    assert!(result.watermark.is_none()); assert!(result.sanitized_package.is_none());
    let result = import(&package(&image().replace("<wp:wrapNone/>", "<wp:wrapSquare wrapText=\"bothSides\"/>"), false));
    assert!(result.sanitized_package.is_none()); assert!(result.watermark.unwrap()["nativeSource"]["retained"][0]["reason"].as_str().unwrap().contains("WrapChangesBody"));
}
#[test]
fn external_media_invalid_crop_flip_and_relative_positions_keep_current_native_drawing_bytes() {
    for (drawing, external, reason) in [
        (image(), true, "AmbiguousWatermarkMedia"),
        (image().replace("<a:stretch>", "<a:srcRect l=\"100000\"/><a:stretch>"), false, "ImageFillRectExtent"),
        (image().replace("relativeFrom=\"page\"", "relativeFrom=\"column\""), false, "RelativePositionBase"),
        (image().replace("<a:xfrm rot=", "<a:xfrm flipH=\"maybe\" rot="), false, "WatermarkFlipValue"),
    ] {
        let bytes = package(&drawing, external); let result = import(&bytes); let payload = result.watermark.unwrap();
        assert!(payload["author"]["rules"].as_array().unwrap().is_empty()); assert!(result.sanitized_package.is_none());
        assert!(payload["nativeSource"]["retained"][0]["reason"].as_str().unwrap().contains(reason));
        assert!(xml_part(&bytes, "word/header1.xml").contains("wp:anchor"));
    }
}
#[test]
fn native_picture_crop_fill_rect_and_shape_flips_are_editable_without_changing_media_bytes() {
    let drawing = image().replace("<a:xfrm rot=", "<a:xfrm flipH=\"1\" flipV=\"true\" rot=")
        .replace("<a:stretch>", "<a:srcRect l=\"10%\" t=\"25000\" r=\"20000\" b=\"25%\"/><a:stretch>")
        .replace("<a:fillRect/>", "<a:fillRect l=\"10000\" r=\"20000\"/>");
    for bytes in [package(&drawing,false), strict_package(&package(&drawing,false))] {
        let result = import(&bytes); let payload = result.watermark.unwrap();
        let config = &payload["author"]["rules"][0]["watermark"]["config"]["image"];
        assert_eq!(config["flipX"],true); assert_eq!(config["flipY"],true);
        assert_eq!(config["crop"],json!({"left":0.1,"top":0.25,"right":0.2,"bottom":0.25}));
        assert_eq!(config["fillRect"],json!({"left":0.1,"top":0.0,"right":0.2,"bottom":0.0}));
        assert!(config.get("tile").is_none());
        let original = Names::read(&mut ZipArchive::new(Cursor::new(&bytes)).unwrap()).unwrap();
        let clean = result.sanitized_package.unwrap(); let mut clean_archive = ZipArchive::new(Cursor::new(&clean)).unwrap();
        let original_media = original.bytes(&mut ZipArchive::new(Cursor::new(&bytes)).unwrap(),"word/media/native.png",MAX_IMAGE).unwrap().unwrap();
        assert_eq!(Names::read(&mut clean_archive).unwrap().bytes(&mut clean_archive,"word/media/native.png",MAX_IMAGE).unwrap().unwrap(),original_media);
        assert!(payload["nativeSource"]["imported"][0]["sourceXml"].as_str().unwrap().contains("flipH=\"1\""));
        assert!(!xml_part(&clean,"word/header1.xml").contains("wp:anchor"));
    }
}
#[test]
fn native_picture_negative_crop_and_tile_density_scale_offsets_alignment_and_flip_keep_separate_fields() {
    let drawing = image().replace("<pic:blipFill>","<pic:blipFill dpi=\"120\">")
        .replace("<a:stretch><a:fillRect/></a:stretch>","<a:srcRect l=\"-25000\" r=\"-25%\"/><a:tile tx=\"19050\" ty=\"-9525\" sx=\"10000\" sy=\"12.5%\" algn=\"br\" flip=\"xy\"/>");
    for bytes in [package(&drawing,false),strict_package(&package(&drawing,false))] {
        let payload = import(&bytes).watermark.unwrap();
        let config = &payload["author"]["rules"][0]["watermark"]["config"]["image"];
        assert_eq!(config["crop"],json!({"left":-0.25,"top":0.0,"right":-0.25,"bottom":0.0}));
        assert_eq!(config["tile"],json!({"offsetX":2.0,"offsetY":-1.0,"scaleX":0.1,"scaleY":0.125,"align":"br","flip":"xy","dpi":120.0}));
        assert!(config.get("fillRect").is_none()); assert_eq!(config["rotate"],90.0);
        assert_eq!(payload["projections"][0]["relationshipId"],"image");
        assert!(config["resource"]["source"].as_str().unwrap().contains("iVBORw0KGgo"));
    }
}
#[test]
fn invalid_ambiguous_crop_stretch_and_tile_inputs_are_retained_atomically() {
    for (fill,reason) in [
        ("<a:srcRect l=\"60000\" r=\"40000\"/><a:stretch><a:fillRect/></a:stretch>","ImageFillRectExtent"),
        ("<a:srcRect/><a:srcRect/><a:stretch><a:fillRect/></a:stretch>","AmbiguousImageCrop"),
        ("<a:stretch><a:fillRect/><a:fillRect/></a:stretch>","AmbiguousImageFillRect"),
        ("<a:tile/><a:stretch><a:fillRect/></a:stretch>","AmbiguousImageFillMode"),
        ("<a:tile sx=\"0\"/>","ImageTileScaleOrDensity"),
        ("<a:tile flip=\"both\"/>","ImageTileAlignmentOrFlip"),
        ("<a:tile algn=\"unknown\"/>","ImageTileAlignmentOrFlip"),
        ("<a:tile tx=\"9525000001\"/>","ImageTileOffset"),
    ] {
        let bytes = package(&image().replace("<a:stretch><a:fillRect/></a:stretch>",fill),false);
        let result = import(&bytes); let payload = result.watermark.unwrap();
        assert!(result.sanitized_package.is_none()); assert!(payload["author"]["rules"].as_array().unwrap().is_empty());
        assert!(payload["nativeSource"]["retained"][0]["reason"].as_str().unwrap().contains(reason));
    }
}
#[test]
fn a_transparent_textbox_has_real_author_layout_and_unsupported_warp_keeps_its_actual_source() {
    let textbox=text().replace("fromWordArt=\"1\"","fromWordArt=\"0\"");let result=import(&package(&textbox,false));let payload=result.watermark.unwrap();
    let rich=&payload["author"]["rules"][0]["watermark"]["config"]["text"]["richText"];
    assert_eq!(rich["fit"],"none");assert_eq!(rich["wrap"],true);assert_eq!(rich["marginLeft"],9.6);
    assert_eq!(rich["paragraphs"][0]["runs"][0]["text"],"CONFIDENTIAL 中文");
    assert!(result.sanitized_package.is_some());
    let supported = import(&package(&text().replace("prst=\"textPlain\"", "prst=\"textWave1\""), false));
    let payload = supported.watermark.expect("supported wave text should produce an author");
    assert_eq!(payload["author"]["rules"][0]["watermark"]["config"]["text"]["richText"]["warp"]["preset"], "textWave1");
    assert!(supported.sanitized_package.is_some(), "the supported warp has one editable owner");
    for (drawing, reason) in [(text().replace("prst=\"textPlain\"", "prst=\"unknownTextWarp\""), "unknown paint option")] {
        let result = import(&package(&drawing, false)); let payload = result.watermark.unwrap();
        assert!(result.sanitized_package.is_none()); assert!(payload["author"]["rules"].as_array().unwrap().is_empty());
        assert!(payload["nativeSource"]["retained"][0]["reason"].as_str().unwrap().contains(reason));
    }
}
#[test]
fn duplicate_native_docpr_ids_prevent_partial_conversion_of_two_drawingml_watermarks() {
    let result = import(&package(&(image() + &image()), false)); let payload = result.watermark.unwrap();
    assert!(result.sanitized_package.is_none()); assert!(payload["author"]["rules"].as_array().unwrap().is_empty());
    assert_eq!(payload["nativeSource"]["retained"].as_array().unwrap().len(), 2);
}

fn textbox(paragraphs: &str, body_properties: &str) -> String {
    let object=format!("<wps:wsp><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm/><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent>{paragraphs}</w:txbxContent></wps:txbx><wps:bodyPr {body_properties}/></wps:wsp>");
    drawing("Watermark Rich Source",&object,WPS,(3048000,1524000))
}
fn regular(text: &str) -> String {
    format!("<w:r><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\"/><w:sz w:val=\"36\"/></w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r>")
}

#[test]
fn mixed_rtl_runs_keep_the_paragraph_base_direction_and_complex_formatting_at_their_original_addresses() {
    let rtl="<w:r><w:rPr><w:rtl/><w:rFonts w:ascii=\"Calibri\" w:cs=\"Tahoma\"/><w:sz w:val=\"36\"/><w:szCs w:val=\"60\"/><w:bCs/><w:iCs/></w:rPr><w:t xml:space=\"preserve\">שלום -12, </w:t></w:r>";
    let contents=textbox(&format!("<w:p>{}{}{}</w:p>",regular("Latin "),rtl,regular("end")),"fromWordArt=\"0\"");
    let payload=import(&package(&contents,false)).watermark.unwrap();let config=&payload["author"]["rules"][0]["watermark"]["config"]["text"];
    assert_eq!(config["content"],"Latin שלום -12, end");let paragraph=&config["richText"]["paragraphs"][0];
    assert_eq!(paragraph["direction"],"auto");assert!(paragraph["runs"][0]["rightToLeft"].is_null());
    let run=&paragraph["runs"][1];assert_eq!(run["rightToLeft"],true);assert_eq!(run["fontFamily"],"Tahoma");
    assert_eq!(run["fontSize"],40.0);assert_eq!(run["bold"],true);assert_eq!(run["italic"],true);
    assert!(paragraph["runs"][2]["rightToLeft"].is_null());
}

#[test]
fn native_tabs_keep_real_stops_alignment_leaders_and_soft_breaks_in_the_author_model() {
    let contents=textbox(&format!("<w:p><w:pPr><w:tabs><w:tab w:val=\"right\" w:pos=\"1080\" w:leader=\"dot\"/><w:tab w:val=\"decimal\" w:pos=\"144pt\"/><w:tab w:val=\"bar\" w:pos=\"3600\"/></w:tabs></w:pPr>{}</w:p>",regular("A").replace("</w:r>","<w:tab/><w:t>12.34</w:t><w:br/><w:t>B</w:t></w:r>")),"fromWordArt=\"0\"");
    let result=import(&package(&contents,false));let payload=result.watermark.unwrap();let rich=&payload["author"]["rules"][0]["watermark"]["config"]["text"]["richText"];
    let paragraph=&rich["paragraphs"][0];assert_eq!(paragraph["runs"][0]["text"],"A\t12.34\u{2028}B");
    assert_eq!(paragraph["defaultTabSize"],48.0);
    assert_eq!(paragraph["tabStops"],json!([{"position":72.0,"align":"right","leader":"dots"},{"position":192.0,"align":"decimal","leader":"none"},{"position":240.0,"align":"bar","leader":"none"}]));
    assert!(result.sanitized_package.is_some());
}

#[test]
fn inherited_word_tab_additions_and_clear_operations_resolve_equivalent_units_before_author_projection() {
    let styles=chart_xml::parse(&format!("<w:styles xmlns:w=\"{}\"><w:style w:styleId=\"base\" w:type=\"paragraph\"><w:pPr><w:tabs><w:tab w:pos=\"720\" w:val=\"left\"/><w:tab w:pos=\"1440\" w:val=\"right\"/></w:tabs></w:pPr></w:style><w:style w:styleId=\"derived\" w:type=\"paragraph\"><w:basedOn w:val=\"base\"/><w:pPr><w:tabs><w:tab w:pos=\"36pt\" w:val=\"clear\"/><w:tab w:pos=\"2160\" w:val=\"decimal\"/></w:tabs></w:pPr></w:style></w:styles>",contract::WORD_NS)).unwrap();
    let paragraph=chart_xml::parse(&format!("<w:p xmlns:w=\"{}\"><w:pPr><w:pStyle w:val=\"derived\"/></w:pPr></w:p>",contract::WORD_NS)).unwrap();
    let (_,resolved)=text_defaults::word_paragraph(&paragraph,Some(&styles)).unwrap();
    let mut owner=paragraph;owner.children=vec![resolved];let author=text_layout::paragraph(&owner,72.0).unwrap();
    assert_eq!(author["defaultTabSize"],72.0);
    assert_eq!(author["tabStops"],json!([{"position":96.0,"align":"right","leader":"none"},{"position":144.0,"align":"decimal","leader":"none"}]));
}

#[test]
fn universal_measurements_and_percent_strings_share_the_declared_ooxml_unit_contract() {
    for (value,expected) in [("1in",1440.0),("2.54cm",1440.0),("25.4mm",1440.0),("72pt",1440.0),("6pc",1440.0),("6pi",1440.0),("-36pt",-720.0),("720",720.0)] {
        assert!((measurement::twips(value).unwrap()-expected).abs()<1e-7,"{value}");
    }
    assert_eq!(measurement::coordinate("1in").unwrap(),914400.0);assert_eq!(measurement::half_points("36pt").unwrap(),72.0);
    for value in ["50%","50000"] {assert_eq!(measurement::percentage(value).unwrap(),0.5);}
    for value in ["NaN","inf","1e3","1.5","2PT","+2pt"] {assert!(measurement::twips(value).is_err(),"{value}");}
    let contents=textbox(&format!("<w:p>{}</w:p>",regular("A").replace("w:val=\"36\"","w:val=\"18pt\"")),"fromWordArt=\"0\" lIns=\"6pt\" rIns=\"6pt\" tIns=\"3pt\" bIns=\"3pt\"")
        .replace("bIns=\"3pt\"/>","bIns=\"3pt\"><a:normAutofit fontScale=\"75%\" lnSpcReduction=\"10%\"/></wps:bodyPr>");
    let payload=import(&package(&contents,false)).watermark.unwrap();let rich=&payload["author"]["rules"][0]["watermark"]["config"]["text"]["richText"];
    assert_eq!(rich["marginLeft"],8.0);assert_eq!(rich["marginTop"],4.0);assert_eq!(rich["fontScale"],0.75);assert_eq!(rich["lineSpacingReduction"],0.1);
    assert_eq!(rich["paragraphs"][0]["runs"][0]["fontSize"],24.0);
}

#[test]
fn margin_band_positioning_uses_each_actual_side_extent_instead_of_the_full_text_area() {
    for (axis,relative,expected) in [("H","leftMargin",48.0),("H","rightMargin",768.0),("V","topMargin",48.0),("V","bottomMargin",1008.0)] {
        let contents=text().replace(&format!("<wp:position{axis} relativeFrom=\"page\">"),&format!("<wp:position{axis} relativeFrom=\"{relative}\">"));
        let payload=import(&package(&contents,false)).watermark.unwrap();let profile=&payload["author"]["rules"][0]["watermark"]["config"]["text"];
        assert_eq!(profile[if axis=="H"{"x"}else{"y"}],expected,"{relative}");
    }
}
