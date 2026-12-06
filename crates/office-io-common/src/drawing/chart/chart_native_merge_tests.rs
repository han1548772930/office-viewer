//! Draft XML source contracts; Office and browser acceptance remain separate.
use super::*;

fn native(chart_ns: &str, title: &str, marker: &str, extra: &str) -> String {
    format!("<c:chartSpace xmlns:c=\"{chart_ns}\" xmlns:a=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\" xmlns:v=\"urn:vendor\">{extra}<c:chart>{title}<c:plotArea><c:lineChart><c:ser><c:idx val=\"7\"/><c:order val=\"0\"/>{marker}<c:cat><c:strRef><c:f>'Data'!$A$2:$A$3</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>A</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>'Data'!$B$2:$B$3</c:f><c:numCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>10</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>")
}
fn title(text: &str) -> String { format!("<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></c:rich></c:tx></c:title>") }
fn manifest(source: &str) -> String {
    let mut root = xml::parse(source).unwrap();
    let mut list = Element::prefixed(CHART_NS, "c", "extLst");
    let mut extension = Element::prefixed(CHART_NS, "c", "ext");extension.set_attr("uri", chart_options::SOURCE_EXTENSION_URI);
    let mut author = Element::prefixed(chart_options::SOURCE_EXTENSION_NS, "ov", "source");
    author.set_text(r#"{"version":1,"nativeSignature":"generated","authored":{"type":"line"}}"#);
    extension.push(author);list.push(extension);root.push(list);root.render()
}

#[test]
fn strict_chart_new_title_marker_and_manifest_use_the_same_native_vocabulary() {
    let original = native(STRICT_CHART_NS, "", "", "<v:source value=\"keep\"/>");
    let before = native(CHART_NS, "", "", "");
    let after = manifest(&native(CHART_NS, &title("Edited"), "<c:marker><c:symbol val=\"diamond\"/><c:spPr><a:solidFill><a:srgbClr val=\"112233\"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val=\"445566\"/></a:solidFill></a:ln></c:spPr></c:marker>", ""));
    let result = merge(&original, &before, &after, MergeOptions::default()).unwrap();
    let root = chart_xml::parse(&result.xml).unwrap();
    for name in ["chartSpace", "title", "marker", "extLst", "ext"] {
        assert!(root.descendants(name).iter().all(|node| node.namespace.as_deref() == Some(STRICT_CHART_NS)), "new {name} must match the original Strict chart");
    }
    for name in ["bodyPr", "p", "r", "t", "solidFill", "srgbClr", "ln"] {
        assert!(root.descendants(name).iter().all(|node| node.namespace.as_deref() == Some(STRICT_MAIN_NS)), "new {name} must match Strict DrawingML");
    }
    let author: Value = serde_json::from_str(&root.descendants("source").into_iter().find(|node| node.namespace.as_deref() == Some(chart_options::SOURCE_EXTENSION_NS)).unwrap().text).unwrap();
    assert_eq!(author["nativeSignature"].as_str(), Some(chart_xml::signature(&root).as_str()));
    assert!(result.xml.contains("value=\"keep\""));
    let recomputed = result.xml.replace("<c:v>10</c:v>", "<c:v>99</c:v>");
    assert_eq!(chart_xml::signature(&root), chart_xml::signature(&chart_xml::parse(&recomputed).unwrap()));
}

#[test]
fn strict_data_refresh_does_not_insert_transitional_cache_children() {
    let original = native(STRICT_CHART_NS, "", "", "");
    let before = native(CHART_NS, "", "", "");
    let after = before.replace("<c:ptCount val=\"1\"/>", "<c:ptCount val=\"2\"/>").replace("<c:v>10</c:v>", "<c:v>20</c:v>").replace("</c:numCache>", "<c:pt idx=\"1\"><c:v>30</c:v></c:pt></c:numCache>");
    let result = merge(&original, &before, &after, MergeOptions { refresh_data: true, replace_external_data: false }).unwrap();
    let root = chart_xml::parse(&result.xml).unwrap();
    assert!(root.descendants("pt").iter().all(|node| node.namespace.as_deref() == Some(STRICT_CHART_NS)));
    assert!(root.descendants("v").iter().any(|node| node.text == "30"));
}

#[test]
fn strict_external_data_relationship_uses_the_native_relationship_namespace() {
    let original = native(STRICT_CHART_NS, "", "", "<c:externalData r:id=\"oldWorkbook\"/>").replace(REL_NS, STRICT_REL_NS);
    let before = native(CHART_NS, "", "", "<c:externalData r:id=\"oldWorkbook\"/>");
    let after = before.replace("oldWorkbook", "newWorkbook");
    let result = merge(&original, &before, &after, MergeOptions { refresh_data: false, replace_external_data: true }).unwrap();
    let root = chart_xml::parse(&result.xml).unwrap();
    let external = root.descendants("externalData")[0];
    assert_eq!(external.attribute_ns(STRICT_REL_NS, "id"), Some("newWorkbook"));
    assert_eq!(external.attribute_ns(REL_NS, "id"), None);
}

#[test]
fn strict_rich_title_without_a_run_template_rebases_fallback_runs_and_text() {
    let original = native(STRICT_CHART_NS, "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn=\"r\"/></a:p></c:rich></c:tx></c:title>", "", "")
        .replace(MAIN_NS, STRICT_MAIN_NS);
    let before = native(CHART_NS, &title(""), "", "");
    let after = native(CHART_NS, &title("Updated"), "", "");
    let result = merge(&original, &before, &after, MergeOptions::default()).unwrap();
    let root = chart_xml::parse(&result.xml).unwrap();
    assert!(root.descendants("t").iter().any(|node| node.text == "Updated"));
    for name in ["p", "pPr", "r", "t"] {
        assert!(root.descendants(name).iter().all(|node| node.namespace.as_deref() == Some(STRICT_MAIN_NS)));
    }
    assert!(result.xml.contains("algn=\"r\""));
}
