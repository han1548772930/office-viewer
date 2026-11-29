use super::{export, parsed, rewrite, rewrite_part, source, table_model};
use serde_json::{Value, json};

fn native(xml: String, members: &str) -> String {
    let start = xml.find("<autoFilter ").unwrap();
    let end = xml[start..].find("</autoFilter>").unwrap() + start + "</autoFilter>".len();
    format!("{}<autoFilter ref=\"B1:B10\"><filterColumn colId=\"0\">{members}</filterColumn></autoFilter>{}", &xml[..start], &xml[end..])
}
fn info(group: &str, date1904: bool) -> Value {
    let root = office_io_common::conditional_format_xml::parse(&format!("<filters xmlns=\"{}\">{group}</filters>", office_io_common::conditional_format_xml::MAIN_NAMESPACE)).unwrap();
    serde_json::to_value(office_io_common::filter_date_groups::read_filter(&office_io_common::OfficeFilterNode::from_element(&root), date1904).unwrap()).unwrap()
}

#[test]
fn native_date_members_keep_calendar_intervals_instead_of_freezing_the_current_values() {
    let group = "<dateGroupItem dateTimeGrouping=\"month\" year=\"2026\" month=\"11\"/>";
    let bytes = rewrite(&export(source()), |xml| native(xml, &format!("<filters>{group}</filters>")));
    let reopened = parsed(&bytes); let sheet = &reopened["payload"]["data"]["sheets"][0];
    assert_eq!(sheet["autoFilter"]["columns"]["1"], json!({ "kind": "tableCondition", "filterInfo": info(group, false) }));
    assert_eq!(sheet["sourceAutoFilter"]["children"][0]["children"][0]["children"][0]["name"], "dateGroupItem");
}

#[test]
fn table_group_reexport_is_native_and_external_group_edits_invalidate_the_saved_definition() {
    let group = "<dateGroupItem dateTimeGrouping=\"month\" year=\"2026\" month=\"11\"/>";
    let mut model = table_model(true);
    model["tables"][0]["autoFilter"]["columns"]["1"] = json!({ "kind": "tableCondition", "filterInfo": info(group, false) });
    let (bytes, warnings) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
    assert!(!warnings.iter().any(|warning| warning.code == "AUTOFILTER_TABLE_CONDITION_SNAPSHOT"));
    let reopened = parsed(&bytes); assert_eq!(reopened["payload"]["data"]["tables"][0]["autoFilter"]["columns"]["1"]["filterInfo"], info(group, false));
    let edited = rewrite_part(&bytes, "xl/tables/table1.xml", |xml| xml.replace("month=\"11\"", "month=\"12\""));
    let edited = parsed(&edited);
    assert_eq!(edited["payload"]["data"]["tables"][0]["autoFilter"]["columns"]["1"]["filterInfo"], info(&group.replace("month=\"11\"", "month=\"12\""), false));
}

#[test]
fn group_boundaries_use_the_real_workbook_calendar_at_the_1900_leap_fiction() {
    let group = "<dateGroupItem dateTimeGrouping=\"day\" year=\"1900\" month=\"2\" day=\"28\"/>";
    for date1904 in [false, true] {
        let model = json!({ "kind": "workbook", "date1904": date1904, "sheets": [source()] });
        let (bytes, _) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
        let bytes = rewrite(&bytes, |xml| native(xml, &format!("<filters>{group}</filters>")));
        assert_eq!(parsed(&bytes)["payload"]["data"]["sheets"][0]["autoFilter"]["columns"]["1"]["filterInfo"], info(group, date1904));
    }
}

#[test]
fn mixed_blank_scalar_and_non_gregorian_groups_retain_complete_native_rules_and_current_hides() {
    for filters in [
        "<filters blank=\"1\"><dateGroupItem dateTimeGrouping=\"year\" year=\"2026\"/></filters>",
        "<filters><dateGroupItem dateTimeGrouping=\"year\" year=\"2026\"/><filter val=\"text\"/></filters>",
        "<filters calendarType=\"hijri\"><dateGroupItem dateTimeGrouping=\"year\" year=\"1448\"/></filters>",
    ] {
        let bytes = rewrite(&export(source()), |xml| native(xml, filters)); let reopened = parsed(&bytes);
        let sheet = &reopened["payload"]["data"]["sheets"][0];
        assert!(sheet.get("autoFilter").is_none()); assert_eq!(sheet["hiddenRows"], json!([2, 3, 5]));
        assert_eq!(sheet["sourceAutoFilter"]["children"][0]["children"][0]["name"], "filters");
    }
}
