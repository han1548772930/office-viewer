//! Styles and parent inheritance for the SpreadsheetML 2003 workbook adapter.

use std::collections::{BTreeMap, BTreeSet};

use office_io_common::conditional_format_xml::Element;
use serde_json::{Map, Value, json};

use super::{attr, child, flag};

fn format_code(value: &str) -> &str {
    match value {
        "General Number" => "General",
        "General Date" => "m/d/yy h:mm",
        "Long Date" => "dddd, mmmm d, yyyy",
        "Medium Date" => "d-mmm-yy",
        "Short Date" => "m/d/yy",
        "Long Time" => "h:mm:ss AM/PM",
        "Medium Time" => "h:mm AM/PM",
        "Short Time" => "h:mm",
        "Fixed" => "0.00",
        "Standard" => "#,##0.00",
        "Percent" => "0%",
        "Scientific" => "0.00E+00",
        "Yes/No" => "\"Yes\";\"Yes\";\"No\"",
        "True/False" => "\"True\";\"True\";\"False\"",
        "On/Off" => "\"On\";\"On\";\"Off\"",
        other => other,
    }
}

pub(super) fn css_color(value: &str) -> bool {
    value.len() == 7
        && value.as_bytes()[0] == b'#'
        && value.as_bytes()[1..].iter().all(u8::is_ascii_hexdigit)
}

// ONLYOFFICE x2t 17bd0351, OOXML/XlsxFormat/Styles/Borders.cpp:
// CBorderProp::ReadAttributes and CBorder::fromXML (legacy worksheet styles).
fn border_edge(border: &Element) -> Option<(&'static str, Value)> {
    let side = match attr(border, "Position")? {
        "Top" => "top",
        "Bottom" => "bottom",
        "Left" => "left",
        "Right" => "right",
        "DiagonalLeft" => "diagonalUp",
        "DiagonalRight" => "diagonalDown",
        _ => return None,
    };
    let weight = attr(border, "Weight").and_then(|value| value.parse::<u8>().ok());
    let style = match attr(border, "LineStyle") {
        Some("None") => return Some((side, Value::Null)),
        Some("Dash") if weight == Some(2) => "medium-dashed",
        Some("DashDot") if weight == Some(2) => "medium-dash-dot",
        Some("DashDotDot") if weight == Some(2) => "medium-dash-dot-dot",
        Some("Dash") => "dashed",
        Some("Dot") => "dotted",
        Some("DashDot") => "dash-dot",
        Some("DashDotDot") => "dash-dot-dot",
        Some("SlantDashDot") => "slant-dash-dot",
        Some("Double") => "double",
        Some("Continuous") | None => match weight {
            None | Some(0) => "hair",
            Some(1) => "thin",
            Some(3) => "thick",
            _ => "medium",
        },
        Some(_) => return None,
    };
    let value = if let Some(color) = attr(border, "Color").filter(|value| css_color(value)) {
        json!({"style": style, "color": color})
    } else {
        json!({"style": style})
    };
    Some((side, value))
}

// CFill::ReadAttributes and CPatternType::FromString (fixed ONLYOFFICE x2t)
// keep the legacy pattern and its two colors. Complete the remaining schema
// aliases and use the color roles specified by MS-EXSPXML3 CT_Interior.
fn interior_patch(interior: &Element, out: &mut Map<String, Value>) {
    let background = attr(interior, "Color").filter(|color| css_color(color));
    let foreground = attr(interior, "PatternColor").filter(|color| css_color(color));
    let Some(raw) = attr(interior, "Pattern").or(background.map(|_| "Solid")) else {
        return;
    };
    let pattern = match raw {
        "None" | "none" => {
            out.insert("fill".into(), Value::Null);
            out.insert("patternFill".into(), Value::Null);
            return;
        }
        "Solid" | "solid" => {
            out.insert("fill".into(), json!(background));
            out.insert("patternFill".into(), Value::Null);
            return;
        }
        "Gray75" | "darkGray" => "darkGray",
        "Gray50" | "mediumGray" => "mediumGray",
        "Gray25" | "lightGray" => "lightGray",
        "Gray125" | "gray125" => "gray125",
        "Gray0625" | "gray0625" => "gray0625",
        "HorzStripe" | "darkHorizontal" => "darkHorizontal",
        "VertStripe" | "darkVertical" => "darkVertical",
        "ReverseDiagStripe" | "darkDown" => "darkDown",
        "DiagStripe" | "darkUp" => "darkUp",
        "DiagCross" | "darkGrid" => "darkGrid",
        "ThickDiagCross" | "darkTrellis" => "darkTrellis",
        "ThinHorzStripe" | "lightHorizontal" => "lightHorizontal",
        "ThinVertStripe" | "lightVertical" => "lightVertical",
        "ThinReverseDiagStripe" | "lightDown" => "lightDown",
        "ThinDiagStripe" | "lightUp" => "lightUp",
        "ThinHorzCross" | "lightGrid" => "lightGrid",
        "ThinDiagCross" | "lightTrellis" => "lightTrellis",
        _ => return,
    };
    out.insert("fill".into(), json!(background));
    out.insert(
        "patternFill".into(),
        json!({
            "pattern": pattern, "foreground": foreground, "background": background,
        }),
    );
}

fn patch(node: &Element) -> Map<String, Value> {
    let mut out = Map::new();
    if let Some(font) = child(node, "Font") {
        let mut values = Map::new();
        if let Some(name) = attr(font, "FontName") {
            values.insert("family".into(), json!(name));
        }
        if let Some(size) = attr(font, "Size")
            .and_then(|value| value.parse::<f64>().ok())
            .filter(|value| *value > 0.0 && value.is_finite())
        {
            values.insert("size".into(), json!(size));
        }
        if let Some(color) = attr(font, "Color").filter(|value| css_color(value)) {
            values.insert("color".into(), json!(color));
        }
        for (key, property) in [
            ("Bold", "bold"),
            ("Italic", "italic"),
            ("StrikeThrough", "strike"),
        ] {
            if let Some(raw) = attr(font, key) {
                values.insert(property.into(), json!(flag(raw)));
            }
        }
        if let Some(underline) = attr(font, "Underline") {
            values.insert(
                "underline".into(),
                json!(matches!(
                    underline,
                    "Double" | "DoubleAccounting" | "SingleAccounting" | "Single"
                )),
            );
        }
        if let Some(align) = attr(font, "VerticalAlign") {
            values.insert(
                "script".into(),
                json!(match align {
                    "Superscript" => "superscript",
                    "Subscript" => "subscript",
                    _ => "baseline",
                }),
            );
        }
        if !values.is_empty() {
            out.insert("font".into(), Value::Object(values));
        }
    }
    if let Some(interior) = child(node, "Interior") {
        interior_patch(interior, &mut out);
    }
    if let Some(code) = child(node, "NumberFormat").and_then(|format| attr(format, "Format")) {
        out.insert("numberFormat".into(), json!(format_code(code)));
    }
    if let Some(alignment) = child(node, "Alignment") {
        if let Some(value) = attr(alignment, "Horizontal") {
            out.insert(
                "horizontal".into(),
                json!(match value {
                    "Left" => "left",
                    "Center" | "CenterAcrossSelection" => "center",
                    "Right" => "right",
                    "Justify" | "Distributed" | "JustifyDistributed" => "justify",
                    _ => "general",
                }),
            );
        }
        if let Some(value) = attr(alignment, "Vertical") {
            out.insert(
                "vertical".into(),
                json!(match value {
                    "Top" => "top",
                    "Center" => "middle",
                    _ => "bottom",
                }),
            );
        }
        if let Some(value) = attr(alignment, "WrapText") {
            out.insert("wrap".into(), json!(flag(value)));
        }
        if let Some(value) = attr(alignment, "ShrinkToFit") {
            out.insert("shrinkToFit".into(), json!(flag(value)));
        }
        if let Some(rotation) = attr(alignment, "Rotate")
            .and_then(|value| value.parse::<i16>().ok())
            .filter(|n| (-90..=90).contains(n))
        {
            out.insert("rotation".into(), json!(rotation));
        }
        if let Some(value) = attr(alignment, "VerticalText") {
            out.insert("rotationVertical".into(), json!(flag(value)));
        }
        if let Some(indent) = attr(alignment, "Indent").and_then(|value| value.parse::<u8>().ok()) {
            out.insert("indent".into(), json!(indent));
        }
    }
    if let Some(borders) = child(node, "Borders") {
        let mut values = Map::new();
        for border in borders
            .children
            .iter()
            .filter(|item| item.is(super::SS, "Border"))
        {
            if let Some((side, value)) = border_edge(border) {
                values.insert(side.into(), value);
            }
        }
        if !values.is_empty() {
            out.insert("border".into(), Value::Object(values));
        }
    }
    if let Some(locked) = child(node, "Protection").and_then(|p| attr(p, "Protected")) {
        out.insert("protection".into(), json!({"locked":flag(locked)}));
    }
    out
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read};

    use serde_json::json;

    #[test]
    fn inherited_pattern_and_explicit_solid_or_clear_survive_xlsx() {
        let xml = r##"<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Styles>
          <Style ss:ID="base"><Interior ss:Color="#FFFFFF" ss:Pattern="ThinHorzCross" ss:PatternColor="#094C88"/></Style>
          <Style ss:ID="child" ss:Parent="base"><Font ss:Bold="1"/></Style>
          <Style ss:ID="clear" ss:Parent="base"><Interior ss:Pattern="None"/></Style>
          <Style ss:ID="solid" ss:Parent="base"><Interior ss:Color="#ABCDEF" ss:Pattern="Solid"/></Style>
          </Styles><Worksheet ss:Name="Legacy"><Table><Row>
            <Cell ss:StyleID="child"><Data ss:Type="Number">3</Data></Cell>
            <Cell ss:StyleID="clear"><Data ss:Type="Number">4</Data></Cell>
            <Cell ss:StyleID="solid"><Data ss:Type="Number">5</Data></Cell>
          </Row></Table></Worksheet></Workbook>"##;
        let imported = crate::parser::parse_excel_bytes(xml.as_bytes(), "legacy.xml")
            .expect("a workbook with authored legacy patterns parses");
        let imported = serde_json::to_value(imported).expect("serialize parsed workbook");
        let cells = &imported["payload"]["data"]["sheets"][0]["cells"];
        assert_eq!(
            cells[0]["authoredStyle"]["patternFill"],
            json!({"pattern":"lightGrid","foreground":"#094C88","background":"#FFFFFF"}),
            "legacy background and stencil ink must remain distinct through inheritance"
        );
        assert!(
            cells[1]["authoredStyle"]["patternFill"].is_null(),
            "None cancels the inherited fill"
        );
        assert!(
            cells[2]["authoredStyle"]["patternFill"].is_null(),
            "Solid cancels the inherited pattern"
        );
        let workbook = json!({"kind":"workbook","sheets":[{"id":"legacy","name":"Legacy","cells":{
            "A1":{"value":3,"style":cells[0]["authoredStyle"]},
            "B1":{"value":4,"style":cells[1]["authoredStyle"]},
            "C1":{"value":5,"style":cells[2]["authoredStyle"]}
        }}]});
        let (bytes, _) = office_writer::export_xlsx_bytes(&workbook.to_string())
            .expect("native XLSX fill records");
        let mut archive = zip::ZipArchive::new(Cursor::new(&bytes)).expect("XLSX OPC package");
        let mut styles = String::new();
        archive
            .by_name("xl/styles.xml")
            .expect("styles member")
            .read_to_string(&mut styles)
            .expect("read style XML");
        assert!(styles.contains(r#"<patternFill patternType="lightGrid"><fgColor rgb="FF094C88"/><bgColor rgb="FFFFFFFF"/></patternFill>"#),
            "native fill must have both correct OOXML color roles");
        let reopened = crate::parser::parse_excel_bytes(&bytes, "reopened.xlsx")
            .expect("the generated fill reopens");
        let reopened = serde_json::to_value(reopened).expect("serialize reopened workbook");
        let cells = &reopened["payload"]["data"]["sheets"][0]["cells"];
        assert_eq!(
            cells[0]["style"]["fillPattern"], "lightgrid",
            "native parser projects the same stencil"
        );
        assert_eq!(
            cells[0]["style"]["fillForeground"], "#094C88",
            "stencil ink survives the new format"
        );
        assert_eq!(
            cells[0]["style"]["fillBackground"], "#FFFFFF",
            "background survives the new format"
        );
        assert_eq!(
            cells[2]["style"]["fill"], "#ABCDEF",
            "solid replacement survives the new format"
        );
    }

    #[test]
    fn inherited_diagonal_edges_keep_direction_color_weight_and_explicit_clear() {
        let source = r##"<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Styles>
          <Style ss:ID="base"><Borders><Border ss:Position="DiagonalRight" ss:LineStyle="DashDot" ss:Weight="2" ss:Color="#123456"/>
            <Border ss:Position="DiagonalLeft" ss:LineStyle="Double" ss:Color="#0000FF"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Color="#ABCDEF"/></Borders></Style>
          <Style ss:ID="child" ss:Parent="base"><Borders><Border ss:Position="DiagonalLeft" ss:LineStyle="None"/><Border ss:Position="Bottom" ss:LineStyle="DashDotDot" ss:Weight="2" ss:Color="#307050"/></Borders></Style>
          </Styles><Worksheet ss:Name="Legacy"><Table><Row><Cell ss:StyleID="child"><Data ss:Type="Number">5</Data></Cell></Row></Table></Worksheet></Workbook>"##;
        let parsed = crate::parser::parse_excel_bytes(source.as_bytes(), "legacy.xml")
            .expect("legacy border styles should parse");
        let payload = serde_json::to_value(parsed).expect("serialize legacy workbook");
        let style = &payload["payload"]["data"]["sheets"][0]["cells"][0]["authoredStyle"];
        assert_eq!(
            style["border"]["diagonalDown"],
            json!({"style":"medium-dash-dot","color":"#123456"})
        );
        assert!(
            style["border"]
                .get("diagonalUp")
                .is_some_and(serde_json::Value::is_null),
            "explicit diagonal clear must override its parent"
        );
        assert_eq!(style["border"]["top"]["style"], "hair");
        let (bytes, _) = office_writer::export_xlsx_bytes(
            &json!({ "kind":"workbook", "name":"Legacy",
                "sheets":[{"id":"legacy","name":"Legacy","cells":{"A1":{"value":5,"style":style}}}]
            })
            .to_string(),
        )
        .expect("write imported native borders");
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("valid XLSX archive");
        let mut native = String::new();
        archive
            .by_name("xl/styles.xml")
            .expect("XLSX styles part")
            .read_to_string(&mut native)
            .expect("read XLSX border records");
        assert!(
            native.contains("<border diagonalDown=\"1\">"),
            "only the non-cleared diagonal may be emitted"
        );
        assert!(
            native
                .contains("<diagonal style=\"mediumDashDot\"><color rgb=\"FF123456\"/></diagonal>"),
            "diagonal must keep line type and RGB"
        );
        assert!(
            native
                .contains("<bottom style=\"mediumDashDotDot\"><color rgb=\"FF307050\"/></bottom>"),
            "cardinal borders must keep line type and RGB"
        );
    }
}

fn merge(target: &mut Map<String, Value>, values: Map<String, Value>) {
    for (key, value) in values {
        if let (Some(Value::Object(child)), Value::Object(other)) = (target.get_mut(&key), &value) {
            merge(child, other.clone());
        } else {
            target.insert(key, value);
        }
    }
}

/// Worst-case escaped JSON / owned string representation for a style clone.
pub(super) fn cost(value: &Value) -> usize {
    match value {
        Value::Object(values) => {
            64 + values
                .iter()
                .map(|(key, value)| 48 + key.len() + cost(value))
                .sum::<usize>()
        }
        Value::String(value) => 32 + value.len().saturating_mul(6),
        _ => 32,
    }
}

pub(super) fn lookup<'a>(
    node: &Element,
    registry: &'a BTreeMap<String, Value>,
) -> Result<Option<&'a Value>, String> {
    let Some(id) = attr(node, "StyleID") else {
        return Ok(None);
    };
    match registry.get(id) {
        Some(value) => Ok(Some(value)),
        None if id == "Default" => Ok(None),
        None => Err("SpreadsheetML references a missing style ID".into()),
    }
}

pub(super) fn read(
    root: &Element,
    budget: &mut super::Budget,
) -> Result<BTreeMap<String, Value>, String> {
    let mut records = BTreeMap::new();
    if let Some(styles) = child(root, "Styles") {
        for style in styles
            .children
            .iter()
            .filter(|item| item.is(super::SS, "Style"))
        {
            let id = attr(style, "ID")
                .filter(|id| !id.is_empty())
                .ok_or("SpreadsheetML style has no ID")?;
            if records.len() >= 65_536 || records.insert(id, style).is_some() {
                return Err("SpreadsheetML style ID or count is invalid".into());
            }
        }
    }
    let mut resolved = BTreeMap::new();
    for id in records.keys() {
        if resolved.contains_key(*id) {
            continue;
        }
        let mut chain = Vec::new();
        let mut seen = BTreeSet::new();
        let mut next = *id;
        let mut values = loop {
            if let Some(Value::Object(known)) = resolved.get(next) {
                break known.clone();
            }
            if !seen.insert(next) || chain.len() >= 64 {
                return Err("SpreadsheetML style parent cycle or depth limit".into());
            }
            let Some(style) = records.get(next) else {
                return Err("Missing SpreadsheetML parent style".into());
            };
            chain.push((next, *style));
            let Some(parent) = attr(style, "Parent") else {
                break Map::new();
            };
            next = parent;
        };
        for (name, style) in chain.into_iter().rev() {
            merge(&mut values, patch(style));
            let estimate = values
                .iter()
                .map(|(key, value)| 48 + key.len() + cost(value))
                .sum::<usize>();
            budget.charge(estimate.saturating_add(name.len()).saturating_add(128))?;
            resolved.insert(name.to_owned(), Value::Object(values.clone()));
        }
    }
    Ok(resolved)
}
