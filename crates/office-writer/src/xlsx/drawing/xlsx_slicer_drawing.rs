use super::{Element, Package, REL, Value, WorkbookInput, cache, invalid, node, part, update};
use crate::ExportError;
use office_io_common::{conditional_format_xml as xml, sheet_shape::{Affine, geometry}};

const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const EMU: f64 = 9525.0;

pub(super) fn view_attributes(
    view: &Value,
    timeline: bool,
    date1904: bool,
    entry: &mut Element,
) -> Result<(), ExportError> {
    for key in ["caption", "style"] {
        if let Some(value) = view[key].as_str() {
            entry.set_attr(
                key,
                if timeline && key == "style" {
                    value.replacen("TimelineStyle", "TimeSlicerStyle", 1)
                } else {
                    value.into()
                },
            );
        }
    }
    for key in ["startItem", "columnCount"] {
        if let Some(value) = view[key].as_u64() {
            entry.set_attr(key, value.to_string());
        }
    }
    if !timeline {
        entry.set_attr(
            "rowHeight",
            emu(view["rowHeight"].as_f64().unwrap_or(22.0))?,
        );
    }
    for key in [
        "showCaption",
        "lockedPosition",
        "showHeader",
        "showSelectionLabel",
        "showTimeLevel",
        "showHorizontalScrollbar",
    ] {
        if let Some(value) = view[key].as_bool() {
            entry.set_attr(key, u8::from(value).to_string());
        }
    }
    for key in ["level", "selectionLevel"] {
        if let Some(value) = view[key].as_str() {
            let level = ["year", "quarter", "month", "day"]
                .iter()
                .position(|v| *v == value)
                .ok_or_else(|| invalid("invalid timeline level"))?;
            entry.set_attr(key, level.to_string());
        }
    }
    if let Some(value) = view["scrollPosition"].as_f64() {
        entry.set_attr("scrollPosition", cache::date_text(value, date1904)?);
    }
    Ok(())
}

fn emu(value: f64) -> Result<String, ExportError> {
    if !value.is_finite() || value.abs() > 1_000_000_000.0 {
        return Err(invalid("drawing coordinate is invalid"));
    }
    Ok((value * EMU).round().to_string())
}
fn marker(value: &Value, name: &str) -> Result<Element, ExportError> {
    let mut result = Element::new(XDR, name);
    for (tag, key, limit, offset) in [
        ("col", "column", 16384, false),
        ("colOff", "offsetX", 0, true),
        ("row", "row", 1048576, false),
        ("rowOff", "offsetY", 0, true),
    ] {
        let mut child = Element::new(XDR, tag);
        let text = if offset {
            emu(value[key].as_f64().unwrap_or(0.0))?
        } else {
            value[key]
                .as_u64()
                .filter(|value| *value < limit)
                .ok_or_else(|| invalid("drawing marker is outside the worksheet"))?
                .to_string()
        };
        child.set_text(text);
        result.push(child);
    }
    Ok(result)
}

pub(super) fn write(
    workbook: &WorkbookInput,
    view: &Value,
    sheet: usize,
    _index: usize,
    name: &str,
    package: &mut Package,
) -> Result<(), ExportError> {
    let path = format!("xl/drawings/drawing{}.xml", sheet + 1);
    if package.xml_bytes(&path)?.is_none() {
        package.add_xml(
            &path,
            "application/vnd.openxmlformats-officedocument.drawing+xml",
            Element::new(XDR, "wsDr").render(),
        )?;
        let sheet_path = format!("xl/worksheets/sheet{}.xml", sheet + 1);
        package.add_relationship(
            Some(&sheet_path),
            "rIdDrawing",
            &format!("{REL}/drawing"),
            &format!("../drawings/drawing{}.xml", sheet + 1),
            false,
        )?;
        update(package, &sheet_path, |root| {
            let mut drawing = Element::new(super::MAIN, "drawing");
            drawing.set_attr("xmlns:r", REL);
            drawing.set_attr_ns(REL, "r:id", "rIdDrawing");
            root.insert_before(
                |child| {
                    [
                        "legacyDrawing",
                        "legacyDrawingHF",
                        "drawingHF",
                        "picture",
                        "oleObjects",
                        "controls",
                        "tableParts",
                        "extLst",
                    ]
                    .contains(&child.name.as_str())
                },
                drawing,
            );
            Ok(())
        })?;
    }
    let existing = part(package, &path)?;
    let id = existing
        .descendants("cNvPr")
        .iter()
        .filter_map(|node| {
            node.attrs
                .get("id")
                .and_then(|value| value.parse::<u32>().ok())
        })
        .max()
        .unwrap_or(0)
        .checked_add(1)
        .ok_or_else(|| invalid("drawing ID overflow"))?;
    let layout = &view["layout"];
    let host = &workbook.sheets[sheet];
    let left = layout["left"].as_f64().map(|x| x - 44.0).unwrap_or(
        view["position"]["column"].as_f64().unwrap_or(0.0)
            * host.default_column_width.unwrap_or(80.0),
    );
    let top = layout["top"].as_f64().map(|y| y - 26.0).unwrap_or(
        view["position"]["row"].as_f64().unwrap_or(0.0) * host.default_row_height.unwrap_or(20.0),
    );
    let width = layout["width"].as_f64().unwrap_or(180.0);
    let height = layout["height"].as_f64().unwrap_or(180.0);
    if width <= 0.0 || height <= 0.0 {
        return Err(invalid("control size must be positive"));
    }
    let drawing = &view["drawing"];
    let mut anchor = if drawing["from"].is_object() && drawing["to"].is_object() {
        let mut anchor = node(
            XDR,
            "twoCellAnchor",
            &[(
                "editAs",
                match drawing["anchorType"].as_str() {
                    Some("none") => "absolute",
                    Some("position") => "oneCell",
                    _ => "twoCell",
                },
            )],
        );
        anchor.push(marker(&drawing["from"], "from")?);
        anchor.push(marker(&drawing["to"], "to")?);
        anchor
    } else {
        let mut anchor = Element::new(XDR, "absoluteAnchor");
        anchor.push(node(XDR, "pos", &[("x", &emu(left)?), ("y", &emu(top)?)]));
        anchor.push(node(
            XDR,
            "ext",
            &[("cx", &emu(width)?), ("cy", &emu(height)?)],
        ));
        anchor
    };
    let timeline = view["type"] == "timeline";
    let control_ns = if timeline {
        "http://schemas.microsoft.com/office/drawing/2012/timeslicer"
    } else {
        "http://schemas.microsoft.com/office/drawing/2010/slicer"
    };
    let mut frame = node(XDR, "graphicFrame", &[("macro", "")]);
    let mut properties = Element::new(XDR, "nvGraphicFramePr");
    let mut identity = node(XDR, "cNvPr", &[("id", &id.to_string()), ("name", name)]);
    if let Some(description) = view["description"].as_str() {
        identity.set_attr("descr", description);
    }
    if let Some(visible) = view["visible"].as_bool() {
        identity.set_attr("hidden", u8::from(!visible).to_string());
    }
    properties.push(identity);
    // Drawing selection and the slicer's lockedPosition setting are independent.
    let mut non_visual = Element::new(XDR, "cNvGraphicFramePr");
    let selectable = view["selectable"].as_bool();
    let keep_ratio = drawing["keepRatio"].as_bool();
    if selectable.is_some() || keep_ratio.is_some() {
        let mut locks = Element::new(DRAWING, "graphicFrameLocks");
        if let Some(value) = selectable {
            locks.set_attr("noSelect", u8::from(!value).to_string());
        }
        if let Some(value) = keep_ratio {
            locks.set_attr("noChangeAspect", u8::from(value).to_string());
        }
        non_visual.push(locks);
    }
    properties.push(non_visual);
    frame.push(properties);
    // Cell markers are world bounds. The local frame retains the authored basis,
    // including reflections. A shear needs the same two transforms as a chart.
    let (transform, parent) = if let Some(value) = view.get("drawingGeometry").filter(|v| !v.is_null()) {
        let geometry: Affine = serde_json::from_value(value.clone()).map_err(|e| invalid(e.to_string()))?;
        let (child, parent) = geometry::split_affine(&geometry).map_err(invalid)?;
        let source = geometry::transform(&child).map_err(invalid)?;
        let local = xml::parse(&format!(r#"<a:root xmlns:a="{DRAWING}">{source}</a:root>"#))
            .map_err(invalid)?.children.remove(0);
        let mut transform = Element::new(XDR, "xfrm");
        for key in ["rot", "flipH", "flipV"] {
            if let Some(value) = local.attribute_ns("", key) {
                transform.set_attr(key, value);
            }
        }
        for item in local.children {
            if parent.is_none() && anchor.name == "absoluteAnchor" {
                let name = if item.name == "off" { "pos" } else { "ext" };
                if let Some(target) = anchor.children.iter_mut().find(|node| node.name == name) {
                    for (key, value) in &item.attrs {
                        target.set_attr(key, value.clone());
                    }
                }
            }
            transform.push(item);
        }
        (transform, parent)
    } else {
        let mut transform = Element::new(XDR, "xfrm");
        transform.push(node(DRAWING, "off", &[("x", &emu(left)?), ("y", &emu(top)?)]));
        transform.push(node(DRAWING, "ext", &[("cx", &emu(width)?), ("cy", &emu(height)?)]));
        (transform, None)
    };
    frame.push(transform);
    let mut graphic = Element::new(DRAWING, "graphic");
    let mut data = node(DRAWING, "graphicData", &[("uri", control_ns)]);
    data.push(node(
        control_ns,
        if timeline { "timeslicer" } else { "slicer" },
        &[("name", name)],
    ));
    graphic.push(data);
    frame.push(graphic);
    let mut alternate = Element::new(MC, "AlternateContent");
    let mut choice = node(
        MC,
        "Choice",
        &[("Requires", "control"), ("xmlns:control", control_ns)],
    );
    if let Some(parent) = parent {
        let group_id = id.checked_add(1).ok_or_else(|| invalid("drawing ID overflow"))?;
        let source = geometry::affine_group(&parent, group_id, "").map_err(invalid)?;
        let mut group = xml::parse(&source).map_err(invalid)?;
        group.push(frame);
        choice.push(group);
    } else {
        choice.push(frame);
    }
    alternate.push(choice);
    alternate.push(Element::new(MC, "Fallback"));
    anchor.push(alternate);
    anchor.push(Element::new(XDR, "clientData"));
    update(package, &path, |root| {
        root.push(anchor);
        Ok(())
    })
}
