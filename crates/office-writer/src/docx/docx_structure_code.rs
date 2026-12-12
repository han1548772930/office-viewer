use serde_json::{Value, json};

use super::super::get;
use crate::{ExportError, ExportWarning};

#[path = "docx_code_tab_metrics.rs"]
mod metrics;
pub(super) use metrics::Metrics;
fn error(message: &str) -> ExportError {
    super::error(message)
}

// Use the same last declaration as Canvas. Unknown positions cannot mask one another.
fn effective_stops<T>(mut entries: Vec<T>, position: impl Fn(&T) -> Option<i64>) -> Vec<T> {
    let mut seen = std::collections::HashSet::new();
    entries.reverse();
    entries.retain(|entry| position(entry).is_none_or(|key| seen.insert(key)));
    entries.reverse();
    entries
}

fn native_declarations(stops: &Value) -> Vec<&Value> {
    effective_stops(stops.as_array().into_iter().flatten().collect::<Vec<&Value>>(), |stop| {
        get(stop, "positionTwips").as_i64()
    })
}

fn xml_declarations(tabs: &super::super::source_xml::Element) -> Vec<&super::super::source_xml::Element> {
    effective_stops(tabs.children().filter(|node| node.is_word("tab")).collect::<Vec<_>>(), |node| {
        node.attribute("pos").and_then(|value| value.parse().ok())
    })
}

pub(super) fn project(
    blocks: &mut [Value],
    config: &Value,
    family: Option<&str>,
    force_family: bool,
    metrics: &mut Metrics,
    warnings: &mut Vec<ExportWarning>,
    native_table: bool,
) -> Result<(), ExportError> {
    let tab = super::layout::number(config, "tabSize", 4.0, 1.0, 16.0)?;
    if tab.fract() != 0.0 {
        return Err(super::error("code tab size must be integral"));
    }
    let wrap = get(config, "wrap")
        .as_bool()
        .ok_or_else(|| super::error("code wrapping must be boolean"))?;
    for block in blocks {
        if get(block, "type").as_str() == Some("sectionBreak") {
            return Err(super::error(
                "a code paragraph cannot contain a section break",
            ));
        }
        if get(block, "type").as_str() == Some("table")
            || block.get("children").is_some()
            || block.get("columns").is_some()
        {
            continue;
        }
        if block.get("style").is_none() {
            block["style"] = json!({});
        }
        let style = block["style"]
            .as_object_mut()
            .ok_or_else(|| super::error("code paragraph style must be an object"))?;
        style.entry("spaceBefore").or_insert(json!(0));
        style.entry("spaceAfter").or_insert(json!(0));
        style.insert("wordWrap".into(), json!(wrap));
        if block.get("metadata").is_none() {
            block["metadata"] = json!({});
        }
        let family = family
            .or_else(|| get(get(block, "metadata"), "documentCodeFontFamily").as_str())
            .unwrap_or("Consolas")
            .to_owned();
        if let Some(runs) = block.get_mut("runs").and_then(Value::as_array_mut) {
            for run in runs {
                let run = run
                    .as_object_mut()
                    .ok_or_else(|| super::error("code text runs must be objects"))?;
                if force_family
                    || !run
                        .get("fontFamily")
                        .and_then(Value::as_str)
                        .is_some_and(|family| !family.is_empty())
                {
                    run.insert("fontFamily".into(), json!(family));
                    if force_family {
                        run.insert("eastAsiaFontFamily".into(), json!(family));
                    } else {
                        run.entry("eastAsiaFontFamily").or_insert(json!(family));
                    }
                }
                run.entry("fontSize").or_insert(json!(10));
            }
        }
        let has_tabs = get(block, "runs")
            .as_array()
            .into_iter()
            .flatten()
            .any(|run| {
                get(run, "text")
                    .as_str()
                    .is_some_and(|text| text.contains('\t'))
            });
        let current = metrics::native_is_current(block, tab as u32);
        let rtl = metrics::native_direction(block) == "rtl";
        let grid = if has_tabs && !current && !rtl {
            metrics.grid(block, tab as u32)?
        } else {
            None
        };
        if rtl
            && !warnings
                .iter()
                .any(|warning| warning.code == "DOCX_CODE_RTL_TABS_UNMAPPED")
        {
            warnings.push(ExportWarning::new("DOCX_CODE_RTL_TABS_UNMAPPED","The current native paragraph direction and tab properties are retained; full RTL code shaping, tab positioning and input geometry are not mapped to Canvas."));
        }
        if has_tabs && !current && !rtl && grid.is_none() {
            warnings.push(ExportWarning::new("DOCX_CODE_TAB_METRICS_MISSING",format!("Code paragraph {} retains its tab characters and native/default stops; no current font measurement was supplied, so tabSize alignment is not established.",get(block,"id").as_str().unwrap_or("<unidentified>"))));
        }
        if has_tabs && current {
            let stops = get(get(get(block, "metadata"), "officeCodeTabSource"), "stops");
            if native_declarations(stops).into_iter().any(|stop| {
                get(stop, "clear").as_bool() != Some(true) &&
                get(stop, "alignment").as_str() != Some("clear")
                    && (!matches!(
                        get(stop, "alignment").as_str(),
                        Some("left" | "center" | "right" | "start" | "end" | "decimal" | "bar")
                    ) || get(stop, "leader").as_str().is_some_and(|value| {
                        !matches!(
                            value,
                            "none" | "dot" | "hyphen" | "underscore" | "heavy" | "middleDot"
                        )
                    }) || !get(stop, "positionTwips")
                        .as_i64()
                        .is_some_and(|position| position >= 0))
            }) {
                warnings.push(ExportWarning::new("DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE","Unsupported native code tab alignment or leader is preserved; its full Canvas alignment is not established."));
            }
        }
        let stops = native_declarations(metrics::native_stops(block))
            .into_iter()
            .filter(|stop| get(stop, "clear").as_bool() != Some(true))
            .filter(|stop| !matches!(get(stop, "alignment").as_str(), Some("bar" | "clear")))
            .collect::<Vec<_>>();
        let implicit_decimal = native_table
            && !rtl
            && metrics::native_source_is_current(block)
            && stops.len() == 1
            && get(stops[0], "alignment").as_str() == Some("decimal")
            && get(stops[0], "positionTwips")
                .as_i64()
                .is_some_and(|position| position >= 0)
            && get(stops[0], "leader")
                .as_str()
                .is_none_or(|leader| leader == "none")
            && get(block, "runs").as_array().is_some_and(|runs| {
                runs.iter()
                    .filter_map(|run| get(run, "text").as_str())
                    .any(|text| !text.is_empty())
                    && runs
                        .iter()
                        .filter_map(|run| get(run, "text").as_str())
                        .all(|text| !text.contains(['\t', '\r']))
            });
        block["metadata"]["officeStructureCode"] = match grid {
            Some((step, count)) => {
                json!({"version":1,"tabSize":tab,"stepTwips":step,"stopCount":count,"nativeTable":native_table})
            }
            None => {
                json!({"version":1,"tabSize":tab,"preserveTabs":true,"nativeTable":native_table,"implicitDecimalMapped":implicit_decimal})
            }
        };
    }
    Ok(())
}

pub(super) fn properties(
    xml: String,
    block: &Value,
    warnings: &mut Vec<ExportWarning>,
) -> Result<String, ExportError> {
    let config = get(get(block, "metadata"), "officeStructureCode");
    if get(config, "version").as_u64() != Some(1) {
        return Ok(xml);
    }
    let mut root =
        super::super::source_xml::parse_xml(&xml, false).map_err(ExportError::invalid)?;
    let bidi = root
        .child("bidi")
        .is_some_and(|node| !matches!(node.attribute("val"), Some("0" | "false" | "off")));
    if bidi
        && !warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_RTL_TABS_UNMAPPED")
    {
        warnings.push(ExportWarning::new("DOCX_CODE_RTL_TABS_UNMAPPED","The actual native paragraph pPr has RTL direction; its current properties are retained while complete Canvas bidi geometry remains unmapped."));
    }
    if bidi && get(config, "preserveTabs").as_bool() != Some(true) {
        return Err(error(
            "DOCX_CODE_RTL_TAB_METRICS_INCOMPATIBLE: an LTR grid cannot replace the actual RTL paragraph stops",
        ));
    }
    if get(config, "preserveTabs").as_bool() == Some(true) {
        let unsupported = root.child("tabs").is_some_and(|tabs| {
            xml_declarations(tabs).into_iter().any(|stop| {
                    stop.attribute("val") != Some("clear")
                        && (!matches!(
                            stop.attribute("val"),
                            Some("left" | "center" | "right" | "start" | "end" | "decimal" | "bar")
                        ) || stop.attribute("leader").is_some_and(|value| {
                            !matches!(
                                value,
                                "none" | "dot" | "hyphen" | "underscore" | "heavy" | "middleDot"
                            )
                        }) || !stop
                            .attribute("pos")
                            .and_then(|value| value.parse::<i64>().ok())
                            .is_some_and(|value| value >= 0))
                })
        });
        if unsupported
            && !warnings
                .iter()
                .any(|warning| warning.code == "DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE")
        {
            warnings.push(ExportWarning::new("DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE","An unsupported native code tab alignment or leader is retained in the actual paragraph properties; its full Canvas effect is not established."));
        }
        let positioned = root
            .child("tabs")
            .map(|tabs| {
                xml_declarations(tabs).into_iter()
                    .filter(|stop| {
                        !matches!(stop.attribute("val"), Some("bar" | "clear"))
                    })
                    .collect::<Vec<_>>()
            })
            .unwrap_or_default();
        if get(config, "nativeTable").as_bool() == Some(true)
            && get(config, "implicitDecimalMapped").as_bool() != Some(true)
            && positioned.len() == 1
            && positioned[0].attribute("val") == Some("decimal")
            && !get(block, "runs")
                .as_array()
                .into_iter()
                .flatten()
                .any(|run| {
                    get(run, "text")
                        .as_str()
                        .is_some_and(|text| text.contains('\t'))
                })
        {
            warnings.push(ExportWarning::new("DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED","A native code paragraph with a single decimal stop and no explicit tab is preserved; the implicit Word table-cell tab has not been mapped to Canvas."));
        }
        return Ok(xml);
    }
    let step = get(config, "stepTwips")
        .as_i64()
        .filter(|step| *step > 0)
        .ok_or_else(|| error("measured code tab advance is missing"))?;
    let count = get(config, "stopCount")
        .as_u64()
        .filter(|count| (1..=16384).contains(count))
        .ok_or_else(|| error("measured code tab extent is missing"))? as usize;
    let mut tabs = root
        .child("tabs")
        .cloned()
        .unwrap_or_else(|| super::super::source_xml::Element::word("tabs"));
    root.content.retain(|node|!matches!(node,super::super::source_xml::Content::Element(node) if node.is_word("tabs")));
    let stops = (1..=count)
        .map(|index| format!("<w:tab w:val=\"left\" w:pos=\"{}\"/>", step * index as i64))
        .collect::<String>();
    let generated = super::super::source_xml::parse_xml(
        &format!(
            "<w:tabs xmlns:w=\"{}\">{stops}</w:tabs>",
            super::super::source_xml::WORD_NAMESPACE
        ),
        false,
    )
    .map_err(ExportError::invalid)?;
    let live = xml_declarations(&tabs);
    let bars = live.iter().copied()
        .filter(|node| node.attribute("val") == Some("bar"))
        .cloned()
        .collect::<Vec<_>>();
    let inherited_bars = native_declarations(metrics::native_stops(block))
        .into_iter()
        .filter(|stop| get(stop, "clear").as_bool() != Some(true))
        .filter(|stop| get(stop, "alignment").as_str() == Some("bar"))
        .filter_map(|stop| get(stop, "positionTwips").as_i64());
    if bars
        .iter()
        .filter_map(|bar| {
            bar.attribute("pos")
                .and_then(|value| value.parse::<i64>().ok())
        })
        .chain(inherited_bars)
        .any(|position| position >= 0 && position <= step * count as i64 && position % step == 0)
    {
        return Err(error(
            "DOCX_CODE_TAB_BAR_COLLISION: the measured code grid coincides with a native bar; its paragraph decoration cannot be discarded",
        ));
    }
    let previous = tabs
        .children()
        .filter(|node| node.is_word("tab") && (node.attribute("val") != Some("bar")
            || !live.iter().any(|active| std::ptr::eq(*active, *node))))
        .cloned()
        .collect::<Vec<_>>();
    if previous.len() > count
        && previous.iter().skip(count).any(|node| {
            node.attributes.iter().any(|attribute| {
                attribute.namespace != super::super::source_xml::WORD_NAMESPACE
                    && attribute.namespace != super::super::source_xml::XMLNS_NAMESPACE
            }) || node.children().next().is_some()
                || !node.text().trim().is_empty()
        })
    {
        return Err(super::error(
            "changing tab size would discard extension properties on additional native tab stops",
        ));
    }
    tabs.content.retain(|node|!matches!(node,super::super::source_xml::Content::Element(node) if node.is_word("tab")));
    tabs.content.extend(
        bars.into_iter()
            .map(super::super::source_xml::Content::Element),
    );
    // w:tabs is additive across the style hierarchy. Cancel inherited source
    // stops which would otherwise interrupt the newly measured paragraph grid.
    for stop in native_declarations(metrics::native_stops(block)) {
        if get(stop, "alignment").as_str() == Some("bar") {
            continue;
        }
        if let Some(position) = get(stop, "positionTwips").as_i64().filter(|position| {
            *position >= 0 && (*position % step != 0 || *position > step * count as i64)
        }) {
            let mut clear = super::super::source_xml::Element::word("tab");
            clear.set_word_attribute("val", "clear");
            clear.set_word_attribute("pos", &position.to_string());
            tabs.content
                .push(super::super::source_xml::Content::Element(clear));
        }
    }
    for (index, stop) in generated.children().enumerate() {
        let mut node = previous.get(index).cloned().unwrap_or_else(|| stop.clone());
        node.set_word_attribute("val", "left");
        node.set_word_attribute("leader", "none");
        node.set_word_attribute("pos", stop.attribute("pos").unwrap_or_default());
        tabs.content
            .push(super::super::source_xml::Content::Element(node));
    }
    let later = [
        "suppressAutoHyphens",
        "kinsoku",
        "wordWrap",
        "overflowPunct",
        "topLinePunct",
        "autoSpaceDE",
        "autoSpaceDN",
        "bidi",
        "adjustRightInd",
        "snapToGrid",
        "spacing",
        "ind",
        "contextualSpacing",
        "mirrorIndents",
        "suppressOverlap",
        "jc",
        "textDirection",
        "textAlignment",
        "textboxTightWrap",
        "outlineLvl",
        "divId",
        "cnfStyle",
        "rPr",
        "sectPr",
        "pPrChange",
    ];
    let index=root.content.iter().position(|node|matches!(node,super::super::source_xml::Content::Element(node) if node.namespace==super::super::source_xml::WORD_NAMESPACE && later.contains(&node.local.as_str()))).unwrap_or(root.content.len());
    root.content
        .insert(index, super::super::source_xml::Content::Element(tabs));
    Ok(root.render(None))
}
