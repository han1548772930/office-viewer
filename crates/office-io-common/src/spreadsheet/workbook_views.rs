//! Native workbook window persistence, adapted from ONLYOFFICE BookViews.cpp.
//! Attribution and license: third_party/onlyoffice-sheet-protection.
use std::collections::BTreeSet;

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::{self as xml, Element};

/// Original window settings with stable identities for index-based sheet references.
/// Parser DTOs use sheet names here; the frontend binds them to model IDs once.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct WorkbookViews {
    pub version: u32,
    pub source_xml: String,
    pub sheet_ids: Vec<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    windows: Option<Vec<WorkbookWindow>>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct WorkbookWindow {
    #[serde(skip_serializing_if = "Option::is_none")]
    source_index: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    active_sheet_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    first_sheet_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    x_window: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    y_window: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    window_width: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    window_height: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    tab_ratio: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    visibility: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    minimized: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    show_sheet_tabs: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    show_horizontal_scroll: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    show_vertical_scroll: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    auto_filter_date_grouping: Option<bool>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    sheet_views: Vec<WindowSheetView>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct WindowSheetView {
    sheet_id: String,
    zoom_percent: Option<u16>,
    zoom_to_fit: Option<bool>,
    active_cell: Option<String>,
    ranges: Option<Vec<String>>,
}

pub struct SheetWindow<'a> {
    source_index: Option<usize>,
    active_sheet_id: Option<&'a str>,
    sheet_views: &'a [WindowSheetView],
}

fn valid_cell(address: &str) -> bool {
    if address.is_empty() || address.len() > 10 {
        return false;
    }
    let position = address.bytes().take_while(u8::is_ascii_uppercase).count();
    if position == 0 || position > 3 {
        return false;
    }
    let column = address[..position]
        .bytes()
        .fold(0, |column, digit| column * 26 + u32::from(digit - b'A' + 1));
    column <= 16_384
        && !address[position..].starts_with('0')
        && address[position..]
            .bytes()
            .all(|byte| byte.is_ascii_digit())
        && address[position..]
            .parse::<u32>()
            .is_ok_and(|row| (1..=1_048_576).contains(&row))
}

impl WindowSheetView {
    fn validate(&self) -> bool {
        !self.sheet_id.is_empty()
            && self.sheet_id.len() <= 4096
            && self
                .zoom_percent
                .is_none_or(|value| (10..=400).contains(&value))
            && self.active_cell.as_deref().is_none_or(valid_cell)
            && self.ranges.as_ref().is_none_or(|items| {
                !items.is_empty()
                    && items.len() <= 128
                    && items.iter().all(|item| {
                        item.len() <= 21
                            && match item.split_once(':') {
                                Some((from, to)) => valid_cell(from) && valid_cell(to),
                                None => valid_cell(item),
                            }
                    })
            })
    }
}

impl WorkbookWindow {
    fn from_node(node: &Element, index: usize, sheets: &[String]) -> Self {
        let attribute = |name| node.attribute_ns("", name);
        let sheet = |name| {
            let index = attribute(name)
                .and_then(|value| value.parse::<usize>().ok())
                .unwrap_or(0);
            sheets.get(index).cloned()
        };
        let flag = |name| attribute(name).map(|value| matches!(value, "1" | "true"));
        let unsigned = |name| attribute(name).and_then(|value| value.parse().ok());
        let signed = |name| attribute(name).and_then(|value| value.parse().ok());
        Self {
            source_index: Some(index),
            active_sheet_id: sheet("activeTab"),
            first_sheet_id: sheet("firstSheet"),
            x_window: signed("xWindow"),
            y_window: signed("yWindow"),
            window_width: unsigned("windowWidth"),
            window_height: unsigned("windowHeight"),
            tab_ratio: unsigned("tabRatio"),
            visibility: attribute("visibility").map(str::to_owned),
            minimized: flag("minimized"),
            show_sheet_tabs: flag("showSheetTabs"),
            show_horizontal_scroll: flag("showHorizontalScroll"),
            show_vertical_scroll: flag("showVerticalScroll"),
            auto_filter_date_grouping: flag("autoFilterDateGrouping"),
            sheet_views: Vec::new(),
        }
    }

    fn apply(&self, view: &mut Element) {
        let numbers = [
            ("xWindow", self.x_window.map(i64::from)),
            ("yWindow", self.y_window.map(i64::from)),
            ("windowWidth", self.window_width.map(i64::from)),
            ("windowHeight", self.window_height.map(i64::from)),
            ("tabRatio", self.tab_ratio.map(i64::from)),
        ];
        let flags = [
            ("minimized", self.minimized),
            ("showSheetTabs", self.show_sheet_tabs),
            ("showHorizontalScroll", self.show_horizontal_scroll),
            ("showVerticalScroll", self.show_vertical_scroll),
            ("autoFilterDateGrouping", self.auto_filter_date_grouping),
        ];
        for (name, value) in numbers {
            if let Some(value) = value {
                view.set_attr(name, value.to_string());
            } else {
                view.remove_attr(name);
            }
        }
        for (name, value) in flags {
            if let Some(value) = value {
                view.set_attr(name, if value { "1" } else { "0" });
            } else {
                view.remove_attr(name);
            }
        }
        if let Some(visibility) = &self.visibility {
            view.set_attr("visibility", visibility);
        } else {
            view.remove_attr("visibility");
        }
    }
}

fn invalid() -> String {
    "WORKBOOK_VIEWS_INVALID: invalid workbook window source".into()
}

fn source(text: &str) -> Result<Element, String> {
    if text.len() > 256 * 1024 {
        return Err(invalid());
    }
    let node = xml::parse(text)?;
    if !node.is_main("bookViews") || !node.text.trim().is_empty() {
        return Err(invalid());
    }
    let views = node
        .children
        .iter()
        .filter(|child| child.is_main("workbookView"));
    let mut count = 0;
    for view in views {
        count += 1;
        if count > 256 {
            return Err(invalid());
        }
        for name in ["xWindow", "yWindow"] {
            if let Some(value) = view.attribute_ns("", name) {
                value.parse::<i32>().map_err(|_| invalid())?;
            }
        }
        for name in [
            "windowWidth",
            "windowHeight",
            "activeTab",
            "firstSheet",
            "tabRatio",
        ] {
            if let Some(value) = view.attribute_ns("", name) {
                value.parse::<u32>().map_err(|_| invalid())?;
            }
        }
        for name in [
            "autoFilterDateGrouping",
            "showSheetTabs",
            "minimized",
            "showHorizontalScroll",
            "showVerticalScroll",
        ] {
            if view
                .attribute_ns("", name)
                .is_some_and(|value| !matches!(value, "0" | "1" | "true" | "false"))
            {
                return Err(invalid());
            }
        }
        if view
            .attribute_ns("", "visibility")
            .is_some_and(|value| !matches!(value, "visible" | "hidden" | "veryHidden"))
        {
            return Err(invalid());
        }
    }
    if count == 0 {
        return Err(invalid());
    }
    Ok(node)
}

fn normalize_namespace(node: &mut Element) {
    if node.namespace == xml::STRICT_MAIN_NAMESPACE {
        node.namespace = xml::MAIN_NAMESPACE.into();
    }
    let declarations: Vec<_> = node
        .attrs
        .iter()
        .filter(|(key, value)| {
            (key.as_str() == "xmlns" || key.starts_with("xmlns:"))
                && value.as_str() == xml::STRICT_MAIN_NAMESPACE
        })
        .map(|(key, _)| key.clone())
        .collect();
    for key in declarations {
        node.set_attr(&key, xml::MAIN_NAMESPACE);
    }
    for child in &mut node.children {
        normalize_namespace(child);
    }
}

impl WorkbookViews {
    /// Validate a bounded native fragment and retain its original sheet identities.
    pub fn from_xml(text: String, sheet_ids: Vec<String>) -> Result<Self, String> {
        let mut result = Self {
            version: 1,
            source_xml: text,
            sheet_ids,
            windows: None,
        };
        let source = result.validate()?;
        result.windows = Some(
            source
                .children
                .iter()
                .filter(|node| node.is_main("workbookView"))
                .enumerate()
                .map(|(index, node)| WorkbookWindow::from_node(node, index, &result.sheet_ids))
                .collect(),
        );
        Ok(result)
    }

    fn validate(&self) -> Result<Element, String> {
        if self.version != 1 || self.sheet_ids.is_empty() || self.sheet_ids.len() > 65_536 {
            return Err(invalid());
        }
        let mut identities = BTreeSet::new();
        let mut bytes = self.source_xml.len();
        for id in &self.sheet_ids {
            bytes += id.len();
            if id.is_empty() || id.len() > 4096 || bytes > 2 * 1024 * 1024 || !identities.insert(id)
            {
                return Err(invalid());
            }
        }
        let node = source(&self.source_xml)?;
        if let Some(windows) = &self.windows {
            let count = node
                .children
                .iter()
                .filter(|node| node.is_main("workbookView"))
                .count();
            let mut indices = BTreeSet::new();
            if windows.is_empty()
                || windows.len() > 256
                || windows.iter().enumerate().any(|(index, window)| {
                    let mut views = BTreeSet::new();
                    window
                        .source_index
                        .is_some_and(|index| index >= count || !indices.insert(index))
                        || window.visibility.as_deref().is_some_and(|value| {
                            !matches!(value, "visible" | "hidden" | "veryHidden")
                        })
                        || [&window.active_sheet_id, &window.first_sheet_id]
                            .into_iter()
                            .flatten()
                            .any(|id| id.is_empty() || id.len() > 4096)
                        || index == 0 && !window.sheet_views.is_empty()
                        || window.sheet_views.len() > 256
                        || window
                            .sheet_views
                            .iter()
                            .any(|view| !view.validate() || !views.insert(&view.sheet_id))
                })
            {
                return Err(invalid());
            }
        }
        Ok(node)
    }

    /// Remap window sheet indexes after reorder/removal while retaining authored
    /// geometry, additional windows, vendor attributes and extension children.
    /// `sheets` contains current stable IDs and their visibility.
    pub fn to_xml(&self, sheets: &[(&str, bool)], active_index: usize) -> Result<String, String> {
        let mut node = self.validate()?;
        if sheets.is_empty() || active_index >= sheets.len() {
            return Err(invalid());
        }
        let visible = |index: usize| sheets.get(index).is_some_and(|(_, visible)| *visible);
        let fallback = if visible(active_index) {
            active_index
        } else {
            sheets.iter().position(|(_, visible)| *visible).unwrap_or(0)
        };
        let remap = |view: &Element, name: &str| -> usize {
            let old = view
                .attribute_ns("", name)
                .and_then(|value| value.parse::<usize>().ok())
                .unwrap_or(0);
            self.sheet_ids
                .get(old)
                .and_then(|id| {
                    sheets
                        .iter()
                        .position(|(current, _)| *current == id.as_str())
                })
                .filter(|index| visible(*index))
                .unwrap_or(fallback)
        };
        let find_sheet = |id: &str| {
            sheets
                .iter()
                .position(|(current, _)| *current == id)
                .filter(|index| visible(*index))
                .unwrap_or(fallback)
        };
        if let Some(windows) = &self.windows {
            let originals: Vec<_> = node
                .children
                .iter()
                .filter(|child| child.is_main("workbookView"))
                .collect();
            let replacements = windows
                .iter()
                .enumerate()
                .map(|(index, window)| {
                    let mut view = window
                        .source_index
                        .and_then(|source| originals.get(source).copied())
                        .cloned()
                        .unwrap_or_else(|| Element::new(xml::MAIN_NAMESPACE, "workbookView"));
                    let active = if index == 0 {
                        fallback
                    } else {
                        window
                            .active_sheet_id
                            .as_deref()
                            .map_or_else(|| remap(&view, "activeTab"), find_sheet)
                    };
                    let first = window
                        .first_sheet_id
                        .as_deref()
                        .map_or_else(|| remap(&view, "firstSheet"), find_sheet);
                    window.apply(&mut view);
                    view.set_attr("activeTab", active.to_string());
                    if first != 0 || view.attribute_ns("", "firstSheet").is_some() {
                        view.set_attr("firstSheet", first.to_string());
                    }
                    view
                })
                .collect();
            node.replace_children(|child| child.is_main("workbookView"), replacements);
            normalize_namespace(&mut node);
            return Ok(node.render());
        }
        let mut index = 0;
        for view in &mut node.children {
            if !view.is_main("workbookView") {
                continue;
            }
            let active = if index == 0 {
                fallback
            } else {
                remap(view, "activeTab")
            };
            let first = remap(view, "firstSheet");
            view.set_attr("activeTab", active.to_string());
            // An omitted firstSheet means index zero; reordering may change it.
            if first != 0 || view.attribute_ns("", "firstSheet").is_some() {
                view.set_attr("firstSheet", first.to_string());
            }
            index += 1;
        }
        normalize_namespace(&mut node);
        Ok(node.render())
    }

    /// Map each surviving window to its index in the retained native source.
    pub fn sheet_windows(&self) -> Result<Vec<SheetWindow<'_>>, String> {
        let workbook = self.validate()?;
        Ok(match &self.windows {
            Some(windows) => windows
                .iter()
                .map(|view| SheetWindow {
                    source_index: view.source_index,
                    active_sheet_id: view.active_sheet_id.as_deref(),
                    sheet_views: &view.sheet_views,
                })
                .collect(),
            None => {
                let count = workbook
                    .children
                    .iter()
                    .filter(|child| child.is_main("workbookView"))
                    .count();
                (0..count)
                    .map(|index| SheetWindow {
                        source_index: Some(index),
                        active_sheet_id: None,
                        sheet_views: &[],
                    })
                    .collect()
            }
        })
    }
}

/// Preserve secondary worksheet or chart-sheet views, remap retained windows,
/// and create an independent default view for each new window.
pub fn secondary_sheet_views(
    windows: &[SheetWindow<'_>],
    source_xml: Option<&str>,
    sheet_id: &str,
    chart_sheet: bool,
) -> Result<Vec<Element>, String> {
    if windows.len() <= 1 {
        return Ok(Vec::new());
    }
    let source = source_xml.map(xml::parse).transpose()?;
    if source
        .as_ref()
        .is_some_and(|node| !node.is_main("sheetViews"))
    {
        return Err(invalid());
    }
    let mut output = Vec::new();
    const KIND: &str = "sheetView";
    for (index, window) in windows.iter().enumerate().skip(1) {
        let retained = source.as_ref().and_then(|parent| {
            let source_index = window.source_index?;
            parent
                .children
                .iter()
                .find(|node| {
                    node.is_main(KIND)
                        && node
                            .attribute_ns("", "workbookViewId")
                            .and_then(|id| id.parse().ok())
                            == Some(source_index)
                })
                .map(|view| parent.detached_child(view))
        });
        let mut view = retained.unwrap_or_else(|| Element::new(xml::MAIN_NAMESPACE, KIND));
        view.set_attr("workbookViewId", index.to_string());
        if let Some(active) = window.active_sheet_id {
            view.set_attr("tabSelected", if active == sheet_id { "1" } else { "0" });
        }
        if let Some(settings) = window
            .sheet_views
            .iter()
            .find(|settings| settings.sheet_id == sheet_id)
        {
            if let Some(percent) = settings.zoom_percent {
                view.set_attr("zoomScale", percent.to_string());
                if !chart_sheet {
                    view.set_attr("zoomScaleNormal", percent.to_string());
                }
            }
            if chart_sheet {
                if let Some(fit) = settings.zoom_to_fit {
                    view.set_attr("zoomToFit", if fit { "1" } else { "0" });
                }
            } else if settings.active_cell.is_some() || settings.ranges.is_some() {
                let pane = view
                    .children
                    .iter()
                    .find(|node| node.is_main("pane"))
                    .and_then(|node| node.attribute_ns("", "activePane"))
                    .map(str::to_owned);
                let mut selection = view
                    .children
                    .iter()
                    .find(|node| {
                        node.is_main("selection")
                            && node.attribute_ns("", "pane") == pane.as_deref()
                    })
                    .cloned()
                    .unwrap_or_else(|| Element::new(xml::MAIN_NAMESPACE, "selection"));
                if let Some(pane) = &pane {
                    selection.set_attr("pane", pane);
                }
                if let Some(cell) = &settings.active_cell {
                    selection.set_attr("activeCell", cell);
                }
                if let Some(ranges) = &settings.ranges {
                    selection.set_attr("sqref", ranges.join(" "));
                }
                selection.remove_attr("activeCellId");
                view.replace_children(
                    |node| {
                        node.is_main("selection")
                            && node.attribute_ns("", "pane") == pane.as_deref()
                    },
                    vec![selection],
                );
            }
        }
        normalize_namespace(&mut view);
        output.push(view);
    }
    Ok(output)
}

#[cfg(test)]
mod tests {
    use super::WorkbookViews;
    use crate::conditional_format_xml;

    #[test]
    fn reorders_windows_by_identity_and_preserves_geometry_and_extensions() {
        let source = "<bookViews xmlns=\"http://purl.oclc.org/ooxml/spreadsheetml/main\" xmlns:v=\"urn:vendor\"><workbookView xWindow=\"-240\" yWindow=\"48\" windowWidth=\"12000\" windowHeight=\"9000\" activeTab=\"0\" firstSheet=\"1\" minimized=\"true\" v:keep=\"yes\"><extLst><ext uri=\"custom\"><v:data/></ext></extLst></workbookView><workbookView activeTab=\"1\" showSheetTabs=\"0\"/></bookViews>";
        let views = WorkbookViews::from_xml(source.into(), vec!["a".into(), "b".into()])
            .expect("valid windows");
        let saved = views
            .to_xml(&[("b", true), ("a", true)], 1)
            .expect("reordered windows");
        let root = conditional_format_xml::parse(&saved).expect("valid output");
        assert_eq!(
            root.children[0].attribute_ns("", "activeTab"),
            Some("1"),
            "primary window follows active model sheet"
        );
        assert_eq!(
            root.children[0].attribute_ns("", "firstSheet"),
            Some("0"),
            "first tab follows its original sheet"
        );
        assert_eq!(
            root.children[1].attribute_ns("", "activeTab"),
            Some("0"),
            "other window follows its sheet identity"
        );
        assert!(
            saved.contains("xWindow=\"-240\"")
                && saved.contains("v:keep=\"yes\"")
                && saved.contains("v:data"),
            "geometry and vendor source survive"
        );
        assert!(
            !saved.contains("purl.oclc.org"),
            "strict namespaces adapt to the transitional output package"
        );
    }

    #[test]
    fn deleted_or_hidden_window_sheet_falls_back_to_visible_sheet() {
        let views = WorkbookViews::from_xml("<bookViews><workbookView/><workbookView activeTab=\"1\" firstSheet=\"1\"/></bookViews>".into(), vec!["a".into(), "b".into()]).expect("valid windows");
        for sheets in [vec![("a", true)], vec![("a", true), ("b", false)]] {
            let saved = views.to_xml(&sheets, 0).expect("valid fallback");
            let root = conditional_format_xml::parse(&saved).expect("valid output");
            assert_eq!(
                root.children[1].attribute_ns("", "activeTab"),
                Some("0"),
                "removed or hidden sheet is not selected"
            );
            assert_eq!(
                root.children[1].attribute_ns("", "firstSheet"),
                Some("0"),
                "first tab remains usable"
            );
        }
    }
}
