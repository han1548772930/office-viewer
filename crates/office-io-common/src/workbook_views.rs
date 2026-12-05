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
        let result = Self {
            version: 1,
            source_xml: text,
            sheet_ids,
        };
        result.validate()?;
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
        source(&self.source_xml)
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
