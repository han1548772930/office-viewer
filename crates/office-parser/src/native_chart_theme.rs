//! Native theme colors and chart-local color mappings are separate sources.
//! Mapping always resolves against the original theme, never another remapped slot.
use std::collections::HashMap;
use office_io_common::{chart_xml::{self, Node}, drawingml_color};

const SLOTS: &[&str] = &["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
const MAPPED_SLOTS: &[&str] = &["bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];

fn drawing(node: &Node, name: &str) -> bool {
    node.name == name && matches!(node.namespace.as_deref(), Some(chart_xml::DRAWING_NS | drawingml_color::STRICT_DRAWING_NS))
}
fn invalid(detail: &str) -> String { format!("CHART_NATIVE_THEME_INVALID: {detail}") }

pub(super) fn colors(source: &str) -> Result<HashMap<String, String>, String> {
    let root = chart_xml::parse(source)?;
    let container = if drawing(&root, "theme") {
        root.children.iter().find(|node| drawing(node, "themeElements")).ok_or_else(|| invalid("themeElements is missing"))?
    } else if drawing(&root, "themeOverride") {
        &root
    } else { return Err(invalid("theme root namespace or type")); };
    let mut schemes = container.children.iter().filter(|node| drawing(node, "clrScheme"));
    let Some(scheme) = schemes.next() else {
        // An override may change only fonts or effects.
        return if drawing(&root, "themeOverride") { Ok(HashMap::new()) } else { Err(invalid("color scheme is missing")) };
    };
    if schemes.next().is_some() { return Err(invalid("competing color schemes")); }
    let mut output = HashMap::new();
    for entry in &scheme.children {
        if !matches!(entry.namespace.as_deref(), Some(chart_xml::DRAWING_NS | drawingml_color::STRICT_DRAWING_NS)) { continue; }
        if !SLOTS.contains(&entry.name.as_str()) { return Err(invalid("unknown color slot")); }
        let mut choices = entry.children.iter().filter(|node| matches!(node.namespace.as_deref(), Some(chart_xml::DRAWING_NS | drawingml_color::STRICT_DRAWING_NS)));
        let color = choices.next().ok_or_else(|| invalid("theme slot has no color"))?;
        if choices.next().is_some() { return Err(invalid("theme slot has competing colors")); }
        let resolved = drawingml_color::resolve_color(color, |_| None).map_err(|error| invalid(&error))?;
        if output.insert(entry.name.clone(), super::css_color(Some(resolved)).ok_or_else(|| invalid("theme color is missing"))?).is_some() {
            return Err(invalid("duplicate theme color slot"));
        }
    }
    Ok(output)
}

pub(super) struct Theme<'a> {
    colors: &'a HashMap<String, String>,
    mapping: HashMap<String, String>,
}
impl<'a> Theme<'a> {
    pub(super) fn plain(colors: &'a HashMap<String, String>) -> Self { Self { colors, mapping: HashMap::new() } }

    pub(super) fn new(root: &Node, colors: &'a HashMap<String, String>) -> Result<Self, String> {
        let mut maps = root.children.iter().filter(|node| node.name == "clrMapOvr" && node.namespace.as_deref() == Some(chart_xml::CHART_NS));
        let mut theme = Self::plain(colors);
        if let Some(map) = maps.next() {
            if maps.next().is_some() { return Err(invalid("competing chart color maps")); }
            for slot in MAPPED_SLOTS {
                if let Some(target) = map.attribute_ns("", slot) {
                    if !SLOTS.contains(&target) { return Err(invalid("chart color map target is invalid")); }
                    theme.mapping.insert((*slot).to_owned(), target.to_owned());
                }
            }
        }
        Ok(theme)
    }

    fn lookup(&self, key: &str) -> Option<&str> {
        if let Some(target) = self.mapping.get(key) { return self.colors.get(target).map(String::as_str); }
        let canonical = match key { "tx1" | "dark1" => "dk1", "bg1" | "light1" => "lt1", "tx2" | "dark2" => "dk2", "bg2" | "light2" => "lt2", other => other };
        self.colors.get(canonical).or_else(|| self.colors.get(key)).map(String::as_str)
    }

    pub(super) fn resolve(&self, node: &Node) -> Result<(String, f64), String> {
        // Do not let the shared resolver's default alias fallback replace an
        // explicitly mapped, unavailable color with the host's default paint.
        if node.name == "schemeClr" && node.attribute_ns("", "val").is_some_and(|key| self.lookup(key).is_none()) {
            return Err("DRAWINGML_COLOR_INVALID: unresolved mapped theme color".into());
        }
        drawingml_color::resolve_color(node, |key| self.lookup(key))
    }
}

#[cfg(test)]
#[path = "native_chart_theme_tests.rs"]
mod tests;
