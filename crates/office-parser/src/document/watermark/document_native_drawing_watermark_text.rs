//! Resolve native theme bindings into the existing editable text profile.
//! Script font changes are independent author runs; a Latin fallback must not
//! erase an explicit CJK/CS font or theme binding.
use super::*;

pub(super) fn theme_colors(theme: Option<&Node>) -> Result<BTreeMap<String,String>,String> {
    let Some(theme) = theme else { return Ok(BTreeMap::new()); };
    let schemes = theme.descendants("clrScheme").into_iter().filter(|node| main(node,"clrScheme")).collect::<Vec<_>>();
    let scheme = match schemes.as_slice() { [] => return Ok(BTreeMap::new()), [scheme] => *scheme, _ => return Err(invalid("drawingAmbiguousThemeColorScheme")) };
    let mut palette = BTreeMap::new();
    for entry in &scheme.children {
        if !matches!(entry.namespace.as_deref(), Some(DRAWING | STRICT_DRAWING)) { continue; }
        if entry.children.len() != 1 || palette.contains_key(&entry.name) { return Err(invalid("drawingAmbiguousThemeColor")); }
        let (hex,alpha) = office_io_common::drawingml_color::resolve_color(&entry.children[0], |_| None)
            .map_err(|error| invalid(&format!("drawingThemeColorUnmapped; {error}")))?;
        let (rgb,_) = office_io_common::chart_color::rgba(&hex).map_err(|error| invalid(&error))?;
        palette.insert(entry.name.clone(),office_io_common::chart_color::css_rgba(rgb,alpha));
    }
    Ok(palette)
}
fn paint_node(name: &str, value: &str) -> Node {
    Node { name:name.into(), namespace:Some(DRAWING.into()), expanded_attrs:BTreeMap::from([
        (String::new(),BTreeMap::from([("val".into(),value.into())]))]), ..Node::default() }
}
pub(super) fn word_color(node: &Node, theme: Option<&Node>) -> Result<(String,f64),String> {
    let palette = theme_colors(theme)?;
    let binding = word_attribute(node,"themeColor");
    let mut color = if let Some(key) = binding {
        paint_node("schemeClr",key)
    } else { paint_node("srgbClr",word_attribute(node,"val").ok_or_else(|| invalid("drawingTextColorMissing"))?) };
    if binding.is_some() {
        for (attribute,operation) in [("themeShade","shade"),("themeTint","tint")] {
            if let Some(value) = word_attribute(node,attribute) {
                if value.len() != 2 { return Err(invalid("drawingWordThemeColorTransform")); }
                let amount = u8::from_str_radix(value,16).map_err(|_| invalid("drawingWordThemeColorTransform"))?;
                color.children.push(paint_node(operation,&(f64::from(amount)*100_000.0/255.0).to_string()));
            }
        }
    }
    office_io_common::drawingml_color::resolve_color(&color,|key| palette.get(key).map(String::as_str))
        .map_err(|error| invalid(&format!("drawingTextColorUnmapped; {error}")))
}

#[derive(Clone,Copy,PartialEq,Eq)]
enum FontClass { Ascii, HighAnsi, EastAsia, Complex }
fn class(character: char) -> FontClass {
    let code = u32::from(character);
    if code < 0x80 { FontClass::Ascii }
    else if matches!(code,0x2e80..=0xa4cf | 0xac00..=0xd7af | 0xf900..=0xfaff | 0xfe10..=0xfe6f | 0xff00..=0xffef | 0x20000..=0x323af) { FontClass::EastAsia }
    else if matches!(code,0x0590..=0x109f | 0x1780..=0x18af | 0xfb1d..=0xfdff | 0xfe70..=0xfeff) { FontClass::Complex }
    else { FontClass::HighAnsi }
}
fn valid_family(value: &str) -> Result<String,String> {
    if value.trim().is_empty() || value.encode_utf16().count() > 256 || value.starts_with('+') || value.contains([',','\\'])
        || value.chars().any(char::is_control) { return Err(invalid("drawingTextFontUnmapped")); }
    Ok(value.to_owned())
}
fn script(language: Option<&str>) -> Option<&'static str> {
    let language = language?.to_ascii_lowercase();
    if language.starts_with("zh-hant") || language.starts_with("zh-tw") || language.starts_with("zh-hk") || language.starts_with("zh-mo") { Some("Hant") }
    else if language.starts_with("zh") { Some("Hans") } else if language.starts_with("ja") { Some("Jpan") }
    else if language.starts_with("ko") { Some("Hang") } else if language.starts_with("ar") || language.starts_with("fa") || language.starts_with("ur") { Some("Arab") }
    else if language.starts_with("he") || language.starts_with("yi") { Some("Hebr") } else if language.starts_with("th") { Some("Thai") }
    else if language.starts_with("hi") || language.starts_with("mr") || language.starts_with("ne") { Some("Deva") }
    else if language.starts_with("bn") { Some("Beng") } else if language.starts_with("gu") { Some("Gujr") }
    else if language.starts_with("pa") { Some("Guru") } else if language.starts_with("ta") { Some("Taml") }
    else if language.starts_with("te") { Some("Telu") } else if language.starts_with("kn") { Some("Knda") }
    else if language.starts_with("ml") { Some("Mlym") } else if language.starts_with("km") { Some("Khmr") }
    else if language.starts_with("lo") { Some("Laoo") } else if language.starts_with("am") { Some("Ethi") } else { None }
}
fn theme_family(theme: Option<&Node>, collection: &str, category: &str, language: Option<&str>) -> Result<String,String> {
    let theme = theme.ok_or_else(|| invalid("drawingTextThemeFontMissing"))?;
    let schemes = theme.descendants("fontScheme").into_iter().filter(|node| main(node,"fontScheme")).collect::<Vec<_>>();
    let [scheme] = schemes.as_slice() else { return Err(invalid("drawingAmbiguousThemeFontScheme")); };
    let collections = scheme.children.iter().filter(|node| main(node,collection)).collect::<Vec<_>>();
    let [fonts] = collections.as_slice() else { return Err(invalid("drawingThemeFontCollectionMissing")); };
    let fonts_for = fonts.children.iter().filter(|node| main(node,category)).collect::<Vec<_>>();
    let [font] = fonts_for.as_slice() else { return Err(invalid("drawingThemeFontCategoryMissing")); };
    if let Some(value) = font.attribute_ns("","typeface").filter(|value| !value.trim().is_empty()) { return valid_family(value); }
    let script = script(language).ok_or_else(|| invalid("drawingThemeSupplementalFontNeedsLanguage"))?;
    let choices = fonts.children.iter().filter(|node| main(node,"font") && node.attribute_ns("","script") == Some(script)).collect::<Vec<_>>();
    let [choice] = choices.as_slice() else { return Err(invalid("drawingThemeSupplementalFontMissing")); };
    valid_family(choice.attribute_ns("","typeface").ok_or_else(|| invalid("drawingThemeSupplementalTypefaceMissing"))?)
}
fn binding(theme: Option<&Node>, value: &str, language: Option<&str>) -> Result<String,String> {
    let (collection,category) = match value {
        "+mj-lt" | "majorAscii" | "majorHAnsi" => ("majorFont","latin"), "+mn-lt" | "minorAscii" | "minorHAnsi" => ("minorFont","latin"),
        "+mj-ea" | "majorEastAsia" => ("majorFont","ea"), "+mn-ea" | "minorEastAsia" => ("minorFont","ea"),
        "+mj-cs" | "majorBidi" => ("majorFont","cs"), "+mn-cs" | "minorBidi" => ("minorFont","cs"),
        _ => return Err(invalid("drawingThemeFontBindingUnmapped")),
    };
    theme_family(theme,collection,category,language)
}
fn language<'a>(properties: &'a Node, category: FontClass) -> Option<&'a str> {
    if word(properties,"rPr") {
        let language = properties.children.iter().find(|node| word(node,"lang"))?;
        let key = match category { FontClass::EastAsia => "eastAsia", FontClass::Complex => "bidi", _ => "val" };
        word_attribute(language,key).or_else(|| word_attribute(language,"val"))
    } else { properties.attribute_ns("","lang") }
}
fn word_family(properties: &Node, theme: Option<&Node>, category: FontClass) -> Result<Option<String>,String> {
    let Some(fonts) = properties.children.iter().find(|node| word(node,"rFonts")) else { return Ok(None); };
    let (direct,themed) = match category { FontClass::Ascii => ("ascii","asciiTheme"), FontClass::HighAnsi => ("hAnsi","hAnsiTheme"),
        FontClass::EastAsia => ("eastAsia","eastAsiaTheme"), FontClass::Complex => ("cs","cstheme") };
    // The Word attribute is cstheme (lowercase t), unlike asciiTheme/hAnsiTheme.
    if let Some(value) = word_attribute(fonts,themed) { return binding(theme,value,language(properties,category)).map(Some); }
    word_attribute(fonts,direct).map(valid_family).transpose()
}
fn drawing_family(properties: &Node, theme: Option<&Node>, category: FontClass) -> Result<Option<String>,String> {
    let name = match category { FontClass::EastAsia => "ea", FontClass::Complex => "cs", _ => "latin" };
    let font = main_child(properties,name).and_then(|node| node.attribute_ns("","typeface")).filter(|value| !value.is_empty());
    if let Some(value) = font { return if value.starts_with('+') { binding(theme,value,language(properties,category)).map(Some) } else { valid_family(value).map(Some) }; }
    if name != "latin" {
        if let Some(value) = main_child(properties,"latin").and_then(|node| node.attribute_ns("","typeface")) {
            if matches!(value,"+mj-lt" | "+mn-lt") {
                return theme_family(theme,if value == "+mj-lt" { "majorFont" } else { "minorFont" },name,language(properties,category)).map(Some);
            }
        }
    }
    Ok(None)
}
pub(super) fn font_runs(properties: &Node, theme: Option<&Node>, content: &str) -> Result<Vec<(String,String,bool)>,String> {
    let is_word = word(properties,"rPr");
    let family_for = |category| if is_word { word_family(properties,theme,category) } else { drawing_family(properties,theme,category) };
    let fallback = || -> Result<Option<String>,String> { match family_for(FontClass::Ascii)? { Some(family) => Ok(Some(family)), None => family_for(FontClass::HighAnsi) } };
    let force_complex = is_word && properties.children.iter().any(|node| (word(node,"cs") || word(node,"rtl")) && !false_value(word_attribute(node,"val")));
    let mut seen: Vec<(FontClass,String)> = Vec::new(); let mut result: Vec<(String,String,bool)> = Vec::new();
    for character in content.chars() {
        let category = if force_complex { FontClass::Complex } else { class(character) };
        let family = if let Some((_,family)) = seen.iter().find(|(class,_)| *class == category) { family.clone() }
            else { let family = match family_for(category)? { Some(family) => family, None => fallback()?.ok_or_else(|| invalid("drawingTextFamilyMissing"))? };
                seen.push((category,family.clone())); family };
        let complex = category == FontClass::Complex;
        if let Some((previous,value,previous_complex)) = result.last_mut() {
            if *previous == family && *previous_complex == complex { value.push(character); continue; }
        }
        result.push((family,character.to_string(),complex));
    }
    if result.is_empty() { result.push((fallback()?.ok_or_else(|| invalid("drawingTextFamilyMissing"))?,String::new(),force_complex)); }
    Ok(result)
}
pub(super) fn direction(paragraph: &Node) -> &'static str {
    let paragraph_rtl = paragraph.children.iter().filter(|node| word(node,"pPr") || main(node,"pPr"))
        .any(|properties| true_value(properties.attribute_ns("","rtl")) || properties.children.iter().any(|node| word(node,"bidi") && !false_value(word_attribute(node,"val"))));
    if paragraph_rtl { "rtl" } else { "ltr" }
}
