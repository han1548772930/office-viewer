//! Preset identities and native PDF appearance commands.
//!
//! Preset identifiers and palette follow onlyoffice-web-comp 99dbe255,
//! sdkjs/pdf/src/annotations/stamps/en-EN.json. Appearance uses independently
//! drawn borders, a signing arrow, and standard PDF fonts.

use std::fmt::Write as _;

use lopdf::{Dictionary, Document, Encoding, Object, Stream, dictionary};

use crate::document::page_tree::PdfError;

pub(super) const NAME_LIMIT: usize = 127;
pub(super) const DATE_KEY: &[u8] = b"OfficeViewerStampDate";
const PRESET_KEY: &[u8] = b"OfficeViewerStampPreset";

const GREEN: [u8; 3] = [14, 138, 38];
const BLUE: [u8; 3] = [78, 128, 245];
const ORANGE: [u8; 3] = [255, 142, 0];
const RED: [u8; 3] = [242, 61, 61];
const VIOLET: [u8; 3] = [128, 0, 133];

#[derive(Clone, Copy)]
enum Style {
    Static,
    CustomText,
    Dated,
    Signing,
}

pub(super) struct Preset {
    pub(super) name: &'static str,
    label: &'static str,
    color: [u8; 3],
    style: Style,
}

impl Preset {
    pub(super) fn color(&self) -> [f64; 3] {
        self.color.map(|value| f64::from(value) / 255.0)
    }

    pub(super) fn dated(&self) -> bool {
        matches!(self.style, Style::Dated)
    }

    fn field_size(&self) -> (f64, f64) {
        match self.style {
            Style::Static | Style::CustomText => (240.0, 52.0),
            Style::Dated => (250.0, 65.0),
            Style::Signing => (210.0, 52.0),
        }
    }
}

const CUSTOM_TEXT: Preset = preset("OfficeViewerCustomText", "", GREEN, Style::CustomText);

const PRESETS: &[Preset] = &[
    preset("D_Approved", "APPROVED", GREEN, Style::Dated),
    preset("D_Received", "RECEIVED", BLUE, Style::Dated),
    preset("D_Reviewed", "REVIEWED", BLUE, Style::Dated),
    preset("D_Revised", "REVISED", BLUE, Style::Dated),
    preset("Expired", "EXPIRED", VIOLET, Style::Static),
    preset("SB_Approved", "APPROVED", GREEN, Style::Static),
    preset("SB_Completed", "COMPLETED", GREEN, Style::Static),
    preset("SB_Confidential", "CONFIDENTIAL", BLUE, Style::Static),
    preset("SB_Draft", "DRAFT", ORANGE, Style::Static),
    preset("SB_Final", "FINAL", GREEN, Style::Static),
    preset("SB_ForComment", "FOR COMMENT", BLUE, Style::Static),
    preset(
        "SB_ForPublicRelease",
        "FOR PUBLIC RELEASE",
        BLUE,
        Style::Static,
    ),
    preset(
        "SB_InformationOnly",
        "INFORMATION ONLY",
        BLUE,
        Style::Static,
    ),
    preset("SB_NotApproved", "NOT APPROVED", RED, Style::Static),
    preset(
        "SB_NotForPublicRelease",
        "NOT FOR PUBLIC RELEASE",
        BLUE,
        Style::Static,
    ),
    preset(
        "SB_PreliminaryResults",
        "PRELIMINARY RESULTS",
        BLUE,
        Style::Static,
    ),
    preset("SB_Revised", "REVISED", BLUE, Style::Static),
    preset("SB_Void", "VOID", RED, Style::Static),
    preset("SH_InitialHere", "INITIAL", BLUE, Style::Signing),
    preset("SH_SignHere", "SIGN HERE", RED, Style::Signing),
    preset("SH_Witness", "WITNESS", ORANGE, Style::Signing),
];

const fn preset(name: &'static str, label: &'static str, color: [u8; 3], style: Style) -> Preset {
    Preset {
        name,
        label,
        color,
        style,
    }
}

pub(super) fn find(name: &str) -> Option<&'static Preset> {
    PRESETS.iter().chain([&CUSTOM_TEXT]).find(|preset| preset.name == name)
}

pub(super) fn fallback_color(name: &str) -> [f64; 3] {
    let candidate = find(name).or_else(|| {
        PRESETS
            .iter()
            .find(|preset| preset.name.strip_prefix("SB_") == Some(name))
    });
    candidate.map_or([0.0; 3], Preset::color)
}

fn pdf_name<'document>(
    document: &'document Document,
    annotation: &'document Dictionary,
    key: &[u8],
) -> Option<&'document str> {
    let bytes = annotation.get_deref(key, document).ok()?.as_name().ok()?;
    if bytes.is_empty() || bytes.len() > NAME_LIMIT {
        return None;
    }
    let name = str::from_utf8(bytes).ok()?;
    (!name.chars().any(char::is_control)).then_some(name)
}

pub(super) fn name<'document>(
    document: &'document Document,
    annotation: &'document Dictionary,
) -> Option<&'document str> {
    let original = pdf_name(document, annotation, b"Name")?;
    if let Some(preset_name) = original.strip_prefix('#')
        && find(preset_name).is_some()
    {
        return Some(preset_name);
    }
    Some(original)
}

pub(super) fn own_preset(document: &Document, annotation: &Dictionary) -> Option<&'static Preset> {
    let preset = find(pdf_name(document, annotation, PRESET_KEY)?)?;
    (name(document, annotation) == Some(preset.name)).then_some(preset)
}

pub(super) fn date<'document>(
    document: &'document Document,
    annotation: &'document Dictionary,
) -> Option<&'document str> {
    own_preset(document, annotation).filter(|preset| preset.dated())?;
    let object = annotation.get_deref(DATE_KEY, document).ok()?;
    let value = str::from_utf8(object.as_str().ok()?).ok()?;
    valid_date(value).then_some(value)
}

pub(super) fn valid_name(name: &str) -> bool {
    !name.trim().is_empty() && name.len() <= NAME_LIMIT && !name.chars().any(char::is_control)
}

pub(super) fn valid_date(date: &str) -> bool {
    let [y1, y2, y3, y4, b'-', m1, m2, b'-', d1, d2] = date.as_bytes() else {
        return false;
    };
    if ![y1, y2, y3, y4, m1, m2, d1, d2]
        .into_iter()
        .all(u8::is_ascii_digit)
    {
        return false;
    }
    let yr = u32::from(y1 - b'0') * 1_000
        + u32::from(y2 - b'0') * 100
        + u32::from(y3 - b'0') * 10
        + u32::from(y4 - b'0');
    let month = (m1 - b'0') * 10 + (m2 - b'0');
    let day = (d1 - b'0') * 10 + (d2 - b'0');
    let month_days = match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 if yr % 4 == 0 && (yr % 100 != 0 || yr % 400 == 0) => 29,
        2 => 28,
        _ => return false,
    };
    yr != 0 && (1..=month_days).contains(&day)
}

pub(super) fn set_name(
    annotation: &mut Dictionary,
    preset: &Preset,
    rotation: i32,
    date: Option<&str>,
) {
    // ONLYOFFICE uses a leading '#' inside its native PDF Name value.
    annotation.set(
        "Name",
        Object::Name(format!("#{}", preset.name).into_bytes()),
    );
    annotation.set(PRESET_KEY, Object::Name(preset.name.as_bytes().into()));
    annotation.set("Rotate", rotation);
    if let Some(date) = date {
        annotation.set(DATE_KEY, Object::string_literal(date));
    } else {
        annotation.remove(DATE_KEY);
    }
}

pub(super) fn appearance(
    preset: &Preset,
    size: [f64; 2],
    rotation: i32,
    color: [f64; 3],
    opacity: f64,
    author: &str,
    date: Option<&str>,
    content: &str,
    budget: &mut usize,
) -> Result<Stream, PdfError> {
    if date.is_some() && !preset.dated() {
        return Err(PdfError::Invalid(
            "A date is only supported on dated PDF stamp presets",
        ));
    }
    let (w, h, matrix) = appearance_frame(size, rotation);
    let (design_w, design_h) = preset.field_size();
    let scale = (w / design_w).min(h / design_h);
    if scale < 1e-7 {
        return Err(PdfError::Invalid("PDF stamp appearance is too small"));
    }
    let [r, g, b] = color;
    let x = (w - design_w * scale) / 2.0;
    let y = (h - design_h * scale) / 2.0;
    let mut body = format!(
        "q\n/GS0 gs\n{r:.6} {g:.6} {b:.6} rg\n{r:.6} {g:.6} {b:.6} RG\n\
         {scale:.10} 0 0 {scale:.10} {x:.8} {y:.8} cm\n2.5 w 1 J 1 j\n\
         3 3 {:.3} {:.3} re S\n",
        design_w - 6.0,
        design_h - 6.0,
    );
    let mut embedded = None;
    match preset.style {
        Style::CustomText => {
            if content.trim().is_empty() || content.chars().count() > 127
                || content.chars().any(|ch| ch.is_control() || matches!(ch, '\u{2028}' | '\u{2029}'))
            {
                return Err(PdfError::Invalid("Invalid custom PDF stamp text"));
            }
            embedded = Some(crate::content::content_objects::stamp_label(
                &mut body, content, design_w, design_h, budget,
            )?);
        }
        Style::Static => label(
            &mut body,
            preset.label,
            "FB",
            design_w / 2.0,
            17.0,
            design_w - 24.0,
            24.0,
        ),
        Style::Dated => {
            let detail = dated_detail(author, date);
            let baseline = if detail.is_empty() { 24.0 } else { 34.0 };
            label(
                &mut body,
                preset.label,
                "FB",
                design_w / 2.0,
                baseline,
                design_w - 24.0,
                24.0,
            );
            if !detail.is_empty() {
                label(
                    &mut body,
                    &detail,
                    "FR",
                    design_w / 2.0,
                    15.0,
                    design_w - 24.0,
                    12.0,
                );
            }
        }
        Style::Signing => {
            body.push_str("15 18 m 30 18 l 30 12 l 46 26 l 30 40 l 30 34 l 15 34 l h f\n");
            label(
                &mut body,
                preset.label,
                "FB",
                (design_w + 45.0) / 2.0,
                17.0,
                design_w - 65.0,
                24.0,
            );
        }
    }
    body.push_str("Q\n");
    let state = dictionary! { "Type" => "ExtGState", "CA" => opacity, "ca" => opacity };
    let font = |base| {
        dictionary! {
            "Type" => "Font", "Subtype" => "Type1", "BaseFont" => base, "Encoding" => "WinAnsiEncoding",
        }
    };
    Ok(Stream::new(
        dictionary! {
            "Type" => "XObject", "Subtype" => "Form", "FormType" => 1,
            "BBox" => vec![0.0, 0.0, w, h].into_iter().map(Object::Real).collect::<Vec<_>>(),
            "Matrix" => matrix.into_iter().map(Object::Real).collect::<Vec<_>>(),
            "Resources" => dictionary! {
                "ExtGState" => dictionary! { "GS0" => state },
                "Font" => embedded.unwrap_or_else(|| dictionary! { "FB" => font("Courier-Bold"), "FR" => font("Courier") }),
            },
        },
        body.into_bytes(),
    ))
}

fn dated_detail(author: &str, date: Option<&str>) -> String {
    let author: String = author
        .chars()
        .filter(|ch| !ch.is_control())
        .take(40)
        .collect();
    match (author.trim(), date) {
        ("", None) => String::new(),
        ("", Some(date)) => date.into(),
        (author, None) => format!("by {author}"),
        (author, Some(date)) => format!("by {author} at {date}"),
    }
}

fn label(
    body: &mut String,
    text: &str,
    font: &str,
    center: f64,
    baseline: f64,
    width: f64,
    max: f64,
) {
    let encoding = Encoding::SimpleEncoding(b"WinAnsiEncoding");
    let mut bytes = Vec::new();
    for character in text.chars() {
        let previous = bytes.len();
        encoding.write_to_bytes(character.encode_utf8(&mut [0; 4]), &mut bytes);
        if bytes.len() == previous {
            bytes.push(b'?');
        }
    }
    if bytes.is_empty() {
        return;
    }
    let advances = bytes.len() as f64 * 0.6;
    let size = (width / advances).min(max);
    let left = center - advances * size / 2.0;
    write!(
        body,
        "BT /{font} {size:.6} Tf 1 0 0 1 {left:.6} {baseline:.6} Tm <"
    )
    .expect("writing stamp content into a String cannot fail");
    for byte in bytes {
        write!(body, "{byte:02X}").expect("writing stamp content into a String cannot fail");
    }
    body.push_str("> Tj ET\n");
}

pub(super) fn appearance_frame(size: [f64; 2], rotation: i32) -> (f64, f64, [f64; 6]) {
    let [width, height] = size;
    let (w, h) = if rotation % 180 == 0 {
        (width, height)
    } else {
        (height, width)
    };
    let matrix = match rotation {
        90 => [0.0, 1.0, -1.0, 0.0, h, 0.0],
        180 => [-1.0, 0.0, 0.0, -1.0, w, h],
        270 => [0.0, -1.0, 1.0, 0.0, 0.0, w],
        _ => [1.0, 0.0, 0.0, 1.0, 0.0, 0.0],
    };
    (w, h, matrix)
}
