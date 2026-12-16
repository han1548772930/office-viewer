//! Self-contained fallback fonts for newly authored PDF appearances. Never
//! assume a system font database exists in a Worker or on the reader's device.
use std::cell::OnceCell;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

use lopdf::{Dictionary, Object, Stream, dictionary};
use pdf_oxide::fonts::{bundled, form_fallback, subset_font_bytes, truetype_parser::TrueTypeFont};

use super::content_objects::FontPlan;
use super::native_fonts::NativeTextMetrics;
use crate::document::page_tree::PdfError;

const PROGRAMS: usize = 4;
thread_local! {
    static METRICS: [OnceCell<TrueTypeFont<'static>>; PROGRAMS] = Default::default();
}

fn program(i: usize) -> &'static [u8] {
    match i {
        0 => bundled::DEJAVU_SANS,
        1 => bundled::DEJAVU_SANS_BOLD,
        2 => form_fallback::font_bytes(form_fallback::Fallback::Cjk),
        _ => form_fallback::font_bytes(form_fallback::Fallback::Emoji),
    }
}

type Alphabet = BTreeMap<char, (u16, u16, f64)>; // CID, original glyph, width

pub(super) fn plan_measured(
    lines: &[String],
    bold: bool,
    italic: bool,
    budget: &mut usize,
    mut advance: Option<&mut f64>,
    metrics: Option<&NativeTextMetrics>,
) -> Result<FontPlan, PdfError> {
    let unique: BTreeSet<_> = lines.iter().flat_map(|line| line.chars()).collect();
    let mut grouped = [
        Alphabet::new(),
        Alphabet::new(),
        Alphabet::new(),
        Alphabet::new(),
    ];
    let mut lookup = BTreeMap::new();
    for ch in unique {
        let mut entry = None;
        for i in [usize::from(bold), 2, 3] {
            let glyph = METRICS.with(|cache| -> Result<_, PdfError> {
                if cache[i].get().is_none() {
                    let face = TrueTypeFont::parse(program(i))
                        .map_err(|_| PdfError::Invalid("Invalid bundled PDF font"))?;
                    let _ = cache[i].set(face);
                }
                let face = cache[i]
                    .get()
                    .ok_or(PdfError::Invalid("Missing PDF font"))?;
                Ok(face
                    .glyph_id(ch as u32)
                    .filter(|gid| *gid != 0)
                    .map(|gid| (gid, face.glyph_width(gid))))
            })?;
            if let Some((gid, width)) = glyph {
                let next = grouped[i].len() + 1;
                let cid = if ch == ' ' {
                    32
                } else {
                    u16::try_from(if next >= 32 { next + 1 } else { next })
                        .map_err(|_| PdfError::Limit)?
                };
                // Keep the imported advances in the subset's /W table even
                // when a bundled substitute supplies the glyph outlines.
                let width = metrics.and_then(|m| m.width(ch))
                    .map(|em| em * 1000.0).unwrap_or(f64::from(width));
                grouped[i].insert(ch, (cid, gid, width));
                entry = Some((i, cid));
                break;
            }
        }
        lookup.insert(
            ch,
            entry.ok_or(PdfError::Invalid("No embedded fallback glyph for PDF text"))?,
        );
    }
    let mut fonts = Vec::new();
    let mut slots = [0u8; PROGRAMS];
    for (i, alphabet) in grouped.iter().enumerate() {
        if alphabet.is_empty() {
            continue;
        }
        slots[i] = fonts.len() as u8;
        fonts.push(embed(i, alphabet, budget)?);
    }
    if fonts.is_empty() {
        fonts.push(dictionary! {"Type"=>"Font","Subtype"=>"Type1","BaseFont"=>"Helvetica"}.into());
    }
    let encoded = lines
        .iter()
        .map(|line| {
            line.chars()
                .flat_map(|ch| {
                    let (i, cid) = lookup[&ch];
                    if let Some(total) = advance.as_deref_mut() {
                        *total += grouped[i][&ch].2 / 1000.0;
                    }
                    let [a, b] = cid.to_be_bytes();
                    [slots[i], a, b]
                })
                .collect()
        })
        .collect();
    Ok(FontPlan {
        fonts,
        multiplex: true,
        encoded,
        synthetic_bold: bold && slots[2] == 0 && !grouped[2].is_empty(),
        synthetic_italic: italic,
    })
}

fn embed(i: usize, alphabet: &Alphabet, budget: &mut usize) -> Result<Object, PdfError> {
    let glyphs = alphabet.values().map(|(_, gid, _)| *gid).collect();
    let (subset, remap) = subset_font_bytes(program(i), 0, &glyphs)
        .map_err(|_| PdfError::Invalid("Cannot subset PDF font"))?;
    let family = [
        "DejaVuSans",
        "DejaVuSans-Bold",
        "DroidSansFallback",
        "NotoEmoji",
    ][i];
    let mut hash = 2166136261u32;
    for &ch in alphabet.keys() {
        hash = (hash ^ ch as u32).wrapping_mul(16777619);
    }
    let tag: String = (0..6)
        .map(|_| {
            let c = (b'A' + (hash % 26) as u8) as char;
            hash /= 26;
            c
        })
        .collect();
    let name = Object::Name(format!("{tag}+{family}").into_bytes());
    let max = alphabet.values().map(|v| v.0 as usize).max().unwrap_or(0);
    let mut map = vec![0u8; (max + 1) * 2];
    let mut widths = vec![Object::Integer(0); max + 1];
    let mut cmap = String::from(
        "/CIDInit /ProcSet findresource begin 12 dict begin begincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n/CMapName /OfficeUnicode def /CMapType 2 def\n1 begincodespacerange <0000> <FFFF> endcodespacerange\n",
    );
    let mut entries = alphabet.iter().peekable();
    while entries.peek().is_some() {
        let count = entries.len().min(100);
        writeln!(cmap, "{count} beginbfchar").unwrap();
        for (&ch, &(cid, gid, width)) in entries.by_ref().take(count) {
            let index = cid as usize;
            map[index * 2..index * 2 + 2].copy_from_slice(
                &remap
                    .get(gid)
                    .ok_or(PdfError::Invalid("Missing subset glyph"))?
                    .to_be_bytes(),
            );
            widths[index] = if (width - width.round()).abs() < 0.0001 {
                (width.round() as i64).into()
            } else {
                width.into()
            };
            write!(cmap, "<{cid:04X}> <").unwrap();
            for unit in ch.encode_utf16(&mut [0; 2]) {
                write!(cmap, "{unit:04X}").unwrap();
            }
            cmap.push_str(">\n");
        }
        cmap.push_str("endbfchar\n");
    }
    cmap.push_str("endcmap CMapName currentdict /CMap defineresource pop end end\n");
    *budget = budget
        .checked_sub(
            subset.len() + map.len() + widths.len() * std::mem::size_of::<Object>() + cmap.len(),
        )
        .ok_or(PdfError::Limit)?;
    let descriptor = dictionary! {"Type"=>"FontDescriptor","FontName"=>name.clone(),"Flags"=>4,
    "FontBBox"=>vec![(-1100).into(),(-500).into(),2100.into(),1500.into()],
    "ItalicAngle"=>0,"Ascent"=>1000,"Descent"=>-250,"CapHeight"=>750,"StemV"=>80,
    "FontFile2"=>Object::Stream(Stream::new(dictionary!{"Length1"=>subset.len() as i64},subset))};
    let cidfont = dictionary! {"Type"=>"Font","Subtype"=>"CIDFontType2","BaseFont"=>name.clone(),
    "CIDSystemInfo"=>dictionary!{"Registry"=>Object::string_literal("Adobe"),"Ordering"=>Object::string_literal("Identity"),"Supplement"=>0},
    "FontDescriptor"=>descriptor,"CIDToGIDMap"=>Object::Stream(Stream::new(Dictionary::new(),map)),
    "W"=>vec![0.into(),Object::Array(widths)]};
    Ok(dictionary!{"Type"=>"Font","Subtype"=>"Type0","BaseFont"=>name,"Encoding"=>"Identity-H",
        "DescendantFonts"=>vec![Object::Dictionary(cidfont)], "ToUnicode"=>Object::Stream(Stream::new(Dictionary::new(),cmap.into_bytes()))}.into())
}
