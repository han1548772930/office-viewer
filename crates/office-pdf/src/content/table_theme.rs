//! PDF table appearance from Univer 1.6.3's public theme descriptors and region rules.
// Independently implemented from table/theme.d.ts and fixed-release Nf/V/Lf.
// Metadata and evidence hashes are retained in .codex-artifacts/univer-1.6.3.

use crate::content::content_objects::PdfContentAlignment;
use crate::content::structured_content::{
    PdfTableCellBorders, PdfTableCellPadding, PdfTableCellStroke, PdfTableCellStyle,
    PdfTableThemeOptions, PdfTableThemeSnapshot, PdfTableVerticalAlign,
};
use crate::content::text_style::PdfTextBaseline;

#[derive(Clone, Copy)]
struct Colors {
    strong: u32,
    medium: u32,
    subtle: u32,
    alternate: u32,
    border: u32,
}

const FAMILIES: [(&str, Colors); 8] = [
    (
        "Neutral",
        Colors {
            strong: 0x111827,
            medium: 0xe5e7eb,
            subtle: 0xf3f4f6,
            alternate: 0xf9fafb,
            border: 0xd0d7e2,
        },
    ),
    (
        "Primary",
        Colors {
            strong: 0x3f7ef7,
            medium: 0xf7faff,
            subtle: 0xeef4ff,
            alternate: 0xf7faff,
            border: 0x3f7ef7,
        },
    ),
    (
        "Blue",
        Colors {
            strong: 0x2563eb,
            medium: 0xbfdbfe,
            subtle: 0xeff6ff,
            alternate: 0xdbeafe,
            border: 0x2563eb,
        },
    ),
    (
        "Cyan",
        Colors {
            strong: 0x0891b2,
            medium: 0xbae6fd,
            subtle: 0xf0f9ff,
            alternate: 0xe0f2fe,
            border: 0x0891b2,
        },
    ),
    (
        "Green",
        Colors {
            strong: 0x16a34a,
            medium: 0xdcfce7,
            subtle: 0xf0fdf4,
            alternate: 0xdcfce7,
            border: 0x16a34a,
        },
    ),
    (
        "Orange",
        Colors {
            strong: 0xea580c,
            medium: 0xfed7aa,
            subtle: 0xfff7ed,
            alternate: 0xffedd5,
            border: 0xea580c,
        },
    ),
    (
        "Purple",
        Colors {
            strong: 0x9333ea,
            medium: 0xe9d5ff,
            subtle: 0xfaf5ff,
            alternate: 0xf3e8ff,
            border: 0x9333ea,
        },
    ),
    (
        "Pink",
        Colors {
            strong: 0xdb2777,
            medium: 0xfbcfe8,
            subtle: 0xfdf2f8,
            alternate: 0xfce7f3,
            border: 0xdb2777,
        },
    ),
];

fn rgb(value: u32) -> [f64; 3] {
    [
        ((value >> 16) & 255) as f64 / 255.0,
        ((value >> 8) & 255) as f64 / 255.0,
        (value & 255) as f64 / 255.0,
    ]
}

fn fill(value: u32) -> PdfTableCellStyle {
    PdfTableCellStyle {
        fill: Some(rgb(value)),
        ..PdfTableCellStyle::default()
    }
}

/// Resolves only the 64 published preset identities; arbitrary IDs have no invented defaults.
pub(super) fn preset(id: &str) -> Option<PdfTableThemeSnapshot> {
    let suffix = id.strip_prefix("univer")?;
    let (family, colors, variant) = FAMILIES.iter().find_map(|(family, colors)| {
        suffix
            .strip_prefix(family)
            .map(|variant| (*family, *colors, variant))
    })?;
    let accepted = match variant {
        "PlainGrid" | "SoftGrid" => matches!(family, "Primary" | "Neutral"),
        "Header" => family == "Primary",
        "HeaderBandedRows" => matches!(family, "Primary" | "Green"),
        "StrongHeader" => family == "Purple",
        "LightPlainGrid"
        | "LightHeader"
        | "LightHeaderBandedRows"
        | "MediumStrongHeader"
        | "MediumFirstColumn"
        | "MediumHeaderFirstColumn"
        | "HorizontalLines" => true,
        _ => false,
    };
    if !accepted {
        return None;
    }
    let border = if variant.starts_with("Light") {
        colors.alternate
    } else if variant.starts_with("Medium") || variant == "SoftGrid" {
        colors.medium
    } else if family == "Neutral" {
        colors.border
    } else {
        colors.strong
    };
    let stroke = PdfTableCellStroke {
        color: rgb(border),
        width: 0.75,
    };
    let horizontal = variant == "HorizontalLines";
    let whole = PdfTableCellStyle {
        fill: Some([1.0; 3]),
        borders: Some(PdfTableCellBorders {
            top: Some(stroke),
            bottom: Some(stroke),
            right: (!horizontal).then_some(stroke),
            left: (!horizontal).then_some(stroke),
        }),
        ..PdfTableCellStyle::default()
    };
    let first_row = match variant {
        "HeaderBandedRows" | "StrongHeader" | "MediumStrongHeader" | "MediumHeaderFirstColumn" => {
            colors.medium
        }
        "LightHeaderBandedRows" => colors.alternate,
        _ => colors.subtle,
    };
    let name = match variant {
        "PlainGrid" => "Plain Grid",
        "Header" => "Header",
        "HeaderBandedRows" => "Header Banded Rows",
        "StrongHeader" => "Strong Header",
        "LightPlainGrid" => "Light Plain Grid",
        "LightHeader" => "Light Header",
        "LightHeaderBandedRows" => "Light Header Banded Rows",
        "MediumStrongHeader" => "Medium Header",
        "MediumFirstColumn" => "Medium First Column",
        "MediumHeaderFirstColumn" => "Medium Header First Column",
        "HorizontalLines" => "Horizontal Lines",
        "SoftGrid" => "Soft Grid",
        _ => return None,
    };
    Some(PdfTableThemeSnapshot {
        id: id.to_owned(),
        name: format!("{family} {name}"),
        whole_table: Some(whole),
        first_row: Some(fill(first_row)),
        last_row: Some(fill(colors.alternate)),
        band_row: Some(fill(colors.subtle)),
        band_col: Some(fill(colors.alternate)),
        first_col: Some(fill(if variant == "MediumFirstColumn" {
            colors.medium
        } else {
            colors.alternate
        })),
        last_col: Some(fill(colors.subtle)),
    })
}

/// Borrowed typography and copied scalar appearance avoid cloning authored theme strings per cell.
#[derive(Debug, Default, Clone, Copy)]
pub(super) struct CellStyle<'spec> {
    pub font_family: Option<&'spec str>,
    pub font_size: Option<f64>,
    pub horizontal_scale: Option<f64>,
    pub char_spacing: Option<f64>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strikeout: Option<bool>,
    pub baseline: Option<PdfTextBaseline>,
    pub text_background_color: Option<Option<[f64; 3]>>,
    pub fill: Option<[f64; 3]>,
    pub no_fill: bool,
    pub font_color: Option<[f64; 3]>,
    pub horizontal_alignment: Option<PdfContentAlignment>,
    pub vertical_align: Option<PdfTableVerticalAlign>,
    pub padding: Option<PdfTableCellPadding>,
    pub borders: Option<PdfTableCellBorders>,
}

impl<'spec> CellStyle<'spec> {
    fn apply(&mut self, style: &'spec PdfTableCellStyle) {
        self.font_family = style.font_family.as_deref().or(self.font_family);
        self.apply_values(style);
    }

    fn apply_values(&mut self, style: &PdfTableCellStyle) {
        self.font_size = style.font_size.or(self.font_size);
        self.horizontal_scale = style.horizontal_scale.or(self.horizontal_scale);
        self.char_spacing = style.char_spacing.or(self.char_spacing);
        self.bold = style.bold.or(self.bold);
        self.italic = style.italic.or(self.italic);
        self.underline = style.underline.or(self.underline);
        self.strikeout = style.strikeout.or(self.strikeout);
        self.baseline = style.baseline.or(self.baseline);
        self.text_background_color = style.text_background_color.or(self.text_background_color);
        if style.no_fill == Some(true) {
            self.no_fill = true;
            self.fill = None;
        } else if style.fill.is_some() {
            self.no_fill = false;
            self.fill = style.fill;
        }
        self.font_color = style.font_color.or(self.font_color);
        self.horizontal_alignment = style.horizontal_alignment.or(self.horizontal_alignment);
        self.vertical_align = style.vertical_align.or(self.vertical_align);
        self.padding = style.padding.or(self.padding);
        if let Some(borders) = style.borders {
            let current = self
                .borders
                .get_or_insert_with(PdfTableCellBorders::default);
            current.top = borders.top.or(current.top);
            current.right = borders.right.or(current.right);
            current.bottom = borders.bottom.or(current.bottom);
            current.left = borders.left.or(current.left);
        }
    }
}

fn regions(theme: &PdfTableThemeSnapshot) -> [Option<&PdfTableCellStyle>; 7] {
    [
        theme.whole_table.as_ref(),
        theme.band_row.as_ref(),
        theme.band_col.as_ref(),
        theme.first_col.as_ref(),
        theme.last_col.as_ref(),
        theme.first_row.as_ref(),
        theme.last_row.as_ref(),
    ]
}

fn active_regions(
    options: PdfTableThemeOptions,
    [row, column]: [usize; 2],
    [rows, columns]: [usize; 2],
) -> [bool; 7] {
    let first_row = options.first_row && row == 0;
    let last_row = options.last_row && row + 1 == rows;
    let first_col = options.first_col && column == 0;
    let last_col = options.last_col && column + 1 == columns;
    let band_row = options.band_row
        && !first_row
        && !last_row
        && row
            .checked_sub(usize::from(options.first_row))
            .is_some_and(|row| row % 2 == 0);
    let band_col = options.band_col
        && !first_col
        && !last_col
        && column
            .checked_sub(usize::from(options.first_col))
            .is_some_and(|column| column % 2 == 0);
    [
        true, band_row, band_col, first_col, last_col, first_row, last_row,
    ]
}

pub(super) fn resolve<'spec>(
    builtin: Option<&PdfTableThemeSnapshot>,
    custom: Option<&'spec PdfTableThemeSnapshot>,
    options: PdfTableThemeOptions,
    position: [usize; 2],
    size: [usize; 2],
    default: Option<&'spec PdfTableCellStyle>,
    direct: Option<&'spec PdfTableCellStyle>,
) -> CellStyle<'spec> {
    let active = active_regions(options, position, size);
    let mut resolved = CellStyle::default();
    if let Some(custom) = custom {
        for (active, region) in active.into_iter().zip(regions(custom)) {
            if let Some(region) = region.filter(|_| active) {
                resolved.apply(region);
            }
        }
    } else if let Some(builtin) = builtin {
        for (active, region) in active.into_iter().zip(regions(builtin)) {
            if let Some(region) = region.filter(|_| active) {
                resolved.apply_values(region);
            }
        }
    }
    if let Some(default) = default {
        resolved.apply(default);
    }
    if let Some(direct) = direct {
        resolved.apply(direct);
    }
    resolved
}

#[cfg(test)]
mod tests {
    use super::{preset, resolve};
    use crate::content::structured_content::{
        PdfTableCellStyle, PdfTableThemeOptions, PdfTableThemeSnapshot,
    };
    use serde_json::json;

    #[test]
    fn published_presets_keep_names_colors_and_point_borders_without_accepting_other_identities() {
        let grid = preset("univerPrimaryPlainGrid").expect("published primary grid");
        assert_eq!(grid.name, "Primary Plain Grid");
        let border = grid
            .whole_table
            .as_ref()
            .unwrap()
            .borders
            .unwrap()
            .left
            .unwrap();
        assert_eq!(border.width, 0.75);
        assert_eq!(border.color, [63.0 / 255.0, 126.0 / 255.0, 247.0 / 255.0]);
        let horizontal = preset("univerBlueHorizontalLines").expect("published minimal theme");
        let borders = horizontal.whole_table.unwrap().borders.unwrap();
        assert!(borders.left.is_none() && borders.right.is_none());
        assert!(borders.top.is_some() && borders.bottom.is_some());
        assert_eq!(
            preset("univerPurpleMediumStrongHeader").unwrap().name,
            "Purple Medium Header"
        );
        for unknown in [
            "plain",
            "custom",
            "univerBlueHeader",
            "univerPrimaryUnknown",
            "univerPrimaryPlainGrid-extra",
        ] {
            assert!(
                preset(unknown).is_none(),
                "{unknown} is not a published preset"
            );
        }
    }

    #[test]
    fn header_bands_and_intersections_follow_the_published_order() {
        let theme: PdfTableThemeSnapshot = serde_json::from_value(json!({"id":"author","name":"Author",
            "wholeTable":{"fill":[0,0,0]},"bandRow":{"fill":[0.1,0.1,0.1]},"bandCol":{"fill":[0.2,0.2,0.2]},
            "firstCol":{"fill":[0.3,0.3,0.3]},"lastCol":{"fill":[0.4,0.4,0.4]},
            "firstRow":{"fill":[0.5,0.5,0.5]},"lastRow":{"fill":[0.6,0.6,0.6]}})).unwrap();
        let options: PdfTableThemeOptions =
            serde_json::from_value(json!({"firstRow":true,"lastRow":true,
            "firstCol":true,"lastCol":true,"bandRow":true,"bandCol":true}))
            .unwrap();
        for (position, expected) in [([0, 0], 0.5), ([1, 1], 0.2), ([2, 2], 0.0), ([4, 4], 0.6)] {
            assert_eq!(
                resolve(None, Some(&theme), options, position, [5, 5], None, None).fill,
                Some([expected; 3])
            );
        }
        assert_eq!(
            resolve(None, Some(&theme), options, [0, 0], [1, 1], None, None).fill,
            Some([0.6; 3])
        );
        let bands = PdfTableThemeOptions {
            band_row: true,
            ..PdfTableThemeOptions::default()
        };
        assert_eq!(
            resolve(None, Some(&theme), bands, [0, 0], [3, 3], None, None).fill,
            Some([0.1; 3])
        );
    }

    #[test]
    fn custom_defaults_and_direct_styles_keep_false_values_and_unrelated_border_sides() {
        let theme = preset("univerPrimaryPlainGrid").unwrap();
        let inherited: PdfTableCellStyle =
            serde_json::from_value(json!({"fontFamily":"Courier","bold":true,
            "fill":[0.2,0.3,0.4],"borders":{"top":{"color":[1,0,0],"width":2}}}))
            .unwrap();
        let direct: PdfTableCellStyle = serde_json::from_value(json!({"bold":false,
            "borders":{"right":{"color":[0,1,0],"width":0}}}))
        .unwrap();
        let style = resolve(
            Some(&theme),
            None,
            PdfTableThemeOptions::default(),
            [0, 0],
            [1, 1],
            Some(&inherited),
            Some(&direct),
        );
        assert_eq!(style.font_family, Some("Courier"));
        assert_eq!(style.bold, Some(false));
        assert_eq!(style.fill, Some([0.2, 0.3, 0.4]));
        let borders = style.borders.unwrap();
        assert_eq!(borders.top.unwrap().width, 2.0);
        assert_eq!(borders.right.unwrap().width, 0.0);
        assert_eq!(borders.bottom.unwrap().width, 0.75);
        assert_eq!(borders.left.unwrap().width, 0.75);
    }
}
