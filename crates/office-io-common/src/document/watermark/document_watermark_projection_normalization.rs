//! Native defaults omitted by Word when saving generated page-flow structures.
//! Table defaults are normalized only for a verified neutral table style.

use crate::conditional_format_xml::{Content, Element};

use super::mapping::WORD;
use super::markup;
use super::styles::{self, Styles};

fn attr<'a>(node: &'a Element, name: &str) -> Option<&'a str> {
    node.attribute_ns(WORD, name)
}

fn remove_attr(node: &mut Element, local: &str) {
    let names = node
        .attrs
        .keys()
        .filter(|name| {
            name.rsplit(':').next() == Some(local)
                && node.attribute_namespaces.get(*name).map(String::as_str) == Some(WORD)
        })
        .cloned()
        .collect::<Vec<_>>();
    for name in names {
        node.remove_attr(&name);
    }
}

fn empty_run_properties(node: &Element) -> bool {
    node.is(WORD, "rPr")
        && markup::plain_container(node, &[])
        && node.children.iter().all(|child| {
            child.namespace == WORD
                && match child.name.as_str() {
                    "rFonts" => {
                        markup::plain_leaf(child, &["ascii", "hAnsi", "eastAsia", "cs", "hint"])
                    }
                    "b" | "bCs" | "i" | "iCs" | "strike" | "sz" | "szCs" | "u" | "color" => {
                        markup::plain_leaf(child, &["val"])
                    }
                    _ => false,
                }
        })
}

fn empty_run(node: &Element) -> bool {
    node.is(WORD, "r")
        && markup::unknown_frame(node, &["rPr", "t"], &[]).is_empty()
        && node.children.iter().all(|child| {
            empty_run_properties(child)
                || child.is(WORD, "t")
                    && markup::plain_container(
                        child,
                        &[("http://www.w3.org/XML/1998/namespace", "space")],
                    )
                    && child.children.is_empty()
                    && child.text.is_empty()
        })
}

fn neutral_table_look(node: &Element) -> bool {
    const FLAGS: &[&str] = &[
        "firstRow",
        "lastRow",
        "firstColumn",
        "lastColumn",
        "noHBand",
        "noVBand",
    ];
    node.is(WORD, "tblLook")
        && markup::plain_leaf(
            node,
            &[
                "val",
                "firstRow",
                "lastRow",
                "firstColumn",
                "lastColumn",
                "noHBand",
                "noVBand",
            ],
        )
        && attr(node, "val").is_none_or(|value| {
            value.len() == 4 && u16::from_str_radix(value, 16).is_ok_and(|bits| bits & !0x07e0 == 0)
        })
        && FLAGS.iter().all(|flag| {
            attr(node, flag)
                .is_none_or(|value| matches!(value, "0" | "1" | "true" | "false" | "on" | "off"))
        })
}

fn normalize_table(node: &mut Element, plain: bool) {
    if plain && node.is(WORD, "tblPr") {
        node.replace_children(
            |child| {
                child.is(WORD, "jc")
                    && attr(child, "val") == Some("left")
                    && markup::plain_leaf(child, &["val"])
                    || neutral_table_look(child)
            },
            Vec::new(),
        );
    }
    if plain && node.is(WORD, "tblCellMar") {
        node.replace_children(
            |child| {
                matches!(child.name.as_str(), "top" | "bottom")
                    && child.namespace == WORD
                    && attr(child, "w") == Some("0")
                    && attr(child, "type") == Some("dxa")
                    && markup::plain_leaf(child, &["w", "type"])
            },
            Vec::new(),
        );
    }
    if plain && node.is(WORD, "trPr") {
        node.replace_children(
            |child| {
                child.namespace == WORD
                    && matches!(child.name.as_str(), "cantSplit" | "tblHeader")
                    && matches!(attr(child, "val"), Some("0" | "false" | "off"))
                    && markup::plain_leaf(child, &["val"])
            },
            Vec::new(),
        );
        for child in &mut node.children {
            if child.namespace == WORD
                && matches!(child.name.as_str(), "cantSplit" | "tblHeader")
                && matches!(attr(child, "val"), Some("1" | "true" | "on"))
            {
                remove_attr(child, "val");
            }
            // CT_Height omits hRule for the minimum-height form in Word's
            // actual SaveAs2 output; the height value remains part of proof.
            if child.is(WORD, "trHeight") && attr(child, "hRule") == Some("atLeast") {
                remove_attr(child, "hRule");
            }
        }
    }
    if node.namespace == WORD && matches!(node.name.as_str(), "tblBorders" | "tcBorders") {
        for border in &mut node.children {
            if border.namespace == WORD && attr(border, "val") == Some("nil") {
                for name in ["color", "sz", "space"] {
                    remove_attr(border, name);
                }
            }
        }
    }
}

pub(super) fn prepare(
    node: &mut Element,
    styles: &Styles,
    plain_table: bool,
) -> Result<(), String> {
    let plain_table = if node.is(WORD, "tbl") {
        styles::child(node, "tblPr")
            .map(|properties| styles.plain_table_defaults(properties))
            .transpose()?
            .unwrap_or(false)
    } else {
        plain_table
    };
    normalize_table(node, plain_table);
    // Word removes empty runs. Keep paragraph mark properties and all visible
    // tokens; whitespace, bookmarks, fields and unknown nodes are not empty.
    if node.is(WORD, "p") {
        node.replace_children(empty_run, Vec::new());
    }
    for child in &mut node.children {
        prepare(child, styles, plain_table)?;
    }
    if node
        .content
        .iter()
        .any(|item| matches!(item, Content::Child(index) if *index >= node.children.len()))
    {
        return Err("DOCX_WATERMARK_PROJECTION_CHANGED: normalized child index".into());
    }
    Ok(())
}
