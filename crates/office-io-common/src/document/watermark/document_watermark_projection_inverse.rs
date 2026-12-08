//! Invert verified generated structures while retaining the current OPC package.
//! Unlike whole-package equivalence, this path never replays old global resources.

use std::collections::{BTreeMap, BTreeSet};

use crate::conditional_format_xml::{self as native, Element};
use crate::document_custom_xml as opc;
use crate::document_watermark::Source;
use crate::document_watermark_package_proof::{self as proof, PackageProof, Part};
use crate::document_watermark_page_flow;

use super::fields::{self, Retained};
use super::mapping::{Mapping, Package, WORD, changed};
use super::normalization;
use super::xml::{self, Context};

const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const INTERNAL: &str = "urn:office-studio:watermark-inverse-field";

#[cfg(test)]
#[path = "document_watermark_projection_inverse_tests.rs"]
mod tests;

fn projection_id(node: &Element) -> Option<&str> {
    if node.is(DRAWING, "docPr") {
        return node.attribute_ns("", "id");
    }
    node.children.iter().find_map(projection_id)
}

fn remove_drawings(node: &mut Element, ids: &BTreeSet<&str>) {
    for child in &mut node.children {
        remove_drawings(child, ids);
    }
    node.replace_children(
        |child| {
            child.is(WORD, "drawing") && projection_id(child).is_some_and(|id| ids.contains(id))
        },
        Vec::new(),
    );
    node.replace_children(
        |child| child.is(WORD, "r") && child.children.is_empty() && child.text.trim().is_empty(),
        Vec::new(),
    );
}

fn generated_anchor(node: &mut Element, in_generated: bool) {
    let in_generated = in_generated || node.is(INTERNAL, "field");
    // The generated field's locked image and optional cached image occupy the
    // same logical drawing slot. Word renumbers their native stacking values.
    // The surrounding drawing order and every authored anchor are preserved.
    if in_generated && node.is(DRAWING, "anchor") {
        node.remove_attr("relativeHeight");
    }
    for child in &mut node.children {
        generated_anchor(child, in_generated);
    }
}

fn canonical(node: &Element, context: &Context<'_>) -> Result<String, String> {
    xml::canonical(node, context)
}

fn bookmark_tokens(node: &mut Element) -> Result<(), String> {
    fn collect(
        node: &Element,
        names: &mut BTreeMap<String, String>,
        used: &mut BTreeSet<String>,
    ) -> Result<(), String> {
        if node.is(WORD, "bookmarkStart") {
            let id = node
                .attribute_ns(WORD, "id")
                .ok_or_else(|| changed("bookmark ID"))?;
            let name = node
                .attribute_ns(WORD, "name")
                .ok_or_else(|| changed("bookmark name"))?;
            if names.insert(id.into(), name.into()).is_some() || !used.insert(name.into()) {
                return Err(changed("ambiguous bookmark identity"));
            }
        }
        for child in &node.children {
            collect(child, names, used)?;
        }
        Ok(())
    }
    fn replace(
        node: &mut Element,
        names: &BTreeMap<String, String>,
        ends: &mut BTreeSet<String>,
    ) -> Result<(), String> {
        if node.is(WORD, "bookmarkStart") || node.is(WORD, "bookmarkEnd") {
            let id = node
                .attribute_ns(WORD, "id")
                .ok_or_else(|| changed("bookmark ID"))?;
            let name = names
                .get(id)
                .ok_or_else(|| changed("unpaired bookmark"))?
                .clone();
            if node.is(WORD, "bookmarkEnd") && !ends.insert(name.clone()) {
                return Err(changed("duplicate bookmark end"));
            }
            let qualified = node
                .attrs
                .keys()
                .find(|key| {
                    key.rsplit(':').next() == Some("id")
                        && node.attribute_namespaces.get(*key).map(String::as_str) == Some(WORD)
                })
                .cloned()
                .ok_or_else(|| changed("bookmark attribute"))?;
            node.set_attr_ns(WORD, &qualified, name);
        }
        for child in &mut node.children {
            replace(child, names, ends)?;
        }
        Ok(())
    }
    let mut names = BTreeMap::new();
    collect(node, &mut names, &mut BTreeSet::new())?;
    let mut ends = BTreeSet::new();
    replace(node, &names, &mut ends)?;
    if ends.len() != names.len() {
        return Err(changed("missing bookmark end"));
    }
    Ok(())
}

fn prepared(
    node: &Element,
    context: &Context<'_>,
    retained: &mut Retained,
) -> Result<Element, String> {
    let mut node = node.clone();
    normalization::prepare(&mut node, context.styles, false)?;
    bookmark_tokens(&mut node)?;
    fields::prepare(&mut node, retained)?;
    generated_anchor(&mut node, false);
    fields::validate_caches(&mut node, &|node| canonical(node, context))?;
    Ok(node)
}

fn retain_namespaces(node: &mut Element, current: &Element) {
    for (name, value) in &current.attrs {
        if name == "xmlns" || name.starts_with("xmlns:") {
            node.set_attr(name, value);
        }
    }
}

fn ends_in_table(node: &Element) -> bool {
    node.is(WORD, "tbl")
        || node.is(WORD, "sdt")
            && node
                .children
                .iter()
                .find(|child| child.is(WORD, "sdtContent"))
                .and_then(|child| child.children.last())
                .is_some_and(ends_in_table)
}

fn retain_terminal_paragraph(
    before: &mut Element,
    observed: &Element,
    context: &Context<'_>,
) -> Result<(), String> {
    let Some(body) = before
        .children
        .iter_mut()
        .find(|node| node.is(WORD, "body"))
    else {
        return Ok(());
    };
    let Some(current) = observed.children.iter().find(|node| node.is(WORD, "body")) else {
        return Ok(());
    };
    let before_end = body
        .children
        .iter()
        .rposition(|node| !node.is(WORD, "sectPr"));
    let current_end = current
        .children
        .iter()
        .rposition(|node| !node.is(WORD, "sectPr"));
    let (Some(before_end), Some(current_end)) = (before_end, current_end) else {
        return Ok(());
    };
    if !ends_in_table(&body.children[before_end])
        || current_end == 0
        || !ends_in_table(&current.children[current_end - 1])
    {
        return Ok(());
    }
    let terminal = &current.children[current_end];
    if !terminal.is(WORD, "p")
        || canonical(terminal, context)? != canonical(&Element::new(WORD, "p"), context)?
    {
        return Ok(());
    }
    // Word materializes the mandatory paragraph after a final table. Retain
    // that current paragraph in the result instead of deleting current content.
    let insertion = before_end + 1;
    body.children.insert(insertion, terminal.clone());
    for item in &mut body.content {
        if let crate::conditional_format_xml::Content::Child(index) = item {
            if *index >= insertion {
                *index += 1;
            }
        }
    }
    let content_at = body.content.iter().position(|item| matches!(item, crate::conditional_format_xml::Content::Child(index) if *index == insertion + 1)).unwrap_or(body.content.len());
    body.content.insert(
        content_at,
        crate::conditional_format_xml::Content::Child(insertion),
    );
    Ok(())
}

/// Undo only recorded native projections in a complete current package.
/// Global styles, theme, settings and all unrelated parts remain current. Every
/// restored story is compared under the current effective styles and resource
/// identities; changed author text, geometry or resources reject the inverse.
pub fn invert_projection(
    proof: &PackageProof,
    current_parts: &[Part],
    main_part: &str,
    source: &Source,
) -> Result<BTreeMap<String, Vec<u8>>, String> {
    proof.validate()?;
    if proof::source_signature(source)? != proof.source_signature {
        return Err(changed("author source identity"));
    }
    let original = Package::new(&proof.parts, &proof.main_part)?;
    let current = Package::new(current_parts, main_part)?;
    let mapping = Mapping::new(&original, &current)?;
    let original_styles = current.styles.with_original_ids(&original.styles)?;
    let mut owners = BTreeSet::from([original.main.clone()]);
    // A save can clone a shared header/footer for a later section. Verify every
    // clone before rebasing any main-document reference to its logical owner.
    for owner in mapping.owners.keys() {
        if original
            .xml
            .get(owner)
            .is_some_and(|node| node.is(WORD, "hdr") || node.is(WORD, "ftr"))
        {
            owners.insert(owner.clone());
        }
    }
    for flow in &source.page_flows {
        owners.insert(opc::part_name_key(&flow.part_name)?);
    }
    for projection in &source.projections {
        owners.insert(opc::part_name_key(&projection.part_name)?);
    }
    let mut result = BTreeMap::new();
    for owner in owners {
        if original
            .xml
            .get(&owner)
            .is_some_and(|node| node.is(WORD, "styles") || node.is(WORD, "settings"))
        {
            return Err(changed(
                "global-resource projection requires a dedicated inverse",
            ));
        }
        let observed_owners = mapping
            .owners
            .get(&owner)
            .ok_or_else(|| changed(format!("unmapped projection owner {owner}")))?;
        for observed_owner in observed_owners {
            let before = original
                .xml
                .get(&owner)
                .ok_or_else(|| changed("recorded projected part"))?;
            let observed = current
                .xml
                .get(observed_owner)
                .ok_or_else(|| changed("current projected part"))?;
            let before_relations = mapping.tokens(&original, &owner, true)?;
            let observed_relations = mapping.tokens(&current, observed_owner, false)?;
            let before_context = Context {
                relationships: &before_relations,
                notes: &original.notes,
                styles: &original_styles,
                page_borders: true,
            };
            let observed_context = Context {
                relationships: &observed_relations,
                notes: &current.notes,
                styles: &current.styles,
                page_borders: true,
            };
            let mut retained = Retained::new();
            let mut expected = prepared(before, &before_context, &mut Retained::new())?;
            let actual = prepared(observed, &observed_context, &mut retained)?;
            retain_terminal_paragraph(&mut expected, &actual, &observed_context)?;
            if canonical(&expected, &before_context)? != canonical(&actual, &observed_context)? {
                return Err(changed(format!("author content in {owner}")));
            }
            let mut authored = if let Some(flow) = source
                .page_flows
                .iter()
                .find(|flow| opc::part_name_key(&flow.part_name).is_ok_and(|key| key == owner))
            {
                let xml = original.parts[&owner]
                    .xml
                    .as_deref()
                    .ok_or_else(|| changed("original flow XML"))?;
                let restored = document_watermark_page_flow::restore(xml, flow)?
                    .ok_or_else(|| changed("recorded projection proof"))?;
                native::parse(&restored)?
            } else {
                before.clone()
            };
            let ids = source
                .projections
                .iter()
                .filter(|projection| {
                    opc::part_name_key(&projection.part_name).is_ok_and(|key| key == owner)
                })
                .map(|projection| projection.drawing_id.as_str())
                .collect::<BTreeSet<_>>();
            remove_drawings(&mut authored, &ids);
            fields::prepare(&mut authored, &mut Retained::new())?;
            mapping.rebase(&mut authored, &original, &current, &owner, observed_owner)?;
            fields::emit(&mut authored, &mut retained)?;
            retain_terminal_paragraph(&mut authored, observed, &observed_context)?;
            retain_namespaces(&mut authored, observed);
            authored.validate_fragment()?;
            result.insert(observed_owner.clone(), authored.render().into_bytes());
        }
    }
    Ok(result)
}

#[cfg(test)]
mod diagnostics {
    use super::*;

    #[test]
    #[ignore = "requires native package fixture"]
    fn inspect_projection_parts() {
        let path = std::env::var("OFFICE_DOCS_PACKAGE_DIAGNOSTIC").expect("fixture path");
        let input: serde_json::Value =
            serde_json::from_str(&std::fs::read_to_string(&path).expect("fixture bytes"))
                .expect("fixture JSON");
        let proof: PackageProof = serde_json::from_value(input["proof"].clone()).expect("proof");
        let parts: Vec<Part> = serde_json::from_value(input["parts"].clone()).expect("parts");
        let source = Source::from_xml(
            proof
                .parts
                .iter()
                .find(|part| part.part_name == proof.source_part)
                .expect("source part")
                .xml
                .as_deref()
                .expect("source XML"),
        )
        .expect("source");
        let inverse = invert_projection(&proof, &parts, "word/document.xml", &source);
        eprintln!(
            "inverse result: {:?}",
            inverse
                .as_ref()
                .map(|parts| parts.keys().collect::<Vec<_>>())
        );
        let original = Package::new(&proof.parts, &proof.main_part).expect("original");
        let current = Package::new(&parts, "word/document.xml").expect("current");
        let mapping = Mapping::new(&original, &current).expect("mapping");
        let styles = current
            .styles
            .with_original_ids(&original.styles)
            .expect("current styles");
        let mut output = serde_json::Map::new();
        for (owner, observed_owners) in &mapping.owners {
            for observed_owner in observed_owners {
                if !original.xml.get(owner).is_some_and(|node| {
                    ["document", "hdr", "ftr", "footnotes", "endnotes"]
                        .contains(&node.name.as_str())
                }) {
                    continue;
                }
                let before_relations = mapping
                    .tokens(&original, owner, true)
                    .expect("original relations");
                let observed_relations = mapping
                    .tokens(&current, observed_owner, false)
                    .expect("current relations");
                let before_context = Context {
                    relationships: &before_relations,
                    notes: &original.notes,
                    styles: &styles,
                    page_borders: true,
                };
                let observed_context = Context {
                    relationships: &observed_relations,
                    notes: &current.notes,
                    styles: &current.styles,
                    page_borders: true,
                };
                for (name, node, context) in [
                    (
                        format!("source/{owner}"),
                        &original.xml[owner],
                        &before_context,
                    ),
                    (
                        format!("word/{owner}"),
                        &current.xml[observed_owner],
                        &observed_context,
                    ),
                ] {
                    let prepared = prepared(node, context, &mut Retained::new()).expect("prepared");
                    output.insert(format!("{name}/xml"), serde_json::json!(prepared.render()));
                    output.insert(
                        name,
                        serde_json::json!(canonical(&prepared, context).expect("canonical")),
                    );
                }
            }
        }
        std::fs::write(
            format!("{path}.inverse.json"),
            serde_json::to_vec_pretty(&output).expect("serialized dump"),
        )
        .expect("diagnostic output");
    }
}
