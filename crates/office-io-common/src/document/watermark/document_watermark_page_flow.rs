//! Reversible native page-flow projections. A complete current-part proof is
//! required before replacing even one retained paragraph or section fragment.
use crate::conditional_format_xml::{self as native, Content, Element};
use crate::document_custom_xml as opc;
use serde::{Deserialize, Serialize};
use std::collections::{BTreeMap, BTreeSet};

pub const MAX_FLOW_BYTES: usize = 16 * 1024 * 1024;
pub const MAX_FLOW_PATCHES: usize = 4096;
/// Conditional native page fields also have complete header-part proofs.
pub const MAX_FLOW_PARTS: usize = 4096;
/// Real bound stores own data, property and relationship parts. Eight fixed
/// dependencies cannot represent the existing 256-store custom XML contract.
pub const MAX_FLOW_DEPENDENCIES: usize = 4096;
const XMLNS: &str = "http://www.w3.org/2000/xmlns/";

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Replacement {
    /// Resolved child indices, including the child to replace. Each recorded
    /// range belongs to the final projected tree, before inverse application.
    pub path: Vec<u32>,
    pub projected_count: u32,
    /// None identifies a derived child that must disappear on verified reopen.
    pub original_xml: Option<String>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PageFlow {
    pub part_name: String,
    pub original_signature: String,
    pub projected_signature: String,
    pub replacements: Vec<Replacement>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub derived_links: Vec<DerivedLink>,
    /// Blank sections own disposable drawings that disappear with the section;
    /// verified author restoration therefore consumes these proofs first.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub derived_drawing_ids: Vec<String>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DerivedLink {
    pub relationship_id: String,
    pub part_name: String,
    pub kind: String,
    pub relationship_signature: String,
    pub part_signature: String,
}
fn invalid(detail: &str) -> String {
    format!("DOCX_WATERMARK_PAGE_FLOW_INVALID: {detail}")
}
fn signature_value(value: &str) -> bool {
    value.len() == 16
        && value
            .bytes()
            .all(|byte| byte.is_ascii_digit() || (b'a'..=b'f').contains(&byte))
}

pub fn validate(flows: &[PageFlow], dependencies: &BTreeMap<String, String>) -> Result<(), String> {
    if flows.len() > MAX_FLOW_PARTS || dependencies.len() > MAX_FLOW_DEPENDENCIES {
        return Err(invalid("part/dependency budget"));
    }
    let mut parts = BTreeSet::new();
    let mut bytes = 0usize;
    let mut patches = 0usize;
    for flow in flows {
        opc::canonical_part_name(&flow.part_name)?;
        if !parts.insert(opc::part_name_key(&flow.part_name)?)
            || !signature_value(&flow.original_signature)
            || !signature_value(&flow.projected_signature)
            || flow.replacements.is_empty()
        {
            return Err(invalid("part identity/proof"));
        }
        let mut paths = BTreeSet::new();
        let mut ranges = BTreeMap::<Vec<u32>, Vec<(u32, u32)>>::new();
        for replacement in &flow.replacements {
            patches = patches
                .checked_add(1)
                .filter(|count| *count <= MAX_FLOW_PATCHES)
                .ok_or_else(|| invalid("replacement budget"))?;
            if replacement.path.is_empty()
                || replacement.path.len() > 128
                || replacement.path.iter().any(|index| *index >= 262_144)
                || replacement.projected_count == 0
                || replacement.projected_count as usize > MAX_FLOW_PATCHES
                || !paths.insert(replacement.path.clone())
            {
                return Err(invalid("replacement address"));
            }
            let (start, parent) = replacement
                .path
                .split_last()
                .ok_or_else(|| invalid("replacement address"))?;
            let end = start
                .checked_add(replacement.projected_count)
                .filter(|end| *end <= 262_144)
                .ok_or_else(|| invalid("replacement range"))?;
            ranges
                .entry(parent.to_vec())
                .or_default()
                .push((*start, end));
            if let Some(xml) = &replacement.original_xml {
                bytes = bytes
                    .checked_add(xml.len())
                    .filter(|bytes| *bytes <= MAX_FLOW_BYTES)
                    .ok_or_else(|| invalid("retained XML budget"))?;
                // This is Office content, not an unchecked XML string payload.
                let root = native::parse(xml)?;
                let note_fragment = matches!(
                    (flow.part_name.as_str(), root.name.as_str()),
                    ("word/footnotes.xml", "footnote") | ("word/endnotes.xml", "endnote")
                );
                let settings_fragment =
                    flow.part_name == "word/settings.xml" && root.name == "compat";
                if note_fragment
                    && (root
                        .attribute_ns(crate::document_watermark::WORD_NS, "id")
                        .and_then(|id| id.parse::<i64>().ok())
                        .is_none_or(|id| {
                            id.unsigned_abs() > crate::document_note_source::NOTE_SAFE_INTEGER
                        })
                        || root
                            .attribute_ns(crate::document_watermark::WORD_NS, "type")
                            .is_some_and(|kind| {
                                ![
                                    "normal",
                                    "separator",
                                    "continuationSeparator",
                                    "continuationNotice",
                                ]
                                .contains(&kind)
                            }))
                {
                    return Err(invalid("retained note fragment identity/type"));
                }
                if root.namespace != crate::document_watermark::WORD_NS
                    || !note_fragment
                        && !settings_fragment
                        && !["p", "tbl", "sdt", "sectPr", "style", "body"]
                            .contains(&root.name.as_str())
                {
                    return Err(invalid("retained fragment kind"));
                }
            }
        }
        for intervals in ranges.values_mut() {
            intervals.sort_unstable();
            if intervals.windows(2).any(|pair| pair[0].1 > pair[1].0) {
                return Err(invalid("overlapping replacement siblings"));
            }
        }
        for path in &paths {
            for depth in 0..path.len().saturating_sub(1) {
                let Some(intervals) = ranges.get(&path[..depth]) else {
                    continue;
                };
                let at = intervals.partition_point(|(start, _)| *start <= path[depth]);
                if at > 0 && intervals[at - 1].1 > path[depth] {
                    return Err(invalid("overlapping replacement owners"));
                }
            }
        }
        if flow.derived_links.len() > 2 || flow.derived_drawing_ids.len() > MAX_FLOW_PATCHES {
            return Err(invalid("derived object budget"));
        }
        let mut links = BTreeSet::new();
        let mut drawings = BTreeSet::new();
        for link in &flow.derived_links {
            opc::canonical_part_name(&link.part_name)?;
            if !["header", "footer"].contains(&link.kind.as_str())
                || !signature_value(&link.relationship_signature)
                || !signature_value(&link.part_signature)
                || link.relationship_id.is_empty()
                || link.relationship_id.len() > 512
                || !links.insert(&link.relationship_id)
            {
                return Err(invalid("derived story link"));
            }
        }
        if flow
            .derived_drawing_ids
            .iter()
            .any(|id| id.is_empty() || id.len() > 512 || !drawings.insert(id))
        {
            return Err(invalid("derived drawing identity"));
        }
    }
    for (part, proof) in dependencies {
        opc::canonical_part_name(part)?;
        if !signature_value(proof) || parts.contains(&opc::part_name_key(part)?) {
            return Err(invalid("dependency identity"));
        }
    }
    Ok(())
}

/// Includes mixed-content order, comments and processing instructions. Prefix
/// spelling and redundant namespace declarations do not make a fresh part stale.
pub fn signature(root: &Element) -> String {
    fn feed(hash: &mut u64, bytes: &[u8]) {
        for byte in (bytes.len() as u64).to_le_bytes().iter().chain(bytes) {
            *hash ^= u64::from(*byte);
            *hash = hash.wrapping_mul(0x100000001b3);
        }
    }
    fn visit(node: &Element, hash: &mut u64) {
        feed(hash, b"element");
        feed(hash, node.namespace.as_bytes());
        feed(hash, node.name.as_bytes());
        let mut attributes = node
            .attrs
            .iter()
            .filter(|(name, _)| name.as_str() != "xmlns" && !name.starts_with("xmlns:"))
            .map(|(name, value)| {
                (
                    (
                        node.attribute_namespaces
                            .get(name)
                            .map(String::as_str)
                            .unwrap_or(""),
                        name.rsplit(':').next().unwrap_or(name),
                    ),
                    value.as_str(),
                )
            })
            .collect::<Vec<_>>();
        attributes.sort_unstable();
        for ((namespace, name), value) in attributes {
            feed(hash, namespace.as_bytes());
            feed(hash, name.as_bytes());
            feed(hash, value.as_bytes());
        }
        for content in &node.content {
            match content {
                Content::Child(index) => {
                    if let Some(child) = node.children.get(*index) {
                        visit(child, hash);
                    }
                }
                Content::Text(text) => {
                    feed(hash, b"text");
                    feed(hash, text.as_bytes());
                }
                Content::Comment(text) => {
                    feed(hash, b"comment");
                    feed(hash, text.as_bytes());
                }
                Content::Instruction(text) => {
                    feed(hash, b"instruction");
                    feed(hash, text.as_bytes());
                }
            }
        }
        feed(hash, b"end");
    }
    let mut hash = 0xcbf29ce484222325u64;
    visit(root, &mut hash);
    format!("{hash:016x}")
}

pub fn fragment(root: &Element, path: &[u32]) -> Result<String, String> {
    let mut node = root;
    let mut bindings = BTreeMap::new();
    for index in std::iter::once(None).chain(path.iter().map(|index| Some(*index))) {
        if let Some(index) = index {
            node = node
                .children
                .get(index as usize)
                .ok_or_else(|| invalid("fragment address"))?;
        }
        for (name, value) in &node.attrs {
            if name == "xmlns" || name.starts_with("xmlns:") {
                bindings.insert(name.clone(), value.clone());
            }
        }
    }
    let mut detached = node.clone();
    for (name, value) in bindings {
        if !detached.attrs.contains_key(&name) {
            detached.set_attr_ns(XMLNS, &name, value);
        }
    }
    Ok(detached.render())
}

/// Rebuilds child/content indices together and retains unrelated mixed content.
pub fn splice(
    parent: &mut Element,
    start: usize,
    count: usize,
    replacements: Vec<Element>,
) -> Result<(), String> {
    let end = start
        .checked_add(count)
        .filter(|end| *end <= parent.children.len())
        .ok_or_else(|| invalid("replacement range"))?;
    let children = std::mem::take(&mut parent.children);
    let contents = std::mem::take(&mut parent.content);
    let mut replacement = Some(replacements);
    let mut inserted = false;
    for content in contents {
        if count == 0 && !inserted && matches!(&content, Content::Child(index) if *index >= start) {
            for child in replacement.take().unwrap_or_default() {
                parent.push(child);
            }
            inserted = true;
        }
        match content {
            Content::Child(index) if index >= start && index < end => {
                if !inserted {
                    for child in replacement.take().unwrap_or_default() {
                        parent.push(child);
                    }
                    inserted = true;
                }
            }
            Content::Child(index) => {
                if let Some(child) = children.get(index) {
                    parent.push(child.clone());
                } else {
                    return Err(invalid("mixed-content child address"));
                }
            }
            item => parent.content.push(item),
        }
    }
    if !inserted {
        if count != 0 || start != children.len() {
            return Err(invalid("replacement content address"));
        }
        for child in replacement.take().unwrap_or_default() {
            parent.push(child);
        }
    }
    Ok(())
}
pub fn owner_mut<'a>(root: &'a mut Element, path: &[u32]) -> Result<&'a mut Element, String> {
    let mut owner = root;
    for index in path {
        owner = owner
            .children
            .get_mut(*index as usize)
            .ok_or_else(|| invalid("replacement owner"))?;
    }
    Ok(owner)
}
pub fn restore(xml: &str, flow: &PageFlow) -> Result<Option<String>, String> {
    validate(std::slice::from_ref(flow), &BTreeMap::new())?;
    let mut root = native::parse(xml)?;
    if signature(&root) != flow.projected_signature {
        return Ok(None);
    }
    let mut replacements = flow.replacements.iter().collect::<Vec<_>>();
    replacements.sort_by(|left, right| right.path.cmp(&left.path));
    for replacement in replacements {
        let (index, path) = replacement
            .path
            .split_last()
            .ok_or_else(|| invalid("empty replacement address"))?;
        let elements = replacement
            .original_xml
            .as_ref()
            .map(|xml| native::parse(xml))
            .transpose()?
            .into_iter()
            .collect();
        splice(
            owner_mut(&mut root, path)?,
            *index as usize,
            replacement.projected_count as usize,
            elements,
        )?;
    }
    if signature(&root) != flow.original_signature {
        return Err(invalid(
            "inverse does not reproduce its original native part",
        ));
    }
    Ok(Some(root.render()))
}

#[cfg(test)]
mod tests {
    use super::*;
    const WORD: &str = crate::document_watermark::WORD_NS;
    #[test]
    fn native_fragments_are_inverse_only_while_every_current_part_token_is_fresh() {
        let original = format!(
            "<w:document xmlns:w=\"{WORD}\"><w:body><w:p><w:r><w:t>ab</w:t></w:r></w:p></w:body></w:document>"
        );
        let mut tree = native::parse(&original).unwrap();
        let before = signature(&tree);
        let xml = fragment(&tree, &[0, 0]).unwrap();
        let first = native::parse(&format!(
            "<w:p xmlns:w=\"{WORD}\"><w:r><w:t>a</w:t></w:r></w:p>"
        ))
        .unwrap();
        let second = native::parse(&format!("<w:p xmlns:w=\"{WORD}\"><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>b</w:t></w:r></w:p>")).unwrap();
        splice(&mut tree.children[0], 0, 1, vec![first, second]).unwrap();
        let flow = PageFlow {
            part_name: "word/document.xml".into(),
            original_signature: before.clone(),
            projected_signature: signature(&tree),
            replacements: vec![Replacement {
                path: vec![0, 0],
                projected_count: 2,
                original_xml: Some(xml),
            }],
            derived_links: Vec::new(),
            derived_drawing_ids: Vec::new(),
        };
        validate(std::slice::from_ref(&flow), &BTreeMap::new()).unwrap();
        let projected = tree.render();
        let restored = restore(&projected, &flow).unwrap().unwrap();
        assert_eq!(signature(&native::parse(&restored).unwrap()), before);
        assert!(
            restore(&projected.replace(">b<", ">native edit<"), &flow)
                .unwrap()
                .is_none()
        );
        assert!(
            restore(
                &projected.replace("</w:body>", "<!--external edit--></w:body>"),
                &flow
            )
            .unwrap()
            .is_none()
        );
    }
    #[test]
    fn derived_styles_are_removed_without_touching_unrelated_extension_content() {
        let original = format!(
            "<w:styles xmlns:w=\"{WORD}\"><!--retained--><w:style w:styleId=\"Normal\"/></w:styles>"
        );
        let mut tree = native::parse(&original).unwrap();
        let before = signature(&tree);
        tree.push(
            native::parse(&format!(
                "<w:style xmlns:w=\"{WORD}\" w:styleId=\"Continuation\"/>"
            ))
            .unwrap(),
        );
        let flow = PageFlow {
            part_name: "word/styles.xml".into(),
            original_signature: before.clone(),
            projected_signature: signature(&tree),
            replacements: vec![Replacement {
                path: vec![1],
                projected_count: 1,
                original_xml: None,
            }],
            derived_links: Vec::new(),
            derived_drawing_ids: Vec::new(),
        };
        assert_eq!(
            signature(&native::parse(&restore(&tree.render(), &flow).unwrap().unwrap()).unwrap()),
            before
        );
    }
    #[test]
    fn prefix_rebinding_and_mixed_content_order_have_expanded_proofs() {
        let first = native::parse(&format!(
            "<w:p xmlns:w=\"{WORD}\"><w:r><w:t>x</w:t></w:r><!--c--></w:p>"
        ))
        .unwrap();
        let second = native::parse(&format!(
            "<p:p xmlns:p=\"{WORD}\"><p:r><p:t>x</p:t></p:r><!--c--></p:p>"
        ))
        .unwrap();
        assert_eq!(signature(&first), signature(&second));
        let changed = native::parse(&format!(
            "<w:p xmlns:w=\"{WORD}\"><!--c--><w:r><w:t>x</w:t></w:r></w:p>"
        ))
        .unwrap();
        assert_ne!(signature(&first), signature(&changed));
    }
    #[test]
    fn complete_projected_sibling_ranges_and_nested_owners_cannot_overlap() {
        let prototype = PageFlow {
            part_name: "word/document.xml".into(),
            original_signature: "0000000000000000".into(),
            projected_signature: "0000000000000001".into(),
            replacements: Vec::new(),
            derived_links: Vec::new(),
            derived_drawing_ids: Vec::new(),
        };
        for path in [vec![0, 2], vec![0, 2, 0]] {
            let mut flow = prototype.clone();
            flow.replacements = vec![
                Replacement {
                    path: vec![0, 1],
                    projected_count: 2,
                    original_xml: None,
                },
                Replacement {
                    path,
                    projected_count: 1,
                    original_xml: None,
                },
            ];
            assert!(
                validate(&[flow], &BTreeMap::new())
                    .unwrap_err()
                    .contains("overlapping")
            );
        }
        let mut adjacent = prototype;
        adjacent.replacements = vec![
            Replacement {
                path: vec![0, 1],
                projected_count: 2,
                original_xml: None,
            },
            Replacement {
                path: vec![0, 3, 0],
                projected_count: 1,
                original_xml: None,
            },
        ];
        validate(&[adjacent], &BTreeMap::new()).unwrap();
    }
    #[test]
    fn complete_note_fragments_keep_part_type_identity_and_freshness_guards() {
        for (part, kind) in [
            ("word/footnotes.xml", "footnote"),
            ("word/endnotes.xml", "endnote"),
        ] {
            let original = format!(
                "<w:{kind}s xmlns:w=\"{WORD}\"><w:{kind} w:id=\"1\"><w:p><w:r><w:t>Author</w:t></w:r></w:p></w:{kind}></w:{kind}s>"
            );
            let mut root = native::parse(&original).unwrap();
            let before = signature(&root);
            let fragment = fragment(&root, &[0]).unwrap();
            root.children[0].push(
                native::parse(&format!(
                    "<w:p xmlns:w=\"{WORD}\"><w:r><w:t>Projected separator</w:t></w:r></w:p>"
                ))
                .unwrap(),
            );
            let proof = PageFlow {
                part_name: part.into(),
                original_signature: before,
                projected_signature: signature(&root),
                replacements: vec![Replacement {
                    path: vec![0],
                    projected_count: 1,
                    original_xml: Some(fragment),
                }],
                derived_links: Vec::new(),
                derived_drawing_ids: Vec::new(),
            };
            assert_eq!(
                signature(
                    &native::parse(&restore(&root.render(), &proof).unwrap().unwrap()).unwrap()
                ),
                proof.original_signature
            );
            assert!(
                restore(
                    &root.render().replace("Author", "Office author edit"),
                    &proof
                )
                .unwrap()
                .is_none()
            );
            let mut foreign = proof.clone();
            foreign.part_name = "word/document.xml".into();
            assert!(
                validate(&[foreign], &BTreeMap::new())
                    .unwrap_err()
                    .contains("fragment kind")
            );
            let mut missing = proof.clone();
            missing.replacements[0].original_xml =
                Some(format!("<w:{kind} xmlns:w=\"{WORD}\"><w:p/></w:{kind}>"));
            assert!(
                validate(&[missing], &BTreeMap::new())
                    .unwrap_err()
                    .contains("identity/type")
            );
            let mut unsupported = proof.clone();
            unsupported.replacements[0].original_xml = Some(format!(
                "<w:{kind} xmlns:w=\"{WORD}\" w:id=\"1\" w:type=\"foreign\"><w:p/></w:{kind}>"
            ));
            assert!(
                validate(&[unsupported], &BTreeMap::new())
                    .unwrap_err()
                    .contains("identity/type")
            );
        }
    }
}
