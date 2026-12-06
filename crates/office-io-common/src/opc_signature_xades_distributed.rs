//! Package-local XAdES qualifying properties and bare-name XPointer targets.
//!
//! ETSI TS 101 903 v1.3.2 and v1.4.2 sections 6.3 and 7.1.4.3.1.

use std::collections::BTreeSet;

use crate::conditional_format_xml::{self, Element};
use crate::opc_signature::{self, ArchiveReferences, XMLDSIG_NAMESPACE};
use crate::opc_signature_parts;
use crate::opc_signature_xml::{CanonicalContext, XML_NAMESPACE};

use super::XADES_NAMESPACES;

const QUALIFYING_REFERENCE_LIMIT: usize = 16;

pub(crate) struct PropertyGroup<'data> {
    pub object: &'data Element,
    pub properties: &'data Element,
    pub signatures: &'data Element,
    pub namespace: &'static str,
    pub context: CanonicalContext,
    pub part: &'data str,
    pub reference_path: Option<&'data str>,
}

struct LinkedProperties<'data> {
    object: &'data Element,
    properties: Element,
    context: CanonicalContext,
    part: String,
    reference_path: &'data str,
}

#[derive(Default)]
pub(crate) struct DistributedProperties<'data> {
    linked: Vec<LinkedProperties<'data>>,
    pub problems: Vec<String>,
}

impl<'data> DistributedProperties<'data> {
    pub(crate) fn read(signature: &'data Element, archive: Option<&ArchiveReferences<'_>>) -> Self {
        let mut found = Self::default();
        let Some(archive) = archive else {
            return found;
        };
        let signature_part = archive.signature_part();
        let Some(signature_id) = signature.attribute_ns("", "Id") else {
            return found;
        };
        let mut remaining = archive.working_budget();
        let mut seen = BTreeSet::new();
        let mut owner = None;
        for object in signature
            .children
            .iter()
            .filter(|object| object.is(XMLDSIG_NAMESPACE, "Object"))
        {
            let qualifying = object.children.iter().filter(|node| {
                XADES_NAMESPACES.contains(&node.namespace.as_str())
                    && matches!(
                        node.name.as_str(),
                        "QualifyingProperties" | "QualifyingPropertiesReference"
                    )
            });
            for node in qualifying {
                if owner.is_some_and(|prior| !std::ptr::eq(prior, object)) {
                    found.problems.push(invalid(
                        "distributed qualifying properties have incompatible ds:Object owners",
                    ));
                    break;
                }
                owner = Some(object);
                if node.name != "QualifyingPropertiesReference" {
                    continue;
                }
                if seen.len() >= QUALIFYING_REFERENCE_LIMIT {
                    found.problems.push(
                        "SIGNATURE_TIMESTAMP_BUDGET: too many qualifying properties references"
                            .into(),
                    );
                    return found;
                }
                let result = (|| {
                    if !node.children.is_empty()
                        || !node.text.trim().is_empty()
                        || node.attribute_ns(XML_NAMESPACE, "base").is_some()
                    {
                        return Err(unsupported(
                            "qualifying properties reference transforms or XML base",
                        ));
                    }
                    let (path, id) =
                        bare_pointer(opc_signature_parts::required_attribute(node, "URI")?)?;
                    if path.is_empty() {
                        return Err(invalid(
                            "qualifying properties reference is missing its package part",
                        ));
                    }
                    let part = opc_part(signature_part, path)?;
                    if part == signature_part || !seen.insert((part.clone(), id)) {
                        return Err(invalid(
                            "duplicate or self-referencing qualifying properties",
                        ));
                    }
                    let source = archive.xml_part(&part)?;
                    remaining = remaining.checked_sub(source.len())
                        .ok_or("SIGNATURE_TIMESTAMP_BUDGET: distributed properties exceed the parsing budget")?;
                    let root = conditional_format_xml::parse(source)?;
                    let ids = opc_signature::id_nodes(&root)?;
                    let (properties, context) = ids
                        .get(id)
                        .ok_or_else(|| invalid("qualifying properties identifier is missing"))?;
                    let target = opc_signature_parts::required_attribute(properties, "Target")?;
                    let (target_path, target_id) = bare_pointer(target)?;
                    if properties.name != "QualifyingProperties"
                        || !XADES_NAMESPACES.contains(&properties.namespace.as_str())
                        || target_path.is_empty()
                        || target_id != signature_id
                        || opc_part(&part, target_path)? != signature_part
                    {
                        return Err(invalid("distributed properties target another signature"));
                    }
                    Ok(LinkedProperties {
                        object,
                        properties: (*properties).clone(),
                        context: context.clone(),
                        part,
                        reference_path: path,
                    })
                })();
                match result {
                    Ok(linked) => found.linked.push(linked),
                    Err(error) => found.problems.push(error),
                }
            }
        }
        found
    }

    pub(crate) fn signed_properties<'tree>(
        &'tree self,
        signature: &'tree Element,
    ) -> Result<Option<&'tree Element>, String> {
        let Some(id) = signature.attribute_ns("", "Id") else {
            return Ok(None);
        };
        let target = format!("#{id}");
        let direct = signature.children.iter()
            .filter(|object| object.is(XMLDSIG_NAMESPACE, "Object"))
            .flat_map(|object| &object.children)
            .filter(|properties| properties.name == "QualifyingProperties"
                && XADES_NAMESPACES.contains(&properties.namespace.as_str())
                && properties.attribute_ns("", "Target") == Some(target.as_str()));
        let linked = self.linked.iter().map(|link| &link.properties);
        let mut result = None;
        for properties in direct.chain(linked) {
            if let Some(signed) = opc_signature::optional_child(properties, &properties.namespace, "SignedProperties")? {
                if result.replace(signed).is_some() {
                    return Err(invalid("multiple XAdES SignedProperties owners"));
                }
            }
        }
        Ok(result)
    }

    pub(crate) fn detached_signed_properties(
        &self,
        signature_part: &str,
        uri: &str,
    ) -> Result<(&Element, CanonicalContext), String> {
        let (location, fragment) = bare_pointer(uri)?;
        let part = opc_part(signature_part, location)?;
        let mut match_node = None;
        for link in self.linked.iter().filter(|link| link.part == part) {
            let properties = &link.properties;
            if let Some(node) = opc_signature::optional_child(properties, &properties.namespace, "SignedProperties")? {
                if element_id(node) == Some(fragment) {
                    let context = link.context.descend(properties)?;
                    if match_node.replace((node, context)).is_some() {
                        return Err(invalid("duplicate detached SignedProperties reference"));
                    }
                }
            }
        }
        match_node.ok_or_else(|| invalid("SignedProperties is not linked to this signature"))
    }

    pub(crate) fn groups<'tree>(
        &'tree self,
        root: &'tree Element,
        signature_part: &'tree str,
    ) -> Result<Vec<PropertyGroup<'tree>>, String> {
        let mut groups = Vec::new();
        let Some(id) = root.attribute_ns("", "Id") else {
            return Ok(groups);
        };
        let target = format!("#{id}");
        let root_context = CanonicalContext::default().descend(root)?;
        for object in root
            .children
            .iter()
            .filter(|object| object.is(XMLDSIG_NAMESPACE, "Object"))
        {
            let context = root_context.descend(object)?;
            for properties in object.children.iter().filter(|node| {
                node.name == "QualifyingProperties"
                    && node.attribute_ns("", "Target") == Some(target.as_str())
            }) {
                append_groups(
                    &mut groups,
                    object,
                    properties,
                    &context,
                    signature_part,
                    None,
                )?;
            }
        }
        for linked in &self.linked {
            append_groups(
                &mut groups,
                linked.object,
                &linked.properties,
                &linked.context,
                &linked.part,
                Some(linked.reference_path),
            )?;
        }
        Ok(groups)
    }
}

fn append_groups<'data>(
    groups: &mut Vec<PropertyGroup<'data>>,
    object: &'data Element,
    properties: &'data Element,
    inherited: &CanonicalContext,
    part: &'data str,
    reference_path: Option<&'data str>,
) -> Result<(), String> {
    let Some(&namespace) = XADES_NAMESPACES
        .iter()
        .find(|&&ns| properties.namespace == ns)
    else {
        return Ok(());
    };
    let context = inherited.descend(properties)?;
    let Some(unsigned) =
        opc_signature::optional_child(properties, namespace, "UnsignedProperties")?
    else {
        return Ok(());
    };
    let Some(signatures) =
        opc_signature::optional_child(unsigned, namespace, "UnsignedSignatureProperties")?
    else {
        return Ok(());
    };
    groups.push(PropertyGroup {
        object,
        properties,
        signatures,
        namespace,
        context: context.descend(unsigned)?.descend(signatures)?,
        part,
        reference_path,
    });
    Ok(())
}

pub(crate) fn bare_pointer(uri: &str) -> Result<(&str, &str), String> {
    let (path, id) = uri
        .split_once('#')
        .ok_or_else(|| invalid("a bare-name XPointer is required"))?;
    if id.is_empty()
        || id.len() > 4096
        || id.chars().any(|character| {
            character.is_whitespace()
                || character.is_control()
                || matches!(character, '/' | '(' | ')' | '#' | '?' | '%')
        })
    {
        return Err(invalid("invalid bare-name XPointer"));
    }
    Ok((path, id))
}

pub(crate) fn opc_part(source: &str, path: &str) -> Result<String, String> {
    opc_signature_parts::resolve_relationship_target(source, path)
        .map_err(|_| unsupported("the referenced XML is outside the OPC package"))
}

pub(crate) fn element_id(node: &Element) -> Option<&str> {
    node.attribute_ns("", "Id")
        .or_else(|| node.attribute_ns(XML_NAMESPACE, "id"))
}

fn invalid(detail: &str) -> String {
    format!("SIGNATURE_INVALID_XADES_REFERENCE: {detail}")
}

fn unsupported(detail: &str) -> String {
    format!("SIGNATURE_UNSUPPORTED_XADES_REFERENCE: {detail}")
}
