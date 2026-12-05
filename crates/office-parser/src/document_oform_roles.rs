//! ONLYOFFICE DOCXF/OFORM field ownership, separate from the acting identity.
//!
//! Wire reference: web-comp 99dbe255, sdk-all.js:17306?17307, 17351?17373,
//! 18864 and 19009?19013; x2t 17bd0351, Sdt.cpp:678?681 and 718?721,
//! BinaryReaderD.cpp:10055?10070 and 10513?10534. The XML and relationship
//! semantics are reimplemented here using the project's bounded OPC readers.

use std::{collections::{BTreeMap, BTreeSet}, io::Cursor};

use office_io_common::{
    chart_xml::{self, Node}, document_content_controls::word,
    document_custom_xml as opc, document_drawing_package as native,
};
use serde_json::{Value, json};
use zip::ZipArchive;

use crate::document_custom_xml::{ContentTypes, PackageNames, bytes, related};

const MAIN: &str = "https://schemas.onlyoffice.com/relationships/oform-main";
const MASTER: &str = "https://schemas.onlyoffice.com/relationships/oform-fieldMaster";
const USER: &str = "https://schemas.onlyoffice.com/relationships/oform-userMaster";
const MAIN_PATH: &str = "oform/main.xml";
const MAX_XML: usize = 2 * 1024 * 1024;

#[derive(Default)]
pub(super) struct Roles {
    pub source: Option<Value>,
    allowed: BTreeMap<String, String>,
}

fn rid(node: &Node) -> Option<&str> {
    let ordinary = node.attribute_ns(native::REL_NS, "id");
    let strict = node.attribute_ns(native::STRICT_REL_NS, "id");
    match (ordinary, strict) {
        (Some(id), None) | (None, Some(id)) if !id.is_empty() => Some(id),
        _ => None,
    }
}

fn children<'a>(node: &'a Node, name: &'a str) -> impl Iterator<Item = &'a Node> {
    node.children.iter().filter(move |child| child.name == name && child.namespace.is_none())
}

fn unique<'a>(mut items: impl Iterator<Item = &'a Node>) -> Option<&'a Node> {
    let node = items.next()?;
    items.next().is_none().then_some(node)
}

fn node(part: &native::Part) -> Option<Node> {
    let bytes = native::decode(&part.data_base64).ok()?;
    let (xml, _, _) = opc::decode_xml_text(&bytes, MAX_XML).ok()?;
    chart_xml::parse(&xml).ok()
}

fn named_relation(owner: &str, relationships: &[native::Relationship], id: &str, kind: &str) -> Option<String> {
    let relationship = relationships.iter().find(|item| item.id == id)?;
    (!relationship.external && relationship.kind == kind).then_some(())?;
    let target = opc::resolve_target(owner, &relationship.target).ok()?;
    opc::part_name_key(&target).ok()
}

fn on_off(value: &str) -> Option<bool> {
    match value {
        "1" | "true" => Some(true),
        "0" | "false" => Some(false),
        _ => None,
    }
}

fn user_role(part: &native::Part) -> Option<String> {
    let user = node(part)?;
    if user.name != "user" || user.namespace.is_some() { return None; }
    let role = unique(children(&user, "role"))?;
    (!role.text.trim().is_empty() && role.text.len() <= 1024 && role.children.is_empty()
        && !role.text.chars().any(char::is_control)).then(|| role.text.clone())
}

fn approved_roles(package: &native::Package) -> Option<BTreeMap<String, String>> {
    let mut parts = BTreeMap::new();
    for part in &package.parts { parts.insert(opc::part_name_key(&part.part_name).ok()?, part); }
    let mut role_names = BTreeMap::<String, (&str, String)>::new();
    for (key, part) in &parts {
        if !key.starts_with("oform/usermasters/") { continue; }
        if let Some(role) = user_role(part) {
            let entry = role_names.entry(role).or_insert((key, String::new()));
            if entry.0 != key { entry.1 = "ambiguous".into(); }
        }
    }
    let roles_by_part = role_names.iter().filter(|(_, (_, conflict))| conflict.is_empty())
        .map(|(role, (part, _))| (*part, role.as_str())).collect::<BTreeMap<_, _>>();
    let mut field_roles = BTreeMap::<String, &str>::new();
    for (key, part) in &parts {
        if !key.starts_with("oform/fieldmasters/") { continue; }
        let Some(field) = node(part).filter(|node| node.namespace.is_none()
            && matches!(node.name.as_str(), "fieldMaster" | "field")) else { continue; };
        let Some(user) = unique(children(&field, "users")).and_then(|users| unique(children(users, "user"))) else { continue; };
        let Some(key_user) = rid(user).and_then(|id| named_relation(&part.part_name, &part.relationships, id, USER)) else { continue; };
        if let Some(role) = roles_by_part.get(key_user.as_str()) { field_roles.insert(key.clone(), *role); }
    }
    let mut main_links = package.relationships.iter().filter(|relationship| relationship.kind == MAIN);
    let lanes = if let Some(main) = main_links.next() {
        if main_links.next().is_some() { return None; }
        let main_key = named_relation(&package.owner_part, &package.relationships, &main.id, MAIN)?;
        let main = parts.get(&main_key)?;
        let layout = node(main)?;
        if layout.name != "document" || layout.namespace.is_some() { return None; }
        let mut finals = children(&layout, "final");
        if let Some(final_state) = finals.next() {
            if finals.next().is_some() || on_off(&final_state.text)? { return None; }
        }
        let mut groups = Vec::new();
        let mut names = BTreeSet::new();
        for group in children(&layout, "fieldGroup") {
            let weight = group.attribute_ns("", "weight")?.parse::<i32>().ok()?;
            let filled = match group.attribute_ns("", "filled") { Some(value) => on_off(value)?, None => false };
            let mut group_roles = BTreeSet::new();
            for user in children(group, "user") {
                let key = named_relation(&main.part_name, &main.relationships, rid(user)?, USER)?;
                group_roles.insert(*roles_by_part.get(key.as_str())?);
            }
            for field in children(group, "field") {
                let key = named_relation(&main.part_name, &main.relationships, rid(field)?, MASTER)?;
                group_roles.insert(*field_roles.get(&key)?);
            }
            if group_roles.len() != 1 { return None; }
            let role = group_roles.into_iter().next()?;
            if !names.insert(role) { return None; }
            groups.push((role, weight, filled));
        }
        groups
    } else { Vec::new() };
    let first_weight = lanes.iter().filter(|(_, _, filled)| !*filled).map(|(_, weight, _)| *weight).min();
    let eligible = |role: &str| lanes.is_empty() || lanes.iter().any(|(name, weight, filled)|
        *name == role && !*filled && Some(*weight) == first_weight);
    Some(package.relationships.iter().filter(|item| item.kind == MASTER).filter_map(|link| {
        let target = named_relation(&package.owner_part, &package.relationships, &link.id, MASTER)?;
        let role = field_roles.get(&target)?;
        eligible(role).then(|| (link.id.clone(), (*role).to_string()))
    }).collect())
}

pub(super) fn load(archive: &mut ZipArchive<Cursor<&[u8]>>, owner: &str) -> Result<Roles, String> {
    let names = PackageNames::read(archive)?;
    let mut roots = related(archive, &names, owner)?.unwrap_or_default().1.into_iter()
        .filter(|entry| matches!(entry.kind.as_str(), MASTER | MAIN)).map(native::Relationship::from).collect::<Vec<_>>();
    // x2t can unpack the OFORM main part without relating it from the body.
    if !roots.iter().any(|entry| entry.kind == MAIN) && bytes(archive, &names, MAIN_PATH, MAX_XML)?.is_some() {
        roots.push(native::Relationship { id: "studioOformMain".into(), kind: MAIN.into(), target: format!("/{MAIN_PATH}"), external: false });
    }
    if roots.is_empty() { return Ok(Roles::default()); }
    if roots.iter().any(|entry| entry.external) { return Err("External OFORM form relationship".into()); }
    let mime = ContentTypes::read(archive, &names)?;
    let package = native::capture_relationships(owner, roots, |name| {
        if !opc::part_name_key(name)?.starts_with("oform/") { return Err("OFORM part outside its package directory".into()); }
        let content_type = mime.for_part(name)?;
        let part = bytes(archive, &names, name, MAX_XML)?.ok_or_else(|| format!("Missing OFORM part {name}"))?;
        let links = related(archive, &names, name)?.unwrap_or_default().1.into_iter().map(native::Relationship::from).collect();
        Ok((content_type, part, links))
    })?;
    let allowed = approved_roles(&package).unwrap_or_default();
    Ok(Roles { source: Some(json!({"version": 1, "package": package})), allowed })
}

impl Roles {
    pub(super) fn invalid() -> Self {
        Self { source: Some(json!({"version": 1, "unavailable": true})), allowed: BTreeMap::new() }
    }

    pub(super) fn field_role(&self, sdt: Option<&Node>, main_story: bool) -> Option<Value> {
        let sdt = sdt?;
        let mut fields = sdt.children.iter().filter(|node| word(node, "oform"))
            .chain(sdt.children.iter().filter(|node| word(node, "formPr"))
                .flat_map(|form| form.children.iter().filter(|node| word(node, "field"))));
        let field = fields.next()?;
        let role = (main_story && fields.next().is_none()).then(|| rid(field)).flatten()
            .and_then(|id| self.allowed.get(id));
        Some(match role {
            Some(role) => json!({"role": role}),
            None => json!({"unavailable": true, "unsupportedOwner": !main_story}),
        })
    }
}
