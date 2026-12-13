//! Reattach active DrawingML controls after the ordinary shape reader has
//! decoded the other leaves. Keep only order and group frames during pruning.
use super::{DrawingBindings, Element, MC, NativeSlicerSource, attribute, boolean, control_branch,
    control_frame, drawing, is_anchor, native_groups, number, string, xdr};
use office_io_common::sheet_shape::{Matrix, MAX_SHAPES};
use serde_json::{Value, json};
use std::collections::{BTreeMap, BTreeSet, VecDeque};

enum Member {
    Control(&'static str, String),
    Group(Value, Vec<Member>),
    Ordinary,
}

pub(crate) struct ControlOrder {
    roots: Vec<Member>,
    seen: BTreeSet<u32>,
    count: usize,
    sheet: u32,
}

impl ControlOrder {
    pub(crate) fn read(root: &Element, sheet: u32) -> Option<Self> {
        let mut order = Self { roots: Vec::new(), seen: BTreeSet::new(), count: 0, sheet };
        let mut roots = Vec::new();
        let mut bindings = DrawingBindings::default();
        order.visit(root, &mut bindings, None, &mut roots)?;
        if !roots.iter().any(contains_control) { return None; }
        order.roots = roots;
        Some(order)
    }

    fn visit(&mut self, node: &Element, bindings: &mut DrawingBindings, parent: Option<&Matrix>, out: &mut Vec<Member>) -> Option<()> {
        let mark = bindings.enter(node);
        if node.is(MC, "AlternateContent") {
            if let Some(active) = control_branch(node, bindings) {
                self.visit(active, bindings, parent, out)?;
            } else { out.push(Member::Ordinary); }
        } else if xdr(node, "wsDr") || is_anchor(node) || node.is(MC, "Choice") || node.is(MC, "Fallback") {
            for child in &node.children { self.visit(child, bindings, parent, out)?; }
        } else if xdr(node, "grpSp") {
            let nv = node.children.iter().find(|n| xdr(n, "nvGrpSpPr"))?;
            let props = nv.children.iter().find(|n| xdr(n, "cNvPr"))?;
            let id = number::<u32>(props, "id").filter(|id| *id > 0)?;
            if !self.seen.insert(id) || self.seen.len() > MAX_SHAPES { return None; }
            let (mut world, mut frame) = native_groups::transform(node).ok()?;
            if let Some(parent) = parent {
                frame.matrix = native_groups::multiply(parent, &frame.matrix);
                world = native_groups::multiply(parent, &world);
            }
            frame.validate().ok()?;
            let mut members = Vec::new();
            for child in &node.children { self.visit(child, bindings, Some(&world), &mut members)?; }
            let locked = nv.children.iter().find(|n| xdr(n, "cNvGrpSpPr"))
                .and_then(|n| n.children.iter().find(|n| drawing(n, "grpSpLocks")))
                .and_then(|n| boolean(n, "noSelect")).unwrap_or(false);
            let key = format!("office-sheet-{}-group-{id}", self.sheet);
            let group = json!({"id":key,"frame":frame,"name":attribute(props,"name").unwrap_or(&key),
                "description":attribute(props,"descr").unwrap_or(""),"visible":!boolean(props,"hidden").unwrap_or(false),
                "selectable":!locked,"metadata":{"nativeGroupId":id}});
            out.push(Member::Group(group, members));
        } else if let Some((kind, control)) = control_frame(node) {
            self.count += 1;
            if self.count > super::MAX_CONTROL_PARTS { return None; }
            out.push(Member::Control(kind.record_name(), string(control, "name")?));
        } else if ["graphicFrame", "sp", "cxnSp", "pic", "contentPart"].iter().any(|tag| xdr(node, tag)) {
            out.push(Member::Ordinary);
        }
        bindings.0.truncate(mark);
        Some(())
    }

    pub(crate) fn restore(self, source: &mut NativeSlicerSource, path: &str, roots: &mut Vec<Value>, groups: &mut Vec<Value>) -> Option<()> {
        let mut staged = groups.clone();
        let mut owners = staged.iter().enumerate().map(|(index, group)| {
            Some((group["id"].as_str()?.to_owned(), index))
        }).collect::<Option<BTreeMap<_, _>>>()?;
        let mut names = BTreeMap::new();
        let next = compose(self.roots, roots.clone(), &mut staged, &mut owners, &mut names)?;
        let mut state = json!({"rootOrder":next, "groups":staged, "controlBindings":names});
        source.bind_group_controls(path, self.sheet, &mut state)?;
        *roots = std::mem::take(state["rootOrder"].as_array_mut()?);
        *groups = std::mem::take(state["groups"].as_array_mut()?);
        Some(())
    }
}

fn contains_control(member: &Member) -> bool {
    match member {
        Member::Control(..) => true,
        Member::Group(_, children) => children.iter().any(contains_control),
        Member::Ordinary => false,
    }
}

fn compose(order: Vec<Member>, previous: Vec<Value>, groups: &mut Vec<Value>, owners: &mut BTreeMap<String, usize>, names: &mut BTreeMap<String, String>) -> Option<Vec<Value>> {
    let mut old = VecDeque::from(previous);
    let mut result = Vec::with_capacity(order.len());
    for member in order {
        match member {
            Member::Control(kind, name) => {
                let key = format!("{kind}:{name}");
                if names.insert(key, name.clone()).is_some() { return None; }
                result.push(json!({"kind":kind,"id":name}));
            }
            Member::Group(mut group, children) if children.iter().any(contains_control) => {
                let id = group["id"].as_str()?.to_owned();
                let reference = json!({"kind":"group","id":id});
                if let Some(index) = owners.get(&id).copied() {
                    if old.pop_front()? != reference { return None; }
                    let prior = std::mem::take(groups[index]["members"].as_array_mut()?);
                    let updated = compose(children, prior, groups, owners, names)?;
                    groups[index]["members"] = Value::Array(updated);
                } else {
                    let members = compose(children, Vec::new(), groups, owners, names)?;
                    group["members"] = Value::Array(members);
                    owners.insert(id, groups.len());
                    groups.push(group);
                }
                result.push(reference);
            }
            _ => result.push(old.pop_front()?),
        }
    }
    old.is_empty().then_some(result)
}
