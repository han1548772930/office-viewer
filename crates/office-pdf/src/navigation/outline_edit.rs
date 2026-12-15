//! Edit the native PDF outline graph without replacing unrelated actions.
use std::collections::{BTreeMap, BTreeSet};

use lopdf::{self, Dictionary, Document, Object, ObjectId, dictionary};
use serde::Deserialize;

use crate::document::page_tree::{self, PdfError};
use crate::navigation::destination::{self, PdfDestination};
use crate::navigation::link_write;

const AUTHORED_ID: &[u8] = b"OfficeViewerOutlineID";
const MAX_ITEMS: usize = 4_000;
const MAX_DEPTH: usize = 64;
const MAX_EDITS: usize = 8_000;
const MAX_ID_BYTES: usize = 256;
const MAX_TITLE_BYTES: usize = 16_384;
const MAX_TITLE_TOTAL: usize = 2 * 1024 * 1024;
const MAX_COPY_BYTES: usize = 8 * 1024 * 1024;

/// A newly authored target uses a page in the requested final page order.
#[derive(Debug, Clone, Copy, Deserialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
#[non_exhaustive]
pub enum PdfOutlineTarget {
    Page {
        page_index: usize,
        destination: Option<PdfDestination>,
    },
    None,
    First,
    Last,
    Previous,
    Next,
}

/// One operation in a native outline edit transaction. Indexes refer to
/// the target parent's children after detaching a moved bookmark.
#[derive(Debug, Clone, Deserialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
#[non_exhaustive]
pub enum PdfOutlineEdit {
    Add {
        id: String,
        parent_id: Option<String>,
        index: usize,
        title: String,
        page_index: Option<usize>,
        destination: Option<PdfDestination>,
        #[serde(default)]
        expanded: bool,
    },
    Update {
        id: String,
        title: Option<String>,
        target: Option<PdfOutlineTarget>,
        expanded: Option<bool>,
    },
    Move {
        id: String,
        parent_id: Option<String>,
        index: usize,
    },
    Delete {
        id: String,
    },
}

fn valid_id(id: &str) -> bool {
    !id.trim().is_empty() && id.len() <= MAX_ID_BYTES && !id.chars().any(char::is_control)
}

fn valid_authored_id(id: &str) -> bool {
    valid_id(id)
        && id
            .strip_prefix("office-outline-")
            .is_some_and(|suffix| !suffix.trim().is_empty())
}

/// An authored outline ID remains usable across native saves and reopen.
pub(crate) fn read_authored_outline_id(
    document: &Document,
    dictionary: &Dictionary,
) -> Option<String> {
    let value = dictionary.get_deref(AUTHORED_ID, document).ok()?;
    if value.as_str().ok()?.len() > MAX_ID_BYTES * 2 + 2 {
        return None;
    }
    lopdf::decode_text_string(value)
        .ok()
        .filter(|id| valid_authored_id(id))
}

fn charge(remaining: &mut usize, used: usize) -> Result<(), PdfError> {
    *remaining = remaining.checked_sub(used).ok_or(PdfError::Limit)?;
    Ok(())
}

fn validate_title(title: &str) -> Result<(), PdfError> {
    if title.trim().is_empty()
        || title
            .chars()
            .any(|ch| ch.is_control() && !matches!(ch, '\t' | '\r' | '\n'))
    {
        return Err(PdfError::Invalid("Invalid PDF bookmark title"));
    }
    let encoded = if title.is_ascii() {
        title.len()
    } else {
        2 + title.encode_utf16().count() * 2
    };
    if title.len().max(encoded) > MAX_TITLE_BYTES {
        return Err(PdfError::Limit);
    }
    Ok(())
}

fn native_title_bytes(document: &Document, dictionary: &Dictionary) -> Result<usize, PdfError> {
    let Ok(value) = dictionary.get_deref(b"Title", document) else {
        return Ok(0);
    };
    let Ok(bytes) = value.as_str() else {
        return Ok(0);
    };
    if bytes.len() > MAX_TITLE_BYTES {
        return Err(PdfError::Limit);
    }
    Ok(lopdf::decode_text_string(value).map_or(0, |value| value.len()))
}

#[derive(Clone, Copy)]
enum BookmarkTarget {
    Page(ObjectId, Option<PdfDestination>),
    Named(&'static str),
}

fn authored_target(
    target: PdfOutlineTarget,
    final_pages: &[ObjectId],
) -> Result<Option<BookmarkTarget>, PdfError> {
    match target {
        PdfOutlineTarget::Page {
            page_index,
            destination,
        } => final_pages
            .get(page_index)
            .copied()
            .map(|page| Some(BookmarkTarget::Page(page, destination)))
            .ok_or(PdfError::Invalid("Unknown PDF bookmark target page")),
        PdfOutlineTarget::None => Ok(None),
        PdfOutlineTarget::First => Ok(Some(BookmarkTarget::Named("FirstPage"))),
        PdfOutlineTarget::Last => Ok(Some(BookmarkTarget::Named("LastPage"))),
        PdfOutlineTarget::Previous => Ok(Some(BookmarkTarget::Named("PrevPage"))),
        PdfOutlineTarget::Next => Ok(Some(BookmarkTarget::Named("NextPage"))),
    }
}

fn edge<'doc>(dictionary: &'doc Dictionary, key: &[u8]) -> Option<&'doc Object> {
    dictionary
        .get(key)
        .ok()
        .filter(|value| !matches!(value, Object::Null))
}

fn structural(document: &Document, dict: &Dictionary) -> bool {
    matches!(
        dict.get_deref(b"Type", document)
            .and_then(Object::as_name)
            .ok(),
        Some(b"Catalog" | b"Pages" | b"Page")
    )
}

struct Source<'doc> {
    id: Option<ObjectId>,
    dictionary: &'doc Dictionary,
}

struct Bookmark<'doc> {
    original: Option<Source<'doc>>,
    authored_id: Option<String>,
    duplicate_authored_id: bool,
    parent: Option<usize>,
    children: Vec<usize>,
    expanded: bool,
    deleted: bool,
    title: Option<String>,
    // None preserves the existing target. Some(None) clears it.
    target: Option<Option<BookmarkTarget>>,
}

struct OutlineTree<'doc> {
    root: Option<Source<'doc>>,
    bookmarks: Vec<Bookmark<'doc>>,
    roots: Vec<usize>,
    ids: BTreeMap<String, usize>,
    active: usize,
}

impl<'doc> OutlineTree<'doc> {
    fn read(document: &'doc Document) -> Result<Self, PdfError> {
        let catalog = document.catalog()?;
        let root = edge(catalog, b"Outlines")
            .map(|value| document.dereference(value))
            .transpose()?;
        let root = match root {
            Some((_, Object::Null)) | None => None,
            Some((id, value)) => Some(Source {
                id,
                dictionary: value.as_dict()?,
            }),
        };
        if root
            .as_ref()
            .is_some_and(|root| structural(document, root.dictionary))
        {
            return Err(PdfError::Invalid("Invalid native PDF outline root"));
        }
        let mut pending = Vec::new();
        if let Some(first) = root
            .as_ref()
            .and_then(|root| edge(root.dictionary, b"First"))
        {
            pending.push((first, None, 0));
        }
        let mut visited = BTreeSet::new();
        if let Some(id) = root.as_ref().and_then(|root| root.id) {
            visited.insert(id);
        }
        let mut tree = Self {
            root,
            bookmarks: Vec::new(),
            roots: Vec::new(),
            ids: BTreeMap::new(),
            active: 0,
        };
        while let Some((value, parent, depth)) = pending.pop() {
            let (id, value) = document.dereference(value)?;
            if matches!(value, Object::Null) {
                continue;
            }
            let dictionary = value.as_dict()?;
            if id.is_some_and(|id| !visited.insert(id)) {
                return Err(PdfError::Invalid("Repeated or cyclic native PDF bookmark"));
            }
            if structural(document, dictionary) {
                return Err(PdfError::Invalid("Invalid native PDF bookmark dictionary"));
            }
            if depth >= MAX_DEPTH || tree.active == MAX_ITEMS {
                return Err(PdfError::Limit);
            }
            let index = tree.bookmarks.len();
            let native_id = || {
                id.map_or_else(
                    || format!("outline-direct-{index}"),
                    |(object, generation)| format!("outline-{object}-{generation}"),
                )
            };
            let preferred = read_authored_outline_id(document, dictionary);
            let duplicate_authored_id = preferred
                .as_ref()
                .is_some_and(|id| tree.ids.contains_key(id));
            let bookmark_id = preferred
                .filter(|_| !duplicate_authored_id)
                .unwrap_or_else(native_id);
            if tree.ids.insert(bookmark_id, index).is_some() {
                return Err(PdfError::Invalid("Repeated native PDF bookmark identity"));
            }
            let expanded = dictionary
                .get_deref(b"Count", document)
                .and_then(Object::as_i64)
                .is_ok_and(|count| count > 0);
            tree.bookmarks.push(Bookmark {
                original: Some(Source { id, dictionary }),
                authored_id: None,
                duplicate_authored_id,
                parent,
                children: Vec::new(),
                expanded,
                deleted: false,
                title: None,
                target: None,
            });
            tree.children_mut(parent).push(index);
            tree.active += 1;
            if let Some(sibling) = edge(dictionary, b"Next") {
                pending.push((sibling, parent, depth));
            }
            if let Some(child) = edge(dictionary, b"First") {
                pending.push((child, Some(index), depth + 1));
            }
        }
        Ok(tree)
    }

    fn children(&self, parent: Option<usize>) -> &[usize] {
        parent.map_or(self.roots.as_slice(), |index| {
            self.bookmarks[index].children.as_slice()
        })
    }

    fn children_mut(&mut self, parent: Option<usize>) -> &mut Vec<usize> {
        if let Some(index) = parent {
            &mut self.bookmarks[index].children
        } else {
            &mut self.roots
        }
    }

    fn active_id(&self, id: &str) -> Result<usize, PdfError> {
        if !valid_id(id) {
            return Err(PdfError::Invalid("Invalid PDF bookmark identity"));
        }
        self.ids
            .get(id)
            .copied()
            .filter(|&index| !self.bookmarks[index].deleted)
            .ok_or(PdfError::Invalid("Unknown PDF bookmark identity"))
    }

    fn parent(&self, id: Option<&str>) -> Result<Option<usize>, PdfError> {
        id.map(|id| self.active_id(id)).transpose()
    }

    fn detach(&mut self, index: usize) -> Result<(), PdfError> {
        let parent = self.bookmarks[index].parent;
        let children = self.children_mut(parent);
        let before = children
            .iter()
            .position(|&child| child == index)
            .ok_or(PdfError::Invalid("Inconsistent native PDF bookmark parent"))?;
        children.remove(before);
        Ok(())
    }

    fn edit(&mut self, edit: &PdfOutlineEdit, final_pages: &[ObjectId]) -> Result<(), PdfError> {
        match edit {
            PdfOutlineEdit::Add {
                id,
                parent_id,
                index,
                title,
                page_index,
                destination,
                expanded,
            } => {
                if !valid_authored_id(id) || self.ids.contains_key(id) {
                    return Err(PdfError::Invalid(
                        "Duplicate or invalid authored PDF bookmark identity",
                    ));
                }
                if self.active == MAX_ITEMS {
                    return Err(PdfError::Limit);
                }
                validate_title(title)?;
                if page_index.is_none() && destination.is_some() {
                    return Err(PdfError::Invalid("PDF destination requires a target page"));
                }
                let parent = self.parent(parent_id.as_deref())?;
                if *index > self.children(parent).len() {
                    return Err(PdfError::Invalid("Invalid new PDF bookmark position"));
                }
                let target = authored_target(
                    page_index.map_or(PdfOutlineTarget::None, |page_index| {
                        PdfOutlineTarget::Page {
                            page_index,
                            destination: *destination,
                        }
                    }),
                    final_pages,
                )?;
                let child = self.bookmarks.len();
                self.bookmarks.push(Bookmark {
                    original: None,
                    authored_id: Some(id.clone()),
                    duplicate_authored_id: false,
                    parent,
                    children: Vec::new(),
                    expanded: *expanded,
                    deleted: false,
                    title: Some(title.clone()),
                    target: Some(target),
                });
                self.children_mut(parent).insert(*index, child);
                self.ids.insert(id.clone(), child);
                self.active += 1;
            }
            PdfOutlineEdit::Update {
                id,
                title,
                target,
                expanded,
            } => {
                let index = self.active_id(id)?;
                let bookmark = &mut self.bookmarks[index];
                if let Some(title) = title {
                    validate_title(title)?;
                    bookmark.title = Some(title.clone());
                }
                if let Some(target) = target {
                    bookmark.target = Some(authored_target(*target, final_pages)?);
                }
                if let Some(expanded) = expanded {
                    bookmark.expanded = *expanded;
                }
            }
            PdfOutlineEdit::Move {
                id,
                parent_id,
                index,
            } => {
                let child = self.active_id(id)?;
                let parent = self.parent(parent_id.as_deref())?;
                let mut ancestor = parent;
                let mut depth = 0;
                while let Some(current) = ancestor {
                    if current == child {
                        return Err(PdfError::Invalid("Cyclic PDF bookmark move"));
                    }
                    depth += 1;
                    if depth >= MAX_DEPTH {
                        return Err(PdfError::Limit);
                    }
                    ancestor = self.bookmarks[current].parent;
                }
                let size = self.children(parent).len()
                    - usize::from(self.bookmarks[child].parent == parent);
                if *index > size {
                    return Err(PdfError::Invalid("Invalid moved PDF bookmark position"));
                }
                self.detach(child)?;
                self.children_mut(parent).insert(*index, child);
                self.bookmarks[child].parent = parent;
            }
            PdfOutlineEdit::Delete { id } => {
                let child = self.active_id(id)?;
                self.detach(child)?;
                let mut pending = vec![child];
                while let Some(index) = pending.pop() {
                    let bookmark = &mut self.bookmarks[index];
                    pending.append(&mut bookmark.children);
                    bookmark.deleted = true;
                    self.active -= 1;
                }
            }
        }
        Ok(())
    }

    fn validate(&self, document: &Document) -> Result<Vec<usize>, PdfError> {
        let mut remaining = MAX_TITLE_TOTAL;
        let mut order = Vec::new();
        let mut pending: Vec<_> = self.roots.iter().rev().map(|&index| (index, 0)).collect();
        while let Some((index, depth)) = pending.pop() {
            if depth >= MAX_DEPTH {
                return Err(PdfError::Limit);
            }
            let bookmark = &self.bookmarks[index];
            let length = if let Some(title) = &bookmark.title {
                title.len()
            } else if let Some(source) = &bookmark.original {
                native_title_bytes(document, source.dictionary)?
            } else {
                0
            };
            charge(&mut remaining, length)?;
            order.push(index);
            pending.extend(
                bookmark
                    .children
                    .iter()
                    .rev()
                    .map(|&child| (child, depth + 1)),
            );
        }
        if order.len() != self.active {
            return Err(PdfError::Invalid("Inconsistent edited PDF outline graph"));
        }
        Ok(order)
    }
}

fn allocate(maximum: &mut u32) -> Result<ObjectId, PdfError> {
    *maximum = maximum.checked_add(1).ok_or(PdfError::Limit)?;
    Ok((*maximum, 0))
}

fn copy_dictionary(
    source: Option<&Source<'_>>,
    bookmark: Option<&Bookmark<'_>>,
    budget: &mut usize,
) -> Result<Dictionary, PdfError> {
    let mut dictionary = Dictionary::new();
    let Some(source) = source else {
        return Ok(dictionary);
    };
    for (key, value) in source.dictionary.iter() {
        if matches!(
            key.as_slice(),
            b"First" | b"Last" | b"Prev" | b"Next" | b"Parent" | b"Count"
        ) || bookmark.is_some_and(|node| {
            key.as_slice() == b"Title" && node.title.is_some()
                || matches!(key.as_slice(), b"Dest" | b"A") && node.target.is_some()
                || key.as_slice() == AUTHORED_ID && node.duplicate_authored_id
        }) {
            continue;
        }
        charge(budget, key.len())?;
        link_write::charge_inline(value, budget, 0)?;
        dictionary.set(key.clone(), value.clone());
    }
    Ok(dictionary)
}

fn set_children(
    dictionary: &mut Dictionary,
    children: &[usize],
    object_ids: &[ObjectId],
    count: i64,
) {
    if let (Some(&first), Some(&last)) = (children.first(), children.last()) {
        dictionary.set("First", object_ids[first]);
        dictionary.set("Last", object_ids[last]);
        dictionary.set("Count", count);
    }
}

struct NativeOutline {
    root_id: ObjectId,
    maximum: u32,
    objects: BTreeMap<ObjectId, Object>,
}

impl NativeOutline {
    fn stage(
        document: &Document,
        tree: &OutlineTree<'_>,
        order: &[usize],
        mut maximum: u32,
    ) -> Result<Self, PdfError> {
        let root_id = tree
            .root
            .as_ref()
            .and_then(|root| root.id)
            .map_or_else(|| allocate(&mut maximum), Ok)?;
        let mut object_ids = vec![(0, 0); tree.bookmarks.len()];
        let mut visible = vec![0; tree.bookmarks.len()];
        for &index in order {
            let bookmark = &tree.bookmarks[index];
            object_ids[index] = bookmark
                .original
                .as_ref()
                .and_then(|source| source.id)
                .map_or_else(|| allocate(&mut maximum), Ok)?;
        }
        let visible_count = |children: &[usize], visible: &[i64]| {
            children
                .iter()
                .map(|&index| {
                    1 + if tree.bookmarks[index].expanded {
                        visible[index]
                    } else {
                        0
                    }
                })
                .sum::<i64>()
        };
        for &index in order.iter().rev() {
            visible[index] = visible_count(&tree.bookmarks[index].children, &visible);
        }
        let mut objects = BTreeMap::new();
        let mut budget = MAX_COPY_BYTES;
        let mut root = copy_dictionary(tree.root.as_ref(), None, &mut budget)?;
        root.set("Type", "Outlines");
        set_children(
            &mut root,
            &tree.roots,
            &object_ids,
            visible_count(&tree.roots, &visible),
        );
        objects.insert(root_id, root.into());
        for parent in std::iter::once(None).chain(order.iter().copied().map(Some)) {
            let siblings = tree.children(parent);
            for (position, &index) in siblings.iter().enumerate() {
                let bookmark = &tree.bookmarks[index];
                let mut dictionary =
                    copy_dictionary(bookmark.original.as_ref(), Some(bookmark), &mut budget)?;
                if let Some(id) = &bookmark.authored_id {
                    dictionary.set(AUTHORED_ID.to_vec(), lopdf::text_string(id));
                }
                if let Some(title) = &bookmark.title {
                    dictionary.set("Title", lopdf::text_string(title));
                }
                if let Some(Some(BookmarkTarget::Named(action))) = bookmark.target {
                    dictionary.set("A", dictionary! { "S" => "Named", "N" => action });
                }
                if let Some(Some(BookmarkTarget::Page(page, destination))) = bookmark.target {
                    dictionary.set(
                        "Dest",
                        destination::write(
                            document,
                            page,
                            destination.as_ref().unwrap_or(&PdfDestination::Fit),
                        )?,
                    );
                }
                dictionary.set("Parent", parent.map_or(root_id, |index| object_ids[index]));
                if position > 0 {
                    dictionary.set("Prev", object_ids[siblings[position - 1]]);
                }
                if let Some(&next) = siblings.get(position + 1) {
                    dictionary.set("Next", object_ids[next]);
                }
                let count = if bookmark.expanded {
                    visible[index]
                } else {
                    -visible[index]
                };
                set_children(&mut dictionary, &bookmark.children, &object_ids, count);
                objects.insert(object_ids[index], dictionary.into());
            }
        }
        Ok(Self {
            root_id,
            maximum,
            objects,
        })
    }
}

/// Write one validated outline transaction. Structural links and open counts
/// follow ONLYOFFICE x2t 17bd0351 SrcWriter/Outline.cpp and PdfEditor.cpp
/// CreateOutlines. Destination edits use final page object references.
pub(crate) fn write_outline_edits(
    document: &mut Document,
    final_pages: &[ObjectId],
    edits: &[PdfOutlineEdit],
) -> Result<(), PdfError> {
    if edits.is_empty() {
        return Ok(());
    }
    if edits.len() > MAX_EDITS {
        return Err(PdfError::Limit);
    }
    if page_tree::has_signatures(document) {
        return Err(PdfError::Signed);
    }
    let mut title_budget = MAX_TITLE_TOTAL;
    for edit in edits {
        let title = match edit {
            PdfOutlineEdit::Add { title, .. } => Some(title),
            PdfOutlineEdit::Update { title, .. } => title.as_ref(),
            _ => None,
        };
        if let Some(title) = title {
            charge(&mut title_budget, title.len())?;
        }
    }
    let mut tree = OutlineTree::read(document)?;
    for edit in edits {
        tree.edit(edit, final_pages)?;
    }
    let order = tree.validate(document)?;
    if order.is_empty() && tree.root.is_none() {
        return Ok(());
    }
    let staged = NativeOutline::stage(document, &tree, &order, document.max_id)?;
    document.catalog_mut()?.set("Outlines", staged.root_id);
    document.max_id = staged.maximum;
    document.objects.extend(staged.objects);
    Ok(())
}

#[cfg(test)]
mod tests {
    use lopdf::{self, Dictionary, Document, Object, ObjectId, dictionary};

    use super::{AUTHORED_ID, PdfOutlineEdit, PdfOutlineTarget, write_outline_edits};
    use crate::document::page_tree::{self, PdfError, PdfPageSpec};
    use crate::navigation::destination::PdfDestination;
    use crate::navigation::outline;

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const OUTPUT_BYTES: usize = 512 * 1024;

    #[test]
    fn named_actions_roundtrip_without_capturing_a_page() {
        for (target, name) in [
            (PdfOutlineTarget::First, "first"),
            (PdfOutlineTarget::Last, "last"),
            (PdfOutlineTarget::Previous, "previous"),
            (PdfOutlineTarget::Next, "next"),
        ] {
            let Fixture {
                mut document,
                pages,
                ..
            } = fixture();
            let id = "office-outline-dynamic".to_string();
            let changes = [
                PdfOutlineEdit::Add {
                    id: id.clone(),
                    parent_id: None,
                    index: 0,
                    title: "Dynamic".into(),
                    page_index: None,
                    destination: None,
                    expanded: false,
                },
                PdfOutlineEdit::Update {
                    id: id.clone(),
                    title: None,
                    target: Some(target),
                    expanded: None,
                },
            ];
            write_outline_edits(&mut document, &pages, &changes).expect("create dynamic bookmark");
            let bytes = page_tree::serialize(&mut document, OUTPUT_BYTES).expect("write actions");
            let saved = Document::load_mem(&bytes).expect("reopen actions");
            let entries = outline::read_outline(&saved, &pages).expect("read bookmarks");
            let entry = entries.iter().find(|item| item.id == id).expect("new item");
            assert_eq!(
                entry.navigation,
                Some(name),
                "action survives native reopen"
            );
            assert!(entry.source_index.is_none(), "no static page binding");
        }
    }

    #[test]
    fn authored_precise_target_survives_rename_reorder_and_native_reopen() {
        let Fixture {
            mut document,
            pages,
            child,
            ..
        } = fixture();
        let id = native_id(child);
        write_outline_edits(
            &mut document,
            &pages,
            &[PdfOutlineEdit::Update {
                id: id.clone(),
                title: None,
                expanded: None,
                target: Some(PdfOutlineTarget::Page {
                    page_index: 1,
                    destination: Some(PdfDestination::Xyz {
                        left: Some(0.25),
                        top: Some(0.75),
                        zoom: Some(2.0),
                    }),
                }),
            }],
        )
        .expect("update exact target");
        write_outline_edits(
            &mut document,
            &pages,
            &[PdfOutlineEdit::Update {
                id,
                title: Some("Renamed exact target".into()),
                expanded: None,
                target: None,
            }],
        )
        .expect("rename retains the original target data");
        let bytes =
            page_tree::serialize(&mut document, OUTPUT_BYTES).expect("serialize precise bookmark");
        let specs = [
            PdfPageSpec::new(Some(1), 200.0, 300.0, 90),
            PdfPageSpec::new(Some(0), 200.0, 300.0, 0),
        ];
        let bytes = page_tree::write_pdf(Some(&bytes), &specs, WORKING_BYTES, OUTPUT_BYTES)
            .expect("reorder without losing targets");
        let opened = Document::load_mem(&bytes).expect("reopen PDF binary");
        let final_pages =
            page_tree::source_pages(&opened, page_tree::page_root(&opened).expect("page root"))
                .expect("final pages");
        let outline = outline::read_outline(&opened, &final_pages).expect("read exact target");
        let entry = outline
            .iter()
            .find(|entry| entry.title == "Renamed exact target")
            .expect("renamed entry");
        assert_eq!(entry.source_index, Some(0));
        assert!(
            matches!(
                entry.destination,
                Some(PdfDestination::Xyz {
                    left: Some(0.25),
                    top: Some(0.75),
                    zoom: Some(2.0)
                })
            ),
            "destination coordinates and zoom survive native rewrite"
        );
    }

    fn fit(page: ObjectId) -> Vec<Object> {
        vec![Object::Reference(page), Object::from("Fit")]
    }

    struct Fixture {
        document: Document,
        pages: Vec<ObjectId>,
        child: ObjectId,
        grandchild: ObjectId,
        external: ObjectId,
        action: ObjectId,
        removed: ObjectId,
        removed_child: ObjectId,
    }

    fn native_id(id: ObjectId) -> String {
        format!("outline-{}-{}", id.0, id.1)
    }

    fn fixture() -> Fixture {
        let specs = [0, 90, 0].map(|rotation| PdfPageSpec::new(None, 200.0, 300.0, rotation));
        let source = page_tree::write_pdf(None, &specs, WORKING_BYTES, OUTPUT_BYTES)
            .expect("create source pages");
        let mut document = Document::load_mem(&source).expect("parse source pages");
        let root = page_tree::page_root(&document).expect("native page root");
        let pages = page_tree::source_pages(&document, root).expect("source page order");
        let removed_child = document
            .add_object(dictionary! { "Title" => lopdf::text_string("Deleted descendant") });
        let removed = document.add_object(dictionary! { "Title" => lopdf::text_string("Removed parent"), "First" => removed_child, "Count" => 1 });
        let action = document.add_object(dictionary! { "S" => "URI", "URI" => Object::string_literal("https://example.test"), "PrivateActionFlag" => true });
        let external = document.add_object(dictionary! {
            "Title" => lopdf::text_string("External"), "A" => action, "Next" => removed, "Count" => 1,
            "VendorBookkeeping" => lopdf::text_string("keep"),
        });
        let grandchild = document.add_object(
            dictionary! { "Title" => lopdf::text_string("Nested"), "Dest" => fit(pages[2]) },
        );
        let child = document.add_object(dictionary! {
            "Title" => lopdf::text_string("Existing child"), "Dest" => fit(pages[1]), "First" => grandchild, "Count" => -1,
        });
        let direct = dictionary! {
            "Title" => lopdf::text_string("Original direct"), "First" => child, "Next" => external, "Count" => 1,
            "Dest" => fit(pages[0]), "C" => vec![Object::Real(0.5), Object::Real(0.25), Object::Real(1.0)],
        };
        document.catalog_mut().expect("native catalog").set(
            "Outlines",
            dictionary! {
                "Type" => "Outlines", "First" => direct, "PrivateRootFlag" => true,
            },
        );
        Fixture {
            document,
            pages,
            child,
            grandchild,
            external,
            action,
            removed,
            removed_child,
        }
    }

    fn root(document: &Document) -> &Dictionary {
        document
            .catalog()
            .expect("catalog survives editing")
            .get_deref(b"Outlines", document)
            .expect("native outline root exists")
            .as_dict()
            .expect("native outline root is a dictionary")
    }

    fn reference(dictionary: &Dictionary, key: &[u8]) -> ObjectId {
        dictionary
            .get(key)
            .and_then(Object::as_reference)
            .expect("standard outline reference")
    }

    fn count(dictionary: &Dictionary) -> i64 {
        dictionary
            .get(b"Count")
            .and_then(Object::as_i64)
            .expect("native outline count")
    }

    #[test]
    fn native_outline_transaction_reopens_links_and_retains_unedited_actions() {
        let Fixture {
            mut document,
            pages,
            child,
            grandchild,
            external,
            action,
            removed,
            removed_child,
        } = fixture();
        let original_direct = "outline-direct-0".to_owned();
        let compose = [pages[2], pages[0], pages[1]];
        let edits = [
            PdfOutlineEdit::Add {
                id: "office-outline-new".into(),
                parent_id: Some(original_direct.clone()),
                index: 1,
                title: "\u{4e66}\u{7b7e}".into(),
                page_index: Some(1),
                destination: None,
                expanded: false,
            },
            PdfOutlineEdit::Move {
                id: original_direct.clone(),
                parent_id: Some(native_id(external)),
                index: 0,
            },
            PdfOutlineEdit::Update {
                id: original_direct.clone(),
                title: Some("Flow moved".into()),
                target: None,
                expanded: None,
            },
            PdfOutlineEdit::Move {
                id: "office-outline-new".into(),
                parent_id: Some(original_direct),
                index: 0,
            },
            PdfOutlineEdit::Update {
                id: native_id(child),
                title: None,
                target: Some(PdfOutlineTarget::Page {
                    page_index: 0,
                    destination: None,
                }),
                expanded: None,
            },
            PdfOutlineEdit::Delete {
                id: native_id(removed),
            },
        ];
        write_outline_edits(&mut document, &compose, &edits)
            .expect("apply final-page targets and restructure existing bookmarks");
        let page_root = page_tree::page_root(&document).expect("retained page tree");
        document
            .get_dictionary_mut(page_root)
            .expect("final page order")
            .set("Kids", compose.map(Object::Reference).to_vec());
        document.prune_objects();
        let mut bytes = Vec::new();
        document
            .save_to(&mut bytes)
            .expect("save native outline structure");
        let opened = Document::load_mem(&bytes).expect("reopen a PDF with the edited outline");
        let result = outline::read_outline(&opened, &compose)
            .expect("read inserted, moved, and retained destinations");
        let titles: Vec<_> = result
            .iter()
            .map(|entry| (entry.title.as_str(), entry.source_index))
            .collect();
        assert_eq!(
            titles,
            [
                ("External", None),
                ("Flow moved", Some(1)),
                ("\u{4e66}\u{7b7e}", Some(1)),
                ("Existing child", Some(0)),
                ("Nested", Some(0))
            ]
        );
        assert_eq!(result[2].id, "office-outline-new");
        assert_eq!(result[1].parent_id.as_deref(), Some(result[0].id.as_str()));
        assert_eq!(result[2].parent_id.as_deref(), Some(result[1].id.as_str()));
        assert_eq!(result[4].parent_id.as_deref(), Some(result[3].id.as_str()));

        let root = root(&opened);
        assert_eq!(reference(root, b"First"), external);
        assert_eq!(reference(root, b"Last"), external);
        assert_eq!(
            count(root),
            4,
            "the closed child hides its own descendant from the document count"
        );
        assert!(
            root.has(b"PrivateRootFlag"),
            "third-party outline root fields survive native editing"
        );
        let external = opened
            .get_dictionary(external)
            .expect("retained native outline object identity");
        assert_eq!(reference(external, b"A"), action);
        assert!(
            !external.has(b"Next"),
            "deletion reconnects the existing root sibling chain"
        );
        assert!(
            opened
                .get_dictionary(action)
                .expect("retained original action")
                .has(b"PrivateActionFlag")
        );
        let moved_id = reference(external, b"First");
        let moved = opened
            .get_dictionary(moved_id)
            .expect("direct input becomes a standard indirect item");
        assert!(moved.has(b"C"));
        assert_eq!(count(moved), 2);
        let added_id = reference(moved, b"First");
        let added = opened.get_dictionary(added_id).expect("added bookmark");
        assert_eq!(reference(added, b"Parent"), moved_id);
        assert_eq!(reference(added, b"Next"), child);
        let child = opened
            .get_dictionary(child)
            .expect("original child object identity");
        assert_eq!(reference(child, b"Prev"), added_id);
        assert_eq!(reference(child, b"First"), grandchild);
        assert_eq!(count(child), -1);
        assert!(
            !opened.objects.contains_key(&removed) && !opened.objects.contains_key(&removed_child),
            "the removed subtree no longer has outline references"
        );
    }

    #[test]
    fn authored_bookmark_ids_survive_preorder_after_duplicate_source_ids_are_resolved() {
        let Fixture {
            mut document,
            pages,
            child,
            external,
            ..
        } = fixture();
        for id in [child, external] {
            document
                .get_dictionary_mut(id)
                .expect("retain imported bookmark identities")
                .set(
                    AUTHORED_ID.to_vec(),
                    lopdf::text_string("office-outline-dupe"),
                );
        }
        write_outline_edits(
            &mut document,
            &pages,
            &[PdfOutlineEdit::Move {
                id: native_id(external),
                parent_id: None,
                index: 0,
            }],
        )
        .expect("address the second imported marker by native fallback identity");
        let source =
            outline::read_outline(&document, &pages).expect("read the reordered original tree");
        assert_eq!(source[0].id, native_id(external));
        assert_eq!(
            source
                .iter()
                .find(|entry| entry.title == "Existing child")
                .expect("first marker owner")
                .id,
            "office-outline-dupe"
        );
        write_outline_edits(
            &mut document,
            &pages,
            &[PdfOutlineEdit::Update {
                id: native_id(external),
                title: None,
                target: Some(PdfOutlineTarget::None),
                expanded: None,
            }],
        )
        .expect("clear the selected item target without affecting neighboring native marks");
        let dictionary = document
            .get_dictionary(external)
            .expect("keep cleared bookmark");
        assert!(!dictionary.has(b"A") && !dictionary.has(b"Dest"));
        assert!(dictionary.has(b"VendorBookkeeping"));
    }

    #[test]
    fn invalid_outline_edit_batches_publish_no_partial_bookmarks() {
        let Fixture {
            mut document,
            pages,
            child,
            ..
        } = fixture();
        let first = PdfOutlineEdit::Update {
            id: "outline-direct-0".into(),
            title: Some("Edited candidate".into()),
            target: None,
            expanded: None,
        };
        let cycle = PdfOutlineEdit::Move {
            id: "outline-direct-0".into(),
            parent_id: Some(native_id(child)),
            index: 0,
        };
        let missing = PdfOutlineEdit::Add {
            id: "office-outline-invalid".into(),
            parent_id: Some("unknown".into()),
            index: 0,
            title: "Invalid".into(),
            page_index: None,
            destination: None,
            expanded: false,
        };
        let target = PdfOutlineEdit::Update {
            id: native_id(child),
            title: None,
            target: Some(PdfOutlineTarget::Page {
                page_index: pages.len(),
                destination: None,
            }),
            expanded: None,
        };
        let duplicate = PdfOutlineEdit::Add {
            id: "office-outline-repeated".into(),
            parent_id: None,
            index: 0,
            title: "Candidate".into(),
            page_index: None,
            destination: None,
            expanded: false,
        };
        let old_max = document.max_id;
        for reject in [cycle, missing, target] {
            assert!(
                matches!(
                    write_outline_edits(&mut document, &pages, &[first.clone(), reject]),
                    Err(PdfError::Invalid(_))
                ),
                "invalid input is rejected before touching the native tree"
            );
        }
        assert!(
            matches!(
                write_outline_edits(&mut document, &pages, &[duplicate.clone(), duplicate]),
                Err(PdfError::Invalid(_))
            ),
            "duplicate IDs reject the whole command list"
        );
        assert_eq!(document.max_id, old_max);
        let before = outline::read_outline(&document, &pages).expect("original native outline");
        assert_eq!(before[0].title, "Original direct");
        assert_eq!(before[0].id, "outline-direct-0");
    }
}
