//! The existing block image and inline imageAtom are the only picture owners.
//! Their native picture projection is shared with group children and wrapping.
use super::*;
use serde_json::json;
const PIC_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";

pub(super) fn collect(model: &Value) -> Result<BTreeMap<String, Value>, ExportError> {
    fn insert(
        out: &mut BTreeMap<String, Value>,
        id: &str,
        image: &Value,
        paragraph: &str,
        run: Option<&str>,
        host: Option<&Value>,
        metadata: &Value,
    ) -> Result<(), ExportError> {
        if id.is_empty() || !image.is_object() {
            return Err(invalid(
                "picture owner has no stable identity or actual image",
            ));
        }
        let mut placement = json!({"anchor":{"paragraphId":paragraph,"runId":run.unwrap_or(id)},"wrappingStyle":image.get("wrappingStyle").and_then(Value::as_str).unwrap_or("inline")});
        for key in ["positionH", "positionV", "distances", "wrapSide", "layer"] {
            if let Some(value) = image.get(key) {
                placement[key] = value.clone();
            }
        }
        if let Some(host) = host {
            placement["host"] = host.clone();
        }
        let mut metadata = metadata.clone();
        if let Some(values) = metadata.as_object_mut() {
            values.remove("imageAtom");
            values.remove("image");
        }
        if out
            .insert(
                id.into(),
                json!({"id":id,"image":image,"placement":placement,"metadata":metadata}),
            )
            .is_some()
        {
            return Err(invalid(
                "picture belongs to multiple actual document positions",
            ));
        }
        Ok(())
    }
    fn blocks(
        values: &[Value],
        host: Option<&Value>,
        out: &mut BTreeMap<String, Value>,
    ) -> Result<(), ExportError> {
        for block in values {
            let paragraph = block
                .get("id")
                .and_then(Value::as_str)
                .ok_or_else(|| invalid("picture paragraph has no identity"))?;
            if block.get("type").and_then(Value::as_str) == Some("image") {
                let metadata = get(block, "metadata");
                insert(
                    out,
                    paragraph,
                    get(metadata, "image"),
                    paragraph,
                    None,
                    host,
                    metadata,
                )?;
            }
            for run in block
                .get("runs")
                .and_then(Value::as_array)
                .into_iter()
                .flatten()
            {
                if let Some(atom) = run
                    .get("metadata")
                    .and_then(|metadata| metadata.get("imageAtom"))
                {
                    if run.get("text").and_then(Value::as_str) != Some("\u{fffc}")
                        || atom.get("version").and_then(Value::as_u64) != Some(1)
                    {
                        return Err(invalid("invalid picture reference atom"));
                    }
                    let run_id = run
                        .get("id")
                        .and_then(Value::as_str)
                        .ok_or_else(|| invalid("picture run has no identity"))?;
                    let id = atom
                        .get("imageId")
                        .and_then(Value::as_str)
                        .ok_or_else(|| invalid("picture atom has no actual owner"))?;
                    if atom
                        .get("runId")
                        .and_then(Value::as_str)
                        .is_some_and(|id| id != run_id)
                    {
                        return Err(invalid("picture atom has a stale run owner"));
                    }
                    insert(
                        out,
                        id,
                        get(atom, "image"),
                        paragraph,
                        Some(run_id),
                        host,
                        get(run, "metadata"),
                    )?;
                }
            }
            if let Some(children) = block.get("children").and_then(Value::as_array) {
                blocks(children, host, out)?;
            }
            if block.get("type").and_then(Value::as_str) == Some("table") {
                for group in super::super::table_writer::content_groups(get(
                    get(block, "metadata"),
                    "table",
                ))? {
                    blocks(group.blocks, host, out)?;
                }
            }
        }
        Ok(())
    }
    let mut out = BTreeMap::new();
    if let Some(values) = model.get("blocks").and_then(Value::as_array) {
        blocks(values, None, &mut out)?;
    }
    let mut sections = vec!["first"];
    sections.extend(
        model
            .get("blocks")
            .and_then(Value::as_array)
            .into_iter()
            .flatten()
            .filter(|block| block.get("type").and_then(Value::as_str) == Some("sectionBreak"))
            .filter_map(|block| block.get("id").and_then(Value::as_str)),
    );
    for (index, section_id) in sections.into_iter().enumerate() {
        let section = get(get(model, "sectionHeaderFooters"), section_id);
        let linked = index > 0
            && (section.is_null()
                || section.get("linkToPrevious").and_then(Value::as_bool) == Some(true));
        for story in [
            "header",
            "footer",
            "firstPageHeader",
            "firstPageFooter",
            "evenPageHeader",
            "evenPageFooter",
        ] {
            if index > 0
                && section
                    .get("storyLinkToPrevious")
                    .and_then(|links| links.get(story))
                    .and_then(Value::as_bool)
                    .unwrap_or(linked)
            {
                continue;
            }
            if let Some(values) = section
                .get("storyContent")
                .and_then(|content| content.get(story))
                .and_then(|content| content.get("blocks"))
                .and_then(Value::as_array)
            {
                let host = json!({"kind":"story","sectionId":section_id,"story":story});
                blocks(values, Some(&host), &mut out)?;
            }
        }
    }
    for (kind, collection) in [("footnote", "footnotes"), ("endnote", "endnotes")] {
        for (id, note) in model
            .get(collection)
            .and_then(Value::as_object)
            .into_iter()
            .flatten()
        {
            if let Some(values) = note
                .get("content")
                .and_then(|content| content.get("blocks"))
                .and_then(Value::as_array)
            {
                let host = json!({"kind":"note","noteKind":kind,"noteId":id});
                blocks(values, Some(&host), &mut out)?;
            }
        }
        if let Some(settings) = model
            .get("noteSettings")
            .and_then(|settings| settings.get(kind))
        {
            for decoration in ["separator", "continuationSeparator", "continuationNotice"] {
                if let Some(values) = settings
                    .get(decoration)
                    .and_then(|content| content.get("blocks"))
                    .and_then(Value::as_array)
                {
                    let host =
                        json!({"kind":"noteDecoration","noteKind":kind,"decoration":decoration});
                    blocks(values, Some(&host), &mut out)?;
                }
            }
            for (index, decoration) in settings
                .get("dormantDecorations")
                .and_then(Value::as_array)
                .into_iter()
                .flatten()
                .enumerate()
            {
                if let Some(values) = decoration.get("blocks").and_then(Value::as_array) {
                    let host = json!({"kind":"noteDecoration","noteKind":kind,"decoration":decoration.get("type").and_then(Value::as_str).unwrap_or("separator"),"dormantIndex":index});
                    blocks(values, Some(&host), &mut out)?;
                }
            }
        }
    }
    Ok(out)
}
pub(super) fn proxy(owner: &Value) -> Result<shapes::Shape, ExportError> {
    let image = &owner["image"];
    let width = shapes::number(image, "width", 0.0).map_err(ExportError::invalid)?;
    let height = shapes::number(image, "height", 0.0).map_err(ExportError::invalid)?;
    serde_json::from_value(json!({"id":owner["id"],"description":image["alt"],"source":{"kind":"preset","preset":"rect"},"geometry":{"width":width,"height":height,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}},"placement":owner["placement"]})).map_err(|error|invalid(&error.to_string()))
}
pub(super) fn picture(
    context: &mut WriteContext<'_>,
    owner: &Value,
    native_id: u32,
) -> Result<Element, ExportError> {
    let image = &owner["image"];
    let width = shapes::number(image, "width", 0.0).map_err(ExportError::invalid)?;
    let height = shapes::number(image, "height", 0.0).map_err(ExportError::invalid)?;
    let source = image
        .get("src")
        .and_then(Value::as_str)
        .ok_or_else(|| invalid("picture has no actual media source"))?;
    let mime = image
        .get("mimeType")
        .and_then(Value::as_str)
        .or_else(|| {
            source
                .strip_prefix("data:")
                .and_then(|source| source.split_once(';').map(|(mime, _)| mime))
        })
        .unwrap_or("image/png");
    let resource = json!({"id":owner["id"],"name":owner["id"],"mimeType":mime,"source":source,"width":width,"height":height});
    let mut author = json!({"id":owner["id"],"resource":resource,"size":{"width":width,"height":height},"anchorType":"2","absolutePosition":{"left":0,"top":0},"rotation":image.get("angle").cloned().unwrap_or(json!(0)),"flipX":image.get("flipX").cloned().unwrap_or(json!(false)),"flipY":image.get("flipY").cloned().unwrap_or(json!(false)),"keepRatio":image.get("keepAspectRatio").cloned().unwrap_or(json!(true)),"altText":image["alt"]});
    if let Some(crop) = image.get("crop") {
        let left = shapes::number(crop, "left", 0.0).map_err(ExportError::invalid)?;
        let right = shapes::number(crop, "right", 0.0).map_err(ExportError::invalid)?;
        let top = shapes::number(crop, "top", 0.0).map_err(ExportError::invalid)?;
        let bottom = shapes::number(crop, "bottom", 0.0).map_err(ExportError::invalid)?;
        if left + right >= 1.0 || top + bottom >= 1.0 {
            return Err(invalid("picture crop leaves no source interval"));
        }
        author["crop"] = json!({"left":width*left/(1.0-left-right),"right":width*right/(1.0-left-right),"top":height*top/(1.0-top-bottom),"bottom":height*bottom/(1.0-top-bottom)});
    }
    let source = owner
        .get("metadata")
        .and_then(|metadata| metadata.get("officeDocumentImageSource"));
    if let Some(geometry) = image.get("drawingGeometry") {
        author["drawingGeometry"] = geometry.clone();
    } else {
        let native_geometry = owner
            .get("metadata")
            .and_then(|metadata| metadata.get("officeDocumentImageGeometry"));
        if source.is_some_and(|source| source.get("baseline") == Some(image)) {
            if let Some(geometry) = native_geometry {
                author["drawingGeometry"] = geometry.clone();
            }
        }
    }
    let frame = office_io_common::sheet_image::geometry(&author).map_err(ExportError::invalid)?;
    let (child, parent) = shapes::geometry::split_affine(&frame).map_err(ExportError::invalid)?;
    author["drawingGeometry"] =
        serde_json::to_value(&child).map_err(|error| invalid(&error.to_string()))?;
    let mut native =
        office_io_common::sheet_image::write(&author, native_id).map_err(ExportError::invalid)?;
    let mut anchor = xml::parse(&native.anchor).map_err(ExportError::invalid)?;
    groups::bind(context, &mut anchor, &mut native.resources, native_id)?;
    let picture = anchor
        .children
        .iter()
        .find(|node| shapes::native::drawing(node, "pic"))
        .ok_or_else(|| invalid("picture projection has no actual native body"))?;
    let mut picture = anchor.detached_child(picture);
    if let Some(source) = source {
        if let Some(current) = source
            .get("sheetImageSource")
            .and_then(|source| source.get("anchorXml"))
            .and_then(Value::as_str)
        {
            let mut original = xml::parse(current).map_err(ExportError::invalid)?;
            if let Some(source_package) = source.get("package") {
                let package: office_io_common::document_drawing_package::Package =
                    serde::Deserialize::deserialize(source_package)
                        .map_err(|error| invalid(&error.to_string()))?;
                native_package::bind(context, &mut original, &package, native_id)?;
            }
            let old = original
                .children
                .iter()
                .find(|node| shapes::native::drawing(node, "pic"))
                .ok_or_else(|| invalid("retained document image has no actual picture"))?;
            let mut old = original.detached_child(old);
            let next = picture
                .children
                .iter()
                .find(|node| shapes::native::drawing(node, "spPr"))
                .ok_or_else(|| invalid("picture projection has no geometry"))?;
            if let Some(properties) = old
                .children
                .iter_mut()
                .find(|node| shapes::native::drawing(node, "spPr"))
            {
                properties.replace_children(
                    |node| shapes::native::main(node, "xfrm"),
                    next.children
                        .iter()
                        .filter(|node| shapes::native::main(node, "xfrm"))
                        .cloned()
                        .collect(),
                );
            }
            let baseline = source.get("baseline").unwrap_or(&Value::Null);
            if image.get("src") != baseline.get("src") {
                old.replace_children(
                    |node| shapes::native::drawing(node, "blipFill"),
                    picture
                        .children
                        .iter()
                        .filter(|node| shapes::native::drawing(node, "blipFill"))
                        .cloned()
                        .collect(),
                );
            } else if image.get("crop") != baseline.get("crop") {
                if let Some(fill) = old
                    .children
                    .iter_mut()
                    .find(|node| shapes::native::drawing(node, "blipFill"))
                {
                    let projected = picture
                        .children
                        .iter()
                        .find(|node| shapes::native::drawing(node, "blipFill"));
                    fill.replace_children(
                        |node| shapes::native::main(node, "srcRect"),
                        projected
                            .into_iter()
                            .flat_map(|node| node.children.iter())
                            .filter(|node| shapes::native::main(node, "srcRect"))
                            .cloned()
                            .collect(),
                    );
                }
            }
            fn identity(node: &mut Element, id: u32) {
                if shapes::native::drawing(node, "cNvPr") {
                    node.set_attr("id", id.to_string());
                }
                for child in &mut node.children {
                    identity(child, id);
                }
            }
            identity(&mut old, native_id);
            picture = old;
        }
    }
    fn rename(node: &mut Element) {
        if node.namespace == shapes::DRAWING_NS {
            node.namespace = PIC_NS.into();
            node.qualified_name = format!("pic:{}", node.name);
        }
        for child in &mut node.children {
            rename(child);
        }
    }
    rename(&mut picture);
    picture.set_attr("xmlns:pic", PIC_NS);
    if let Some(parent) = parent {
        let group_id = context.shapes.next_id;
        context.shapes.next_id = group_id
            .checked_add(1)
            .ok_or_else(|| invalid("picture affine group identity overflow"))?;
        let group = shapes::geometry::affine_group(&parent, group_id, &picture.render())
            .map_err(ExportError::invalid)?;
        let source = xml::parse(&group).map_err(ExportError::invalid)?;
        let converted = to_word_object(&source, true)?;
        let root = xml::parse(&format!(
            "<root xmlns:wpg=\"{}\">{converted}</root>",
            contract::WPG_NS
        ))
        .map_err(ExportError::invalid)?;
        return Ok(root.detached_child(
            root.children
                .first()
                .ok_or_else(|| invalid("picture affine group is missing"))?,
        ));
    }
    Ok(picture)
}
pub(super) fn run(
    context: &mut WriteContext<'_>,
    run: &Value,
) -> Result<Option<String>, ExportError> {
    let Some(atom) = run
        .get("metadata")
        .and_then(|metadata| metadata.get("imageAtom"))
    else {
        return Ok(None);
    };
    if atom.get("version").and_then(Value::as_u64) != Some(1)
        || run.get("text").and_then(Value::as_str) != Some("\u{fffc}")
        || atom
            .get("runId")
            .is_some_and(|id| Some(id) != run.get("id"))
    {
        return Err(invalid("invalid actual document image atom"));
    }
    let id = atom
        .get("imageId")
        .and_then(Value::as_str)
        .ok_or_else(|| invalid("picture atom has no identity"))?;
    if let Some(group) = groups::image(context, id)? {
        return Ok(Some(group));
    }
    let owner = json!({"id":id,"image":atom["image"],"placement":{"anchor":{"paragraphId":"image","runId":run["id"]},"wrappingStyle":atom["image"].get("wrappingStyle").and_then(Value::as_str).unwrap_or("inline")},"metadata":run["metadata"]});
    standalone(context, owner).map(Some)
}
pub(super) fn block(
    context: &mut WriteContext<'_>,
    block: &Value,
) -> Result<Option<String>, ExportError> {
    let id = block
        .get("id")
        .and_then(Value::as_str)
        .ok_or_else(|| invalid("picture block has no identity"))?;
    if let Some(group) = groups::image(context, id)? {
        return Ok(Some(group));
    }
    let image = get(get(block, "metadata"), "image");
    if !image.is_object() {
        return Ok(None);
    }
    standalone(context,json!({"id":id,"image":image,"placement":{"anchor":{"paragraphId":id,"runId":id},"wrappingStyle":image.get("wrappingStyle").and_then(Value::as_str).unwrap_or("inline")},"metadata":block["metadata"]})).map(Some)
}
fn standalone(context: &mut WriteContext<'_>, mut owner: Value) -> Result<String, ExportError> {
    for key in ["positionH", "positionV", "distances", "wrapSide", "layer"] {
        if let Some(value) = owner["image"].get(key).cloned() {
            owner["placement"][key] = value;
        }
    }
    let native_id = context.shapes.next_id;
    context.shapes.next_id = native_id
        .checked_add(1)
        .ok_or_else(|| invalid("picture native ID overflow"))?;
    let child_id = context.shapes.next_id;
    context.shapes.next_id = child_id
        .checked_add(1)
        .ok_or_else(|| invalid("picture native ID overflow"))?;
    let mut picture = picture(context, &owner, child_id)?;
    let proxy = proxy(&owner)?;
    let width = shapes::emu(proxy.geometry.width)
        .map_err(ExportError::invalid)?
        .max(1)
        .to_string();
    let height = shapes::emu(proxy.geometry.height)
        .map_err(ExportError::invalid)?
        .max(1)
        .to_string();
    let uri = if picture.is(contract::WPG_NS, "grpSp") {
        picture.name = "wgp".into();
        picture.qualified_name = "wpg:wgp".into();
        picture.replace_children(|node| node.is(contract::WPG_NS, "cNvPr"), Vec::new());
        contract::WPG_NS
    } else {
        PIC_NS
    };
    let drawing = word_graphic(
        &proxy,
        native_id,
        &width,
        &height,
        &format!(
            "<a:graphicData uri=\"{uri}\">{}</a:graphicData>",
            picture.render()
        ),
    )?;
    Ok(format!("<w:r>{drawing}</w:r>"))
}
