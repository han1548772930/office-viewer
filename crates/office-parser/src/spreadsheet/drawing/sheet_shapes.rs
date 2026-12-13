//! Native worksheet shape import through actual OPC drawing relationships.
use std::collections::{BTreeMap,BTreeSet};
use std::io::{BufReader,Cursor,Read};
use zip::ZipArchive;
use serde_json::json;
use office_io_common::{sheet_shape as contract,conditional_format_xml::{self as xml,Element,XmlSelectionLimits}};
use crate::{model::WorkbookPayload,xlsx_parts::{self,WorkbookParts}};
const STRICT_REL:&str="http://purl.oclc.org/ooxml/officeDocument/relationships";
fn relationship_id(node:&Element)->Result<&str,String>{node.attribute_ns(contract::REL_NS,"id").or_else(||node.attribute_ns(STRICT_REL,"id")).ok_or_else(||contract::invalid("missing drawing relationship ID"))}
pub(crate) fn relations(archive:&mut ZipArchive<Cursor<&[u8]>>,owner:&str)->Result<Vec<xlsx_parts::Relationship>,String>{
    let path=xlsx_parts::relationship_part_path(owner);
    let exists=match archive.by_name(&path){Ok(_)=>true,Err(zip::result::ZipError::FileNotFound)=>false,Err(e)=>return Err(contract::invalid(&e.to_string()))};
    if exists{xlsx_parts::relationships(&xlsx_parts::required_xml_part(archive,&path)?)}else{Ok(Vec::new())}
}
pub(crate) fn sources(archive:&mut ZipArchive<Cursor<&[u8]>>,parts:&WorkbookParts)->Result<(Option<contract::Source>,BTreeSet<(u32,u32)>),String>{
    let mut source=None;let mut watermark=BTreeSet::new();let mut total=0usize;
    for path in &parts.custom_xml{
        let mut file=archive.by_name(path).map_err(|e|contract::invalid(&e.to_string()))?;
        let mut prefix=[0u8;4096];let length=file.read(&mut prefix).map_err(|e|contract::invalid(&e.to_string()))?;
        let head=String::from_utf8_lossy(&prefix[..length]);
        let shape=path==contract::SOURCE_PART||head.contains(contract::SOURCE_NS);
        let mark=head.contains(office_io_common::sheet_watermark::NAMESPACE);
        if !shape&&!mark{continue;}
        if file.size()>contract::MAX_BYTES as u64{return Err(contract::limit("shape author source XML exceeds 32 MiB"));}
        let mut bytes=prefix[..length].to_vec();file.take(contract::MAX_BYTES as u64+1).read_to_end(&mut bytes).map_err(|e|contract::invalid(&e.to_string()))?;
        total=total.saturating_add(bytes.len());if total>contract::MAX_BYTES{return Err(contract::limit("combined shape sources exceed 32 MiB"));}
        let text=office_io_common::document_custom_xml::decode_xml_text(&bytes,contract::MAX_BYTES)?.0;
        if shape{if source.replace(contract::Source::from_xml(&text)?).is_some(){return Err(contract::invalid("duplicate related shape author sources"));}}
        if mark{let source=office_io_common::sheet_watermark::WatermarkSource::from_xml(&text)?;for p in source.projections{watermark.insert((p.office_sheet_id,p.shape_id));}}
    }Ok((source,watermark))
}
pub(crate) fn content_types(archive:&mut ZipArchive<Cursor<&[u8]>>)->Result<(BTreeMap<String,String>,BTreeMap<String,String>),String>{
    let root=xml::parse(&xlsx_parts::required_xml_part(archive,"[Content_Types].xml")?)?;let mut defaults=BTreeMap::new();let mut overrides=BTreeMap::new();
    if !root.is("http://schemas.openxmlformats.org/package/2006/content-types","Types"){return Err(contract::invalid("invalid package content types"));}
    for node in &root.children{let mime=node.attribute_ns("","ContentType").ok_or_else(||contract::invalid("missing resource MIME type"))?;if node.name=="Default"{let extension=node.attribute_ns("","Extension").ok_or_else(||contract::invalid("missing resource extension"))?;if defaults.insert(extension.to_ascii_lowercase(),mime.into()).is_some(){return Err(contract::invalid("duplicate content type"));}}else if node.name=="Override"{let path=node.attribute_ns("","PartName").and_then(|p|xlsx_parts::resolve_target("",p)).ok_or_else(||contract::invalid("invalid content type part"))?;if overrides.insert(path.to_ascii_lowercase(),mime.into()).is_some(){return Err(contract::invalid("duplicate content type override"));}}}Ok((defaults,overrides))
}
pub(crate) fn resources(archive:&mut ZipArchive<Cursor<&[u8]>>,path:&str,anchor:&Element,relations:&[xlsx_parts::Relationship],types:&(BTreeMap<String,String>,BTreeMap<String,String>))->Result<Vec<contract::Resource>,String>{
    fn collect(node:&Element,result:&mut BTreeSet<String>){if crate::sheet_smart_art::graphic_data(node).is_some(){return;}for(key,value)in &node.attrs{if node.attribute_namespaces.get(key).is_some_and(|ns|ns==contract::REL_NS||ns==STRICT_REL){result.insert(value.clone());}}for child in &node.children{collect(child,result);}}
    let mut used=BTreeSet::new();collect(anchor,&mut used);let mut result=Vec::new();let mut total=0usize;
    for id in used{let relation=relations.iter().find(|r|r.id==id).ok_or_else(||contract::invalid("missing shape resource relationship"))?;
        if relation.kind!="image"&&relation.kind!="hyperlink"{
            if relation.kind=="chart"||anchor.children.iter().any(|node|contract::native::drawing(node,"grpSp")){continue;}
            return Err(contract::invalid("shape resource requires an additional typed adapter"));
        }
        if relation.external{result.push(contract::Resource{id,kind:relation.kind.clone(),target:Some(relation.target.clone()),mime_type:None,data_base64:None});continue;}
        if relation.kind!="image"{return Err(contract::invalid("internal shape hyperlinks require a location adapter"));}
        let target=xlsx_parts::resolve_target(path,&relation.target).ok_or_else(||contract::invalid("shape resource escapes the OPC package"))?;
        let extension=target.rsplit('.').next().unwrap_or("").to_ascii_lowercase();let mime=types.1.get(&target.to_ascii_lowercase()).or_else(||types.0.get(&extension)).ok_or_else(||contract::invalid("missing shape resource content type"))?;
        let file=archive.by_name(&target).map_err(|e|contract::invalid(&e.to_string()))?;if file.size()>8*1024*1024{return Err(contract::limit("shape media exceeds 8 MiB"));}
        let mut bytes=Vec::new();file.take(8*1024*1024+1).read_to_end(&mut bytes).map_err(|e|contract::invalid(&e.to_string()))?;total=total.saturating_add(bytes.len());if total>contract::MAX_BYTES{return Err(contract::limit("shape resources exceed 32 MiB"));}
        result.push(contract::Resource{id,kind:"image".into(),target:None,mime_type:Some(mime.clone()),data_base64:Some(office_io_common::document_custom_xml::encode_resource(&bytes))});
    }result.extend(crate::sheet_smart_art::resources_for_anchor(archive,path,anchor)?);Ok(result)
}
pub(crate) fn dependencies(archive:&mut ZipArchive<Cursor<&[u8]>>,owner:&str,node:&Element,types:&(BTreeMap<String,String>,BTreeMap<String,String>))->Result<office_io_common::document_drawing_package::Package,String>{
    use office_io_common::{document_custom_xml as opc,document_drawing_package as native};
    fn relations(archive:&mut ZipArchive<Cursor<&[u8]>>,part:&str)->Result<Vec<native::Relationship>,String>{let path=opc::relationship_part(part);let exists=match archive.by_name(&path){Ok(_)=>true,Err(zip::result::ZipError::FileNotFound)=>false,Err(error)=>return Err(error.to_string())};if !exists{return Ok(Vec::new());}Ok(opc::relationships(&xlsx_parts::required_xml_part(archive,&path)?)?.into_iter().map(native::Relationship::from).collect())}
    let root_relations=relations(archive,owner)?;native::capture(owner,node,&root_relations,|path|{
        let kind=types.1.get(&path.to_ascii_lowercase()).or_else(||types.0.get(&path.rsplit('.').next().unwrap_or("").to_ascii_lowercase())).ok_or_else(||contract::invalid("drawing dependency has no content type"))?.clone();
        let file=archive.by_name(path).map_err(|error|error.to_string())?;if file.size()>native::MAX_PART_BYTES as u64{return Err(contract::limit("drawing dependency exceeds 16 MiB"));}let mut bytes=Vec::new();file.take(native::MAX_PART_BYTES as u64+1).read_to_end(&mut bytes).map_err(|error|error.to_string())?;Ok((kind,bytes,relations(archive,path)?))
    })
}

#[derive(Default)]
struct LegacyShapes {
    shapes: Vec<contract::Shape>,
    images: Vec<serde_json::Value>,
    groups: Vec<serde_json::Value>,
    roots: Vec<serde_json::Value>,
}

fn legacy_shapes(archive: &mut ZipArchive<Cursor<&[u8]>>, owner: &str, marker: &Element, sheet: u32,
    types: &(BTreeMap<String,String>, BTreeMap<String,String>), warnings: &mut Vec<String>,
) -> Result<LegacyShapes, String> {
    let id = relationship_id(marker)?;
    let links = relations(archive, owner)?;
    let Some(link) = links.iter().find(|link| link.id == id && link.kind == "vmlDrawing" && !link.external) else { return Ok(LegacyShapes::default()); };
    let path = xlsx_parts::resolve_target(owner, &link.target).ok_or_else(|| contract::invalid("invalid VML drawing path"))?;
    let root = xml::parse(&xlsx_parts::required_xml_part(archive, &path)?)?;
    let templates = crate::office_vml::templates(&root);
    let sheet_id = format!("office-sheet-{sheet}");
    let mut projection = LegacyShapes::default();
    let media_relations = relations(archive, &path)?;
    let mut remaining_image_bytes = contract::MAX_BYTES;
    for (index, node) in root.children.iter().enumerate() {
        if crate::office_vml::is_group(node) {
            let Some((frame,_)) = crate::office_vml::group_frame(node) else { continue; };
            let prefix = format!("office-vml-{sheet}-{index}");
            let media = match crate::office_vml::media::relationship_holder(node) {
                Some(holder) => match resources(archive, &path, &holder, &media_relations, types) {
                    Ok(media) => media,
                    Err(error) => {
                        warnings.push(format!("SHEET_VML_GROUP_IMAGE_SOURCE: {sheet}: {error}"));
                        continue;
                    }
                },
                None => Vec::new(),
            };
            let Some(drawing) = crate::office_vml::project_group(node, &templates, &prefix, frame, root.detached_child(node).render(), &media, remaining_image_bytes) else {
                warnings.push(format!("SHEET_VML_GROUP_SOURCE: {sheet}: group could not be projected"));
                continue;
            };
            if projection.shapes.len() + projection.groups.len() + projection.images.len()
                + drawing.groups.len() + drawing.leaves.len() > contract::MAX_SHAPES {
                return Err(contract::limit("too many VML group members"));
            }
            for member in drawing.leaves {
                match member {
                    crate::office_vml::GroupMember::Shape(mut shape) => {
                        shape.sheet_id = Some(sheet_id.clone());
                        shape.validate()?;
                        projection.shapes.push(shape);
                    }
                    crate::office_vml::GroupMember::Image(image) => {
                        remaining_image_bytes -= image["resource"]["source"].as_str().map_or(0, str::len);
                        projection.images.push(image);
                    }
                }
            }
            projection.groups.extend(drawing.groups);
            projection.roots.push(drawing.root);
            continue;
        }
        let Some(projected) = crate::office_vml::project(node, &templates) else { continue; };
        let geometry = projected.frame;
        let left = geometry.matrix.e + (geometry.matrix.a * geometry.width + geometry.matrix.c * geometry.height - geometry.width) / 2.0;
        let top = geometry.matrix.f + (geometry.matrix.b * geometry.width + geometry.matrix.d * geometry.height - geometry.height) / 2.0;
        let placement = crate::office_vml::sheet_placement(node, &geometry, left, top);
        let prefix = if node.name == "polyline" { "office-vml-ink" } else { "office-vml-shape" };
        let legacy = json!({"version":1,"xml":root.detached_child(node).render()});
        let metadata = if node.name == "polyline" {json!({"officeVmlInkSource":legacy})} else {json!({"officeVmlShapeSource":legacy})};
        let shape = contract::Shape { id: format!("{prefix}-{sheet}-{index}"), sheet_id: Some(sheet_id.clone()),
            name: node.attribute_ns("", "id").map(str::to_owned), description: None, visible: Some(projected.visible), selectable: Some(true),
            geometry, source: projected.source, placement: Some(placement), shape_data: Some(projected.paint),
            metadata: Some(metadata),
            office_shape_geometry: None, office_shape_transform: None, office_shape_unmapped: Vec::new(), office_smart_art_shapes: Vec::new() };
        shape.validate()?;
        projection.roots.push(json!({"kind":"shape","id":shape.id}));
        projection.shapes.push(shape);
        if projection.shapes.len() + projection.groups.len() + projection.images.len() > contract::MAX_SHAPES { return Err(contract::limit("too many VML shapes")); }
    }
    Ok(projection)
}

pub(crate) fn restore(bytes:&[u8],workbook:&mut WorkbookPayload)->Result<Vec<String>,String>{
    let mut archive=ZipArchive::new(Cursor::new(bytes)).map_err(|e|contract::invalid(&e.to_string()))?;let parts=xlsx_parts::workbook_parts(&mut archive)?;
    let(saved,watermark)=sources(&mut archive,&parts)?;let image_source=crate::sheet_images::source(&mut archive,&parts.custom_xml)?;let types=content_types(&mut archive)?;let theme=crate::xlsx_color_resources::read_color_resources(&mut archive)?.theme_xml;
    let theme_fingerprint=theme.as_deref().map(xml::parse).transpose()?.map(|node|node.fingerprint());
    let mut warnings=Vec::new();let mut total=0usize;let mut count=0usize;
    let mut control_budget = contract::MAX_BYTES;
    let book_extensions = xml::extract(
        BufReader::new(archive.by_name(&parts.workbook_path).map_err(|error| error.to_string())?),
        XmlSelectionLimits::default(), |path, node| Ok(path.first().is_some_and(|root| root.is_main("workbook"))
            && crate::native_slicer_source::is_control_extension(path, node)),
    )?;
    crate::native_slicer_source::retain_extensions(&mut workbook.native_slicers, &parts.workbook_path,
        None, &book_extensions.fragments, &mut control_budget)?;
    for part in parts.sheets.into_iter().chain(parts.chart_sheets){
        let Some(sheet_index)=workbook.sheets.iter().position(|s|s.name==part.name)else{continue;};
        if workbook.formula_calendar_source.as_ref().is_some_and(|s|s.helpers.iter().any(|h|h.office_sheet_id==part.office_sheet_id)){continue;}
        let file=archive.by_name(&part.path).map_err(|e|contract::invalid(&e.to_string()))?;if file.size()>512*1024*1024{return Err(contract::limit("worksheet drawing scan exceeds 512 MiB"));}
        let selected = xml::extract(BufReader::new(file), XmlSelectionLimits::default(), |path, node| {
            Ok(path.first().is_some_and(|root| root.is_main("worksheet") || root.is_main("chartsheet"))
                && ((path.len() == 2 && (node.is_main("drawing") || node.is_main("legacyDrawing")))
                    || crate::native_slicer_source::is_control_extension(path, node)))
        })?;
        crate::native_slicer_source::retain_extensions(&mut workbook.native_slicers, &part.path,
            Some(&part), &selected.fragments, &mut control_budget)?;
        let mut drawing_owners=selected.fragments.iter().filter(|node| node.is_main("drawing"));
        let owner=drawing_owners.next();
        if drawing_owners.next().is_some(){return Err(contract::invalid("worksheet has multiple drawing owners"));}
        let mut vml_roots = Vec::new();
        let mut vml_groups = Vec::new();
        if let Some(legacy)=selected.fragments.iter().find(|node| node.is_main("legacyDrawing")) {
            let LegacyShapes { shapes, images, groups, roots } =
                legacy_shapes(&mut archive,&part.path,legacy,part.office_sheet_id,&types,&mut warnings)?;
            for shape in shapes {
                let value=serde_json::to_value(&shape).map_err(|error|contract::invalid(&error.to_string()))?;
                total=total.saturating_add(serde_json::to_vec(&value).map_err(|error|contract::invalid(&error.to_string()))?.len());
                count+=1;
                if total>contract::MAX_BYTES||count>contract::MAX_SHAPES{return Err(contract::limit("imported VML shapes exceed worksheet drawing budget"));}
                workbook.sheets[sheet_index].shapes.push(value);
            }
            for image in images {
                total = total.saturating_add(serde_json::to_vec(&image).map_err(|error|contract::invalid(&error.to_string()))?.len());
                count += 1;
                if total > contract::MAX_BYTES || count > contract::MAX_SHAPES {
                    return Err(contract::limit("imported VML images exceed worksheet drawing budget"));
                }
                workbook.sheets[sheet_index].images.push(image);
            }
            total=total.saturating_add(serde_json::to_vec(&groups).map_err(|error|contract::invalid(&error.to_string()))?.len());
            count+=groups.len();
            if total>contract::MAX_BYTES||count>contract::MAX_SHAPES{return Err(contract::limit("imported VML groups exceed worksheet drawing budget"));}
            vml_groups = groups;
            vml_roots = roots;
        }
        let Some(owner)=owner else{
            if !vml_roots.is_empty() {
                workbook.sheets[sheet_index].drawing_state=Some(json!({"version":1,"revision":0,"groups":vml_groups,"rootOrder":vml_roots}));
            }
            continue;
        };let relations=relations(&mut archive,&part.path)?;let relation=relations.iter().find(|r|r.id==relationship_id(owner).unwrap_or("")).ok_or_else(||contract::invalid("missing worksheet drawing relationship"))?;
        if relation.external||relation.kind!="drawing"{return Err(contract::invalid("worksheet drawing must be an internal typed relationship"));}
        let path=xlsx_parts::resolve_target(&part.path,&relation.target).ok_or_else(||contract::invalid("drawing escapes the OPC package"))?;
        let mut drawing=xml::parse(&xlsx_parts::required_xml_part(&mut archive,&path)?)?;if !contract::native::drawing(&drawing,"wsDr"){return Err(contract::invalid("invalid drawing root"));}
        crate::native_slicer_source::retain_control_sources(
            &mut archive, &mut workbook.native_slicers, &part, &path, &drawing, &types, &mut control_budget,
        )?;
        let control_order = workbook.native_slicers.as_ref().and_then(|_| {
            crate::native_slicer_source::ControlOrder::read(&drawing, part.office_sheet_id)
        });
        let legacy_roots = vml_roots.len();
        let legacy_groups = vml_groups.len();
        let drawing_relations=self::relations(&mut archive,&path)?;
        let group_author=saved.as_ref().and_then(|s|s.groups.iter().find(|g|g.office_sheet_id==part.office_sheet_id));
        let includes_controls = group_author.is_some_and(|group| group.state.get("controlBindings").is_some());
        // Older projections predate native control composition and fingerprint
        // the remaining objects only. New ones cover the entire drawing.
        if !includes_controls && let Some(source) = &workbook.native_slicers {
            source.remove_controls(&path, &mut drawing);
        }
        let broken_compatibility = includes_controls && workbook.native_slicers.as_ref()
            .is_some_and(|source| source.incomplete_control_graph(&path));
        let mut group_fresh=if let Some(group)=group_author.filter(|_| !broken_compatibility){
            let mut observed=drawing.clone();
            observed.replace_children(|anchor|{
                contract::native::native_id(anchor).is_ok_and(|id|watermark.contains(&(part.office_sheet_id,id))&&workbook.watermark.is_some())
            },Vec::new());
            let dependencies=dependencies(&mut archive,&path,&observed,&types)?;
            let mut proof=dependencies.relationships.iter().map(|relationship|Ok((relationship.id.clone(),office_io_common::sheet_watermark::media_fingerprint(&serde_json::to_vec(&(relationship,&dependencies.parts)).map_err(|error|contract::invalid(&error.to_string()))?)))).collect::<Result<Vec<_>,String>>()?;
            proof.sort();let mut expected=group.resource_fingerprints.clone();expected.sort();
            observed.fingerprint()==group.fingerprint&&proof==expected
                &&saved.as_ref().unwrap().projections.iter().filter(|p|p.office_sheet_id==part.office_sheet_id).all(|p|p.theme_fingerprint.as_ref().is_none_or(|fingerprint|Some(fingerprint)==theme_fingerprint.as_ref()))
        }else{false};
        let mut restored_state = group_author.filter(|_| group_fresh).map(|group| group.state.clone());
        if includes_controls {
            if group_fresh {
                group_fresh = workbook.native_slicers.as_mut().is_some_and(|source| {
                    restored_state.as_mut().is_some_and(|state| {
                        source.bind_group_controls(&path, part.office_sheet_id, state).is_some()
                    })
                });
            }
            if let Some(source) = &workbook.native_slicers {
                source.remove_controls(&path, &mut drawing);
            }
        }
        let mut ids=BTreeMap::new();
        let mut chart_owners=BTreeMap::new();
        for(index,reference)in crate::sheet_chart_source::chart_references(&drawing)?.into_iter().enumerate(){
            if let Some(native_id) = reference
                .frame
                .descendants("cNvPr")
                .into_iter()
                .find(|node| contract::native::drawing(node, "cNvPr"))
                .and_then(|node| node.attribute_ns("", "id").and_then(|value| value.parse::<u32>().ok()))
            {
                if let Some(chart)=workbook.sheets[sheet_index].charts.iter().find(|chart|chart.index==index){let id=chart.authored.as_ref().and_then(|author|author.get("id")).and_then(serde_json::Value::as_str).map(str::to_owned).unwrap_or_else(||format!("{}chart-{}-{}",if chart.pivot_table_id.is_some(){"pivot-"}else{""},sheet_index+1,index+1));ids.insert(native_id.to_string(),id.clone());chart_owners.insert(native_id,(index,id));}
            }
        }
        for image in &workbook.sheets[sheet_index].images{if let Some(native_id)=image.get("metadata").and_then(|metadata|metadata.get("officeNativeImageId")).and_then(serde_json::Value::as_u64){if let Some(id)=image.get("id").and_then(serde_json::Value::as_str){ids.insert(native_id.to_string(),id.into());}}}
        if let Some(source)=&image_source{for image in source.projections.iter().filter(|image|image.office_sheet_id==part.office_sheet_id){if let Some(id)=image.author.get("id").and_then(serde_json::Value::as_str){ids.insert(image.native_id.to_string(),id.into());}}}
        for anchor in &drawing.children{if !anchor.children.iter().any(|n|contract::native::drawing(n,"sp")||contract::native::drawing(n,"cxnSp")||contract::native::drawing(n,"grpSp")){continue;}let id=contract::native::native_id(anchor)?;
            if watermark.contains(&(part.office_sheet_id,id))&&workbook.watermark.is_some(){continue;}
            let author=saved.as_ref().and_then(|s|s.projections.iter().find(|p|p.office_sheet_id==part.office_sheet_id&&p.native_id==id));
            if anchor.children.iter().any(|n|contract::native::drawing(n,"grpSp"))&&author.is_none(){continue;}
            if ids.insert(id.to_string(),author.map(|p|p.author.id.clone()).unwrap_or_else(||format!("office-shape-{}-{id}",part.office_sheet_id))).is_some(){return Err(contract::invalid("duplicate native shape ID"));}
        }
        for anchor in &drawing.children {
            if !anchor.children.iter().any(|node|contract::native::drawing(node,"grpSp")){continue;}
            for native_id in contract::native::anchor_ids(anchor)? {
                let key=native_id.to_string();if ids.contains_key(&key){continue;}
                let author=saved.as_ref().and_then(|source|source.projections.iter().find(|projection|projection.office_sheet_id==part.office_sheet_id&&projection.native_id==native_id));
                ids.insert(key,author.map(|projection|projection.author.id.clone()).unwrap_or_else(||format!("office-shape-{}-{native_id}",part.office_sheet_id)));
            }
        }
        let sheet_id=format!("office-sheet-{}",part.office_sheet_id);
        let active_drawing=crate::sheet_chart_source::active_drawing_view(&drawing)?;
        for anchor in &active_drawing.children{for(native_id,geometry)in contract::native_groups::chart_frames(anchor)?{if let Some((index,_))=chart_owners.get(&native_id){if let Some(chart)=workbook.sheets[sheet_index].charts.iter_mut().find(|chart|chart.index==*index){chart.drawing_geometry=Some(serde_json::to_value(geometry).map_err(|error|contract::invalid(&error.to_string()))?);}}}}
        if group_fresh{
            for projection in saved.as_ref().unwrap().projections.iter().filter(|p|p.office_sheet_id==part.office_sheet_id){
                let mut shape=projection.author.clone();shape.sheet_id=Some(sheet_id.clone());
                let value=serde_json::to_value(&shape).map_err(|e|contract::invalid(&e.to_string()))?;total=total.saturating_add(serde_json::to_vec(&value).map_err(|e|contract::invalid(&e.to_string()))?.len());count+=1;
                if total>contract::MAX_BYTES||count>contract::MAX_SHAPES{return Err(contract::limit("restored grouped shape authors exceed budget"));}
                workbook.sheets[sheet_index].shapes.push(value);
            }
            workbook.sheets[sheet_index].drawing_state=restored_state;
            if let Some(source)=&image_source{for image in source.projections.iter().filter(|image|image.office_sheet_id==part.office_sheet_id&&image.parent_native_id.is_some()){
                if drawing.children.iter().any(|anchor|contract::native::anchor_ids(anchor).is_ok_and(|ids|image.parent_native_id.is_some_and(|parent|ids.first()==Some(&parent))&&ids.contains(&image.native_id))){workbook.sheets[sheet_index].images.push(image.author.clone());}
            }}
        }
        let mut restored_caches=BTreeSet::new();let mut normalized_groups=BTreeSet::new();let mut current_groups=vml_groups;let mut current_roots=vml_roots;
        let picture_groups=workbook.sheets[sheet_index].images.iter().filter_map(|image|image.get("metadata").and_then(|metadata|metadata.get("officeNativeImageId")).and_then(serde_json::Value::as_u64).map(|id|id as u32)).collect::<BTreeSet<_>>();
        if !group_fresh{
        for anchor in &drawing.children{
            if let Some(native_id) = crate::office_ink::sheet_identity(anchor) {
                let package = dependencies(&mut archive, &path, anchor, &types)?;
                let previous = saved.as_ref().and_then(|source| source.projections.iter().find(|entry|
                    entry.office_sheet_id == part.office_sheet_id && entry.native_id == native_id));
                let author = previous.map(|entry| entry.author.id.clone()).unwrap_or_else(|| format!("office-ink-{}-{native_id}", part.office_sheet_id));
                match crate::office_ink::project_sheet(anchor, &package, native_id, &sheet_id, author, None) {
                    Ok(Some(shape)) => {
                        let value = serde_json::to_value(&shape).map_err(|error| contract::invalid(&error.to_string()))?;
                        total = total.saturating_add(serde_json::to_vec(&value).map_err(|error| contract::invalid(&error.to_string()))?.len());
                        count += 1;
                        if total > contract::MAX_BYTES || count > contract::MAX_SHAPES {
                            return Err(contract::limit("imported InkML exceeds worksheet drawing budget"));
                        }
                        current_roots.push(json!({"kind":"shape","id":shape.id}));
                        workbook.sheets[sheet_index].shapes.push(value);
                    }
                    Ok(None) | Err(_) => {
                        let source = contract::native::NativeAnchor { version:1, anchor_xml:anchor.render(), resources:Vec::new(),
                            native_id_to_shape_id:ids.clone(), theme_xml:None, retained_authors:Vec::new(),
                            retained_drawing_state:None, package:Some(package) };
                        total = total.saturating_add(serde_json::to_vec(&source).map_err(|error| contract::invalid(&error.to_string()))?.len());
                        if total > contract::MAX_BYTES { return Err(contract::limit("retained InkML exceeds worksheet drawing budget")); }
                        workbook.sheets[sheet_index].native_drawing_anchors.push(source);
                        warnings.push(format!("SHEET_INKML_PROJECTION_UNAVAILABLE: {} retained InkML package", part.name));
                    }
                }
                continue;
            }
            if !anchor.children.iter().any(|n|contract::native::drawing(n,"sp")||contract::native::drawing(n,"cxnSp")||contract::native::drawing(n,"grpSp")){
                if let Some(native_id)=contract::native::anchor_ids(anchor)?.first(){
                    if let Some((_,id))=chart_owners.get(native_id){current_roots.push(json!({"kind":"chart","id":id}));}
                    else if let Some(image)=workbook.sheets[sheet_index].images.iter().find(|image|image["metadata"]["officeNativeImageId"].as_u64()==Some(*native_id as u64)){current_roots.push(json!({"kind":"image","id":image["id"]}));}
                    else if anchor.children.iter().any(|node|crate::sheet_smart_art::graphic_data(node).is_some()){
                        let id=saved.as_ref().and_then(|source|source.projections.iter().find(|projection|projection.office_sheet_id==part.office_sheet_id&&projection.native_id==*native_id)).map(|projection|projection.author.id.clone()).unwrap_or_else(||format!("office-smart-art-{}-{native_id}",part.office_sheet_id));
                        current_roots.push(json!({"kind":"shape","id":id}));
                    }
                }
                continue;
            }
            let id=contract::native::native_id(anchor)?;if !ids.contains_key(&id.to_string()){continue;}
            if picture_groups.contains(&id){if let Some(image)=workbook.sheets[sheet_index].images.iter().find(|image|image["metadata"]["officeNativeImageId"].as_u64()==Some(id as u64)){current_roots.push(json!({"kind":"image","id":image["id"]}));}normalized_groups.insert(id);continue;}
            let resources=resources(&mut archive,&path,anchor,&drawing_relations,&types)?;
            let author=saved.as_ref().and_then(|s|s.projections.iter().find(|p|p.office_sheet_id==part.office_sheet_id&&p.native_id==id));
            let fresh=author.is_some_and(|p|contract::fingerprint(anchor,&resources).is_ok_and(|fingerprint|fingerprint==p.fingerprint)
                && p.theme_fingerprint.as_ref().is_none_or(|fingerprint|Some(fingerprint)==theme_fingerprint.as_ref()));
            if let Some(group)=anchor.children.iter().find(|node|contract::native::drawing(node,"grpSp")){
                if fresh{restored_caches.insert(id);}
                else if contract::native_groups::supported(group){
                    let mut embedded=crate::sheet_smart_art::read_embedded(&mut archive,&path,anchor,&sheet_id,part.office_sheet_id,saved.as_ref(),theme.clone())?;
                    match crate::office_ink::read_group_members(group, &ids, |member| dependencies(&mut archive, &path, member, &types)) {
                        Ok(ink) => embedded.extend(ink),
                        Err(error) => {
                            warnings.push(format!("SHEET_NATIVE_GROUP_INK: {}: {error}", part.name));
                            continue;
                        }
                    }
                    let mut decoded=contract::native_groups::read_with_embedded_shapes(anchor,&sheet_id,resources,&ids,&format!("office-sheet-{}",part.office_sheet_id),&embedded)?;
                    for group in &mut decoded.groups{
                        let Some(native)=group.get_mut("metadata").and_then(|metadata|metadata.get_mut("officeSheetGroupSource"))else{continue;};let mut container=Element::prefixed(contract::DRAWING_NS,"xdr","groupSource");
                        let properties=native.get("propertiesXml").and_then(serde_json::Value::as_str).ok_or_else(||contract::invalid("native group properties were not retained"))?;container.push(xml::parse(properties)?);
                        if let Some(nonvisual)=native.get("nonvisualXml").and_then(serde_json::Value::as_str){container.push(xml::parse(nonvisual)?);}
                        for extension in native.get("extensionsXml").and_then(serde_json::Value::as_array).into_iter().flatten(){container.push(xml::parse(extension.as_str().ok_or_else(||contract::invalid("native group extension is not XML"))?)?);}
                        native["package"]=serde_json::to_value(dependencies(&mut archive,&path,&container,&types)?).map_err(|error|contract::invalid(&error.to_string()))?;
                        if let Some(theme)=&theme{native["themeXml"]=json!(theme);}
                    }
                    let native_ids=contract::native::anchor_ids(anchor)?;
                    let retained=saved.as_ref().map(|source|source.projections.iter().filter(|projection|projection.office_sheet_id==part.office_sheet_id&&native_ids.contains(&projection.native_id)).map(|projection|projection.author.clone()).collect::<Vec<_>>()).unwrap_or_default();
                    if !retained.is_empty(){let root_id=decoded.root["id"].as_str().unwrap();if let Some(group)=decoded.groups.iter_mut().find(|group|group["id"].as_str()==Some(root_id)){group["metadata"]["retainedShapeAuthors"]=json!(retained);if let Some(source)=group_author{group["metadata"]["retainedDrawingState"]=source.state.clone();}}}
                    for mut shape in decoded.shapes{
                        if let Some(source)=shape.metadata.as_mut().and_then(|metadata|metadata.get_mut("officeShapeSource")){if let Some(theme)=&theme{source["themeXml"]=json!(theme);}}
                        if let Some(author)=saved.as_ref().and_then(|source|source.projections.iter().find(|projection|projection.office_sheet_id==part.office_sheet_id&&projection.author.id==shape.id)){shape.metadata.get_or_insert_with(||json!({}))["retainedShapeAuthors"]=json!([author.author]);}
                        let value=serde_json::to_value(shape).map_err(|error|contract::invalid(&error.to_string()))?;total=total.saturating_add(serde_json::to_vec(&value).map_err(|error|contract::invalid(&error.to_string()))?.len());count+=1;
                        if total>contract::MAX_BYTES||count>contract::MAX_SHAPES{return Err(contract::limit("native group members exceed import budget"));}
                        workbook.sheets[sheet_index].shapes.push(value);
                    }
                    for mut image in decoded.images{
                        if let Some(prior)=image_source.as_ref().and_then(|source|source.projections.iter().find(|projection|projection.office_sheet_id==part.office_sheet_id&&projection.author["id"]==image["id"])){
                            image["metadata"]["retainedImageAuthors"]=json!([prior.author]);
                        }
                        total=total.saturating_add(serde_json::to_vec(&image).map_err(|error|contract::invalid(&error.to_string()))?.len());count+=1;if total>contract::MAX_BYTES||count>contract::MAX_SHAPES{return Err(contract::limit("native mixed group images exceed budget"));}workbook.sheets[sheet_index].images.push(image);
                    }
                    for chart in decoded.charts{if let Some((index,_))=chart["nativeId"].as_u64().and_then(|id|chart_owners.get(&(id as u32))){if let Some(owner)=workbook.sheets[sheet_index].charts.iter_mut().find(|chart|chart.index==*index){owner.drawing_geometry=Some(chart["geometry"].clone());}}}
                    total=total.saturating_add(serde_json::to_vec(&decoded.groups).map_err(|error|contract::invalid(&error.to_string()))?.len());if total>contract::MAX_BYTES{return Err(contract::limit("native group source metadata exceeds 32 MiB"));}
                    normalized_groups.insert(id);current_groups.extend(decoded.groups);current_roots.push(decoded.root);continue;
                }else{continue;}
            }
            let mut shape=if fresh{author.unwrap().author.clone()}else{contract::native::read(anchor,&sheet_id,resources,&ids)?};shape.sheet_id=Some(sheet_id.clone());
            if !fresh { if let Some(source)=shape.metadata.as_mut().and_then(|m|m.get_mut("officeShapeSource")) { if let Some(theme)=&theme {source["themeXml"]=json!(theme);} } }
            if !fresh{if let Some(author)=author{let metadata=shape.metadata.get_or_insert_with(||json!({}));metadata["retainedShapeAuthors"]=json!([author.author]);warnings.push(format!("SHEET_SHAPE_NATIVE_EDITS: {} / {}; current native geometry/paint/resources take precedence",part.name,shape.id));}}
            let value=serde_json::to_value(&shape).map_err(|e|contract::invalid(&e.to_string()))?;
            total=total.saturating_add(serde_json::to_vec(&value).map_err(|e|contract::invalid(&e.to_string()))?.len());count+=1;
            if total>contract::MAX_BYTES||count>contract::MAX_SHAPES{return Err(contract::limit("imported workbook shapes exceed budget"));}
            workbook.sheets[sheet_index].shapes.push(value);
            current_roots.push(json!({"kind":"shape","id":shape.id}));
        }
        }
        if !group_fresh && let Some(order) = control_order && let Some(source) = workbook.native_slicers.as_mut() {
            let mut roots = current_roots.split_off(legacy_roots);
            let mut groups = current_groups.split_off(legacy_groups);
            let prior_count = groups.len();
            if order.restore(source, &path, &mut roots, &mut groups).is_some() {
                count += groups.len().saturating_sub(prior_count);
                let bytes = serde_json::to_vec(&(&roots, &groups)).map_err(|error| contract::invalid(&error.to_string()))?;
                if count > contract::MAX_SHAPES || bytes.len() > contract::MAX_BYTES {
                    return Err(contract::limit("worksheet control groups exceed drawing budget"));
                }
            } else {
                warnings.push(format!("SHEET_NATIVE_CONTROL_ORDER: {} ambiguous group owners, retaining standalone controls", part.name));
            }
            current_roots.extend(roots);
            current_groups.extend(groups);
        }
        if group_fresh {
            if let Some(state)=workbook.sheets[sheet_index].drawing_state.as_mut() {
                if let Some(roots)=state["rootOrder"].as_array_mut(){roots.extend(current_roots);}
                if let Some(groups)=state["groups"].as_array_mut(){groups.extend(current_groups);}
            }
        } else if !current_roots.is_empty(){
            workbook.sheets[sheet_index].drawing_state=Some(json!({"version":1,"revision":0,"groups":current_groups,"rootOrder":current_roots}));
        }
        for anchor in &drawing.children {
            if !anchor.children.iter().any(|n|contract::native::drawing(n,"grpSp")){continue;}
            if contract::native::native_id(anchor).is_ok_and(|id|picture_groups.contains(&id)){continue;}
            if contract::native::native_id(anchor).is_ok_and(|id|restored_caches.contains(&id)){continue;}
            if contract::native::native_id(anchor).is_ok_and(|id|normalized_groups.contains(&id)){continue;}
            if group_fresh&&contract::native::anchor_ids(anchor)?.first().is_some_and(|id|group_author.unwrap().native_group_ids.contains(id)){continue;}
            let resources=resources(&mut archive,&path,anchor,&drawing_relations,&types)?;
            let current_ids=contract::native::anchor_ids(anchor)?;
            let previous=saved.as_ref().and_then(|s|s.retained_anchors.iter().find(|p|p.office_sheet_id==part.office_sheet_id&&current_ids.first()==Some(&p.native_id)));
            let mut retained_authors=previous.map(|p|p.source.retained_authors.clone()).unwrap_or_default();
            if let Some(saved)=&saved{for projection in saved.projections.iter().filter(|p|p.office_sheet_id==part.office_sheet_id&&current_ids.contains(&p.native_id)){
                if !retained_authors.iter().any(|shape|shape.id==projection.author.id){retained_authors.push(projection.author.clone());}
            }}
            let retained_drawing_state=group_author.map(|p|p.state.clone()).or_else(||previous.and_then(|p|p.source.retained_drawing_state.clone()));
            let package=dependencies(&mut archive,&path,anchor,&types)?;
            let source=contract::native::NativeAnchor {version:1,anchor_xml:anchor.render(),resources,native_id_to_shape_id:ids.clone(),theme_xml:theme.clone(),retained_authors,retained_drawing_state,package:Some(package)};
            contract::native::anchor_ids(anchor)?;
            total=total.saturating_add(serde_json::to_vec(&source).map_err(|e|contract::invalid(&e.to_string()))?.len());
            if total>contract::MAX_BYTES{return Err(contract::limit("retained drawing containers exceed 32 MiB"));}
            workbook.sheets[sheet_index].native_drawing_anchors.push(source);
            warnings.push(format!("SHEET_SHAPE_NATIVE_GROUP_PENDING: {} grouped drawing XML/resources retained; full editor normalization remains pending",part.name));
        }
    }Ok(warnings)
}
