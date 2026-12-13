//! Read actual current section geometry in expanded OOXML names. The complete
//! sectPr remains retained by the existing source DTO for unmodeled properties.
use std::collections::BTreeMap;

use office_io_common::{chart_xml::{self,Node},document_content_controls::{word,word_attribute}};

use crate::{document_format_sidecar::parse_xml,document_native_xml::{complete_fragment,scope},model::{DocumentSectionGeometryPayload,DocumentSectionColumnPayload}};

fn error(message:&str)->String{format!("DOCX_SECTION_GEOMETRY: {message}")}
fn child<'a>(root:&'a Node,name:&str)->Result<Option<&'a Node>,String>{
    let mut nodes=root.children.iter().filter(|node|word(node,name));let first=nodes.next();
    if nodes.next().is_some(){return Err(error("duplicate section geometry property"));}Ok(first)
}
fn value(node:Option<&Node>,key:&str)->Result<Option<u32>,String>{
    node.and_then(|node|word_attribute(node,key)).map(|value|value.parse::<u32>().map_err(|_|error("section measurement must be an unsigned native integer"))).transpose()
}
fn pixels(node:Option<&Node>,key:&str)->Result<Option<f64>,String>{Ok(value(node,key)?.map(|value|f64::from(value)/15.0))}
fn contains_word_content(node:&Node)->bool{word(node,&node.name)||node.children.iter().any(contains_word_content)}

pub(crate) fn read(xml:Option<&str>,inherited:&BTreeMap<String,String>)->Result<Option<DocumentSectionGeometryPayload>,String>{
    let Some(xml)=xml else{return Ok(None);};
    let raw=parse_xml(xml)?;let xml=complete_fragment(xml,&raw,&scope(&raw,inherited))?;
    let root=chart_xml::parse(&xml)?;
    if !word(&root,"sectPr"){return Err(error("invalid section root"));}
    // Keep signed increments and line pitch in their native integer units.
    let grid = child(&root, "docGrid")?;
    let measure = |key: &str| grid.and_then(|node| word_attribute(node, key))
        .map(|raw| raw.parse::<i32>().map_err(|_| error("invalid signed document grid measurement")))
        .transpose();
    let grid_char_space_4096 = measure("charSpace")?;
    let grid_line_pitch_twips = measure("linePitch")?;
    let grid_type = match grid.and_then(|node| word_attribute(node, "type")) {
        None => None,
        Some("default") => Some(0),
        Some("lines") => Some(1),
        Some("linesAndChars") => Some(2),
        Some("snapToChars") => Some(3),
        Some(_) => return Err(error("invalid document grid type")),
    };
    let size=child(&root,"pgSz")?;let margins=child(&root,"pgMar")?;let columns=child(&root,"cols")?;
    let children=columns.map(|columns|columns.children.iter().filter(|node|word(node,"col")).collect::<Vec<_>>()).unwrap_or_default();
    let unequal=match columns.and_then(|columns|word_attribute(columns,"equalWidth")){None|Some("1"|"true"|"on")=>false,Some("0"|"false"|"off")=>true,_=>return Err(error("invalid equal-width switch"))};
    let count=if unequal{Some(children.len()as u32)}else{value(columns,"num")?.or(Some(1))};
    if count.is_some_and(|count|count==0||count>45){return Err(error("section column count must be between 1 and 45"));}
    let mut unsupported=Vec::new();
    if columns.is_some_and(|columns|!columns.text.trim().is_empty()||columns.children.iter().any(|node|
        if word(node,"col"){!node.text.trim().is_empty()||node.children.iter().any(contains_word_content)}else{contains_word_content(node)})){
        unsupported.push("unmappedNativeSectionColumnContent".into());
    }
    let mut column_properties=None;
    if unequal{
        if children.is_empty()||children.len()>45{return Err(error("explicit section columns need between 1 and 45 native column definitions"));}
        let mut result=Vec::new();
        for node in &children{
            if let Some(width)=pixels(Some(node),"w")?.filter(|width|*width>0.0){result.push(DocumentSectionColumnPayload{width,padding_end:pixels(Some(node),"space")?.unwrap_or(0.0)});}
            else{unsupported.push("missingExplicitSectionColumnWidth".into());break;}
        }
        if result.len()==children.len(){column_properties=Some(result);}
    }
    // Fit metadata preserves oversized author intent only while both the
    // current native columns and their real page-width context still match.
    if let Some(author)=columns.and_then(|node|node.attribute_ns("urn:office-studio:section-columns:1","author")).filter(|value|value.len()<=1024*1024)
        .and_then(|value|serde_json::from_str::<serde_json::Value>(value).ok()){
        let host=value(size,"w")?.zip(value(margins,"left")?).zip(value(margins,"right")?).and_then(|((width,left),right)|width.checked_sub(left)?.checked_sub(right));
        let native=children.iter().map(|node|Ok(serde_json::json!([value(Some(node),"w")?,value(Some(node),"space")?.unwrap_or(0)]))).collect::<Result<Vec<_>,String>>()?;
        if unequal&&host.is_some()&&author["version"]==1&&author["hostTwips"].as_u64()==host.map(u64::from)&&author["native"]==serde_json::json!(native){
            if let Some(source)=author["columns"].as_array().filter(|columns|columns.len()==children.len()){
                let original=source.iter().map(|column|{
                    let width=column["width"].as_f64().filter(|value|value.is_finite()&&*value>0.0&&*value<=1e6)?;
                    let padding_end=column["paddingEnd"].as_f64().filter(|value|value.is_finite()&&*value>=0.0&&*value<=1e6)?;
                    Some(DocumentSectionColumnPayload{width,padding_end})
                }).collect::<Option<Vec<_>>>();
                if original.is_some(){column_properties=original;}
            }
        }
    }
    let column_source=columns.map(|_|{
        let raw=parse_xml(&xml)?;
        let node=raw.children.iter().zip(&root.children).find(|(_,node)|word(node,"cols")).map(|(raw,_)|raw).ok_or_else(||error("native columns source cannot be addressed"))?;
        Ok::<_,String>(serde_json::json!({"version":1,"xml":complete_fragment(&xml,node,&scope(node,&scope(&raw,&BTreeMap::new())))?}))
    }).transpose()?;
    let orientation=size.and_then(|node|word_attribute(node,"orient")).map(str::to_owned);
    if orientation.as_deref().is_some_and(|orientation|!matches!(orientation,"portrait"|"landscape")){return Err(error("invalid page orientation"));}
    let section_start=child(&root,"type")?.and_then(|node|word_attribute(node,"val")).map(str::to_owned);
    if section_start.as_deref().is_some_and(|kind|!matches!(kind,"nextPage"|"continuous"|"nextColumn"|"evenPage"|"oddPage")){return Err(error("invalid native section start"));}
    let separator=columns.and_then(|node|word_attribute(node,"sep")).map(|value|match value{"0"|"false"|"off"=>Ok("none".into()),"1"|"true"|"on"=>Ok("line".into()),_=>Err(error("invalid native column separator"))}).transpose()?;
    Ok(Some(DocumentSectionGeometryPayload{version:1,grid_type,grid_char_space_4096,grid_line_pitch_twips,width:pixels(size,"w")?,height:pixels(size,"h")?,margin_top:pixels(margins,"top")?,margin_right:pixels(margins,"right")?,
        margin_bottom:pixels(margins,"bottom")?,margin_left:pixels(margins,"left")?,orientation,column_count:count,column_gap:Some(pixels(columns,"space")?.unwrap_or(48.0)),column_separator:separator,column_properties,column_source,
        page_number_start:value(child(&root,"pgNumType")?,"start")?,section_start,unsupported_features:unsupported}))
}

#[cfg(test)]
mod tests{
    use super::*;
    const WORD:&str="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    #[test]
    fn current_grid_uses_the_inherited_word_prefix_and_preserves_explicit_zero() {
        let scope = BTreeMap::from([("d".into(), WORD.into()), ("f".into(), "urn:other".into())]);
        for (index, kind) in ["default", "lines", "linesAndChars", "snapToChars"].iter().enumerate() {
            let xml = format!(r#"<d:sectPr><f:docGrid d:type="invalid"/><d:docGrid d:type="{kind}" d:charSpace="-4096"/>
                <d:sectPrChange><d:sectPr><d:docGrid d:type="invalid"/></d:sectPr></d:sectPrChange></d:sectPr>"#);
            let geometry = read(Some(&xml), &scope).unwrap().unwrap();
            assert_eq!(geometry.grid_type, Some(index as u8));
            assert_eq!(geometry.grid_char_space_4096, Some(-4096));
            assert_eq!(geometry.grid_line_pitch_twips, None);
        }
        let omitted = read(Some(r#"<d:sectPr><d:docGrid f:type="lines"/></d:sectPr>"#), &scope).unwrap().unwrap();
        assert!(serde_json::to_value(omitted).unwrap().get("gridType").is_none());
        for leaf in [r#"<d:docGrid d:charSpace="2147483648"/>"#, r#"<d:docGrid d:linePitch="12px"/>"#, "<d:docGrid/><d:docGrid/>", r#"<d:docGrid d:type="3"/>"#] {
            assert!(read(Some(&format!("<d:sectPr>{leaf}</d:sectPr>")), &scope).is_err());
        }
    }
    #[test]
    fn strict_aliases_and_zero_margins_map_current_geometry_without_foreign_name_collisions(){
        let xml="<q:sectPr xmlns:q=\"http://purl.oclc.org/ooxml/wordprocessingml/main\" xmlns:f=\"urn:foreign\"><f:pgSz q:w=\"1\"/><q:pgSz q:w=\"9000\" q:h=\"12000\" q:orient=\"landscape\"/><q:pgMar q:left=\"0\" q:right=\"450\"/><q:cols q:num=\"2\" q:space=\"300\" q:sep=\"1\"/><q:pgNumType q:start=\"3\"/></q:sectPr>";
        let value=read(Some(xml),&BTreeMap::new()).unwrap().unwrap();assert_eq!(value.width,Some(600.0));assert_eq!(value.margin_left,Some(0.0));assert_eq!(value.margin_right,Some(30.0));assert_eq!(value.column_count,Some(2));assert_eq!(value.column_gap,Some(20.0));assert_eq!(value.page_number_start,Some(3));
    }
    #[test]
    fn duplicate_properties_and_invalid_native_measurements_cannot_guess_a_geometry(){
        for content in ["<w:pgSz w:w=\"bad\"/>","<w:pgSz/><w:pgSz/>","<w:cols w:num=\"-1\"/>","<w:pgSz w:orient=\"sideways\"/>"]{
            assert!(read(Some(&format!("<w:sectPr xmlns:w=\"{WORD}\">{content}</w:sectPr>")),&BTreeMap::new()).is_err());
        }
    }
    #[test]
    fn explicit_unequal_columns_map_current_widths_while_equal_width_children_are_dormant(){
        for unequal in [false,true]{let xml=format!("<w:sectPr xmlns:w=\"{WORD}\"><w:cols w:equalWidth=\"{}\" w:num=\"2\" w:space=\"300\"><w:col w:w=\"2000\"/><w:col w:w=\"4000\"/></w:cols></w:sectPr>",u8::from(!unequal));
            let result=read(Some(&xml),&BTreeMap::new()).unwrap().unwrap();assert_eq!(result.column_count,Some(2));assert!(result.unsupported_features.is_empty());
            if unequal{let columns=result.column_properties.unwrap();assert_eq!(columns[0].width,2000.0/15.0);assert_eq!(columns[1].width,4000.0/15.0);assert_eq!(columns[0].padding_end,0.0);}else{assert!(result.column_properties.is_none());}
            assert!(result.column_source.unwrap()["xml"].as_str().unwrap().contains("4000"));
        }
    }
    #[test]
    fn schema_defaults_are_global_720_twips_and_per_column_zero_with_equal_width_default_true(){
        for content in ["<w:cols w:num=\"2\"/>","<w:cols w:num=\"2\"><w:col w:w=\"1\"/><w:col w:w=\"2\"/></w:cols>"]{
            let xml=format!("<w:sectPr xmlns:w=\"{WORD}\">{content}</w:sectPr>");let result=read(Some(&xml),&BTreeMap::new()).unwrap().unwrap();
            assert_eq!(result.column_count,Some(2));assert_eq!(result.column_gap,Some(48.0));assert!(result.column_properties.is_none());assert!(result.unsupported_features.is_empty());
        }
    }
    #[test]
    fn missing_explicit_width_preserves_source_and_records_an_unmapped_geometry_instead_of_guessing(){
        let xml=format!("<w:sectPr xmlns:w=\"{WORD}\"><w:cols w:equalWidth=\"0\"><w:col/><w:col w:w=\"3000\"/></w:cols></w:sectPr>");
        let result=read(Some(&xml),&BTreeMap::new()).unwrap().unwrap();assert!(result.column_properties.is_none());assert_eq!(result.unsupported_features,vec!["missingExplicitSectionColumnWidth"]);
        assert!(result.column_source.unwrap()["xml"].as_str().unwrap().contains("<w:col/>"));
    }
    #[test]
    fn strict_alias_explicit_columns_resolve_expanded_names_and_ignore_foreign_attribute_collisions(){
        let xml="<q:sectPr xmlns:q=\"http://purl.oclc.org/ooxml/wordprocessingml/main\" xmlns:f=\"urn:foreign\"><q:cols q:equalWidth=\"off\" q:num=\"99\"><f:col q:w=\"1\"/><q:col f:w=\"1\" q:w=\"1500\"/><q:col q:w=\"4500\" q:space=\"120\"/></q:cols></q:sectPr>";
        let result=read(Some(xml),&BTreeMap::new()).unwrap().unwrap();assert_eq!(result.column_count,Some(2));let columns=result.column_properties.unwrap();assert_eq!(columns[0].width,100.0);assert_eq!(columns[1].width,300.0);assert_eq!(columns[1].padding_end,8.0);
    }
    fn authored_columns()->String{
        let author=serde_json::json!({"version":1,"hostTwips":7500,"native":[[3000,0],[4500,150]],"columns":[{"width":400,"paddingEnd":40},{"width":600,"paddingEnd":10}]}).to_string().replace('&',"&amp;").replace('"',"&quot;");
        format!("<w:sectPr xmlns:w=\"{WORD}\" xmlns:o=\"urn:office-studio:section-columns:1\"><w:pgSz w:w=\"9000\"/><w:pgMar w:left=\"750\" w:right=\"750\"/><w:cols w:equalWidth=\"0\" o:author=\"{author}\"><w:col w:w=\"3000\" w:space=\"0\"/><w:col w:w=\"4500\" w:space=\"150\"/></w:cols></w:sectPr>")
    }
    #[test]
    fn author_intent_is_restored_only_against_the_actual_native_width_gap_and_host_baseline(){
        let xml=authored_columns();let result=read(Some(&xml),&BTreeMap::new()).unwrap().unwrap();let columns=result.column_properties.unwrap();assert_eq!(columns[0].width,400.0);assert_eq!(columns[1].width,600.0);assert_eq!(columns[0].padding_end,40.0);
        for changed in [xml.replace("w:w=\"3000\"","w:w=\"3150\""),xml.replace("w:space=\"0\"","w:space=\"15\""),xml.replace("w:left=\"750\"","w:left=\"900\""),xml.replace("w:w=\"9000\"","w:w=\"9100\""),xml.replace(" w:right=\"750\"","")]{
            let current=read(Some(&changed),&BTreeMap::new()).unwrap().unwrap().column_properties.unwrap();assert!(current[0].width<400.0);assert_eq!(current[1].width,300.0);
        }
        let equal=read(Some(&xml.replace("w:equalWidth=\"0\"","w:equalWidth=\"1\"")),&BTreeMap::new()).unwrap().unwrap();assert!(equal.column_properties.is_none());
    }
    #[test]
    fn malformed_or_unknown_author_descriptors_leave_current_native_columns_authoritative(){
        for change in [authored_columns().replace("&quot;version&quot;:1","&quot;version&quot;:2"),authored_columns().replace("&quot;width&quot;:400","&quot;width&quot;:-1"),authored_columns().replace("o:author=\"{","o:author=\"invalid{")]{
            let result=read(Some(&change),&BTreeMap::new()).unwrap().unwrap();assert_eq!(result.column_properties.unwrap()[0].width,200.0);
        }
    }
    #[test]
    fn unmapped_word_content_is_retained_but_cannot_be_exported_as_only_column_properties(){
        for content in ["<w:p/>","<w:col w:w=\"3000\"><w:p/></w:col>","<f:future xmlns:f=\"urn:future\"><w:p/></f:future>"]{
            let xml=format!("<w:sectPr xmlns:w=\"{WORD}\"><w:cols>{content}</w:cols></w:sectPr>");let result=read(Some(&xml),&BTreeMap::new()).unwrap().unwrap();assert_eq!(result.unsupported_features,vec!["unmappedNativeSectionColumnContent"]);assert!(result.column_source.unwrap()["xml"].as_str().unwrap().contains("w:p"));
        }
    }
    #[test]
    fn column_count_and_native_switches_reject_invalid_or_unbounded_geometry(){
        for content in ["<w:cols w:num=\"0\"/>","<w:cols w:num=\"46\"/>","<w:cols w:equalWidth=\"maybe\"/>","<w:cols w:equalWidth=\"0\"/>","<w:cols w:equalWidth=\"0\"><w:col w:w=\"NaN\"/></w:cols>"]{
            assert!(read(Some(&format!("<w:sectPr xmlns:w=\"{WORD}\">{content}</w:sectPr>")),&BTreeMap::new()).is_err());
        }
    }
}


#[cfg(test)]
#[test]
fn doc_grid_stays_in_native_section_properties_across_two_edited_exports() {
    use serde_json::{Value, json};

    let xml = r#"<w:sectPr><w:docGrid w:type="snapToChars" w:linePitch="360" w:charSpace="-4096"/></w:sectPr>"#;
    let mut model = json!({
        "kind":"document", "name":"grid",
        "blocks":[{"id":"body","type":"paragraph","runs":[{"id":"run","text":"initial"}]}],
        "metadata":{"source":{"sectionLayout":[{"sectionPropertiesXml":xml}]},
            "officeSectionLayoutOwners":{"version":1,"ids":["first"]}}
    });
    for (text, width) in [("edit one", 620), ("edit two", 640)] {
        model["blocks"][0]["runs"][0]["text"] = json!(text);
        model["sectionSetup"] = json!({"width":width,"columnCount":2});
        let (bytes, _) = office_writer::export_docx_bytes(&model.to_string()).unwrap();
        let dto = crate::parser::parse_document_bytes(&bytes, "grid.docx").unwrap();
        let mut dto = serde_json::to_value(dto).unwrap();
        let layout = dto["payload"]["data"]["sectionLayout"].take();
        let section = &layout[0];
        assert_eq!(section["geometry"]["gridType"], 3);
        assert_eq!(section["geometry"]["gridCharSpace4096"], -4096);
        assert_eq!(section["geometry"]["gridLinePitchTwips"], 360);
        assert_eq!(section["geometry"]["columnCount"], 2);
        assert_eq!(section["geometry"]["width"].as_f64(), Some(f64::from(width)));
        let xml = section["sectionPropertiesXml"].as_str().unwrap();
        for value in ["snapToChars", "-4096", "360"] {
            assert!(xml.contains(value));
        }
        assert_ne!(layout, Value::Null);
        model["metadata"]["source"]["sectionLayout"] = layout;
    }
}
