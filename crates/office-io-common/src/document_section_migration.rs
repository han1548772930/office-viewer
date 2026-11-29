//! Shared, atomic policy for two verified legacy section-geometry source flags.
//! XML vocabulary/namespace readers remain in their native IO adapters.
use serde::{Serialize,Deserialize};
use serde_json::{Value,json};

pub const LEGACY_EXPLICIT_COLUMNS:&str="explicitSectionColumnWidths";
pub const LEGACY_IMPLICIT_GAP:&str="implicitSectionColumnGap";
const OLD_WIDTHS:&str=LEGACY_EXPLICIT_COLUMNS;
const OLD_GAP:&str=LEGACY_IMPLICIT_GAP;
fn get<'a>(value:&'a Value,key:&str)->&'a Value{value.get(key).unwrap_or(&Value::Null)}
fn invalid(message:&str)->String{format!("DOCX_SECTION_GEOMETRY: {message}")}
fn same_number(left:&Value,right:&Value)->bool{left.as_f64().zip(right.as_f64()).is_some_and(|(left,right)|left.is_finite()&&right.is_finite()&&(left-right).abs()<1e-6)}

#[derive(Debug,Clone,Serialize,Deserialize)]
#[serde(rename_all="camelCase")]
pub struct DocumentSectionColumn{pub width:f64,pub padding_end:f64}
pub struct DocumentSectionColumnsSource{pub count:u32,pub gap:f64,pub columns:Option<Vec<DocumentSectionColumn>>,pub xml:String}

pub fn migrate_document_section_geometry(model:&mut Value,read:impl Fn(&str,bool)->Result<DocumentSectionColumnsSource,String>)->Result<usize,String>{
    let source=get(get(get(model,"metadata"),"source"),"sectionLayout");
    let Some(sections)=source.as_array()else{if source.is_null(){return Ok(0);}return Err(invalid("section layout source must be an array"));};
    for section in sections{if get(section,"geometry").get("unsupportedFeatures").is_some_and(|flags|!flags.is_array()){
        return Err(invalid("section source flags must be a typed array"));
    }}
    if !sections.iter().any(|section|get(get(section,"geometry"),"unsupportedFeatures").as_array().is_some_and(|values|!values.is_empty())){return Ok(0);}
    let blocks=get(model,"blocks").as_array().ok_or_else(||invalid("legacy document has no block array"))?;
    let markers=blocks.iter().enumerate().filter_map(|(index,block)|(get(block,"type").as_str()==Some("sectionBreak")).then_some(index)).collect::<Vec<_>>();
    if sections.len()!=markers.len()+1{return Err(invalid("legacy section source has no unique marker mapping"));}
    let mut pending=Vec::new();
    for (index,section) in sections.iter().enumerate(){
        let geometry=get(section,"geometry");let Some(flags)=get(geometry,"unsupportedFeatures").as_array().filter(|values|!values.is_empty())else{continue;};
        if get(geometry,"version").as_u64()!=Some(1)||flags.iter().any(|flag|!matches!(flag.as_str(),Some(OLD_WIDTHS|OLD_GAP))){
            return Err(invalid("unrecognized or still-unmapped section geometry cannot be migrated"));
        }
        let setup=if index==0{get(model,"sectionSetup")}else{get(get(&blocks[markers[index-1]],"sectionBreak"),"setup")};
        if !setup.is_null()&&!setup.is_object(){return Err(invalid("legacy section setup must be an object"));}
        let own=setup.get("columnSource");
        if own.is_some_and(|source|get(source,"version").as_u64()!=Some(1)){return Err(invalid("legacy current column source version is invalid"));}
        let xml=own.and_then(|value|get(value,"xml").as_str()).or_else(||get(section,"sectionPropertiesXml").as_str()).ok_or_else(||invalid("legacy column source is unavailable"))?;
        if xml.len()>1024*1024{return Err(invalid("legacy column source exceeds its admission budget"));}
        let native=read(xml,own.is_some())?;
        let count=native.count;let gap=native.gap;let columns=native.columns;
        if count==0||count>45||!gap.is_finite()||gap<0.0||gap>1e6||native.xml.len()>1024*1024
            ||columns.as_ref().is_some_and(|columns|columns.len()!=count as usize||columns.iter().any(|column|
                !column.width.is_finite()||column.width<=0.0||column.width>1e6||!column.padding_end.is_finite()||column.padding_end<0.0||column.padding_end>1e6)){
            return Err(invalid("native migration reader returned incomplete geometry"));
        }
        let mut next=setup.as_object().cloned().unwrap_or_default();
        // A current complete column capsule accompanies the current domain
        // intent. A legacy source can fill only verifiable unchanged defaults.
        if own.is_none(){
            let authored_columns=setup.get("columnProperties").is_some();
            if !authored_columns{
                for (key,current) in [("columnCount",json!(count)),("columnGap",json!(gap))]{
                    if let Some(value)=setup.get(key){
                        let baseline=geometry.get(key);
                        if !same_number(value,&current)&&!baseline.is_some_and(|baseline|same_number(value,baseline)){return Err(invalid("legacy column settings conflict with current native source; explicit mapping is required"));}
                    }
                    next.insert(key.into(),current);
                }
                if let Some(columns)=&columns{next.insert("columnProperties".into(),json!(columns));}
                else{next.remove("columnProperties");}
            }
            next.insert("columnSource".into(),json!({"version":1,"xml":native.xml}));
        }
        pending.push((index,Value::Object(next)));
    }
    // Stage every section before publishing anything to the owned candidate.
    for (index,setup) in &pending{
        if *index==0{model["sectionSetup"]=setup.clone();}
        else{model["blocks"][markers[*index-1]]["sectionBreak"]["setup"]=setup.clone();}
        model["metadata"]["source"]["sectionLayout"][*index]["geometry"]["unsupportedFeatures"]=json!([]);
    }
    Ok(pending.len())
}

