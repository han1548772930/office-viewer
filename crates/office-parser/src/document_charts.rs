//! Current Word chart parts and embedded XLSX data become the typed document
//! chart owner. Native caches cover linked/literal charts, while the complete
//! OPC closure always remains available for exact untouched native writeback.
use super::*;
use std::collections::HashMap;
use office_io_common::chart_xml::{self,Node};
const CHART_NS:&str="http://schemas.openxmlformats.org/drawingml/2006/chart";

fn scalar(cell:&rxls::Cell)->Value{match cell{rxls::Cell::Text(value)=>json!(value),rxls::Cell::Number(value)|rxls::Cell::Date(value)=>json!(value),rxls::Cell::Bool(value)=>json!(value),rxls::Cell::Formula{cached,..}=>scalar(cached),rxls::Cell::Error(_)=>Value::Null}}
fn points(node:&Node)->Result<Vec<Value>,String>{
    let numeric=node.name=="numRef"||node.name=="numLit"||node.descendants("numCache").len()>0;
    let values=node.descendants("pt");let count=node.descendants("ptCount").iter().filter_map(|node|node.attrs.get("val").and_then(|value|value.parse::<usize>().ok())).max().unwrap_or(0).max(values.iter().filter_map(|node|node.attrs.get("idx").and_then(|value|value.parse::<usize>().ok()).map(|value|value+1)).max().unwrap_or(0));
    if count>1_000_000{return Err(invalid("native chart data point count exceeds budget"));}let mut result=vec![Value::Null;count];
    for value in values{let index=value.attrs.get("idx").and_then(|value|value.parse::<usize>().ok()).filter(|index|*index<count).ok_or_else(||invalid("native chart data point has an invalid index"))?;let value=value.child("v").map(|node|node.text.as_str()).unwrap_or("");result[index]=if numeric{value.parse::<f64>().ok().filter(|value|value.is_finite()).map(|value|json!(value)).unwrap_or_else(||json!(value))}else{json!(value)};}
    Ok(result)
}
fn reference(node:Option<&Node>)->Option<&str>{node?.descendants("f").into_iter().next().map(|node|node.text.as_str())}
fn range(value:&str)->Option<(String,u32,u16,u32,u16)>{
    let(sheet,cells)=value.rsplit_once('!')?;let sheet=sheet.trim_matches('\'').replace("''","'");let sheet=sheet.rsplit(']').next().unwrap_or(&sheet).to_owned();
    fn point(value:&str)->Option<(u32,u16)>{let value=value.replace('$',"");let letters=value.bytes().take_while(u8::is_ascii_alphabetic).count();if letters==0{return None;}let mut column=0u32;for byte in value.as_bytes().get(..letters)?{column=column.checked_mul(26)?.checked_add(u32::from(byte.to_ascii_uppercase()-b'A'+1))?;}let row=value.get(letters..)?.parse::<u32>().ok()?.checked_sub(1)?;Some((row,u16::try_from(column.checked_sub(1)?).ok()?))}
    let(first,last)=cells.split_once(':').unwrap_or((cells,cells));let(a,b)=point(first)?;let(c,d)=point(last)?;(a<=c&&b<=d&&u64::from(c-a+1)*u64::from(d-b+1)<=1_000_000).then_some((sheet,a,b,c,d))
}
fn vector(node:Option<&Node>,workbook:Option<&rxls::Workbook>)->Result<Vec<Value>,String>{
    let Some(node)=node else{return Ok(Vec::new());};
    if let Some((sheet,first_row,first_col,last_row,last_col))=reference(Some(node)).and_then(range){if let Some(sheet)=workbook.and_then(|workbook|workbook.sheets.iter().find(|candidate|candidate.name==sheet)){
        return Ok((first_row..=last_row).flat_map(|row|(first_col..=last_col).map(move|col|sheet.cell(row,col).map(scalar).unwrap_or(Value::Null))).collect());
    }}
    let body=node.children.iter().find(|node|["numRef","strRef","numLit","strLit","multiLvlStrRef"].contains(&node.name.as_str())).unwrap_or(node);points(body)
}
pub(super) fn read(archive:&mut ZipArchive<Cursor<&[u8]>>,owner:&str,graphic:&Element,geometry:shapes::Affine,placement:Value,previous:Option<&Value>,theme_xml:Option<&String>)->Result<Value,String>{
    let chart=graphic.descendants("chart").into_iter().find(|node|node.is(CHART_NS,"chart")).ok_or_else(||invalid("Word chart graphic has no actual chart reference"))?;
    let relation=chart.attribute_ns(shapes::REL_NS,"id").ok_or_else(||invalid("Word chart has no typed relationship"))?;
    let relationships=super::relations(archive,owner)?;let package=super::package(archive,owner,graphic,&relationships)?;
    let relation=package.relationships.iter().find(|value|value.id==relation&&!value.external&&opc::relationship_is(&value.kind,"chart")).ok_or_else(||invalid("Word chart relationship has the wrong type/target"))?;
    let path=opc::resolve_target(owner,&relation.target)?;let part=package.parts.iter().find(|part|part.part_name==path).ok_or_else(||invalid("Word chart part is missing"))?;
    let source=opc::decode_xml_text(&native_package::decode(&part.data_base64)?,native_package::MAX_PART_BYTES)?.0;let root=chart_xml::parse(&source)?;
    let mut theme=HashMap::new();
    if let Some(source)=theme_xml{let root=xml::parse(source)?;for scheme in root.descendants("clrScheme"){for entry in scheme.children{if let Some(value)=entry.children.first().and_then(|color|color.attribute_ns("","val").or_else(||color.attribute_ns("","lastClr"))){theme.insert(entry.name.clone(),value.to_owned());}}}}
    let parsed=crate::native_chart::read(0,&source,&theme)?;let payload=parsed.payload;
    let embedded=root.descendants("externalData").into_iter().find_map(|node|node.attribute_ns(shapes::REL_NS,"id").map(str::to_owned)).and_then(|id|part.relationships.iter().find(|relation|relation.id==id&&!relation.external&&opc::relationship_is(&relation.kind,"package"))).map(|relation|opc::resolve_target(&part.part_name,&relation.target)).transpose()?.and_then(|target|package.parts.iter().find(|part|part.part_name==target));
    let workbook_bytes=embedded.map(|part|native_package::decode(&part.data_base64)).transpose()?;let workbook=workbook_bytes.as_deref().map(rxls::Workbook::open).transpose().map_err(|error|invalid(&format!("embedded chart workbook: {error}")))?;
    let mut fields=vec![json!("Category")];let mut columns=Vec::<Vec<Value>>::new();let mut values=Vec::new();let mut options=payload.options.unwrap_or_default();
    let plots=root.descendants("ser");
    for(index,series)in plots.iter().enumerate(){
        let category=series.child("xVal").or_else(||series.child("cat"));let value=series.child("yVal").or_else(||series.child("val"));
        if index==0{columns.push(vector(category,workbook.as_ref())?);}
        let name=vector(series.child("tx"),workbook.as_ref())?.first().and_then(Value::as_str).map(str::to_owned).or_else(||payload.series.get(index).and_then(|series|series.name.clone())).unwrap_or_else(||format!("Series {}",index+1));
        fields.push(json!(name));columns.push(vector(value,workbook.as_ref())?);values.push(fields.len()-1);
        if let Some(series)=payload.series.get(index){if let Some(style)=&series.options{options.series.insert(fields.len()-1,style.clone());}for trend in &series.trendlines{let mut trend=trend.clone();trend.series_index=fields.len()-1;options.trendlines.push(trend);}for error in &series.error_bars{let mut error=error.options.clone();error.series_index=fields.len()-1;options.error_bars.push(error);}}
        if let Some(bubble)=series.child("bubbleSize"){fields.push(json!(format!("Bubble size {}",index+1)));columns.push(vector(Some(bubble),workbook.as_ref())?);}
    }
    if columns.is_empty(){return Err(invalid("native Word chart has no readable data series"));}
    let count=columns.iter().map(Vec::len).max().unwrap_or(0);if fields.len()>1000||count>250000||count.saturating_mul(fields.len())>2_000_000{return Err(invalid("Word chart tabular data exceeds the typed document budget"));}
    if columns[0].is_empty(){columns[0]=(0..count).map(|index|json!(index+1)).collect();}
    let records=(0..count).map(|row|columns.iter().map(|column|column.get(row).cloned().unwrap_or(Value::Null)).collect::<Vec<_>>()).collect::<Vec<_>>();
    let id=previous.and_then(|author|author.get("id")).and_then(Value::as_str).map(str::to_owned).unwrap_or_else(||format!("office-chart-{owner}-{}",geometry.matrix.e));
    let mut author=json!({"id":id,"type":payload.kind,"data":{"fields":fields,"records":records,"date1904":workbook.as_ref().map(|workbook|workbook.date1904).unwrap_or(false)},"geometry":geometry,"placement":placement,"title":payload.title.unwrap_or_default(),"subtitle":payload.subtitle.unwrap_or_default(),"palette":[],"options":options,"legend":{"visible":payload.legend,"position":payload.legend_position.unwrap_or_else(||"bottom".into())},"categoryField":0,"valueFields":values,"seriesToCategory":{},"xAxis":payload.x_axis,"yAxis":payload.y_axis,"revision":0,"metadata":{"officeDocumentChartSource":{"version":1,"graphicDataXml":graphic.render(),"package":package,"themeXml":theme_xml,"nativeChartXml":source,"unresolved":payload.unsupported_reasons}}});
    for key in ["xAxis","yAxis"]{if author.get(key).is_some_and(Value::is_null){author.as_object_mut().unwrap().remove(key);}}
    let baseline=contract::semantic(&author);author["metadata"]["officeDocumentChartSource"]["baseline"]=baseline;if let Some(previous)=previous{author["metadata"]["retainedChartAuthors"]=json!([previous]);}Ok(author)
}
