use serde::{Deserialize,Serialize};
use serde_json::Value;
use rusqlite::{Connection,params};
use std::collections::BTreeSet;
use crate::{error::{ApiError,Result},protocol::{Path,Segment,Mutation},mutations};
#[derive(Debug,Clone,Serialize,Deserialize,PartialEq,Eq)]
#[serde(rename_all="camelCase")]
pub enum Action{View,Edit,Copy,Comment,Export,Print,Manage,Restore}
#[derive(Debug,Clone,Serialize,Deserialize,PartialEq,Eq)]
#[serde(rename_all="camelCase",tag="kind",deny_unknown_fields)]
pub enum Scope{Unit,Path{path:Path},Sheet{sheet_id:String},Entity{id:String},Range{sheet_id:String,start_row:u32,end_row:u32,start_column:u32,end_column:u32}}
#[derive(Debug,Clone,Serialize,Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct Grant{pub grant_id:String,pub user_id:String,pub scope:Scope,pub actions:Vec<Action>,pub deny:bool}
#[derive(Debug,Clone)]pub struct Targets{pub paths:Vec<Path>,pub sheets:BTreeSet<String>,pub entities:BTreeSet<String>,pub cells:Vec<(String,u32,u32)>,pub whole:bool}
impl Targets{pub fn whole()->Self{Self{paths:Vec::new(),sheets:BTreeSet::new(),entities:BTreeSet::new(),cells:Vec::new(),whole:true}}}
pub fn grants(connection:&Connection,unit:&str)->Result<Vec<Grant>>{let mut statement=connection.prepare("SELECT grant_id,user_id,scope,actions,deny FROM grants WHERE unit_id=? ORDER BY grant_id")?;let values=statement.query_map(params![unit],|row|Ok((row.get::<_,String>(0)?,row.get::<_,String>(1)?,row.get::<_,String>(2)?,row.get::<_,String>(3)?,row.get::<_,bool>(4)?)))?.collect::<std::result::Result<Vec<_>,_>>()?;values.into_iter().map(|(grant_id,user_id,scope,actions,deny)|Ok(Grant{grant_id,user_id,scope:serde_json::from_str(&scope)?,actions:serde_json::from_str(&actions)?,deny})).collect()}
fn matches(scope:&Scope,targets:&Targets)->bool{if targets.whole{return true;}match scope{Scope::Unit=>true,Scope::Path{path}=>targets.paths.iter().any(|candidate|mutations::prefix(path,candidate)||mutations::prefix(candidate,path)),Scope::Sheet{sheet_id}=>targets.sheets.contains(sheet_id),Scope::Entity{id}=>targets.entities.contains(id),Scope::Range{sheet_id,start_row,end_row,start_column,end_column}=>targets.cells.iter().any(|(sheet,row,column)|sheet==sheet_id&&row>=start_row&&row<=end_row&&column>=start_column&&column<=end_column)}}
pub fn authorize(connection:&Connection,unit:&str,user:&str,action:Action,targets:&Targets)->Result<()>{
    let owner:String=connection.query_row("SELECT owner_id FROM units WHERE unit_id=?",params![unit],|row|row.get(0)).map_err(|error|if matches!(error,rusqlite::Error::QueryReturnedNoRows){ApiError::not_found()}else{error.into()})?;
    if owner==user{return Ok(());}
    let rows=grants(connection,unit)?;let matching=rows.iter().filter(|grant|(grant.user_id==user||grant.user_id=="*")&&grant.actions.contains(&action)&&matches(&grant.scope,targets)).collect::<Vec<_>>();
    if matching.iter().any(|grant|grant.deny)||!matching.iter().any(|grant|!grant.deny&&grant.scope==Scope::Unit){return Err(ApiError::forbidden());}Ok(())
}
fn collect_ids(value:&Value,ids:&mut BTreeSet<String>,count:&mut usize)->Result<()>{*count+=1;if *count>2_000_000{return Err(ApiError::new(413,"RESOURCE_LIMIT","Permission target traversal exceeds its node budget."));}match value{Value::Array(items)=>for item in items{collect_ids(item,ids,count)?;},Value::Object(fields)=>{if let Some(id)=fields.get("id").and_then(Value::as_str){ids.insert(id.into());}for key in ["shapeId","imageId","chartId","controlId","sectionId","noteId"]{if let Some(id)=fields.get(key).and_then(Value::as_str){ids.insert(id.into());}}for value in fields.values(){collect_ids(value,ids,count)?;}},_=>{}}Ok(())}
pub fn targets(before:&Value,after:&Value,changes:&[Mutation])->Result<Targets>{
    let mut result=Targets{paths:Vec::new(),sheets:BTreeSet::new(),entities:BTreeSet::new(),cells:Vec::new(),whole:false};
    for change in changes{let path=mutations::path(change);result.paths.push(path.clone());let mut sheet=None;
        for(index,segment)in path.iter().enumerate(){if let Segment::Id(id)=segment{result.entities.insert(id.clone());if index>0&&matches!(&path[index-1],Segment::Key(key)if key=="sheets"){sheet=Some(id.clone());result.sheets.insert(id.clone());}}
            if index>0&&matches!(&path[index-1],Segment::Key(key)if key=="cells"){if let(Segment::Key(cell),Some(sheet))=(segment,&sheet){if let Some((row,column))=cell.split_once(':').and_then(|(row,column)|Some((row.parse::<u32>().ok()?,column.parse::<u32>().ok()?))){result.cells.push((sheet.clone(),row,column));}}}
        }
        for model in [before,after]{for index in 0..=path.len(){if let Ok(value)=mutations::read(model,&path[..index]){if let Some(id)=value.get("id").and_then(Value::as_str){result.entities.insert(id.into());}}}if let Ok(value)=mutations::read(model,path){collect_ids(value,&mut result.entities,&mut 0)?;}}
        if path.len()==1{result.whole=true;}
    }Ok(result)
}

