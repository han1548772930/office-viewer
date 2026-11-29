//! Versioned, deterministic mutations over stable author identities. Array
//! objects are addressed by ID; UTF-16 positions never split a scalar value.
use serde_json::{Value,json};
use crate::{error::{ApiError,Result},protocol::{Mutation,Path,Segment}};

pub fn prefix(left:&Path,right:&Path)->bool{left.len()<=right.len()&&left.iter().zip(right).all(|(left,right)|left==right)}
pub fn path(mutation:&Mutation)->&Path{match mutation{Mutation::Set{path,..}|Mutation::Remove{path}|Mutation::Insert{path,..}|Mutation::Text{path,..}=>path}}
fn identity_index(items:&[Value],id:&str)->Result<usize>{let mut matches=items.iter().enumerate().filter(|(_,item)|item.get("id").and_then(Value::as_str)==Some(id));let index=matches.next().map(|(index,_)|index).ok_or_else(ApiError::not_found)?;if matches.next().is_some(){return Err(ApiError::invalid("The requested author identity is ambiguous."));}Ok(index)}
pub fn read<'a>(value:&'a Value,path:&[Segment])->Result<&'a Value>{
    let mut current=value;for segment in path{current=match segment{Segment::Key(key)=>current.get(key).ok_or_else(ApiError::not_found)?,Segment::Index(index)=>current.get(index).ok_or_else(ApiError::not_found)?,Segment::Id(id)=>{let items=current.as_array().ok_or_else(ApiError::not_found)?;&items[identity_index(items,id)?]}};}Ok(current)
}
fn read_mut<'a>(value:&'a mut Value,path:&[Segment])->Result<&'a mut Value>{
    let Some((head,tail))=path.split_first()else{return Ok(value);};
    let next=match head{Segment::Key(key)=>value.get_mut(key).ok_or_else(ApiError::not_found)?,Segment::Index(index)=>value.get_mut(index).ok_or_else(ApiError::not_found)?,Segment::Id(id)=>{let items=value.as_array_mut().ok_or_else(ApiError::not_found)?;let index=identity_index(items,id)?;&mut items[index]}};read_mut(next,tail)
}
fn utf16_byte(value:&str,offset:usize)->Result<usize>{let mut units=0;for(index,ch)in value.char_indices(){if units==offset{return Ok(index);}units+=ch.len_utf16();if units>offset{return Err(ApiError::invalid("A text offset splits a UTF-16 surrogate pair."));}}if units==offset{Ok(value.len())}else{Err(ApiError::invalid("Text offset is outside its current author."))}}
pub fn apply(value:&mut Value,mutation:&Mutation)->Result<()>{
    let target=path(mutation);if target.is_empty()||target.len()>128{return Err(ApiError::invalid("A mutation needs a bounded author path."));}
    for segment in target{if let Segment::Key(key)|Segment::Id(key)=segment{if key.is_empty()||key.len()>4096||matches!(key.as_str(),"__proto__"|"constructor"|"prototype"){return Err(ApiError::invalid("A mutation path contains an invalid property or identity."));}}}
    if target.iter().any(|segment|matches!(segment,Segment::Index(_))){return Err(ApiError::new(409,"POSITIONAL_MUTATION_UNSUPPORTED","Mutable author arrays must use stable ID segments; positional edits need a confirmed field replacement."));}
    if matches!(target.first(),Some(Segment::Key(key))if key=="id"||key=="kind"){return Err(ApiError::invalid("Unit identity cannot be changed by a content mutation."));}
    match mutation{
        Mutation::Set{path,value:next}=>{let(parent,last)=path.split_at(path.len()-1);let owner=read_mut(value,parent)?;match &last[0]{Segment::Key(key)=>{owner.as_object_mut().ok_or_else(||ApiError::invalid("Set property has no object owner."))?.insert(key.clone(),next.clone());},Segment::Index(index)=>{let slot=owner.as_array_mut().and_then(|items|items.get_mut(*index)).ok_or_else(ApiError::not_found)?;*slot=next.clone();},Segment::Id(id)=>{if next.get("id").and_then(Value::as_str)!=Some(id){return Err(ApiError::invalid("An object replacement cannot change its identity."));}*read_mut(owner,last)?=next.clone();}}},
        Mutation::Remove{path}=>{let(parent,last)=path.split_at(path.len()-1);let owner=read_mut(value,parent)?;match &last[0]{Segment::Key(key)=>{owner.as_object_mut().ok_or_else(||ApiError::invalid("Remove property has no object owner."))?.remove(key);},Segment::Index(index)=>{let items=owner.as_array_mut().ok_or_else(||ApiError::invalid("Remove index has no array owner."))?;if *index>=items.len(){return Err(ApiError::not_found());}items.remove(*index);},Segment::Id(id)=>{let items=owner.as_array_mut().ok_or_else(||ApiError::invalid("Remove identity has no array owner."))?;let index=items.iter().position(|item|item.get("id").and_then(Value::as_str)==Some(id)).ok_or_else(ApiError::not_found)?;items.remove(index);}}},
        Mutation::Insert{path,before_id,value:next}=>{let items=read_mut(value,path)?.as_array_mut().ok_or_else(||ApiError::invalid("Insert needs an author array."))?;let id=next.get("id").and_then(Value::as_str).filter(|id|!id.is_empty()).ok_or_else(||ApiError::invalid("Inserted objects need a stable identity."))?;if items.iter().any(|item|item.get("id").and_then(Value::as_str)==Some(id)){return Err(ApiError::conflict("The inserted identity already exists."));}let index=match before_id{Some(before)=>items.iter().position(|item|item.get("id").and_then(Value::as_str)==Some(before)).ok_or_else(||ApiError::conflict("The insertion neighbour no longer exists."))?,None=>items.len()};items.insert(index,next.clone());},
        Mutation::Text{path,offset,delete,insert}=>{let owner=read_mut(value,path)?;let old=owner.as_str().ok_or_else(||ApiError::invalid("A text mutation needs a text author."))?;let end=offset.checked_add(*delete).ok_or_else(||ApiError::invalid("Text interval overflow."))?;let(start,finish)=(utf16_byte(old,*offset)?,utf16_byte(old,end)?);let mut next=String::with_capacity(old.len()-finish+start+insert.len());next.push_str(&old[..start]);next.push_str(insert);next.push_str(&old[finish..]);*owner=Value::String(next);},
    }Ok(())
}
/** Overlapping structural/replacement changes are explicit conflicts. Stable
 * independent fields and native text splices have deterministic transforms. */
pub fn rebase(mut incoming:Vec<Mutation>,remote:&[crate::protocol::Changeset],identity:(&str,&str))->Result<Vec<Mutation>>{
    for changeset in remote{
        let mut groups=Vec::<Path>::new();for mutation in &incoming{if let Mutation::Text{path,..}=mutation{if !groups.contains(path){groups.push(path.clone());}}}
        for text_path in groups{
            let remote_text=changeset.mutations.iter().filter(|mutation|matches!(mutation,Mutation::Text{path,..}if path==&text_path)).collect::<Vec<_>>();if remote_text.is_empty(){continue;}
            if incoming.iter().chain(&changeset.mutations).any(|mutation|!matches!(mutation,Mutation::Text{..})&&(prefix(path(mutation),&text_path)||prefix(&text_path,path(mutation)))){return Err(ApiError::conflict("A transaction mixes a text author with overlapping structural edits."));}
            let local=incoming.iter().filter(|mutation|matches!(mutation,Mutation::Text{path,..}if path==&text_path)).collect::<Vec<_>>();
            let replacement=crate::text_delta::rebase(&local,&remote_text,&text_path,identity<(changeset.client_id.as_str(),changeset.transaction_id.as_str()))?;
            let first=incoming.iter().position(|mutation|matches!(mutation,Mutation::Text{path,..}if path==&text_path)).unwrap();let mut next=Vec::with_capacity(incoming.len()+replacement.len());
            for(index,mutation)in incoming.into_iter().enumerate(){if index==first{next.extend(replacement.clone());}if !matches!(&mutation,Mutation::Text{path,..}if path==&text_path){next.push(mutation);}}incoming=next;
        }
        for other in &changeset.mutations{let mut next=Vec::new();for mut mutation in incoming{
        if let(Mutation::Insert{path,before_id,value},Mutation::Insert{path:remote_path,before_id:remote_before,value:remote_value})=(&mut mutation,other){
            let inserted=value.get("id").and_then(Value::as_str);let remote_id=remote_value.get("id").and_then(Value::as_str);
            if path==remote_path&&inserted!=remote_id{if before_id==remote_before&&identity<(changeset.client_id.as_str(),changeset.transaction_id.as_str()){*before_id=remote_id.map(str::to_owned);}next.push(mutation);continue;}
        }
        let(a,b)=(path(&mutation),path(other));if !prefix(a,b)&&!prefix(b,a){next.push(mutation);continue;}
        if a==b&&matches!((&mutation,other),(Mutation::Text{..},Mutation::Text{..})){next.push(mutation);continue;}
        let independent_insert=match other{Mutation::Insert{path,value,..}=>{let id=value.get("id").and_then(Value::as_str);matches!(a.get(path.len()),Some(Segment::Id(target))if Some(target.as_str())!=id)||matches!(&mutation,Mutation::Insert{path:incoming,value:inserted,..}if incoming==path&&inserted.get("id").and_then(Value::as_str)!=id)},_=>false};
        if independent_insert{next.push(mutation);continue;}
        if mutation==*other{continue;}
        return Err(ApiError::conflict("Concurrent structural or property edits require rebasing against the confirmed snapshot.").detail(json!({"serverRevision":changeset.server_revision,"path":a,"remotePath":b})));
    }incoming=next;}}Ok(incoming)
}
pub fn validate(model:&Value,unit_id:&str,max_bytes:usize)->Result<()>{
    if !model.is_object()||!matches!(model.get("kind").and_then(Value::as_str),Some("workbook"|"document"))||model.get("id").and_then(Value::as_str)!=Some(unit_id){return Err(ApiError::invalid("The snapshot must be a canonical workbook or document with its unit identity."));}
    validate_json(model)?;
    match model.get("kind").and_then(Value::as_str){
        Some("workbook")=>{
            let sheets=model.get("sheets").and_then(Value::as_array).ok_or_else(||ApiError::invalid("A workbook snapshot needs a real sheets array."))?;
            if sheets.is_empty()||sheets.len()>10000{return Err(ApiError::invalid("A workbook needs 1–10000 sheets."));}
            let mut ids=std::collections::BTreeSet::new();
            for sheet in sheets {let id=sheet.get("id").and_then(Value::as_str).ok_or_else(||ApiError::invalid("Every sheet needs a stable identity."))?;super::store::id(id)?;if !ids.insert(id){return Err(ApiError::invalid("Worksheet identities are duplicated."));}
                let cells=sheet.get("cells").and_then(Value::as_object).ok_or_else(||ApiError::invalid("A sheet needs a sparse cell dictionary."))?;
                for(key,cell)in cells {let Some((row,column))=key.split_once(':').and_then(|(r,c)|Some((r.parse::<u32>().ok()?,c.parse::<u32>().ok()?))) else{return Err(ApiError::invalid("A sparse cell key must use row:column coordinates."));};if row>=1048576||column>=16384||cell.get("row").and_then(Value::as_u64)!=Some(u64::from(row))||cell.get("col").and_then(Value::as_u64)!=Some(u64::from(column)){return Err(ApiError::invalid("A sparse cell coordinate differs from its author."));}}
            }
            if let Some(active)=model.get("activeSheetId"){if !active.as_str().is_some_and(|id|ids.contains(id)){return Err(ApiError::invalid("The active sheet identity does not exist."));}}
        }
        Some("document")=>{if !model.get("blocks").is_some_and(Value::is_array)||!model.get("page").is_some_and(Value::is_object){return Err(ApiError::invalid("A document needs structured blocks and page setup."));}}
        _=>{}
    }
    if serde_json::to_vec(model)?.len()>max_bytes{return Err(ApiError::new(413,"RESOURCE_LIMIT","Snapshot exceeds its byte budget."));}Ok(())
}
pub fn validate_json(model:&Value)->Result<()> {
    let mut pending=vec![(model,0usize)];let mut count=0usize;
    while let Some((value,depth))=pending.pop(){count+=1;if count>2_000_000||depth>128{return Err(ApiError::new(413,"RESOURCE_LIMIT","JSON structure exceeds its depth or node budget."));}
        match value {
            Value::Array(items)=>{for item in items{pending.push((item,depth+1));}},
            Value::Object(fields)=>{for(key,value)in fields{if key.len()>4096||matches!(key.as_str(),"__proto__"|"constructor"|"prototype"){return Err(ApiError::invalid("JSON property name exceeds its byte budget or is not portable."));}pending.push((value,depth+1));}},
            Value::Number(number)=>{if number.as_f64().is_none_or(|value|!value.is_finite()){return Err(ApiError::invalid("JSON numeric values must be finite IEEE-754 data."));}},
            _=>{}
        }
    }Ok(())
}

