//! Versioned, deterministic mutations over stable author identities. Array
//! objects are addressed by ID; UTF-16 positions never split a scalar value.
use serde_json::{Value,json};
use crate::{error::{ApiError,Result},protocol::{Mutation,Path,Segment}};

pub fn prefix(left:&Path,right:&Path)->bool{left.len()<=right.len()&&left.iter().zip(right).all(|(left,right)|left==right)}
pub fn path(mutation:&Mutation)->&Path{match mutation{Mutation::Set{path,..}|Mutation::Remove{path}|Mutation::Insert{path,..}|Mutation::Text{path,..}=>path}}
pub fn read<'a>(value:&'a Value,path:&[Segment])->Result<&'a Value>{
    let mut current=value;for segment in path{current=match segment{Segment::Key(key)=>current.get(key),Segment::Index(index)=>current.get(index),Segment::Id(id)=>current.as_array().and_then(|items|items.iter().find(|item|item.get("id").and_then(Value::as_str)==Some(id)))}.ok_or_else(ApiError::not_found)?;}Ok(current)
}
fn read_mut<'a>(value:&'a mut Value,path:&[Segment])->Result<&'a mut Value>{
    let Some((head,tail))=path.split_first()else{return Ok(value);};
    let next=match head{Segment::Key(key)=>value.get_mut(key),Segment::Index(index)=>value.get_mut(index),Segment::Id(id)=>value.as_array_mut().and_then(|items|items.iter_mut().find(|item|item.get("id").and_then(Value::as_str)==Some(id)))}.ok_or_else(ApiError::not_found)?;read_mut(next,tail)
}
fn utf16_byte(value:&str,offset:usize)->Result<usize>{let mut units=0;for(index,ch)in value.char_indices(){if units==offset{return Ok(index);}units+=ch.len_utf16();if units>offset{return Err(ApiError::invalid("A text offset splits a UTF-16 surrogate pair."));}}if units==offset{Ok(value.len())}else{Err(ApiError::invalid("Text offset is outside its current author."))}}
pub fn apply(value:&mut Value,mutation:&Mutation)->Result<()>{
    let target=path(mutation);if target.is_empty()||target.len()>128{return Err(ApiError::invalid("A mutation needs a bounded author path."));}
    if matches!(target.first(),Some(Segment::Key(key))if key=="id"||key=="kind"){return Err(ApiError::invalid("Unit identity cannot be changed by a content mutation."));}
    match mutation{
        Mutation::Set{path,value:next}=>{let(parent,last)=path.split_at(path.len()-1);let owner=read_mut(value,parent)?;match &last[0]{Segment::Key(key)=>{owner.as_object_mut().ok_or_else(||ApiError::invalid("Set property has no object owner."))?.insert(key.clone(),next.clone());},Segment::Index(index)=>{let slot=owner.as_array_mut().and_then(|items|items.get_mut(*index)).ok_or_else(ApiError::not_found)?;*slot=next.clone();},Segment::Id(id)=>{if next.get("id").and_then(Value::as_str)!=Some(id){return Err(ApiError::invalid("An object replacement cannot change its identity."));}*read_mut(owner,last)?=next.clone();}}},
        Mutation::Remove{path}=>{let(parent,last)=path.split_at(path.len()-1);let owner=read_mut(value,parent)?;match &last[0]{Segment::Key(key)=>{owner.as_object_mut().ok_or_else(||ApiError::invalid("Remove property has no object owner."))?.remove(key);},Segment::Index(index)=>{let items=owner.as_array_mut().ok_or_else(||ApiError::invalid("Remove index has no array owner."))?;if *index>=items.len(){return Err(ApiError::not_found());}items.remove(*index);},Segment::Id(id)=>{let items=owner.as_array_mut().ok_or_else(||ApiError::invalid("Remove identity has no array owner."))?;let index=items.iter().position(|item|item.get("id").and_then(Value::as_str)==Some(id)).ok_or_else(ApiError::not_found)?;items.remove(index);}}},
        Mutation::Insert{path,before_id,value:next}=>{let items=read_mut(value,path)?.as_array_mut().ok_or_else(||ApiError::invalid("Insert needs an author array."))?;let id=next.get("id").and_then(Value::as_str).filter(|id|!id.is_empty()).ok_or_else(||ApiError::invalid("Inserted objects need a stable identity."))?;if items.iter().any(|item|item.get("id").and_then(Value::as_str)==Some(id)){return Err(ApiError::conflict("The inserted identity already exists."));}let index=before_id.as_ref().and_then(|id|items.iter().position(|item|item.get("id").and_then(Value::as_str)==Some(id))).unwrap_or(items.len());items.insert(index,next.clone());},
        Mutation::Text{path,offset,delete,insert}=>{let owner=read_mut(value,path)?;let old=owner.as_str().ok_or_else(||ApiError::invalid("A text mutation needs a text author."))?;let end=offset.checked_add(*delete).ok_or_else(||ApiError::invalid("Text interval overflow."))?;let(start,finish)=(utf16_byte(old,*offset)?,utf16_byte(old,end)?);let mut next=String::with_capacity(old.len()-finish+start+insert.len());next.push_str(&old[..start]);next.push_str(insert);next.push_str(&old[finish..]);*owner=Value::String(next);},
    }Ok(())
}
fn text_pair(incoming:&Mutation,remote:&Mutation,after_tie:bool)->Result<Vec<Mutation>>{
    let(Mutation::Text{path,offset,delete,insert},Mutation::Text{offset:other,delete:removed,insert:added,..})=(incoming,remote)else{return Ok(vec![incoming.clone()]);};
    let end=offset.checked_add(*delete).ok_or_else(||ApiError::invalid("Text interval overflow."))?;let other_end=other.checked_add(*removed).ok_or_else(||ApiError::invalid("Text interval overflow."))?;let added=added.encode_utf16().count();
    let mut ranges=Vec::new();let left_end=end.min(*other);if *offset<left_end{ranges.push((*offset,left_end-*offset));}
    let right_start=(*offset).max(other_end);if right_start<end{ranges.push((right_start-*removed+added,end-right_start));}
    let mut point=if *offset<*other{*offset}else if *offset>other_end{*offset-*removed+added}else if *offset==*other&&!after_tie{*other}else{*other+added};
    ranges.sort_by(|left,right|right.0.cmp(&left.0));let mut output=Vec::new();for(start,length)in ranges{output.push(Mutation::Text{path:path.clone(),offset:start,delete:length,insert:String::new()});if point>start{point-=length.min(point-start);}}
    if !insert.is_empty(){output.push(Mutation::Text{path:path.clone(),offset:point,delete:0,insert:insert.clone()});}
    Ok(output)
}
/** Overlapping structural/replacement changes are explicit conflicts. Stable
 * independent fields and native text splices have deterministic transforms. */
pub fn rebase(mut incoming:Vec<Mutation>,remote:&[crate::protocol::Changeset],identity:(&str,&str))->Result<Vec<Mutation>>{
    for changeset in remote{for other in &changeset.mutations{let mut next=Vec::new();for mutation in incoming{
        let(a,b)=(path(&mutation),path(other));if !prefix(a,b)&&!prefix(b,a){next.push(mutation);continue;}
        if a==b&&matches!((&mutation,other),(Mutation::Text{..},Mutation::Text{..})){next.extend(text_pair(&mutation,other,identity>(changeset.client_id.as_str(),changeset.transaction_id.as_str()))?);continue;}
        let independent_insert=match other{Mutation::Insert{path,value,..}=>{let id=value.get("id").and_then(Value::as_str);matches!(a.get(path.len()),Some(Segment::Id(target))if Some(target.as_str())!=id)},_=>false};
        if independent_insert{next.push(mutation);continue;}
        if mutation==*other{continue;}
        return Err(ApiError::conflict("Concurrent structural or property edits require rebasing against the confirmed snapshot.").detail(json!({"serverRevision":changeset.server_revision,"path":a,"remotePath":b})));
    }incoming=next;}}Ok(incoming)
}
pub fn validate(model:&Value,unit_id:&str,max_bytes:usize)->Result<()>{
    if !model.is_object()||!matches!(model.get("kind").and_then(Value::as_str),Some("workbook"|"document"))||model.get("id").and_then(Value::as_str)!=Some(unit_id){return Err(ApiError::invalid("The snapshot must be a canonical workbook or document with its unit identity."));}
    if serde_json::to_vec(model)?.len()>max_bytes{return Err(ApiError::new(413,"RESOURCE_LIMIT","Snapshot exceeds its byte budget."));}Ok(())
}

