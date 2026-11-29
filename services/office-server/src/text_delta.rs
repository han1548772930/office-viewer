//! Text transaction composition and OT in UTF-16 coordinates. A transaction's
//! later splices address its own earlier result; they cannot be rebased as
//! independent offsets. Components avoid materializing a document-sized array.
use std::collections::VecDeque;
use crate::{error::{ApiError,Result},protocol::{Mutation,Path}};

#[derive(Debug,Clone)] enum Component {Retain(usize),Delete(usize),Insert(String)}
impl Component {fn len(&self)->usize{match self{Self::Retain(value)|Self::Delete(value)=>*value,Self::Insert(value)=>value.encode_utf16().count()}}}
fn push(output:&mut Vec<Component>,component:Component){
    if component.len()==0{return;}
    if matches!((&component,output.last()),(Component::Insert(_),Some(Component::Delete(_)))){let deleted=output.pop().unwrap();push(output,component);output.push(deleted);return;}
    match(output.last_mut(),component){
        (Some(Component::Retain(left)),Component::Retain(right))=>*left+=right,
        (Some(Component::Delete(left)),Component::Delete(right))=>*left+=right,
        (Some(Component::Insert(left)),Component::Insert(right))=>left.push_str(&right),
        (_,component)=>output.push(component),
    }
}
fn byte_at(text:&str,offset:usize)->Result<usize>{let mut position=0;for(byte,ch)in text.char_indices(){if position==offset{return Ok(byte);}position+=ch.len_utf16();if position>offset{return Err(ApiError::invalid("A text component splits a UTF-16 scalar."));}}if position==offset{Ok(text.len())}else{Err(ApiError::invalid("A text component is outside its current author."))}}
fn take(queue:&mut VecDeque<Component>,length:usize)->Result<Component>{
    let component=queue.pop_front().ok_or_else(||ApiError::invalid("A text delta has inconsistent source lengths."))?;
    if length>component.len(){return Err(ApiError::invalid("A text delta component is too short."));}
    match component{
        Component::Retain(value)=>{if value>length{queue.push_front(Component::Retain(value-length));}Ok(Component::Retain(length))},
        Component::Delete(value)=>{if value>length{queue.push_front(Component::Delete(value-length));}Ok(Component::Delete(length))},
        Component::Insert(value)=>{let byte=byte_at(&value,length)?;if byte<value.len(){queue.push_front(Component::Insert(value[byte..].into()));}Ok(Component::Insert(value[..byte].into()))},
    }
}
fn minimum_source(operations:&[&Mutation])->Result<usize>{
    let mut difference=0i128;let mut required=0i128;
    for operation in operations{let Mutation::Text{offset,delete,insert,..}=operation else{continue;};
        let end=offset.checked_add(*delete).ok_or_else(||ApiError::invalid("Text range overflow."))?;
        required=required.max(end as i128-difference);difference+=insert.encode_utf16().count() as i128-*delete as i128;
    }usize::try_from(required.max(0)).map_err(|_|ApiError::invalid("Text transaction exceeds its source length budget."))
}
fn compose(left:Vec<Component>,right:Vec<Component>)->Result<Vec<Component>>{
    let(mut left,mut right)=(VecDeque::from(left),VecDeque::from(right));let mut output=Vec::new();
    while !left.is_empty()||!right.is_empty(){
        if matches!(right.front(),Some(Component::Insert(_))){push(&mut output,right.pop_front().unwrap());continue;}
        if matches!(left.front(),Some(Component::Delete(_))){push(&mut output,left.pop_front().unwrap());continue;}
        let length=left.front().zip(right.front()).map(|(a,b)|a.len().min(b.len())).ok_or_else(||ApiError::invalid("Composed text delta has inconsistent target length."))?;
        let(a,b)=(take(&mut left,length)?,take(&mut right,length)?);
        match(a,b){
            (Component::Retain(_),Component::Retain(_))=>push(&mut output,Component::Retain(length)),
            (Component::Retain(_),Component::Delete(_))=>push(&mut output,Component::Delete(length)),
            (Component::Insert(value),Component::Retain(_))=>push(&mut output,Component::Insert(value)),
            (Component::Insert(_),Component::Delete(_))=>{},
            _=>return Err(ApiError::invalid("Invalid text composition components.")),
        }
    }Ok(output)
}
fn delta(operations:&[&Mutation],source:usize)->Result<Vec<Component>>{
    let mut output=if source==0{Vec::new()}else{vec![Component::Retain(source)]};let mut length=source;
    for operation in operations{let Mutation::Text{offset,delete,insert,..}=operation else{continue;};
        let end=offset.checked_add(*delete).filter(|end|*end<=length).ok_or_else(||ApiError::invalid("Text transaction splice is outside its source."))?;
        let mut splice=Vec::new();push(&mut splice,Component::Retain(*offset));push(&mut splice,Component::Delete(*delete));push(&mut splice,Component::Insert(insert.clone()));push(&mut splice,Component::Retain(length-end));
        output=compose(output,splice)?;length=length.checked_sub(*delete).and_then(|length|length.checked_add(insert.encode_utf16().count())).ok_or_else(||ApiError::invalid("Text transaction length overflow."))?;
    }Ok(output)
}
fn transform(left:Vec<Component>,right:Vec<Component>,left_first:bool)->Result<Vec<Component>>{
    let(mut left,mut right)=(VecDeque::from(left),VecDeque::from(right));let mut output=Vec::new();
    while !left.is_empty()||!right.is_empty(){
        if matches!(left.front(),Some(Component::Insert(_)))&&(left_first||!matches!(right.front(),Some(Component::Insert(_)))){push(&mut output,left.pop_front().unwrap());continue;}
        if let Some(Component::Insert(_))=right.front(){let inserted=right.pop_front().unwrap();push(&mut output,Component::Retain(inserted.len()));continue;}
        let length=left.front().zip(right.front()).map(|(a,b)|a.len().min(b.len())).ok_or_else(||ApiError::invalid("Text deltas do not share one source revision."))?;
        let(a,b)=(take(&mut left,length)?,take(&mut right,length)?);
        match(a,b){
            (Component::Retain(_),Component::Retain(_))=>push(&mut output,Component::Retain(length)),
            (Component::Delete(_),Component::Retain(_))=>push(&mut output,Component::Delete(length)),
            (Component::Retain(_),Component::Delete(_))|(Component::Delete(_),Component::Delete(_))=>{},
            _=>return Err(ApiError::invalid("Invalid text transform components.")),
        }
    }Ok(output)
}
pub fn rebase(incoming:&[&Mutation],remote:&[&Mutation],path:&Path,incoming_first:bool)->Result<Vec<Mutation>>{
    let source=minimum_source(incoming)?.max(minimum_source(remote)?);let components=transform(delta(incoming,source)?,delta(remote,source)?,incoming_first)?;
    let mut result=Vec::new();let mut offset=0usize;
    for component in components{match component{
        Component::Retain(length)=>offset+=length,
        Component::Delete(length)=>result.push(Mutation::Text{path:path.clone(),offset,delete:length,insert:String::new()}),
        Component::Insert(text)=>{let length=text.encode_utf16().count();if let Some(Mutation::Text{insert,..})=result.last_mut().filter(|mutation|matches!(mutation,Mutation::Text{offset:at,insert,..}if *at==offset&&insert.is_empty())){*insert=text;}else{result.push(Mutation::Text{path:path.clone(),offset,delete:0,insert:text});}offset+=length;}
    }}Ok(result)
}
