//! Bounded persistent workers. No Office conversion occurs on this server.
use std::{sync::{Arc,atomic::{AtomicBool,Ordering}},thread::{self,JoinHandle},time::{Duration,Instant}};
use serde_json::{Value,json};
use crate::{error::{ApiError,Result},protocol::{Job,JobKind,PROTOCOL_VERSION},store::Store};

pub struct Workers {stop:Arc<AtomicBool>,threads:Vec<JoinHandle<()>>}
impl Workers {
    pub fn start(store:Store)->Result<Self> {
        let stop=Arc::new(AtomicBool::new(false));let mut workers=Self{stop:stop.clone(),threads:Vec::new()};
        for index in 0..store.config().job_workers {let current=store.clone();let cancelled=stop.clone();let thread=thread::Builder::new().name(format!("office-job-{index}")).spawn(move||{
            while !cancelled.load(Ordering::Acquire) {
                match current.claim_job() {
                    Ok(Some(job))=>{
                        let outcome=std::panic::catch_unwind(std::panic::AssertUnwindSafe(||execute(&current,&job,&cancelled))).unwrap_or_else(|_|Err(ApiError::new(500,"JOB_PANIC","The job worker terminated unexpectedly.")));
                        if let Err(error)=current.finish_job(&job,outcome){eprintln!("Could not persist job {} completion: {}",job.job_id,error);}
                    }
                    Ok(None)=>thread::park_timeout(Duration::from_millis(200)),
                    Err(error)=>{eprintln!("Job queue persistence failed: {error}");thread::park_timeout(Duration::from_secs(1));}
                }
            }
        }).map_err(ApiError::from)?;workers.threads.push(thread);}
        Ok(workers)
    }
}
impl Drop for Workers {fn drop(&mut self){self.stop.store(true,Ordering::Release);for thread in &self.threads{thread.thread().unpark();}for thread in self.threads.drain(..){if thread.join().is_err(){eprintln!("An office-server job worker panicked during shutdown.");}}}}
fn format_path(path:&str)->bool {
    let segments=path.split('/').skip(1).map(|segment|segment.replace("~1","/").replace("~0","~")).collect::<Vec<_>>();
    segments.iter().any(|segment|matches!(segment.as_str(),
        "style"|"styles"|"authoredStyle"|"authoredStyleReference"|"clearedStyleProperties"|"themeStyle"|"defaultStyle"|"workbookDefaultStyle"|
        "rowStyles"|"columnStyles"|"rowStyleSpans"|"columnStyleSpans"|"rangeThemeRules"|"rangeThemes"|"textStyle"|"paragraphStyle"|
        "font"|"fontFamily"|"fontSize"|"bold"|"italic"|"underline"|"strike"|"subscript"|"superscript"|"highlight"|"color"|"fill"|
        "horizontal"|"vertical"|"alignment"|"lineSpacing"|"spacingBefore"|"spacingAfter"|"indent"|"firstLineIndent"|"hangingIndent"|
        "numberFormat"|"border"|"borders"|"wrap"|"wrapStrategy"|"rotation"|"rotationVertical"|"shrinkToFit"|"padding"|"margins"))
}
fn property_change_kind<'a>(path:&str,fallback:&'a str)->&'a str {if format_path(path){"format"}else{fallback}}
struct Execution<'a>{store:&'a Store,job:&'a Job,stop:&'a AtomicBool,started:Instant,visited:u64,changes:Vec<Value>,result_bytes:usize}
struct DiffWriter<'a,'context>{execution:&'a Execution<'context>,written:usize,limit:usize,next_check:usize,failure:Option<ApiError>}
impl std::io::Write for DiffWriter<'_,'_>{
    fn write(&mut self,bytes:&[u8])->std::io::Result<usize>{
        let next=self.written.checked_add(bytes.len()).ok_or_else(||std::io::Error::other("Difference byte count overflow."))?;
        if next>self.limit {self.failure=Some(ApiError::new(413,"JOB_RESULT_LIMIT","The difference result exceeds its remaining byte budget."));return Err(std::io::Error::other("Difference result byte budget exceeded."));}
        if next>=self.next_check {if let Err(error)=self.execution.check("comparing",None){self.failure=Some(error);return Err(std::io::Error::other("Difference execution stopped."));}self.next_check=next.saturating_add(65536);}
        self.written=next;Ok(bytes.len())
    }
    fn flush(&mut self)->std::io::Result<()>{Ok(())}
}
impl Execution<'_>{
    fn check(&self,stage:&str,total:Option<u64>)->Result<()> {
        if self.stop.load(Ordering::Acquire){return Err(ApiError::new(503,"SERVER_STOPPING","The server is stopping; retry this durable job."));}
        if self.started.elapsed()>Duration::from_secs(self.store.config().job_timeout_seconds){return Err(ApiError::new(408,"JOB_TIMEOUT","The job exceeded its execution deadline."));}
        self.store.job_checkpoint(self.job,stage,self.visited,total)
    }
    fn push_change(&mut self,change:Value)->Result<()> {
        self.visited=self.visited.saturating_add(1);
        let mut measure=DiffWriter{execution:self,written:0,limit:self.store.config().max_media_bytes.saturating_sub(4096).saturating_sub(self.result_bytes),next_check:0,failure:None};
        if let Err(error)=serde_json::to_writer(&mut measure,&change){return Err(measure.failure.unwrap_or_else(||ApiError::internal(error.to_string())));}
        let bytes=measure.written;drop(measure);
        self.result_bytes=self.result_bytes.checked_add(bytes).and_then(|value|value.checked_add(1)).ok_or_else(||ApiError::new(413,"JOB_RESULT_LIMIT","The difference result byte count overflowed."))?;
        if self.changes.len()>=100000||self.visited>2_000_000||self.result_bytes>self.store.config().max_media_bytes.saturating_sub(4096){return Err(ApiError::new(413,"JOB_DIFF_LIMIT","The semantic difference exceeds its result or traversal budget."));}
        if self.visited%512==0{self.check("comparing",None)?;}
        self.changes.push(change);Ok(())
    }
    fn diff(&mut self,left:&Value,right:&Value,path:&str,depth:usize)->Result<()> {
        self.visited+=1;if self.visited%512==0{self.check("comparing",None)?;}
        if depth>128||self.visited>2_000_000||self.changes.len()>100000{return Err(ApiError::new(413,"JOB_DIFF_LIMIT","The semantic difference exceeds its traversal budget."));}
        if left==right{return Ok(());}
        match (left,right){
            (Value::Object(before),Value::Object(after))=>{
                for key in before.keys().chain(after.keys()).collect::<std::collections::BTreeSet<_>>(){let nested=format!("{}/{}",path,key.replace('~',"~0").replace('/',"~1"));match (before.get(key),after.get(key)){
                    (Some(left),Some(right))=>self.diff(left,right,&nested,depth+1)?,
                    (Some(value),None)=>self.push_change(json!({"kind":property_change_kind(&nested,"removed"),"path":nested,"before":value}))?,
                    (None,Some(value))=>self.push_change(json!({"kind":property_change_kind(&nested,"added"),"path":nested,"after":value}))?,_=>{}
                }}
            }
            (Value::Array(before),Value::Array(after)) if before.iter().chain(after).all(|value|value.get("id").and_then(Value::as_str).is_some())=>{
                let ids=|values:&Vec<Value>|values.iter().filter_map(|value|value.get("id").and_then(Value::as_str).map(str::to_owned)).collect::<Vec<_>>();let old=ids(before);let new=ids(after);
                if old.iter().collect::<std::collections::BTreeSet<_>>().len()!=old.len()||new.iter().collect::<std::collections::BTreeSet<_>>().len()!=new.len(){return Err(ApiError::invalid("An author array contains duplicate identities."));}
                if old!=new{self.push_change(json!({"kind":"order","path":path,"before":old,"after":new}))?;}
                let left=before.iter().filter_map(|value|Some((value["id"].as_str()?,value))).collect::<std::collections::BTreeMap<_,_>>();let right=after.iter().filter_map(|value|Some((value["id"].as_str()?,value))).collect::<std::collections::BTreeMap<_,_>>();
                for id in left.keys().chain(right.keys()).collect::<std::collections::BTreeSet<_>>(){let nested=format!("{path}/@{}",id.replace('~',"~0").replace('/',"~1"));match (left.get(id),right.get(id)){
                    (Some(before),Some(after))=>self.diff(before,after,&nested,depth+1)?,
                    (Some(value),None)=>self.push_change(json!({"kind":"removed","path":nested,"before":value}))?,
                    (None,Some(value))=>self.push_change(json!({"kind":"added","path":nested,"after":value}))?,_=>{}
                }}
            }
            _=>self.push_change(json!({"kind":property_change_kind(path,"content"),"path":path,"before":left,"after":right}))?,
        }Ok(())
    }
}
fn execute(store:&Store,job:&Job,stop:&AtomicBool)->Result<Value> {
    let mut execution=Execution{store,job,stop,started:Instant::now(),visited:0,changes:Vec::new(),result_bytes:0};execution.check("reading-confirmed-source",None)?;
    let source=store.snapshot(&job.unit_id,&job.user_id,Some(job.source_revision))?;
    if !matches!(job.kind,JobKind::RevisionDiff{..}) {
        crate::model_permissions::authorize(&source.model,&job.user_id,&crate::permissions::Action::Export,&crate::permissions::Targets::whole())?;
    }
    execution.visited=1;execution.check("source-read",Some(1))?;
    let output=match job.kind {
        JobKind::Snapshot=>json!({"protocolVersion":PROTOCOL_VERSION,"kind":"snapshot","sourceRevision":job.source_revision,"snapshot":source}),
        JobKind::MediaManifest=>{
            let manifest=store.media_manifest_for_snapshot(&job.unit_id,&job.user_id,&source.model)?;execution.visited=manifest.len() as u64;execution.check("media-index-read",Some(manifest.len() as u64))?;
            json!({"protocolVersion":PROTOCOL_VERSION,"kind":"mediaManifest","unitId":job.unit_id,"sourceRevision":job.source_revision,"media":manifest})
        }
        JobKind::RevisionDiff{from_revision}=>{
            let before=store.snapshot(&job.unit_id,&job.user_id,Some(from_revision))?;execution.check("comparing",None)?;execution.diff(&before.model,&source.model,"",0)?;
            json!({"protocolVersion":PROTOCOL_VERSION,"kind":"revisionDiff","unitId":job.unit_id,"fromRevision":from_revision,"sourceRevision":job.source_revision,"changes":execution.changes})
        }
    };
    execution.check("publishing",Some(execution.visited))?;Ok(output)
}
