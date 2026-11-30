use rusqlite::{Connection,OptionalExtension,params};
use serde_json::Value;
use super::{Store,digest,id,revision,version};
use crate::{config::now_ms,error::{ApiError,Result},permissions::{self,Action,Targets},protocol::{CreateJob,Job,JobKind,JobStatus,PROTOCOL_VERSION,ServerEvent}};

pub(super) fn read(connection:&Connection,unit:&str,job_id:&str)->Result<Job> {
    let data:String=connection.query_row("SELECT data FROM jobs WHERE unit_id=? AND job_id=?",params![unit,job_id],|row|row.get(0)).optional()?.ok_or_else(ApiError::not_found)?;Ok(serde_json::from_str(&data)?)
}
pub(super) fn persist(connection:&Connection,job:&Job)->Result<()> {
    let status=match job.status {JobStatus::Queued=>"queued",JobStatus::Running=>"running",JobStatus::Succeeded=>"succeeded",JobStatus::Failed=>"failed",JobStatus::Cancelled=>"cancelled"};
    connection.execute("UPDATE jobs SET status=?,cancel_requested=?,attempt=?,data=?,updated_at=? WHERE job_id=?",params![status,job.cancel_requested,job.attempt,serde_json::to_string(job)?,job.updated_at,job.job_id])?;Ok(())
}
pub(super) fn authorize(connection:&Connection,job:&Job)->Result<()> {
    Store::active(connection,&job.user_id)?;
    permissions::authorize(connection,&job.unit_id,&job.user_id,Action::View,&Targets::whole())?;
    if !matches!(job.kind,JobKind::RevisionDiff{..}) {
        permissions::authorize(connection,&job.unit_id,&job.user_id,Action::Export,&Targets::whole())?;
    }
    Ok(())
}

#[derive(Debug, PartialEq, Eq)]
pub(crate) struct JobAuthorizationRevision {
    revision: u64,
    permission_generation: u64,
}

fn require_snapshot(connection: &Connection, unit: &str, source_revision: u64) -> Result<()> {
    let exists: bool = connection.query_row(
        "SELECT EXISTS(SELECT 1 FROM snapshots WHERE unit_id=? AND revision=?)",
        params![unit, revision(source_revision)?],
        |row| row.get(0),
    )?;
    if exists { Ok(()) } else { Err(ApiError::not_found()) }
}
impl Store {
    pub fn create_job(&self,unit:&str,user:&str,request:CreateJob)->Result<Job> {
        version(request.protocol_version)?;id(&request.request_id)?;revision(request.source_revision)?;
        if let JobKind::RevisionDiff{from_revision}=&request.kind {revision(*from_revision)?;}
        let hash=digest(&serde_json::to_vec(&request)?);let mut connection=self.connection()?;let transaction=connection.transaction()?;Self::active(&transaction,user)?;
        let previous=transaction.query_row("SELECT request_hash,data FROM jobs WHERE unit_id=? AND user_id=? AND request_id=?",params![unit,user,request.request_id],|row|Ok((row.get::<_,String>(0)?,row.get::<_,String>(1)?))).optional()?;
        if let Some((previous,data))=previous {if previous!=hash{return Err(ApiError::new(409,"REQUEST_ID_REUSED","A job request identity already exists with different content."));}let job:Job=serde_json::from_str(&data)?;authorize(&transaction,&job)?;return Ok(job);}
        let queued:usize=transaction.query_row("SELECT count(*) FROM jobs WHERE status IN ('queued','running')",[],|row|crate::sqlite_numbers::count(row, 0))?;
        if queued>=self.config().max_queue{return Err(ApiError::new(429,"JOB_QUEUE_FULL","The durable job queue is full."));}
        require_snapshot(&transaction, unit, request.source_revision)?;
        if let JobKind::RevisionDiff{from_revision}=&request.kind {
            require_snapshot(&transaction, unit, *from_revision)?;
        }
        let now=now_ms();let job=Job{protocol_version:PROTOCOL_VERSION,job_id:uuid::Uuid::new_v4().to_string(),unit_id:unit.into(),user_id:user.into(),source_revision:request.source_revision,kind:request.kind,status:JobStatus::Queued,stage:"queued".into(),completed:0,total:None,attempt:0,cancel_requested:false,created_at:now,updated_at:now,result_media_id:None,error:None};
        authorize(&transaction,&job)?;
        transaction.execute("INSERT INTO jobs(job_id,unit_id,user_id,request_id,request_hash,source_revision,status,data,created_at,updated_at) VALUES(?,?,?,?,?,?,'queued',?,?,?)",params![job.job_id,unit,user,request.request_id,hash,revision(job.source_revision)?,serde_json::to_string(&job)?,now,now])?;
        transaction.commit()?;drop(connection);self.notify(ServerEvent::Job{unit_id:unit.into(),job_id:job.job_id.clone()});Ok(job)
    }
    pub fn job(&self,unit:&str,user:&str,job_id:&str)->Result<Job> {
        let connection=self.connection()?;Self::active(&connection,user)?;let job=read(&connection,unit,job_id)?;permissions::authorize(&connection,unit,user,Action::View,&Targets::whole())?;
        if job.user_id!=user{permissions::authorize(&connection,unit,user,Action::Manage,&Targets::whole())?;}authorize(&connection,&job)?;Ok(job)
    }
    pub fn jobs(&self,unit:&str,user:&str,limit:usize)->Result<Vec<Job>> {
        let connection=self.connection()?;Self::active(&connection,user)?;permissions::authorize(&connection,unit,user,Action::View,&Targets::whole())?;
        let manager=permissions::authorize(&connection,unit,user,Action::Manage,&Targets::whole()).is_ok();
        let mut statement=connection.prepare("SELECT data FROM jobs WHERE unit_id=? AND (? OR user_id=?) ORDER BY created_at DESC LIMIT ?")?;
        let rows=statement.query_map(params![unit,manager,user,limit.clamp(1,1000) as i64],|row|row.get::<_,String>(0))?.collect::<std::result::Result<Vec<_>,_>>()?;rows.into_iter().map(|data|serde_json::from_str(&data).map_err(ApiError::from)).collect()
    }
    pub fn cancel_job(&self,unit:&str,user:&str,job_id:&str)->Result<Job> {
        let mut connection=self.connection()?;let transaction=connection.transaction()?;Self::active(&transaction,user)?;let mut job=read(&transaction,unit,job_id)?;permissions::authorize(&transaction,unit,user,Action::View,&Targets::whole())?;
        if job.user_id!=user{permissions::authorize(&transaction,unit,user,Action::Manage,&Targets::whole())?;}
        if matches!(job.status,JobStatus::Queued|JobStatus::Running){job.cancel_requested=true;job.updated_at=now_ms();if job.status==JobStatus::Queued{job.status=JobStatus::Cancelled;job.stage="cancelled".into();}persist(&transaction,&job)?;}
        transaction.commit()?;drop(connection);self.notify(ServerEvent::Job{unit_id:unit.into(),job_id:job_id.into()});Ok(job)
    }
    pub fn job_result(&self,unit:&str,user:&str,job_id:&str)->Result<(super::MediaInfo,Vec<u8>)> {
        let job=self.job(unit,user,job_id)?;if job.status!=JobStatus::Succeeded{return Err(ApiError::new(409,"JOB_NOT_READY","The job has no successful result."));}
        // A comparison is a view of two confirmed versions. Recheck their
        // model permissions when reading the result, including removed text.
        let source=self.snapshot(unit,user,Some(job.source_revision))?;
        if let JobKind::RevisionDiff{from_revision}=&job.kind {
            self.snapshot(unit,user,Some(*from_revision))?;
        } else {
            self.authorize(unit,user,Action::Export)?;
            crate::model_permissions::authorize(&source.model,user,&Action::Export,&Targets::whole())?;
        }
        self.media(unit,user,job.result_media_id.as_deref().ok_or_else(||ApiError::internal("A completed job has no persisted result."))?)
    }
    pub fn download_job_result(&self,unit:&str,user:&str,job_id:&str)->Result<(super::MediaInfo,Vec<u8>)> {
        let job=self.job(unit,user,job_id)?;
        self.authorize(unit,user,Action::Export)?;
        let source=self.snapshot(unit,user,Some(job.source_revision))?;
        crate::model_permissions::authorize(&source.model,user,&Action::Export,&Targets::whole())?;
        if let JobKind::RevisionDiff{from_revision}=&job.kind {
            let before=self.snapshot(unit,user,Some(*from_revision))?;
            crate::model_permissions::authorize(&before.model,user,&Action::Export,&Targets::whole())?;
        }
        self.job_result(unit,user,job_id)
    }
    pub(crate) fn recover_jobs(&self)->Result<()> {
        let mut connection=self.connection()?;let transaction=connection.transaction()?;
        let mut statement=transaction.prepare("SELECT data FROM jobs WHERE status='running'")?;
        let rows=statement.query_map([],|row|row.get::<_,String>(0))?.collect::<std::result::Result<Vec<_>,_>>()?;drop(statement);
        for data in rows {let mut job:Job=serde_json::from_str(&data)?;job.updated_at=now_ms();job.status=if job.cancel_requested{JobStatus::Cancelled}else{JobStatus::Queued};job.stage=if job.cancel_requested{"cancelled"}else{"recovered"}.into();job.completed=0;job.total=None;job.error=None;persist(&transaction,&job)?;}
        transaction.commit()?;Ok(())
    }
    pub(crate) fn claim_job(&self)->Result<Option<Job>> {
        let mut connection=self.connection()?;let transaction=connection.transaction()?;
        let data=transaction.query_row("SELECT data FROM jobs WHERE status='queued' ORDER BY created_at,job_id LIMIT 1",[],|row|row.get::<_,String>(0)).optional()?;
        let Some(data)=data else{return Ok(None);};let mut job:Job=serde_json::from_str(&data)?;
        if job.cancel_requested {job.status=JobStatus::Cancelled;job.stage="cancelled".into();}
        else if let Err(error)=authorize(&transaction,&job){job.status=JobStatus::Failed;job.stage="failed".into();job.error=Some(error);}
        else {job.status=JobStatus::Running;job.stage="reading-confirmed-source".into();job.attempt=job.attempt.saturating_add(1);}
        job.updated_at=now_ms();persist(&transaction,&job)?;transaction.commit()?;drop(connection);self.notify(ServerEvent::Job{unit_id:job.unit_id.clone(),job_id:job.job_id.clone()});
        if job.status==JobStatus::Running{Ok(Some(job))}else{Ok(None)}
    }
    pub(crate) fn job_checkpoint(
        &self,
        job: &Job,
        stage: &str,
        completed: u64,
        total: Option<u64>,
        authorized_revision: &mut Option<JobAuthorizationRevision>,
    ) -> Result<()> {
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        let mut current = read(&transaction, &job.unit_id, &job.job_id)?;
        if current.cancel_requested || current.status != JobStatus::Running || current.attempt != job.attempt {
            return Err(ApiError::new(409, "JOB_CANCELLED", "The running job was cancelled or replaced."));
        }
        Self::active(&transaction, &current.user_id)?;
        let revision = transaction.query_row(
            "SELECT revision,permission_generation FROM units WHERE unit_id=?",
            [&current.unit_id],
            |row| Ok(JobAuthorizationRevision { revision: crate::sqlite_numbers::unsigned(row, 0)?, permission_generation: crate::sqlite_numbers::unsigned(row, 1)? }),
        )?;
        if authorized_revision.as_ref() != Some(&revision) {
            authorize(&transaction, &current)?;
        }
        current.stage = stage.into();
        current.completed = completed;
        current.total = total;
        current.updated_at = now_ms();
        persist(&transaction, &current)?;
        transaction.commit()?;
        *authorized_revision = Some(revision);
        Ok(())
    }
    pub(crate) fn finish_job(&self,job:&Job,result:Result<Value>)->Result<()> {
        let mut connection=self.connection()?;let transaction=connection.transaction()?;let mut current=read(&transaction,&job.unit_id,&job.job_id)?;
        if current.status!=JobStatus::Running||current.attempt!=job.attempt{return Ok(());}
        let result=if current.cancel_requested {Err(ApiError::new(409,"JOB_CANCELLED","The running job was cancelled."))}else{authorize(&transaction,&current).and(result)};
        match result {
            Ok(value)=>{
                let bytes=serde_json::to_vec(&value)?;if bytes.len()>self.config().max_media_bytes{current.status=JobStatus::Failed;current.error=Some(ApiError::new(413,"JOB_RESULT_LIMIT","The job result exceeds its byte budget."));current.stage="failed".into();}
                else {let media=super::resources::insert_media(&transaction,&job.unit_id,&job.user_id,"application/json",&format!("{}.json",job.job_id),&bytes)?;transaction.execute("INSERT INTO media_refs(unit_id,media_id,reference_id) VALUES(?,?,?)",params![job.unit_id,media.media_id,format!("job:{}",job.job_id)])?;current.result_media_id=Some(media.media_id);current.status=JobStatus::Succeeded;current.stage="completed".into();current.error=None;}
            }
            Err(error)=>{current.status=if error.code=="JOB_CANCELLED"{JobStatus::Cancelled}else if error.code=="SERVER_STOPPING"{JobStatus::Queued}else{JobStatus::Failed};current.stage=if current.status==JobStatus::Cancelled{"cancelled"}else if current.status==JobStatus::Queued{"recovered"}else{"failed"}.into();current.error=if current.status==JobStatus::Queued{None}else{Some(error)};}
        }
        current.updated_at=now_ms();persist(&transaction,&current)?;transaction.commit()?;drop(connection);self.notify(ServerEvent::Job{unit_id:job.unit_id.clone(),job_id:job.job_id.clone()});Ok(())
    }
}
