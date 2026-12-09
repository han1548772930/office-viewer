use rusqlite::{Connection,OptionalExtension,params};
use serde::{Deserialize,Serialize};
use serde_json::{Value,json};
use super::{Store,digest,id,revision};
use crate::{config::now_ms,error::{ApiError,Result},permissions::{self,Action,Targets},protocol::{Mutation,PROTOCOL_VERSION,ServerEvent}};
use crate::comment_anchors::{self, CommentAnchor};

#[derive(Debug,Clone,Serialize,Deserialize)] #[serde(rename_all="camelCase")]
pub struct MediaInfo {pub media_id:String,pub unit_id:String,pub mime_type:String,pub name:String,pub sha256:String,pub byte_length:usize,pub created_at:i64}
#[derive(Debug,Clone,Serialize,Deserialize)] #[serde(rename_all="camelCase")]
pub struct Comment {pub comment_id:String,pub thread_id:String,pub unit_id:String,pub user_id:String,pub body:String,pub anchor:Option<CommentAnchor>,pub resolved:bool,pub deleted:bool,pub source_revision:u64,pub created_at:i64,pub updated_at:i64}
#[derive(Debug,Clone,Serialize,Deserialize)] #[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct CommentWrite {pub comment_id:String,#[serde(default)]pub thread_id:Option<String>,#[serde(default)]pub body:Option<String>,#[serde(default)]pub anchor:Option<CommentAnchor>,#[serde(default)]pub resolved:Option<bool>,#[serde(default)]pub deleted:Option<bool>,pub source_revision:u64,#[serde(default)]pub expected_updated_at:Option<i64>}
#[derive(Debug,Clone,Serialize,Deserialize)] #[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct Embedding {pub embedding_id:String,pub child_id:String,pub mode:String,#[serde(default)]pub child_revision:Option<u64>,#[serde(default)]pub snapshot:Option<Value>}

pub(super) fn insert_media(connection:&Connection,unit:&str,user:&str,mime:&str,name:&str,bytes:&[u8])->Result<MediaInfo> {
    let media=MediaInfo{media_id:uuid::Uuid::new_v4().to_string(),unit_id:unit.into(),mime_type:mime.into(),name:name.into(),sha256:digest(bytes),byte_length:bytes.len(),created_at:now_ms()};
    connection.execute("INSERT INTO media(media_id,unit_id,owner_id,mime_type,name,sha256,bytes,created_at) VALUES(?,?,?,?,?,?,?,?)",params![media.media_id,unit,user,mime,name,media.sha256,bytes,media.created_at])?; Ok(media)
}
fn authorize_comment(
    connection: &Connection, unit: &str, user: &str, model: &Value,
    anchor: Option<&CommentAnchor>,
) -> Result<()> {
    let Some(anchor) = anchor else {
        permissions::authorize(connection, unit, user, Action::View, &Targets::whole())?;
        return permissions::authorize(connection, unit, user, Action::Comment, &Targets::whole());
    };
    for path in anchor.paths() {
        let mutation = Mutation::Set { path: path.clone(), value: Value::Null };
        let target = permissions::targets(model, model, &[mutation])?;
        permissions::authorize(connection, unit, user, Action::View, &target)?;
        permissions::authorize(connection, unit, user, Action::Comment, &target)?;
    }
    Ok(())
}

pub(super) fn transform_comment_anchors(
    connection: &Connection, unit: &str, source_revision: u64, before: &Value, after: &Value,
    changes: &[Mutation],
) -> Result<()> {
    let mut statement = connection.prepare("SELECT data FROM comments WHERE unit_id=?")?;
    let rows = statement.query_map([unit], |row| row.get::<_, String>(0))?
        .collect::<std::result::Result<Vec<_>, _>>()?;
    drop(statement);
    for data in rows {
        let mut comment: Comment = serde_json::from_str(&data)?;
        let Some(anchor) = comment.anchor.as_mut() else { continue };
        let was_orphaned = anchor.orphaned;
        comment_anchors::transform(anchor, before, after, changes);
        if was_orphaned && anchor.orphaned { continue; }
        comment.source_revision = source_revision;
        connection.execute(
            "UPDATE comments SET data=? WHERE unit_id=? AND comment_id=?",
            params![serde_json::to_string(&comment)?, unit, comment.comment_id],
        )?;
    }
    Ok(())
}
impl Store {
    pub fn upload_media(&self,unit:&str,user:&str,mime:&str,name:&str,bytes:&[u8])->Result<MediaInfo> {
        if bytes.is_empty()||bytes.len()>self.config().max_media_bytes||mime.is_empty()||mime.len()>256||mime.chars().any(char::is_control)||name.len()>1024||name.chars().any(char::is_control) {return Err(ApiError::invalid("Media type, name or byte budget is invalid."));}
        let connection=self.connection()?; Self::active(&connection,user)?; permissions::authorize(&connection,unit,user,Action::Edit,&Targets::whole())?; insert_media(&connection,unit,user,mime,name,bytes)
    }
    pub fn media(&self,unit:&str,user:&str,media_id:&str)->Result<(MediaInfo,Vec<u8>)> {
        let connection=self.connection()?; Self::active(&connection,user)?; permissions::authorize(&connection,unit,user,Action::View,&Targets::whole())?;
        let statement = format!("SELECT mime_type,name,sha256,bytes,created_at FROM media m WHERE unit_id=?1 AND media_id=?3 AND {}", crate::pdf_model::VISIBLE_MEDIA);
        let row=connection.query_row(&statement,params![unit,user,media_id],|row|Ok((row.get::<_,String>(0)?,row.get::<_,String>(1)?,row.get::<_,String>(2)?,row.get::<_,Vec<u8>>(3)?,row.get::<_,i64>(4)?))).optional()?.ok_or_else(ApiError::not_found)?;
        Ok((MediaInfo{media_id:media_id.into(),unit_id:unit.into(),mime_type:row.0,name:row.1,sha256:row.2,byte_length:row.3.len(),created_at:row.4},row.3))
    }
    pub fn media_manifest(&self,unit:&str,user:&str)->Result<Vec<MediaInfo>> {
        let connection=self.connection()?; Self::active(&connection,user)?; permissions::authorize(&connection,unit,user,Action::View,&Targets::whole())?;
        let statement = format!("SELECT media_id,mime_type,name,sha256,length(bytes),created_at FROM media m WHERE unit_id=?1 AND {} ORDER BY media_id LIMIT 10001", crate::pdf_model::VISIBLE_MEDIA);
        let mut statement=connection.prepare(&statement)?;
        let rows=statement.query_map(params![unit,user],|row|Ok(MediaInfo{media_id:row.get(0)?,unit_id:unit.into(),mime_type:row.get(1)?,name:row.get(2)?,sha256:row.get(3)?,byte_length:crate::sqlite_numbers::count(row, 4)?,created_at:row.get(5)?}))?.collect::<std::result::Result<Vec<_>,_>>()?;
        if rows.len()>10000{return Err(ApiError::new(413,"RESOURCE_LIMIT","Media manifest exceeds its row budget."));} Ok(rows)
    }
    pub fn media_manifest_for_snapshot(&self,unit:&str,user:&str,model:&Value)->Result<Vec<MediaInfo>> {
        let mut references=std::collections::BTreeSet::new();let mut pending=vec![model];let mut count=0usize;
        while let Some(value)=pending.pop(){count+=1;if count>2_000_000{return Err(ApiError::new(413,"RESOURCE_LIMIT","Media ownership traversal exceeds its node budget."));}match value{Value::String(value)=>{references.insert(value.as_str());},Value::Object(fields)=>{for value in fields.values(){pending.push(value);}},Value::Array(values)=>for value in values{pending.push(value);},_=>{}}}
        Ok(self.media_manifest(unit,user)?.into_iter().filter(|media|references.contains(media.media_id.as_str())).collect())
    }
    pub fn media_references(&self,unit:&str,user:&str,media:&str,references:Vec<String>)->Result<Value> {
        if references.len()>10000{return Err(ApiError::invalid("Too many media references."));} for reference in &references {id(reference)?;}
        let mut connection=self.connection()?; let transaction=connection.transaction()?; Self::active(&transaction,user)?; permissions::authorize(&transaction,unit,user,Action::Edit,&Targets::whole())?;
        if transaction.query_row("SELECT 1 FROM media WHERE unit_id=? AND media_id=?",params![unit,media],|_|Ok(())).optional()?.is_none(){return Err(ApiError::not_found());}
        transaction.execute("DELETE FROM media_refs WHERE unit_id=? AND media_id=?",params![unit,media])?;
        let unique=references.iter().collect::<std::collections::BTreeSet<_>>(); for reference in unique {transaction.execute("INSERT INTO media_refs(unit_id,media_id,reference_id) VALUES(?,?,?)",params![unit,media,reference])?;}
        transaction.commit()?; Ok(json!({"protocolVersion":PROTOCOL_VERSION,"unitId":unit,"mediaId":media,"references":references}))
    }
    pub fn delete_media(&self,unit:&str,user:&str,media:&str)->Result<()> {
        let mut connection=self.connection()?; let transaction=connection.transaction()?; Self::active(&transaction,user)?; permissions::authorize(&transaction,unit,user,Action::Manage,&Targets::whole())?;
        let referenced:bool=transaction.query_row("SELECT EXISTS(SELECT 1 FROM media_refs WHERE media_id=?)",[media],|row|row.get(0))?;
        if referenced {return Err(ApiError::conflict("A referenced media resource cannot be deleted."));}
        // Retained model snapshots are immutable resource owners too. Do not let
        // garbage collection break an older version or a completed job result.
        let mut statement=transaction.prepare("SELECT model FROM snapshots WHERE unit_id=?")?;
        let models=statement.query_map([unit],|row|row.get::<_,String>(0))?.collect::<std::result::Result<Vec<_>,_>>()?;drop(statement);
        if models.iter().any(|value|value.contains(media)) || transaction.query_row("SELECT EXISTS(SELECT 1 FROM jobs WHERE unit_id=? AND json_extract(data,'$.resultMediaId')=?)",params![unit,media],|row|row.get::<_,bool>(0))? {return Err(ApiError::conflict("Historical content or a job still owns this resource."));}
        if transaction.execute("DELETE FROM media WHERE unit_id=? AND media_id=?",params![unit,media])?==0{return Err(ApiError::not_found());}transaction.commit()?;Ok(())
    }
    pub fn comments(&self,unit:&str,user:&str)->Result<Vec<Comment>> {
        let connection=self.connection()?; Self::active(&connection,user)?; permissions::authorize(&connection,unit,user,Action::View,&Targets::whole())?;
        let mut statement=connection.prepare("SELECT data FROM comments WHERE unit_id=? ORDER BY comment_id LIMIT 10001")?;
        let rows=statement.query_map([unit],|row|row.get::<_,String>(0))?.collect::<std::result::Result<Vec<_>,_>>()?;
        if rows.len()>10000{return Err(ApiError::new(413,"RESOURCE_LIMIT","Comment row budget exceeded."));}
        rows.into_iter().map(|value|serde_json::from_str(&value).map_err(ApiError::from)).collect()
    }
    pub fn write_comment(&self, unit: &str, user: &str, input: CommentWrite) -> Result<Comment> {
        id(&input.comment_id)?;
        if input.body.as_ref().is_some_and(|body| body.len() > 65536) {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Comment text exceeds 64 KiB.",
            ));
        }
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        Self::active(&transaction, user)?;
        let current = super::content::snapshot(&transaction, unit, None)?;
        let previous = transaction
            .query_row(
                "SELECT data FROM comments WHERE unit_id=? AND comment_id=?",
                params![unit, input.comment_id],
                |row| row.get::<_, String>(0),
            )
            .optional()?
            .map(|value| serde_json::from_str::<Comment>(&value))
            .transpose()?;
        if input.source_revision != current.revision {
            return Err(ApiError::conflict(
                "Comment anchors must use the current confirmed revision.",
            ));
        }
        if let Some(comment) = &previous
            && input.expected_updated_at.is_none()
            && input.resolved.is_none()
            && input.deleted.is_none()
            && !comment.deleted
            && !comment.resolved
            && comment.user_id == user
            && input.body.as_ref() == Some(&comment.body)
            && input.thread_id.as_deref().unwrap_or(&input.comment_id) == comment.thread_id.as_str()
            && (comment.thread_id != comment.comment_id || input.anchor == comment.anchor)
        {
            authorize_comment(
                &transaction,
                unit,
                user,
                &current.model,
                comment.anchor.as_ref(),
            )?;
            return Ok(comment.clone());
        }
        let now = now_ms();
        let comment = if let Some(mut old) = previous {
            if input.expected_updated_at != Some(old.updated_at) {
                return Err(ApiError::conflict(
                    "The comment was modified by another writer.",
                ));
            }
            authorize_comment(
                &transaction,
                unit,
                user,
                &current.model,
                old.anchor.as_ref(),
            )?;
            if old.user_id != user && (input.body.is_some() || input.deleted.is_some()) {
                permissions::authorize(
                    &transaction,
                    unit,
                    user,
                    Action::Manage,
                    &Targets::whole(),
                )?;
            }
            if input
                .thread_id
                .as_ref()
                .is_some_and(|thread| *thread != old.thread_id)
                || input.anchor.is_some()
            {
                return Err(ApiError::invalid(
                    "A comment's thread or anchor cannot be replaced in place.",
                ));
            }
            if let Some(body) = input.body {
                old.body = body;
            }
            if let Some(resolved) = input.resolved {
                old.resolved = resolved;
            }
            if let Some(deleted) = input.deleted {
                old.deleted = deleted;
            }
            old.source_revision = current.revision;
            old.updated_at = now.max(old.updated_at + 1);
            old
        } else {
            let thread = input.thread_id.unwrap_or_else(|| input.comment_id.clone());
            id(&thread)?;
            let anchor = if thread == input.comment_id {
                if let Some(anchor) = &input.anchor {
                    comment_anchors::validate(&current.model, anchor)?;
                }
                input.anchor
            } else {
                let root = transaction
                    .query_row(
                        "SELECT data FROM comments WHERE unit_id=? AND comment_id=?",
                        params![unit, thread],
                        |row| row.get::<_, String>(0),
                    )
                    .optional()?
                    .ok_or_else(ApiError::not_found)?;
                let parent: Comment = serde_json::from_str(&root)?;
                if parent.comment_id != parent.thread_id {
                    return Err(ApiError::invalid("Replies must identify the thread root."));
                }
                parent.anchor
            };
            authorize_comment(&transaction, unit, user, &current.model, anchor.as_ref())?;
            let body = input
                .body
                .filter(|body| !body.is_empty())
                .ok_or_else(|| ApiError::invalid("A new comment needs content."))?;
            Comment {
                comment_id: input.comment_id,
                thread_id: thread,
                unit_id: unit.into(),
                user_id: user.into(),
                body,
                anchor,
                resolved: false,
                deleted: false,
                source_revision: current.revision,
                created_at: now,
                updated_at: now,
            }
        };
        transaction.execute("INSERT INTO comments(unit_id,comment_id,thread_id,user_id,data) VALUES(?,?,?,?,?) ON CONFLICT(unit_id,comment_id) DO UPDATE SET data=excluded.data",params![unit,comment.comment_id,comment.thread_id,comment.user_id,serde_json::to_string(&comment)?])?;
        transaction.execute("INSERT INTO audit_events(unit_id,user_id,kind,data,created_at) VALUES(?,?,'comment',?,?)",params![unit,user,serde_json::to_string(&comment)?,now])?;
        transaction.commit()?;
        drop(connection);
        self.notify(ServerEvent::Comments {
            unit_id: unit.into(),
            thread_id: comment.thread_id.clone(),
            updated_at: comment.updated_at,
        });
        Ok(comment)
    }
    pub fn embeddings(&self,unit:&str,user:&str)->Result<Vec<Embedding>> {
        let connection=self.connection()?;Self::active(&connection,user)?;permissions::authorize(&connection,unit,user,Action::View,&Targets::whole())?;
        let mut statement=connection.prepare("SELECT embedding_id,child_id,mode,child_revision,snapshot FROM embeddings WHERE parent_id=? ORDER BY embedding_id")?;
        let rows=statement.query_map([unit],|row|Ok((row.get::<_,String>(0)?,row.get::<_,String>(1)?,row.get::<_,String>(2)?,crate::sqlite_numbers::optional_unsigned(row, 3)?,row.get::<_,Option<String>>(4)?)))?.collect::<std::result::Result<Vec<_>,_>>()?;
        rows.into_iter().map(|(embedding_id,child_id,mode,child_revision,snapshot)|Ok(Embedding{embedding_id,child_id,mode,child_revision,snapshot:snapshot.map(|value|serde_json::from_str(&value)).transpose()?})).collect()
    }
    pub fn embedding_catalog(&self, unit: &str, user: &str) -> Result<Vec<Embedding>> {
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        permissions::authorize(&connection, unit, user, Action::View, &Targets::whole())?;
        let mut statement = connection.prepare(
            "SELECT embedding_id,child_id,mode,child_revision FROM embeddings
             WHERE parent_id=? ORDER BY embedding_id",
        )?;
        let rows = statement.query_map([unit], |row| {
            Ok(Embedding {
                embedding_id: row.get(0)?,
                child_id: row.get(1)?,
                mode: row.get(2)?,
                child_revision: crate::sqlite_numbers::optional_unsigned(row, 3)?,
                snapshot: None,
            })
        })?;
        Ok(rows.collect::<std::result::Result<Vec<_>, _>>()?)
    }

    pub fn embedding(&self, unit: &str, user: &str, embedding_id: &str) -> Result<Embedding> {
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        permissions::authorize(&connection, unit, user, Action::View, &Targets::whole())?;
        let record = connection
            .query_row(
                "SELECT child_id,mode,child_revision,snapshot FROM embeddings
                 WHERE parent_id=? AND embedding_id=?",
                params![unit, embedding_id],
                |row| {
                    Ok((
                        row.get::<_, String>(0)?,
                        row.get::<_, String>(1)?,
                        crate::sqlite_numbers::optional_unsigned(row, 2)?,
                        row.get::<_, Option<String>>(3)?,
                    ))
                },
            )
            .optional()?
            .ok_or_else(ApiError::not_found)?;
        let (child_id, mode, child_revision, stored_snapshot) = record;
        if mode == "reference" {
            permissions::authorize(
                &connection,
                &child_id,
                user,
                Action::View,
                &Targets::whole(),
            )?;
        }
        let snapshot = stored_snapshot
            .map(|source| serde_json::from_str(&source))
            .transpose()?;
        Ok(Embedding {
            embedding_id: embedding_id.into(),
            child_id,
            mode,
            child_revision,
            snapshot,
        })
    }
    /// Resolve the active relationship and list its visible worksheet targets.
    pub fn embedding_targets(&self, unit: &str, user: &str, embedding_id: &str) -> Result<Value> {
        let mut embedding = self.embedding(unit, user, embedding_id)?;
        let model = match embedding.snapshot.take() {
            Some(model) => model,
            None => self.snapshot(&embedding.child_id, user, None)?.model,
        };
        let mut worksheets = Vec::new();
        if model["kind"] == "workbook" {
            for sheet in model["sheets"].as_array().into_iter().flatten() {
                let hidden = &sheet["metadata"]["hiddenState"];
                if sheet["visible"].as_bool() == Some(false)
                    || matches!(hidden.as_str(), Some("hidden" | "veryHidden"))
                    || matches!(hidden.as_u64(), Some(1 | 2))
                {
                    continue;
                }
                if let (Some(id), Some(name)) = (sheet["id"].as_str(), sheet["name"].as_str()) {
                    worksheets.push(json!({ "subUnitId": id, "name": name }));
                }
            }
        }
        Ok(json!({
            "protocolVersion": PROTOCOL_VERSION, "unitId": unit, "embedding": embedding,
            "worksheets": worksheets,
        }))
    }

    pub fn set_embedding(
        &self,
        unit: &str,
        user: &str,
        mut embedding: Embedding,
    ) -> Result<Embedding> {
        id(&embedding.embedding_id)?;
        id(&embedding.child_id)?;
        if embedding.child_id == unit
            || !matches!(embedding.mode.as_str(), "reference" | "snapshot")
        {
            return Err(ApiError::invalid(
                "An embedding needs a separate child unit and reference/snapshot mode.",
            ));
        }
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        Self::active(&transaction, user)?;
        permissions::authorize(&transaction, unit, user, Action::Edit, &Targets::whole())?;
        permissions::authorize(
            &transaction,
            &embedding.child_id,
            user,
            Action::Copy,
            &Targets::whole(),
        )?;
        permissions::authorize(
            &transaction,
            &embedding.child_id,
            user,
            Action::View,
            &Targets::whole(),
        )?;
        let prior_revision = if embedding.mode == "snapshot" && embedding.child_revision.is_none() {
            transaction
                .query_row(
                    "SELECT child_revision FROM embeddings
                 WHERE parent_id=? AND embedding_id=? AND child_id=? AND mode='snapshot'",
                    params![unit, embedding.embedding_id, embedding.child_id],
                    |row| crate::sqlite_numbers::optional_unsigned(row, 0),
                )
                .optional()?
                .flatten()
        } else {
            None
        };
        let child = super::content::snapshot(
            &transaction,
            &embedding.child_id,
            embedding.child_revision.or(prior_revision),
        )?;
        if embedding.mode == "snapshot" {
            embedding.child_revision = Some(child.revision);
            embedding.snapshot = Some(child.model);
        } else {
            embedding.snapshot = None;
            embedding.child_revision = None;
        }
        let cycle:bool=transaction.query_row("WITH RECURSIVE descendants(id) AS (SELECT child_id FROM embeddings WHERE parent_id=? UNION SELECT e.child_id FROM embeddings e JOIN descendants d ON e.parent_id=d.id) SELECT EXISTS(SELECT 1 FROM descendants WHERE id=?)",params![embedding.child_id,unit],|row|row.get(0))?;
        if cycle {
            return Err(ApiError::conflict(
                "Embedding would create a parent-child cycle.",
            ));
        }
        transaction.execute("INSERT INTO embeddings(parent_id,embedding_id,child_id,mode,child_revision,snapshot) VALUES(?,?,?,?,?,?) ON CONFLICT(parent_id,embedding_id) DO UPDATE SET child_id=excluded.child_id,mode=excluded.mode,child_revision=excluded.child_revision,snapshot=excluded.snapshot",params![unit,embedding.embedding_id,embedding.child_id,embedding.mode,embedding.child_revision.map(revision).transpose()?,embedding.snapshot.as_ref().map(serde_json::to_string).transpose()?])?;
        transaction.commit()?;
        drop(connection);
        self.notify(ServerEvent::Embedding {
            unit_id: unit.into(),
            embedding_id: embedding.embedding_id.clone(),
        });
        Ok(embedding)
    }
    pub fn remove_embedding(&self, unit: &str, user: &str, embedding: &str) -> Result<()> {
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        permissions::authorize(&connection, unit, user, Action::Edit, &Targets::whole())?;
        if connection.execute(
            "DELETE FROM embeddings WHERE parent_id=? AND embedding_id=?",
            params![unit, embedding],
        )? == 0
        {
            return Err(ApiError::not_found());
        }
        drop(connection);
        self.notify(ServerEvent::Embedding {
            unit_id: unit.into(),
            embedding_id: embedding.into(),
        });
        Ok(())
    }
}
