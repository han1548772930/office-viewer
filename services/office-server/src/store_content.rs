use super::{Store, digest, id, revision, version};
use crate::{
    config::now_ms,
    document_protection,
    error::{ApiError, Result},
    mutations,
    permissions::{self, Action, Grant, Scope, Targets},
    protocol::{
        Changeset, ChangesetRequest, CreateUnit, Mutation, PROTOCOL_VERSION, Segment, ServerEvent,
        Snapshot,
    },
};
use rusqlite::{Connection, OptionalExtension, params};
use serde::{Deserialize, Serialize};
use serde_json::{Value, json};

pub(super) struct StagedChangeset {
    pub change: Changeset,
    pub updated: Option<(Value, Value)>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ChangesetPage {
    pub protocol_version: u32,
    pub unit_id: String,
    pub after_revision: u64,
    pub revision: u64,
    pub changesets: Vec<Changeset>,
    pub has_more: bool,
}
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct HistoryVersion {
    pub revision: u64,
    pub timestamp: i64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub user_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub label: Option<String>,
}
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct HistoryPage {
    pub protocol_version: u32,
    pub unit_id: String,
    pub revision: u64,
    pub versions: Vec<HistoryVersion>,
    pub has_more: bool,
}
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RestoreRequest {
    pub protocol_version: u32,
    pub request_id: String,
    pub client_id: String,
    pub base_server_revision: u64,
    pub source_revision: u64,
}

pub(super) fn snapshot(
    connection: &Connection,
    unit: &str,
    revision_number: Option<u64>,
) -> Result<Snapshot> {
    let row = if let Some(revision_number) = revision_number {
        connection
            .query_row(
                "SELECT revision,model,created_at FROM snapshots WHERE unit_id=? AND revision=?",
                params![unit, revision(revision_number)?],
                |row| {
                    Ok((
                        crate::sqlite_numbers::unsigned(row, 0)?,
                        row.get::<_, String>(1)?,
                        row.get::<_, i64>(2)?,
                    ))
                },
            )
            .optional()?
    } else {
        connection
            .query_row(
                "SELECT revision,model,updated_at FROM units WHERE unit_id=?",
                [unit],
                |row| {
                    Ok((
                        crate::sqlite_numbers::unsigned(row, 0)?,
                        row.get::<_, String>(1)?,
                        row.get::<_, i64>(2)?,
                    ))
                },
            )
            .optional()?
    }
    .ok_or_else(ApiError::not_found)?;
    let mut model = serde_json::from_str(&row.1)?;
    crate::sheet_thread_contract::identify(&mut model);
    Ok(Snapshot {
        protocol_version: PROTOCOL_VERSION,
        unit_id: unit.into(),
        revision: row.0,
        model,
        timestamp: row.2,
    })
}
fn changes(
    connection: &Connection,
    unit: &str,
    after: u64,
    limit: usize,
) -> Result<Vec<Changeset>> {
    let mut statement = connection.prepare(
        "SELECT data FROM changesets WHERE unit_id=? AND revision>? ORDER BY revision LIMIT ?",
    )?;
    let rows = statement
        .query_map(params![unit, revision(after)?, limit as i64], |row| {
            row.get::<_, String>(0)
        })?
        .collect::<std::result::Result<Vec<_>, _>>()?;
    rows.into_iter()
        .map(|data| serde_json::from_str(&data).map_err(ApiError::from))
        .collect()
}
fn prior(
    connection: &Connection,
    unit: &str,
    user: &str,
    client: &str,
    transaction: &str,
    hash: &str,
) -> Result<Option<Changeset>> {
    let old=connection.query_row("SELECT user_id,request_hash,data FROM changesets WHERE unit_id=? AND client_id=? AND transaction_id=?",params![unit,client,transaction],|row|Ok((row.get::<_,String>(0)?,row.get::<_,String>(1)?,row.get::<_,String>(2)?))).optional()?;
    match old {
        Some((owner, old_hash, data)) if owner == user && old_hash == hash => {
            Ok(Some(serde_json::from_str(&data)?))
        }
        Some(_) => Err(ApiError::new(
            409,
            "TRANSACTION_ID_REUSED",
            "A transaction identity was already used with different content or user.",
        )),
        None => Ok(None),
    }
}
fn confirm(
    connection: &Connection,
    unit: &str,
    user: &str,
    request: &ChangesetRequest,
    hash: &str,
    latest: &Snapshot,
    next: &Value,
    applied: Vec<Mutation>,
) -> Result<Changeset> {
    let timestamp = now_ms();
    let next_revision = latest
        .revision
        .checked_add(1)
        .ok_or_else(|| ApiError::new(507, "REVISION_LIMIT", "Document revision limit reached."))?;
    let change = Changeset {
        protocol_version: PROTOCOL_VERSION,
        unit_id: unit.into(),
        client_id: request.client_id.clone(),
        transaction_id: request.transaction_id.clone(),
        user_id: user.into(),
        base_server_revision: latest.revision,
        server_revision: next_revision,
        mutations: applied,
        timestamp,
        label: request.label.clone(),
    };
    let model = serde_json::to_string(next)?;
    connection.execute("INSERT INTO changesets(unit_id,revision,client_id,transaction_id,user_id,request_hash,data) VALUES(?,?,?,?,?,?,?)",params![unit,revision(next_revision)?,request.client_id,request.transaction_id,user,hash,serde_json::to_string(&change)?])?;
    connection.execute(
        "INSERT INTO snapshots(unit_id,revision,model,created_at) VALUES(?,?,?,?)",
        params![unit, revision(next_revision)?, model, timestamp],
    )?;
    connection.execute(
        "UPDATE units SET revision=?,model=?,updated_at=? WHERE unit_id=? AND revision=?",
        params![
            revision(next_revision)?,
            model,
            timestamp,
            unit,
            revision(latest.revision)?
        ],
    )?;
    super::resources::transform_comment_anchors(
        connection,
        unit,
        next_revision,
        &latest.model,
        next,
        &change.mutations,
    )?;
    Ok(change)
}
impl Store {
    pub fn create_unit(&self, user: &str, mut request: CreateUnit) -> Result<Snapshot> {
        version(request.protocol_version)?;
        let unit = request
            .unit_id
            .or_else(|| {
                request
                    .model
                    .get("id")
                    .and_then(Value::as_str)
                    .map(str::to_owned)
            })
            .unwrap_or_else(|| uuid::Uuid::new_v4().to_string());
        id(&unit)?;
        crate::sheet_thread_contract::identify(&mut request.model);
        mutations::validate(&request.model, &unit, self.config().max_json_bytes)?;
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        Self::active(&transaction, user)?;
        super::external_access::require_internal(&transaction, user)?;
        if transaction
            .query_row("SELECT 1 FROM units WHERE unit_id=?", [&unit], |_| Ok(()))
            .optional()?
            .is_some()
        {
            return Err(ApiError::conflict("The unit identity already exists."));
        }
        let timestamp = now_ms();
        crate::sheet_pivot_chart_contract::transition(&serde_json::Value::Null, &request.model)?;
        crate::pdf_model::validate_bindings(&transaction, &unit, &request.model)?;
        let model = serde_json::to_string(&request.model)?;
        transaction.execute("INSERT INTO units(unit_id,owner_id,kind,revision,model,created_at,updated_at) VALUES(?,?,?,0,?,?,?)",params![unit,user,request.model["kind"].as_str().unwrap_or_default(),model,timestamp,timestamp])?;
        transaction.execute(
            "INSERT INTO snapshots(unit_id,revision,model,created_at) VALUES(?,0,?,?)",
            params![unit, model, timestamp],
        )?;
        transaction.commit()?;
        Ok(Snapshot {
            protocol_version: PROTOCOL_VERSION,
            unit_id: unit,
            revision: 0,
            model: request.model,
            timestamp,
        })
    }
    pub fn list_units(&self, user: &str, limit: usize, after: Option<&str>) -> Result<Value> {
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        let mut statement=connection.prepare("SELECT unit_id,kind,revision,updated_at FROM units WHERE unit_id>? ORDER BY unit_id LIMIT 10000")?;
        let rows = statement
            .query_map([after.unwrap_or("")], |row| {
                Ok((
                    row.get::<_, String>(0)?,
                    row.get::<_, String>(1)?,
                    crate::sqlite_numbers::unsigned(row, 2)?,
                    row.get::<_, i64>(3)?,
                ))
            })?
            .collect::<std::result::Result<Vec<_>, _>>()?;
        let mut units = Vec::new();
        let limit = limit.clamp(1, 1000);
        for (unit, kind, revision, updated) in rows {
            if permissions::authorize(&connection, &unit, user, Action::View, &Targets::whole())
                .is_ok()
            {
                units.push(
                    json!({"unitId":unit,"kind":kind,"revision":revision,"updatedAt":updated}),
                );
                if units.len() > limit {
                    break;
                }
            }
        }
        let more = units.len() > limit;
        units.truncate(limit);
        Ok(json!({"protocolVersion":PROTOCOL_VERSION,"units":units,"hasMore":more}))
    }
    pub fn snapshot(
        &self,
        unit: &str,
        user: &str,
        revision_number: Option<u64>,
    ) -> Result<Snapshot> {
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        permissions::authorize(&connection, unit, user, Action::View, &Targets::whole())?;
        let snapshot = snapshot(&connection, unit, revision_number)?;
        crate::model_permissions::authorize(
            &snapshot.model,
            user,
            &Action::View,
            &Targets::whole(),
        )?;
        Ok(snapshot)
    }
    /// Capture a confirmed PDF revision for the client's native export worker.
    pub fn pdf_export_snapshot(
        &self,
        unit: &str,
        user: &str,
        revision: Option<u64>,
    ) -> Result<Snapshot> {
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        permissions::authorize(&connection, unit, user, Action::View, &Targets::whole())?;
        permissions::authorize(&connection, unit, user, Action::Export, &Targets::whole())?;
        let snapshot = snapshot(&connection, unit, revision)?;
        if snapshot.model["kind"] != "pdf" {
            return Err(ApiError::invalid(
                "Confirmed PDF export requires a PDF unit.",
            ));
        }
        crate::pdf_model::validate_bindings(&connection, unit, &snapshot.model)?;
        Ok(snapshot)
    }
    /// Store the binary addressed by the next PDF author transaction.
    pub fn stage_pdf_media(
        &self,
        unit: &str,
        user: &str,
        media_id: &str,
        mime: &str,
        name: &str,
        bytes: &[u8],
    ) -> Result<super::MediaInfo> {
        id(media_id)?;
        let suffix = match mime {
            "application/pdf" => "pdf",
            "image/avif" => "avif",
            "image/bmp" => "bmp",
            "image/gif" => "gif",
            "image/jpeg" => "jpeg",
            "image/png" => "png",
            "image/webp" => "webp",
            _ => return Err(ApiError::invalid("Invalid PDF resource format.")),
        };
        if bytes.is_empty()
            || bytes.len() > self.config().max_media_bytes
            || name.len() > 1024
            || name.chars().any(char::is_control)
        {
            return Err(ApiError::invalid("Invalid PDF resource name or size."));
        }
        let sha256 = digest(bytes);
        if media_id != format!("pdf-{}-{suffix}-{sha256}", digest(unit.as_bytes())) {
            return Err(ApiError::invalid(
                "PDF resource identity does not match its bytes.",
            ));
        }
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        Self::active(&transaction, user)?;
        permissions::authorize(&transaction, unit, user, Action::View, &Targets::whole())?;
        permissions::authorize(&transaction, unit, user, Action::Edit, &Targets::whole())?;
        let kind: String =
            transaction.query_row("SELECT kind FROM units WHERE unit_id=?", [unit], |row| {
                row.get(0)
            })?;
        if kind != "pdf" {
            return Err(ApiError::invalid("PDF resource stage requires a PDF unit."));
        }
        let previous = transaction.query_row("SELECT unit_id,mime_type,name,sha256,length(bytes),created_at FROM media WHERE media_id=?", [media_id], |row| {
            Ok((row.get::<_, String>(0)?, row.get::<_, String>(1)?, row.get::<_, String>(2)?, row.get::<_, String>(3)?, crate::sqlite_numbers::count(row, 4)?, row.get::<_, i64>(5)?))
        }).optional()?;
        let (name, created_at) = match previous {
            Some((owner_unit, format, stored_name, hash, size, time))
                if owner_unit == unit
                    && format == mime
                    && hash == sha256
                    && size == bytes.len() =>
            {
                (stored_name, time)
            }
            Some(_) => {
                return Err(ApiError::conflict(
                    "A PDF resource identity already has different content.",
                ));
            }
            None => {
                let time = now_ms();
                transaction.execute("INSERT INTO media(media_id,unit_id,owner_id,mime_type,name,sha256,bytes,created_at) VALUES(?,?,?,?,?,?,?,?)",
                    params![media_id, unit, user, mime, name, sha256, bytes, time])?;
                (name.to_owned(), time)
            }
        };
        transaction.commit()?;
        Ok(super::MediaInfo {
            media_id: media_id.into(),
            unit_id: unit.into(),
            mime_type: mime.into(),
            name,
            sha256,
            byte_length: bytes.len(),
            created_at,
        })
    }
    pub fn changesets(
        &self,
        unit: &str,
        user: &str,
        after: u64,
        limit: usize,
    ) -> Result<ChangesetPage> {
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        permissions::authorize(&connection, unit, user, Action::View, &Targets::whole())?;
        let current: u64 = connection.query_row(
            "SELECT revision FROM units WHERE unit_id=?",
            [unit],
            |row| crate::sqlite_numbers::unsigned(row, 0),
        )?;
        if after > current {
            return Err(ApiError::conflict(
                "The requested revision is newer than the confirmed document.",
            ));
        }
        let limit = limit.clamp(1, 1000);
        let mut values = changes(&connection, unit, after, limit + 1)?;
        let has_more = values.len() > limit;
        values.truncate(limit);
        Ok(ChangesetPage {
            protocol_version: PROTOCOL_VERSION,
            unit_id: unit.into(),
            after_revision: after,
            revision: current,
            changesets: values,
            has_more,
        })
    }
    /// Commit one unit through the same staging boundary as a linked request.
    pub fn commit(&self, unit: &str, user: &str, request: ChangesetRequest) -> Result<Changeset> {
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        let staged = self.stage_changeset(&transaction, unit, user, &request, false)?;
        transaction.commit()?;
        if let Some((before, after)) = &staged.updated {
            self.advance_presence(&staged.change, before, after);
        }
        drop(connection);
        if staged.updated.is_some() {
            self.notify(ServerEvent::Revision {
                unit_id: unit.into(),
                revision: staged.change.server_revision,
                transaction_id: staged.change.transaction_id.clone(),
            });
        }
        Ok(staged.change)
    }

    /// Stage model, history and deduplication writes in the caller's transaction.
    /// No presence or network observer sees an uncommitted participant.
    pub(super) fn stage_changeset(
        &self,
        connection: &Connection,
        unit: &str,
        user: &str,
        request: &ChangesetRequest,
        allow_empty: bool,
    ) -> Result<StagedChangeset> {
        version(request.protocol_version)?;
        id(&request.client_id)?;
        id(&request.transaction_id)?;
        if (!allow_empty && request.mutations.is_empty())
            || request.mutations.len() > 100000
            || request
                .label
                .as_ref()
                .is_some_and(|label| label.len() > 1024)
        {
            return Err(ApiError::invalid(
                "A changeset exceeds mutation/label limits or is empty outside a linked group.",
            ));
        }
        let hash = digest(&serde_json::to_vec(&request)?);
        Self::active(connection, user)?;
        let latest = snapshot(connection, unit, None)?;
        if request.base_server_revision > latest.revision {
            return Err(ApiError::conflict(
                "The changeset base revision is newer than the server.",
            ));
        }
        let original_base = snapshot(connection, unit, Some(request.base_server_revision))?.model;
        let mut original = original_base.clone();
        let mut prepared = request.mutations.clone();
        for mutation in &mut prepared {
            mutations::prepare(&original, mutation)?;
            mutations::apply(&mut original, mutation)?;
        }
        crate::sheet_thread_contract::identify(&mut original);
        mutations::validate(&original, unit, self.config().max_json_bytes)?;
        crate::sheet_pivot_chart_contract::transition(&original_base, &original)?;
        crate::pdf_model::validate_bindings(connection, unit, &original)?;
        let managing_signatures =
            crate::signature_permissions::transition(&original_base, &original)?;
        let changing_document_protection =
            document_protection::changeset(&original_base, &original, user, managing_signatures)?;
        if managing_signatures || changing_document_protection {
            permissions::authorize(connection, unit, user, Action::Manage, &Targets::whole())?;
        }
        let managing_authored_permissions =
            crate::model_permissions::security_state(&original_base)?
                != crate::model_permissions::security_state(&original)?
                && crate::model_permissions::content_unchanged_except_permissions(
                    &original_base,
                    &original,
                )?;
        if managing_authored_permissions {
            permissions::authorize(connection, unit, user, Action::Manage, &Targets::whole())?;
        } else {
            permissions::authorize(connection, unit, user, Action::View, &Targets::whole())?;
            if request.mutations.is_empty() {
                permissions::authorize(connection, unit, user, Action::Edit, &Targets::whole())?;
            }
            permissions::authorize_mutations(
                connection,
                unit,
                user,
                Action::Edit,
                &original_base,
                &original,
                &request.mutations,
            )?;
        }
        if let Some(old) = prior(
            connection,
            unit,
            user,
            &request.client_id,
            &request.transaction_id,
            &hash,
        )? {
            return Ok(StagedChangeset {
                change: old,
                updated: None,
            });
        }
        drop(original);
        if managing_signatures
            && (original_base.get("nativeSignature") != latest.model.get("nativeSignature")
                || !crate::signature_permissions::author_equivalent(&original_base, &latest.model)?)
        {
            return Err(ApiError::conflict(
                "Office signatures must be prepared against the current author content and signature set.",
            ));
        }
        let remote = changes(connection, unit, request.base_server_revision, 1001)?;
        if remote.len() > 1000 {
            return Err(ApiError::new(
                409,
                "RESYNC_REQUIRED",
                "Rebase the offline queue against a current confirmed snapshot.",
            ));
        }
        let mut applied =
            match crate::sheet_cell_rebase::rebase(&original_base, &latest.model, &prepared)? {
                Some(mapped) => mapped,
                None => mutations::rebase(
                    prepared,
                    &remote,
                    (&request.client_id, &request.transaction_id),
                )?,
            };
        drop(original_base);
        let mut next = latest.model.clone();
        for mutation in &mut applied {
            mutations::prepare(&next, mutation)?;
            mutations::apply(&mut next, mutation)?;
        }
        crate::sheet_thread_contract::identify(&mut next);
        mutations::validate(&next, unit, self.config().max_json_bytes)?;
        crate::sheet_pivot_chart_contract::transition(&latest.model, &next)?;
        crate::pdf_model::validate_bindings(connection, unit, &next)?;
        let managing_signatures = crate::signature_permissions::transition(&latest.model, &next)?;
        let changing_document_protection =
            document_protection::changeset(&latest.model, &next, user, managing_signatures)?;
        if changing_document_protection || managing_signatures {
            permissions::authorize(connection, unit, user, Action::Manage, &Targets::whole())?;
        }
        if managing_authored_permissions
            && !crate::model_permissions::content_unchanged_except_permissions(
                &latest.model,
                &next,
            )?
        {
            return Err(ApiError::forbidden());
        }
        if crate::model_permissions::security_state(&latest.model)?
            != crate::model_permissions::security_state(&next)?
        {
            permissions::authorize(connection, unit, user, Action::Manage, &Targets::whole())?;
        }
        if crate::model_permissions::locked_content_changed(&latest.model, &next)? {
            return Err(ApiError::new(
                403,
                "CONTENT_LOCKED",
                "A content/control lock prevents this change; update the lock explicitly before editing.",
            ));
        }
        if !managing_authored_permissions {
            permissions::authorize_mutations(
                connection,
                unit,
                user,
                Action::Edit,
                &latest.model,
                &next,
                &applied,
            )?;
        }
        let change = confirm(
            connection, unit, user, request, &hash, &latest, &next, applied,
        )?;
        Ok(StagedChangeset {
            change,
            updated: Some((latest.model, next)),
        })
    }
    pub fn history(
        &self,
        unit: &str,
        user: &str,
        before: Option<u64>,
        limit: usize,
    ) -> Result<HistoryPage> {
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        permissions::authorize(&connection, unit, user, Action::View, &Targets::whole())?;
        let latest: u64 = connection.query_row(
            "SELECT revision FROM units WHERE unit_id=?",
            [unit],
            |row| crate::sqlite_numbers::unsigned(row, 0),
        )?;
        let limit = limit.clamp(1, 1000);
        let mut statement=connection.prepare("SELECT s.revision,s.created_at,c.user_id,c.data FROM snapshots s LEFT JOIN changesets c ON c.unit_id=s.unit_id AND c.revision=s.revision WHERE s.unit_id=? AND (? IS NULL OR s.revision<?) ORDER BY s.revision DESC LIMIT ?")?;
        let before = before.map(revision).transpose()?;
        let rows = statement
            .query_map(params![unit, before, before, (limit + 1) as i64], |row| {
                Ok((
                    crate::sqlite_numbers::unsigned(row, 0)?,
                    row.get::<_, i64>(1)?,
                    row.get::<_, Option<String>>(2)?,
                    row.get::<_, Option<String>>(3)?,
                ))
            })?
            .collect::<std::result::Result<Vec<_>, _>>()?;
        let mut versions = rows
            .into_iter()
            .map(|(revision, timestamp, user_id, data)| {
                let change = data
                    .map(|value| serde_json::from_str::<Changeset>(&value))
                    .transpose()?;
                Ok(HistoryVersion {
                    revision,
                    timestamp,
                    user_id,
                    label: change.and_then(|value| value.label),
                })
            })
            .collect::<Result<Vec<_>>>()?;
        let has_more = versions.len() > limit;
        versions.truncate(limit);
        Ok(HistoryPage {
            protocol_version: PROTOCOL_VERSION,
            unit_id: unit.into(),
            revision: latest,
            versions,
            has_more,
        })
    }
    pub fn restore(&self, unit: &str, user: &str, request: RestoreRequest) -> Result<Changeset> {
        version(request.protocol_version)?;
        id(&request.request_id)?;
        id(&request.client_id)?;
        let hash = digest(&serde_json::to_vec(&request)?);
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        Self::active(&transaction, user)?;
        permissions::authorize(&transaction, unit, user, Action::View, &Targets::whole())?;
        permissions::authorize(&transaction, unit, user, Action::Restore, &Targets::whole())?;
        permissions::authorize(&transaction, unit, user, Action::Edit, &Targets::whole())?;
        let latest = snapshot(&transaction, unit, None)?;
        let source = snapshot(&transaction, unit, Some(request.source_revision))?;
        let requested_base = snapshot(&transaction, unit, Some(request.base_server_revision))?;
        crate::model_permissions::authorize(&source.model, user, &Action::View, &Targets::whole())?;
        document_protection::restore(&requested_base.model, &source.model)?;
        // ONLYOFFICE History.js routes requestRestore separately from author
        // edits. Restore the persisted source pair, never a caller-supplied model.
        // Recheck Manage even for a duplicate request after permissions change.
        if crate::signature_permissions::restore_requires_manage(&latest.model, &source.model)?
            || crate::signature_permissions::restore_requires_manage(
                &requested_base.model,
                &source.model,
            )?
            || crate::model_permissions::security_state(&latest.model)?
                != crate::model_permissions::security_state(&source.model)?
            || crate::model_permissions::security_state(&requested_base.model)?
                != crate::model_permissions::security_state(&source.model)?
        {
            permissions::authorize(&transaction, unit, user, Action::Manage, &Targets::whole())?;
        }
        if let Some(old) = prior(
            &transaction,
            unit,
            user,
            &request.client_id,
            &request.request_id,
            &hash,
        )? {
            return Ok(old);
        }
        if request.base_server_revision != latest.revision {
            return Err(ApiError::conflict(
                "Restoration needs the current confirmed revision.",
            ));
        }
        let next = source.model;
        crate::pdf_model::validate_bindings(&transaction, unit, &next)?;
        document_protection::restore(&latest.model, &next)?;
        if crate::model_permissions::security_state(&latest.model)?
            != crate::model_permissions::security_state(&next)?
        {
            permissions::authorize(&transaction, unit, user, Action::Manage, &Targets::whole())?;
        }
        if crate::model_permissions::locked_content_changed(&latest.model, &next)? {
            return Err(ApiError::new(
                403,
                "CONTENT_LOCKED",
                "A content/control lock prevents restoring this version.",
            ));
        }
        let before = latest
            .model
            .as_object()
            .ok_or_else(|| ApiError::internal("Invalid persisted model."))?;
        let after = next
            .as_object()
            .ok_or_else(|| ApiError::internal("Invalid persisted historical model."))?;
        let mut applied = Vec::new();
        for key in before.keys() {
            if key != "id" && key != "kind" && !after.contains_key(key) {
                applied.push(Mutation::Remove {
                    path: vec![Segment::Key(key.clone())],
                    next_id: None,
                });
            }
        }
        for (key, value) in after {
            if key != "id" && key != "kind" && before.get(key) != Some(value) {
                applied.push(Mutation::Set {
                    path: vec![Segment::Key(key.clone())],
                    value: value.clone(),
                });
            }
        }
        let normalized = ChangesetRequest {
            protocol_version: PROTOCOL_VERSION,
            client_id: request.client_id,
            transaction_id: request.request_id,
            base_server_revision: latest.revision,
            mutations: applied.clone(),
            label: Some(format!("Restore revision {}", request.source_revision)),
        };
        let change = confirm(
            &transaction,
            unit,
            user,
            &normalized,
            &hash,
            &latest,
            &next,
            applied,
        )?;
        transaction.commit()?;
        self.advance_presence(&change, &latest.model, &next);
        drop(connection);
        self.notify(ServerEvent::Revision {
            unit_id: unit.into(),
            revision: change.server_revision,
            transaction_id: change.transaction_id.clone(),
        });
        Ok(change)
    }
    pub fn permission_grants(&self, unit: &str, user: &str) -> Result<Value> {
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        if permissions::authorize(&connection, unit, user, Action::View, &Targets::whole()).is_err()
        {
            permissions::authorize(&connection, unit, user, Action::Manage, &Targets::whole())?;
        }
        permission_policy(&connection, unit, user)
    }
    pub fn set_grants(
        &self,
        unit: &str,
        user: &str,
        expected: u64,
        grants: Vec<Grant>,
    ) -> Result<Value> {
        if grants.len() > 10000 {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Permission rule budget exceeded.",
            ));
        }
        let mut names = std::collections::BTreeSet::new();
        for grant in &grants {
            id(&grant.grant_id)?;
            id(&grant.user_id)?;
            if !names.insert(&grant.grant_id) || grant.actions.is_empty() {
                return Err(ApiError::invalid(
                    "Permission identities must be unique and actions nonempty.",
                ));
            }
            if let Scope::Range {
                start_row,
                end_row,
                start_column,
                end_column,
                ..
            } = &grant.scope
            {
                if start_row > end_row || start_column > end_column {
                    return Err(ApiError::invalid("Permission range is reversed."));
                }
            }
        }
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        Self::active(&transaction, user)?;
        permissions::authorize(&transaction, unit, user, Action::Manage, &Targets::whole())?;
        let generation: u64 = transaction.query_row(
            "SELECT permission_generation FROM units WHERE unit_id=?",
            [unit],
            |row| crate::sqlite_numbers::unsigned(row, 0),
        )?;
        if generation != expected {
            return Err(ApiError::conflict("The permission policy has changed."));
        }
        transaction.execute("DELETE FROM grants WHERE unit_id=?", [unit])?;
        for grant in &grants {
            transaction.execute("INSERT INTO grants(unit_id,grant_id,user_id,scope,actions,deny) VALUES(?,?,?,?,?,?)",params![unit,grant.grant_id,grant.user_id,serde_json::to_string(&grant.scope)?,serde_json::to_string(&grant.actions)?,grant.deny])?;
        }
        let next = generation.checked_add(1).ok_or_else(|| {
            ApiError::new(507, "REVISION_LIMIT", "Policy generation limit reached.")
        })?;
        transaction.execute(
            "UPDATE units SET permission_generation=? WHERE unit_id=?",
            params![revision(next)?, unit],
        )?;
        transaction.execute("INSERT INTO audit_events(unit_id,user_id,kind,data,created_at) VALUES(?,?,'permissions',?,?)",params![unit,user,serde_json::to_string(&grants)?,now_ms()])?;
        let policy = permission_policy(&transaction, unit, user)?;
        transaction.commit()?;
        drop(connection);
        self.notify(ServerEvent::Permissions {
            unit_id: unit.into(),
            generation: next,
        });
        Ok(policy)
    }
}

fn permission_policy(connection: &Connection, unit: &str, user: &str) -> Result<Value> {
    let (generation, owner_user_id): (u64, String) = connection.query_row(
        "SELECT permission_generation,owner_id FROM units WHERE unit_id=?",
        [unit],
        |row| Ok((crate::sqlite_numbers::unsigned(row, 0)?, row.get(1)?)),
    )?;
    let targets = Targets::whole();
    let mut capabilities = serde_json::Map::new();
    for (key, action) in [
        ("view", Action::View),
        ("edit", Action::Edit),
        ("copy", Action::Copy),
        ("comment", Action::Comment),
        ("chat", Action::Chat),
        ("export", Action::Export),
        ("print", Action::Print),
        ("manage", Action::Manage),
        ("restore", Action::Restore),
    ] {
        let allowed = permissions::authorize(connection, unit, user, action, &targets).is_ok();
        capabilities.insert(key.into(), Value::Bool(allowed));
    }
    let can_manage = matches!(capabilities.get("manage"), Some(Value::Bool(true)));
    let mut grants = permissions::grants(connection, unit)?;
    grants.retain(|grant| can_manage || grant.user_id == user || grant.user_id == "*");
    Ok(json!({
        "protocolVersion": PROTOCOL_VERSION,
        "unitId": unit,
        "generation": generation,
        "grants": grants,
        "canManage": can_manage,
        "capabilities": capabilities,
        "actionCeiling": super::external_access::action_ceiling(connection, user)?,
        "validUntil": super::external_access::valid_until(connection, user)?,
        "ownerUserId": owner_user_id,
    }))
}
