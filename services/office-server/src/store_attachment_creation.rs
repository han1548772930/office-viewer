//! Atomic creation of an Office model and its retained attachment binaries.

use std::collections::BTreeSet;

use base64::engine::general_purpose::STANDARD;
use rusqlite::{OptionalExtension, params};
use serde::Deserialize;
use serde_json::Value;

use crate::config;
use crate::error::{ApiError, Result};
use crate::mutations;
use crate::protocol::{PROTOCOL_VERSION, Snapshot};
use crate::store;
use crate::store::Store;

#[derive(Debug, Deserialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CreateUnitWithMedia {
    pub protocol_version: u32,
    pub unit_id: String,
    pub model: Value,
    pub media: Vec<PreparedMedia>,
}

#[derive(Debug, Deserialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PreparedMedia {
    pub media_id: String,
    pub name: String,
    pub mime_type: String,
    pub size: usize,
    pub sha256: String,
    pub data_base64: String,
}

fn model_references_media(model: &Value, unit: &str, media: &str) -> bool {
    match model {
        Value::Object(object) => {
            (object.get("unitId").and_then(Value::as_str) == Some(unit)
                && object.get("mediaId").and_then(Value::as_str) == Some(media))
                || object
                    .values()
                    .any(|child| model_references_media(child, unit, media))
        }
        Value::Array(items) => items
            .iter()
            .any(|child| model_references_media(child, unit, media)),
        _ => false,
    }
}

impl Store {
    /// Binary preparation, Unit insertion and the initial snapshot commit as
    /// one SQLite transaction. A repeated identical creation is idempotent.
    pub fn create_unit_with_media(
        &self,
        user: &str,
        request: CreateUnitWithMedia,
    ) -> Result<Snapshot> {
        use base64::Engine;

        store::version(request.protocol_version)?;
        store::id(&request.unit_id)?;
        mutations::validate(
            &request.model,
            &request.unit_id,
            self.config().max_json_bytes,
        )?;
        if request.media.len() > 10_000 {
            return Err(ApiError::invalid("Too many retained attachment resources."));
        }
        let mut identities = BTreeSet::new();
        let mut total_bytes = 0_usize;
        let mut decoded = Vec::with_capacity(request.media.len());
        for media in &request.media {
            store::id(&media.media_id)?;
            total_bytes = total_bytes.checked_add(media.size).ok_or_else(|| {
                ApiError::invalid("The retained attachment byte count overflowed.")
            })?;
            if !identities.insert(media.media_id.as_str())
                || media.size == 0
                || total_bytes > self.config().max_media_bytes
                || media.mime_type.is_empty()
                || media.mime_type.len() > 256
                || media.mime_type.chars().any(char::is_control)
                || media.name.len() > 1024
                || media.name.chars().any(char::is_control)
                || media.data_base64.len() != media.size.div_ceil(3) * 4
                || !model_references_media(&request.model, &request.unit_id, &media.media_id)
            {
                return Err(ApiError::invalid(
                    "A retained attachment or model reference is invalid.",
                ));
            }
            let bytes = STANDARD
                .decode(&media.data_base64)
                .map_err(|_| ApiError::invalid("A retained attachment is not valid Base64."))?;
            if bytes.len() != media.size || store::digest(&bytes) != media.sha256 {
                return Err(ApiError::invalid(
                    "A retained attachment length or SHA-256 is invalid.",
                ));
            }
            decoded.push(bytes);
        }
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        Self::active(&transaction, user)?;
        super::external_access::require_internal(&transaction, user)?;
        let existing = transaction
            .query_row(
                "SELECT owner_id FROM units WHERE unit_id=?",
                [&request.unit_id],
                |row| row.get::<_, String>(0),
            )
            .optional()?;
        if let Some(owner) = existing {
            if owner != user {
                return Err(ApiError::conflict("The unit identity already exists."));
            }
            let original = super::content::snapshot(&transaction, &request.unit_id, Some(0))?;
            if original.model != request.model {
                return Err(ApiError::conflict(
                    "The creation identity has different initial content.",
                ));
            }
            for (media, bytes) in request.media.iter().zip(&decoded) {
                let matches = transaction
                    .query_row(
                        "SELECT sha256,bytes FROM media WHERE unit_id=? AND media_id=?",
                        params![request.unit_id, media.media_id],
                        |row| Ok((row.get::<_, String>(0)?, row.get::<_, Vec<u8>>(1)?)),
                    )
                    .optional()?
                    .is_some_and(|(hash, previous)| hash == media.sha256 && previous == *bytes);
                if !matches {
                    return Err(ApiError::conflict(
                        "The creation identity has different retained binaries.",
                    ));
                }
            }
            return Ok(original);
        }
        let timestamp = config::now_ms();
        let serialized = serde_json::to_string(&request.model)?;
        transaction.execute(
            "INSERT INTO units(unit_id,owner_id,kind,revision,model,created_at,updated_at) VALUES(?,?,?,0,?,?,?)",
            params![request.unit_id, user, request.model["kind"].as_str().unwrap_or_default(), serialized, timestamp, timestamp],
        )?;
        transaction.execute(
            "INSERT INTO snapshots(unit_id,revision,model,created_at) VALUES(?,0,?,?)",
            params![request.unit_id, serialized, timestamp],
        )?;
        for (media, bytes) in request.media.iter().zip(&decoded) {
            transaction.execute(
                "INSERT INTO media(media_id,unit_id,owner_id,mime_type,name,sha256,bytes,created_at) VALUES(?,?,?,?,?,?,?,?)",
                params![media.media_id, request.unit_id, user, media.mime_type, media.name, media.sha256, bytes, timestamp],
            )?;
            transaction.execute(
                "INSERT INTO media_refs(unit_id,media_id,reference_id) VALUES(?,?,?)",
                params![
                    request.unit_id,
                    media.media_id,
                    format!("initial-{}", media.media_id)
                ],
            )?;
        }
        crate::sheet_pivot_chart_contract::transition(&serde_json::Value::Null, &request.model)?;
        crate::pdf_model::validate_bindings(&transaction, &request.unit_id, &request.model)?;
        transaction.commit()?;
        Ok(Snapshot {
            protocol_version: PROTOCOL_VERSION,
            unit_id: request.unit_id,
            revision: 0,
            model: request.model,
            timestamp,
        })
    }
}
