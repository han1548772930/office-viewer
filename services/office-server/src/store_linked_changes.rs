//! Multiple units share one SQLite confirmation and immutable retry identity.

use std::collections::BTreeSet;

use rusqlite::OptionalExtension;
use rusqlite::params;
use serde::{Deserialize, Serialize};

use super::Store;
use crate::error::{ApiError, Result};
use crate::protocol::{Changeset, ChangesetRequest, Mutation, PROTOCOL_VERSION, ServerEvent};

/// A participant retains its own revision and normal mutation authorization.
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct LinkedChangesetParticipant {
    pub unit_id: String,
    pub client_id: String,
    pub base_server_revision: u64,
    pub mutations: Vec<Mutation>,
    #[serde(default)]
    pub label: Option<String>,
}

/// Stable identity covers the entire ordered participant set and payload.
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct LinkedChangesetRequest {
    pub protocol_version: u32,
    pub client_id: String,
    pub transaction_id: String,
    pub participants: Vec<LinkedChangesetParticipant>,
}

/// Every contained confirmation is durable before the response is observable.
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct LinkedChangeset {
    pub protocol_version: u32,
    pub client_id: String,
    pub transaction_id: String,
    pub changesets: Vec<Changeset>,
}

impl Store {
    /// Confirm all participants together, or roll back every staged write.
    /// Retrying the same identity cannot confirm a different set of documents.
    pub fn commit_linked(
        &self,
        user: &str,
        request: LinkedChangesetRequest,
    ) -> Result<LinkedChangeset> {
        super::version(request.protocol_version)?;
        super::id(&request.client_id)?;
        super::id(&request.transaction_id)?;
        if !(2..=100).contains(&request.participants.len()) {
            return Err(ApiError::invalid(
                "A linked changeset needs 2–100 distinct units.",
            ));
        }
        let mut units = BTreeSet::new();
        for participant in &request.participants {
            super::id(&participant.unit_id)?;
            super::id(&participant.client_id)?;
            if !units.insert(&participant.unit_id) {
                return Err(ApiError::invalid("A linked changeset repeats a unit."));
            }
        }
        let encoded = serde_json::to_vec(&request)?;
        if encoded.len() > self.config().max_json_bytes {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Linked mutations exceed the JSON budget.",
            ));
        }
        let hash = super::digest(&encoded);
        drop(encoded);
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        Self::active(&transaction, user)?;
        let prior: Option<(String, String, String)> = transaction.query_row(
            "SELECT user_id,request_hash,data FROM linked_changesets WHERE client_id=? AND transaction_id=?",
            params![request.client_id, request.transaction_id],
            |row| Ok((row.get(0)?, row.get(1)?, row.get(2)?)),
        ).optional()?;
        if let Some((owner, previous_hash, _)) = &prior {
            if owner != user || previous_hash != &hash {
                return Err(ApiError::conflict(
                    "The linked transaction identity already has different content or user.",
                ));
            }
        }
        // Bound aggregate author models as well as the request. Staging keeps
        // before/after owners until presence can advance after the SQL commit.
        let mut model_bytes = 0usize;
        for participant in &request.participants {
            let bytes: i64 = transaction
                .query_row(
                    "SELECT length(CAST(model AS BLOB)) FROM units WHERE unit_id=?",
                    [&participant.unit_id],
                    |row| row.get(0),
                )
                .optional()?
                .ok_or_else(ApiError::not_found)?;
            model_bytes = model_bytes
                .checked_add(
                    usize::try_from(bytes)
                        .map_err(|_| ApiError::invalid("Invalid model byte count."))?,
                )
                .ok_or_else(|| ApiError::invalid("Linked model byte count overflow."))?;
        }
        if model_bytes > self.config().max_json_bytes {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Linked author models exceed the aggregate JSON budget.",
            ));
        }
        let mut staged = Vec::with_capacity(request.participants.len());
        for participant in &request.participants {
            let child = ChangesetRequest {
                protocol_version: request.protocol_version,
                client_id: participant.client_id.clone(),
                transaction_id: request.transaction_id.clone(),
                base_server_revision: participant.base_server_revision,
                mutations: participant.mutations.clone(),
                label: participant.label.clone(),
            };
            let result =
                self.stage_changeset(&transaction, &participant.unit_id, user, &child, true)?;
            if result.updated.is_some() == prior.is_some() {
                return Err(ApiError::conflict(
                    "A linked transaction cannot adopt separately confirmed or missing participants.",
                ));
            }
            staged.push(result);
        }
        if let Some((_, _, data)) = prior {
            // Staging above repeats each participant's current authorization.
            return Ok(serde_json::from_str(&data)?);
        }
        let result = LinkedChangeset {
            protocol_version: PROTOCOL_VERSION,
            client_id: request.client_id,
            transaction_id: request.transaction_id,
            changesets: staged.iter().map(|entry| entry.change.clone()).collect(),
        };
        transaction.execute(
            "INSERT INTO linked_changesets(client_id,transaction_id,user_id,request_hash,data) VALUES(?,?,?,?,?)",
            params![result.client_id, result.transaction_id, user, hash, serde_json::to_string(&result)?],
        )?;
        transaction.commit()?;
        for entry in &staged {
            if let Some((before, after)) = &entry.updated {
                self.advance_presence(&entry.change, before, after);
            }
        }
        drop(connection);
        for change in &result.changesets {
            self.notify(ServerEvent::Revision {
                unit_id: change.unit_id.clone(),
                revision: change.server_revision,
                transaction_id: change.transaction_id.clone(),
            });
        }
        Ok(result)
    }
}
