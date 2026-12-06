//! Document chat follows ONLYOFFICE common/main/lib/controller/Chat.js:
//! ordered plain text, authenticated authors and 2048 UTF-16 unit messages.
//! This adapter adds durable acknowledgements and retry identities. Chat never
//! changes the Office author model, content revision, or undo history.

use super::Store;
use crate::config;
use crate::error::{ApiError, Result};
use crate::permissions::{self, Action, Targets};
use crate::protocol::{PROTOCOL_VERSION, ServerEvent};
use rusqlite::{Connection, OptionalExtension, params};
use serde::{Deserialize, Serialize};

const MAX_TEXT_UNITS: usize = 32_768;
const MESSAGE_UNITS: usize = 2048;
const MAX_MESSAGES: u64 = 100_000;

/// One atomic user submission. Retries must keep request_id and text identical.
#[derive(Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct ChatWrite {
    pub protocol_version: u32,
    pub request_id: String,
    pub text: String,
}

/// A persistent message. Author identity and name come from authentication.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct ChatMessage {
    pub unit_id: String,
    pub sequence: u64,
    pub request_id: String,
    pub user_id: String,
    pub display_name: String,
    pub text: String,
    pub timestamp: i64,
}

/// An ordered page. next_sequence advances only through returned messages.
#[derive(Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct ChatPage {
    pub protocol_version: u32,
    pub unit_id: String,
    pub messages: Vec<ChatMessage>,
    pub next_sequence: u64,
    pub has_more: bool,
}

fn authorize(connection: &Connection, unit: &str, user: &str) -> Result<()> {
    Store::active(connection, user)?;
    permissions::authorize(connection, unit, user, Action::View, &Targets::whole())?;
    permissions::authorize(connection, unit, user, Action::Chat, &Targets::whole())
}

fn chunks(text: &str) -> Result<Vec<&str>> {
    if text.trim().is_empty() || text.encode_utf16().count() > MAX_TEXT_UNITS {
        return Err(ApiError::invalid(
            "Chat text must contain 1 to 32768 UTF-16 units.",
        ));
    }
    let mut parts = Vec::new();
    let mut start = 0;
    let mut units = 0;
    for (offset, scalar) in text.char_indices() {
        if units + scalar.len_utf16() > MESSAGE_UNITS {
            parts.push(&text[start..offset]);
            start = offset;
            units = 0;
        }
        units += scalar.len_utf16();
    }
    parts.push(&text[start..]);
    Ok(parts)
}

impl Store {
    /// Read chat after a durable sequence, or the latest page on initial open.
    pub fn chat(&self, unit: &str, user: &str, after: Option<u64>, limit: u64) -> Result<ChatPage> {
        if !(1..=200).contains(&limit) || after.is_some_and(|value| value > MAX_MESSAGES) {
            return Err(ApiError::invalid("Chat cursor or page size is invalid."));
        }
        let connection = self.connection()?;
        authorize(&connection, unit, user)?;
        let newest: u64 = connection.query_row(
            "SELECT COALESCE(MAX(sequence),0) FROM chat_messages WHERE unit_id=?",
            [unit],
            |row| crate::sqlite_numbers::unsigned(row, 0),
        )?;
        let cursor = after.unwrap_or_else(|| newest.saturating_sub(limit));
        if cursor > newest {
            return Err(ApiError::conflict(
                "Chat cursor is ahead of confirmed messages.",
            ));
        }
        let mut statement = connection.prepare(
            "SELECT data FROM chat_messages WHERE unit_id=? AND sequence>? ORDER BY sequence LIMIT ?",
        )?;
        let rows = statement.query_map(
            params![unit, super::revision(cursor)?, super::revision(limit + 1)?],
            |row| row.get::<_, String>(0),
        )?;
        let mut messages = Vec::new();
        for row in rows {
            messages.push(serde_json::from_str::<ChatMessage>(&row?)?);
        }
        let has_more = messages.len() > limit as usize;
        messages.truncate(limit as usize);
        let next_sequence = messages.last().map_or(cursor, |message| message.sequence);
        Ok(ChatPage {
            protocol_version: PROTOCOL_VERSION,
            unit_id: unit.into(),
            messages,
            next_sequence,
            has_more,
        })
    }

    /// Commit every chunk and the retry acknowledgement in one transaction.
    pub fn send_chat(&self, unit: &str, user: &str, request: ChatWrite) -> Result<ChatPage> {
        super::version(request.protocol_version)?;
        super::id(&request.request_id)?;
        let parts = chunks(&request.text)?;
        let hash = super::digest(request.text.as_bytes());
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        authorize(&transaction, unit, user)?;
        let previous: Option<(String, String)> = transaction.query_row(
            "SELECT request_hash,data FROM chat_requests WHERE unit_id=? AND user_id=? AND request_id=?",
            params![unit, user, request.request_id], |row| Ok((row.get(0)?, row.get(1)?)),
        ).optional()?;
        if let Some((old_hash, data)) = previous {
            if old_hash != hash {
                return Err(ApiError::conflict(
                    "Chat retry identity was reused with different text.",
                ));
            }
            return Ok(serde_json::from_str(&data)?);
        }
        let mut sequence: u64 = transaction.query_row(
            "SELECT COALESCE(MAX(sequence),0) FROM chat_messages WHERE unit_id=?",
            [unit],
            |row| crate::sqlite_numbers::unsigned(row, 0),
        )?;
        if sequence + parts.len() as u64 > MAX_MESSAGES {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Document chat reached its message budget.",
            ));
        }
        let name: String = transaction.query_row(
            "SELECT display_name FROM identities WHERE user_id=?",
            [user],
            |row| row.get(0),
        )?;
        let timestamp = config::now_ms();
        let mut messages = Vec::with_capacity(parts.len());
        for text in parts {
            sequence += 1;
            let message = ChatMessage {
                unit_id: unit.into(),
                sequence,
                request_id: request.request_id.clone(),
                user_id: user.into(),
                display_name: name.clone(),
                text: text.into(),
                timestamp,
            };
            transaction.execute(
                "INSERT INTO chat_messages(unit_id,sequence,data) VALUES(?,?,?)",
                params![
                    unit,
                    super::revision(sequence)?,
                    serde_json::to_string(&message)?
                ],
            )?;
            messages.push(message);
        }
        let page = ChatPage {
            protocol_version: PROTOCOL_VERSION,
            unit_id: unit.into(),
            messages,
            next_sequence: sequence,
            has_more: false,
        };
        transaction.execute("INSERT INTO chat_requests(unit_id,user_id,request_id,request_hash,data) VALUES(?,?,?,?,?)",
            params![unit, user, request.request_id, hash, serde_json::to_string(&page)?])?;
        transaction.commit()?;
        drop(connection);
        self.notify(ServerEvent::Chat {
            unit_id: unit.into(),
            sequence,
        });
        Ok(page)
    }
}

#[cfg(test)]
#[path = "store_chat_tests.rs"]
mod tests;
