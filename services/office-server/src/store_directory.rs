//! Document-scoped ONLYOFFICE ExternalUsers info/mention directory adapter.
//! Stable IDs survive departure; no query enumerates unrelated server identities.
use super::Store;
use crate::error::{ApiError, Result};
use crate::permissions::{self, Action, Targets};
use crate::protocol::PROTOCOL_VERSION;
use rusqlite::params;
use serde::{Deserialize, Serialize};
use std::collections::BTreeSet;

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct DirectoryRequest {
    pub protocol_version: u32,
    /// `info` retains historical attribution; `mention` needs current access.
    pub kind: String,
    #[serde(default)]
    pub ids: Vec<String>,
    #[serde(default)]
    pub after: String,
    #[serde(default)]
    pub search: String,
}
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct DirectoryMember {
    pub user_id: String,
    pub display_name: String,
    pub external: bool,
    pub available: bool,
    pub role: u8,
}
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct DirectoryPage {
    pub protocol_version: u32,
    pub unit_id: String,
    pub members: Vec<DirectoryMember>,
    /// Cursor advances even when a scanned page has no matching active members.
    pub next_after: Option<String>,
}
impl Store {
    pub fn directory(
        &self,
        unit: &str,
        user: &str,
        input: DirectoryRequest,
    ) -> Result<DirectoryPage> {
        super::version(input.protocol_version)?;
        if !matches!(input.kind.as_str(), "info" | "mention")
            || input.ids.len() > 100
            || input.search.encode_utf16().count() > 128
            || input.after.len() > 256
            || (!input.ids.is_empty() && (!input.after.is_empty() || !input.search.is_empty()))
        {
            return Err(ApiError::invalid(
                "Invalid member query; request at most 100 IDs or one search page.",
            ));
        }
        for id in &input.ids {
            super::id(id)?;
        }
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        permissions::authorize(&connection, unit, user, Action::View, &Targets::whole())?;
        let ids: BTreeSet<&str> = input.ids.iter().map(String::as_str).collect();
        // Explicit grants, offline authors and issued invitations are scoped to this Unit.
        // A wildcard does not reveal every account on the service.
        let sql = "WITH candidates(user_id) AS (
            SELECT owner_id FROM units WHERE unit_id=?1 UNION
            SELECT user_id FROM grants WHERE unit_id=?1 AND user_id!='*' UNION
            SELECT user_id FROM changesets WHERE unit_id=?1 UNION
            SELECT user_id FROM comments WHERE unit_id=?1 UNION
            SELECT user_id FROM external_access WHERE unit_id=?1 UNION
            SELECT json_extract(data,'$.userId') FROM chat_messages WHERE unit_id=?1
        ) SELECT i.user_id,i.display_name,EXISTS(SELECT 1 FROM external_access e WHERE e.user_id=i.user_id)
          FROM candidates c JOIN identities i USING(user_id)
          WHERE i.user_id>?2 AND (?3='[]' OR i.user_id IN (SELECT value FROM json_each(?3)))
          ORDER BY i.user_id LIMIT 101";
        let mut statement = connection.prepare(sql)?;
        let mut rows = statement
            .query_map(
                params![unit, input.after, serde_json::to_string(&input.ids)?],
                |row| {
                    Ok(DirectoryMember {
                        user_id: row.get(0)?,
                        display_name: row.get(1)?,
                        external: row.get(2)?,
                        available: false,
                        role: 0,
                    })
                },
            )?
            .collect::<std::result::Result<Vec<_>, _>>()?;
        let has_more = rows.len() > 100;
        rows.truncate(100);
        let next_after = has_more
            .then(|| rows.last().map(|member| member.user_id.clone()))
            .flatten();
        let search = input.search.to_lowercase();
        let owner: String = connection.query_row(
            "SELECT owner_id FROM units WHERE unit_id=?",
            [unit],
            |row| row.get(0),
        )?;
        let mut members = Vec::new();
        for mut member in rows {
            member.available = Self::active(&connection, &member.user_id)
                .and_then(|()| {
                    permissions::authorize(
                        &connection,
                        unit,
                        &member.user_id,
                        Action::View,
                        &Targets::whole(),
                    )
                })
                .is_ok();
            member.role = if member.user_id == owner {
                2
            } else if member.available
                && permissions::authorize(
                    &connection,
                    unit,
                    &member.user_id,
                    Action::Edit,
                    &Targets::whole(),
                )
                .is_ok()
            {
                1
            } else {
                0
            };
            if (input.kind == "info" || member.available)
                && (ids.is_empty() || ids.contains(member.user_id.as_str()))
                && (search.is_empty()
                    || member.display_name.to_lowercase().contains(&search)
                    || member.user_id.to_lowercase().contains(&search))
            {
                members.push(member);
            }
        }
        Ok(DirectoryPage {
            protocol_version: PROTOCOL_VERSION,
            unit_id: unit.into(),
            members,
            next_after,
        })
    }
}
