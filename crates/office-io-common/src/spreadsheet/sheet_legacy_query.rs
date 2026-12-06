//! Workbook-local identity and capabilities for an Excel 2003 query table.
//! Connection text and credentials are deliberately not part of this model.

use std::collections::BTreeSet;

use serde::{Deserialize, Serialize};

/// Fixed overwrite is the only layout that does not move neighboring cells.
#[derive(Clone, Copy, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum RefreshPolicy {
    FixedOverwrite,
    Disabled,
    CacheOnly,
}

/// A query's name also identifies the named range for its retained worksheet cache.
#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct LegacyQueryTable {
    pub name: String,
    pub has_headers: bool,
    pub policy: RefreshPolicy,
}

impl LegacyQueryTable {
    /// Construct a query identity without importing connection credentials.
    pub fn new(name: &str, has_headers: bool, policy: RefreshPolicy) -> Option<Self> {
        valid_name(name).then(|| Self {
            name: name.to_owned(),
            has_headers,
            policy,
        })
    }
}

fn valid_name(name: &str) -> bool {
    !name.is_empty()
        && name.len() <= 1024
        && name.trim() == name
        && !name.chars().any(char::is_control)
}

/// Bound worksheet metadata and reject ambiguous case-insensitive identities.
pub fn validate_queries(queries: &[LegacyQueryTable]) -> Result<(), String> {
    let mut names = BTreeSet::new();
    if queries.len() > 128
        || queries
            .iter()
            .any(|query| !valid_name(&query.name) || !names.insert(query.name.to_lowercase()))
    {
        return Err("invalid, duplicate, or excessive SpreadsheetML query table names".into());
    }
    Ok(())
}
