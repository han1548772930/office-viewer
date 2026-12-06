use serde::{Deserialize, Serialize};
use serde_json::Value;
pub const PROTOCOL_VERSION: u32 = 1;

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(
    rename_all = "camelCase",
    tag = "kind",
    content = "value",
    deny_unknown_fields
)]
pub enum Segment {
    Key(String),
    Id(String),
    Index(usize),
}
pub type Path = Vec<Segment>;
#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
#[serde(
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    tag = "kind",
    deny_unknown_fields
)]
pub enum Mutation {
    Set {
        path: Path,
        value: Value,
    },
    Remove {
        path: Path,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        next_id: Option<String>,
    },
    Insert {
        path: Path,
        #[serde(default)]
        before_id: Option<String>,
        value: Value,
    },
    Move {
        path: Path,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        from_path: Option<Path>,
        id: String,
        #[serde(default)]
        before_id: Option<String>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        next_id: Option<String>,
    },
    Text {
        path: Path,
        offset: usize,
        delete: usize,
        insert: String,
    },
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ChangesetRequest {
    pub protocol_version: u32,
    pub client_id: String,
    pub transaction_id: String,
    pub base_server_revision: u64,
    pub mutations: Vec<Mutation>,
    #[serde(default)]
    pub label: Option<String>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Changeset {
    pub protocol_version: u32,
    pub unit_id: String,
    pub client_id: String,
    pub transaction_id: String,
    pub user_id: String,
    pub base_server_revision: u64,
    pub server_revision: u64,
    pub mutations: Vec<Mutation>,
    pub timestamp: i64,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub label: Option<String>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Snapshot {
    pub protocol_version: u32,
    pub unit_id: String,
    pub revision: u64,
    pub model: Value,
    pub timestamp: i64,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CreateUnit {
    pub protocol_version: u32,
    pub unit_id: Option<String>,
    pub model: Value,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    tag = "kind",
    deny_unknown_fields
)]
pub enum JobKind {
    Snapshot,
    RevisionDiff { from_revision: u64 },
    MediaManifest,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CreateJob {
    pub protocol_version: u32,
    pub request_id: String,
    pub source_revision: u64,
    pub kind: JobKind,
}
#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub enum JobStatus {
    Queued,
    Running,
    Succeeded,
    Failed,
    Cancelled,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Job {
    pub protocol_version: u32,
    pub job_id: String,
    pub unit_id: String,
    pub user_id: String,
    pub source_revision: u64,
    pub kind: JobKind,
    pub status: JobStatus,
    pub stage: String,
    pub completed: u64,
    pub total: Option<u64>,
    pub attempt: u32,
    pub cancel_requested: bool,
    pub created_at: i64,
    pub updated_at: i64,
    pub result_media_id: Option<String>,
    pub error: Option<crate::error::ApiError>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    tag = "type"
)]
pub enum ServerEvent {
    Revision {
        unit_id: String,
        revision: u64,
        transaction_id: String,
    },
    Permissions {
        unit_id: String,
        generation: u64,
    },
    Job {
        unit_id: String,
        job_id: String,
    },
    Presence {
        unit_id: String,
        user_id: String,
        client_id: String,
        value: Value,
        expires_at: i64,
    },
    Comments {
        unit_id: String,
        thread_id: String,
        updated_at: i64,
    },
    Chat {
        unit_id: String,
        sequence: u64,
    },
    Members {
        unit_id: String,
    },
    Embedding {
        unit_id: String,
        embedding_id: String,
    },
    ResyncRequired {
        unit_id: String,
    },
}
impl ServerEvent {
    pub fn unit_id(&self) -> &str {
        match self {
            Self::Revision { unit_id, .. }
            | Self::Permissions { unit_id, .. }
            | Self::Job { unit_id, .. }
            | Self::Presence { unit_id, .. }
            | Self::Comments { unit_id, .. }
            | Self::Chat { unit_id, .. }
            | Self::Members { unit_id }
            | Self::Embedding { unit_id, .. }
            | Self::ResyncRequired { unit_id } => unit_id,
        }
    }
}
