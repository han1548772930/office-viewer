//! SQLite is the confirmation boundary: log, model, snapshot and deduplication
//! commit together. HTTP callers run these synchronous operations off the I/O loop.
use crate::{
    config::{Config, now_ms},
    error::{ApiError, Result},
    permissions::{self, Action, Targets},
    protocol::{PROTOCOL_VERSION, ServerEvent},
};
use rusqlite::{Connection, OptionalExtension, params};
use serde::{Deserialize, Serialize};
use serde_json::{Value, json};
use sha2::{Digest, Sha256};
use std::{
    collections::{BTreeMap, VecDeque},
    sync::{Arc, Condvar, Mutex, MutexGuard},
    time::Duration,
};

#[path = "store_attachment_creation.rs"]
mod attachment_creation;
#[path = "store_chat.rs"]
mod chat;
#[path = "store_directory.rs"]
mod directory;
#[path = "store_external_access.rs"]
pub(crate) mod external_access;
pub use directory::{DirectoryMember, DirectoryPage, DirectoryRequest};
#[path = "store_content.rs"]
mod content;
#[path = "store_jobs.rs"]
mod job_store;
#[path = "store_linked_changes.rs"]
mod linked_changes;
#[path = "store_resources.rs"]
mod resources;
pub use crate::comment_anchors::{CommentAnchor, CommentRange};
pub use attachment_creation::{CreateUnitWithMedia, PreparedMedia};
pub use chat::{ChatMessage, ChatPage, ChatWrite};
pub use content::{ChangesetPage, HistoryPage, RestoreRequest};
pub use external_access::{ExternalAccess, ExternalAccessCreate, ExternalAccessUpdate};
pub(crate) use job_store::JobAuthorizationRevision;
pub use linked_changes::{LinkedChangeset, LinkedChangesetParticipant, LinkedChangesetRequest};
pub use resources::{Comment, CommentWrite, Embedding, MediaInfo};

#[derive(Clone)]
pub struct Store(pub(crate) Arc<Shared>);
pub(crate) struct Shared {
    pub config: Config,
    pub database: Mutex<Connection>,
    pub changed: Condvar,
    pub generation: Mutex<u64>,
    pub events: Mutex<VecDeque<(u64, ServerEvent)>>,
    pub presence: Mutex<BTreeMap<(String, String, String), Presence>>,
    pub session_id: String,
    _process_lock: std::fs::File,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Identity {
    pub user_id: String,
    pub display_name: String,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
/// A transient member of one unit, with identity supplied by the service.
pub struct Presence {
    pub unit_id: String,
    pub user_id: String,
    pub display_name: String,
    pub client_id: String,
    pub value: Value,
    pub expires_at: i64,
}
pub(crate) fn digest(bytes: &[u8]) -> String {
    const HEX: &[u8; 16] = b"0123456789abcdef";
    let digest = Sha256::digest(bytes);
    let mut result = String::with_capacity(digest.len() * 2);
    for byte in digest {
        result.push(char::from(HEX[usize::from(byte >> 4)]));
        result.push(char::from(HEX[usize::from(byte & 15)]));
    }
    result
}
pub(crate) fn id(value: &str) -> Result<()> {
    if value.trim().is_empty() || value.len() > 256 || value.chars().any(char::is_control) {
        return Err(ApiError::invalid(
            "An identity must contain 1–256 non-control UTF-8 bytes.",
        ));
    }
    Ok(())
}
pub(crate) fn version(version: u32) -> Result<()> {
    if version != PROTOCOL_VERSION {
        return Err(ApiError::new(
            409,
            "PROTOCOL_VERSION",
            "Unsupported office-server protocol.",
        ));
    }
    Ok(())
}
pub(crate) fn revision(value: u64) -> Result<i64> {
    if value > 9_007_199_254_740_991 {
        return Err(ApiError::invalid(
            "Revision is outside the shared safe-integer range.",
        ));
    }
    i64::try_from(value)
        .map_err(|_| ApiError::invalid("Revision is outside the SQLite integer range."))
}

impl Store {
    pub fn open(config: Config) -> Result<Self> {
        std::fs::create_dir_all(&config.data_dir)?;
        let process_lock = std::fs::File::options()
            .read(true)
            .write(true)
            .create(true)
            .truncate(false)
            .open(config.data_dir.join("office-server.lock"))?;
        process_lock.try_lock().map_err(|error|ApiError::new(409,"DATA_DIRECTORY_LOCKED",format!("This data directory is already owned by another office-server process or cannot be locked: {error}")))?;
        let database = Connection::open(config.database())?;
        database.busy_timeout(Duration::from_secs(10))?;
        database.execute_batch(include_str!("schema.sql"))?;
        database.execute_batch("CREATE TABLE IF NOT EXISTS comments(unit_id TEXT NOT NULL REFERENCES units(unit_id),comment_id TEXT NOT NULL,thread_id TEXT NOT NULL,user_id TEXT NOT NULL REFERENCES identities(user_id),data TEXT NOT NULL,PRIMARY KEY(unit_id,comment_id)); CREATE TABLE IF NOT EXISTS audit_events(event_id INTEGER PRIMARY KEY AUTOINCREMENT,unit_id TEXT NOT NULL,user_id TEXT NOT NULL,kind TEXT NOT NULL,data TEXT NOT NULL,created_at INTEGER NOT NULL);")?;
        let store = Self(Arc::new(Shared {
            config,
            database: Mutex::new(database),
            changed: Condvar::new(),
            generation: Mutex::new(0),
            events: Mutex::new(VecDeque::new()),
            presence: Mutex::new(BTreeMap::new()),
            session_id: uuid::Uuid::new_v4().to_string(),
            _process_lock: process_lock,
        }));
        store.recover_jobs()?;
        Ok(store)
    }
    pub fn config(&self) -> &Config {
        &self.0.config
    }
    pub(crate) fn connection(&self) -> Result<MutexGuard<'_, Connection>> {
        self.0
            .database
            .lock()
            .map_err(|_| ApiError::internal("The persistence owner is unavailable."))
    }
    pub fn create_identity(&self, user: &str, name: &str) -> Result<String> {
        id(user)?;
        if user.starts_with("external-") {
            return Err(ApiError::invalid(
                "The external- identity namespace is reserved for document invitations.",
            ));
        }
        id(name)?;
        let token = format!(
            "{}{}",
            uuid::Uuid::new_v4().simple(),
            uuid::Uuid::new_v4().simple()
        );
        let connection = self.connection()?;
        if connection
            .query_row("SELECT 1 FROM identities WHERE user_id=?", [user], |_| {
                Ok(())
            })
            .optional()?
            .is_some()
        {
            return Err(ApiError::conflict(
                "Identity already exists; tokens are not silently replaced.",
            ));
        }
        connection.execute(
            "INSERT INTO identities(user_id,display_name,token_hash,created_at) VALUES(?,?,?,?)",
            params![user, name, digest(token.as_bytes()), now_ms()],
        )?;
        Ok(token)
    }
    pub fn disable_identity(&self, user: &str) -> Result<()> {
        let connection = self.connection()?;
        if connection.execute("UPDATE identities SET disabled=1 WHERE user_id=?", [user])? == 0 {
            return Err(ApiError::not_found());
        }
        Ok(())
    }
    pub fn authenticate(&self, token: &str) -> Result<Identity> {
        if token.len() < 32 || token.len() > 512 {
            return Err(ApiError::new(
                401,
                "UNAUTHENTICATED",
                "A valid bearer token is required.",
            ));
        }
        let connection = self.connection()?;
        let identity = connection
            .query_row(
                "SELECT user_id,display_name FROM identities WHERE token_hash=? AND disabled=0",
                [digest(token.as_bytes())],
                |row| {
                    Ok(Identity {
                        user_id: row.get(0)?,
                        display_name: row.get(1)?,
                    })
                },
            )
            .optional()?
            .ok_or_else(|| {
                ApiError::new(401, "UNAUTHENTICATED", "A valid bearer token is required.")
            })?;
        Self::active(&connection, &identity.user_id)?;
        Ok(identity)
    }
    pub(crate) fn active(connection: &Connection, user: &str) -> Result<()> {
        if connection
            .query_row(
                "SELECT 1 FROM identities WHERE user_id=? AND disabled=0",
                [user],
                |_| Ok(()),
            )
            .optional()?
            .is_none()
        {
            return Err(ApiError::new(
                401,
                "UNAUTHENTICATED",
                "This identity is unavailable.",
            ));
        }
        external_access::active(connection, user)
    }
    pub fn authorize(&self, unit: &str, user: &str, action: Action) -> Result<()> {
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        permissions::authorize(&connection, unit, user, action, &Targets::whole())
    }
    pub(crate) fn notify(&self, event: ServerEvent) {
        if let (Ok(mut generation), Ok(mut events)) =
            (self.0.generation.lock(), self.0.events.lock())
        {
            *generation = generation.saturating_add(1);
            events.push_back((*generation, event));
            while events.len() > 2048 {
                events.pop_front();
            }
            self.0.changed.notify_all();
        }
    }
    pub fn event_cursor(&self) -> (String, u64) {
        (
            self.0.session_id.clone(),
            self.0
                .generation
                .lock()
                .map(|value| *value)
                .unwrap_or_default(),
        )
    }
    pub fn wait_events(
        &self,
        unit: &str,
        user: &str,
        cursor: u64,
        session: Option<&str>,
        wait_ms: u64,
    ) -> Result<Value> {
        self.authorize(unit, user, Action::View)?;
        if let Ok(generation) = self.0.generation.lock() {
            if *generation <= cursor && wait_ms > 0 {
                let _guard = self
                    .0
                    .changed
                    .wait_timeout(generation, Duration::from_millis(wait_ms.min(25000)))
                    .map_err(|_| ApiError::internal("The event queue is unavailable."))?;
            }
        }
        self.authorize(unit, user, Action::View)?;
        let event_generation = self
            .0
            .generation
            .lock()
            .map_err(|_| ApiError::internal("The event generation is unavailable."))?;
        let events = self
            .0
            .events
            .lock()
            .map_err(|_| ApiError::internal("The event queue is unavailable."))?;
        let resync = session.is_some_and(|value| value != self.0.session_id)
            || events
                .front()
                .is_some_and(|(sequence, _)| cursor.saturating_add(1) < *sequence);
        let values = events
            .iter()
            .filter(|(sequence, event)| *sequence > cursor && event.unit_id() == unit)
            .map(|(sequence, event)| json!({"cursor":sequence,"event":event}))
            .collect::<Vec<_>>();
        let (revision, permission_generation): (u64, u64) = self.connection()?.query_row(
            "SELECT revision,permission_generation FROM units WHERE unit_id=?",
            [unit],
            |row| {
                Ok((
                    crate::sqlite_numbers::unsigned(row, 0)?,
                    crate::sqlite_numbers::unsigned(row, 1)?,
                ))
            },
        )?;
        let next = *event_generation;
        Ok(
            json!({"protocolVersion":PROTOCOL_VERSION,"unitId":unit,"sessionId":self.0.session_id,"cursor":next,"revision":revision,"permissionGeneration":permission_generation,"resyncRequired":resync,"events":values}),
        )
    }
    pub fn presence(&self, unit: &str, user: &str) -> Result<Vec<Presence>> {
        self.authorize(unit, user, Action::View)?;
        let now = now_ms();
        let mut presence = self
            .0
            .presence
            .lock()
            .map_err(|_| ApiError::internal("Presence owner unavailable."))?;
        presence.retain(|_, entry| entry.expires_at > now);
        Ok(presence
            .values()
            .filter(|entry| entry.unit_id == unit)
            .cloned()
            .collect())
    }
    pub(super) fn advance_presence(
        &self,
        change: &crate::protocol::Changeset,
        before: &Value,
        after: &Value,
    ) {
        if let Ok(mut entries) = self.0.presence.lock() {
            let now = now_ms();
            for entry in entries.values_mut() {
                if entry.unit_id == change.unit_id && entry.expires_at > now {
                    crate::presence_rebase::advance(&mut entry.value, change, before, after);
                }
            }
        }
    }
    pub fn set_presence(
        &self,
        unit: &str,
        user: &str,
        client: &str,
        value: Value,
    ) -> Result<Presence> {
        id(client)?;
        if serde_json::to_vec(&value)?.len() > 16_384 {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Presence exceeds its byte budget.",
            ));
        }
        let connection = self.connection()?;
        Self::active(&connection, user)?;
        permissions::authorize(&connection, unit, user, Action::View, &Targets::whole())?;
        let display_name = connection.query_row(
            "SELECT display_name FROM identities WHERE user_id=?",
            [user],
            |row| row.get(0),
        )?;
        let presence = Presence {
            unit_id: unit.into(),
            user_id: user.into(),
            display_name,
            client_id: client.into(),
            value,
            expires_at: now_ms() + 30_000,
        };
        let mut entries = self
            .0
            .presence
            .lock()
            .map_err(|_| ApiError::internal("Presence owner unavailable."))?;
        entries.retain(|_, value| value.expires_at > now_ms());
        if entries.len() >= 10000
            && !entries.contains_key(&(unit.into(), user.into(), client.into()))
        {
            return Err(ApiError::new(
                429,
                "RESOURCE_LIMIT",
                "Presence capacity reached.",
            ));
        }
        entries.insert((unit.into(), user.into(), client.into()), presence.clone());
        drop(entries);
        drop(connection);
        self.notify(ServerEvent::Presence {
            unit_id: unit.into(),
            user_id: user.into(),
            client_id: client.into(),
            value: presence.value.clone(),
            expires_at: presence.expires_at,
        });
        Ok(presence)
    }
    pub fn remove_presence(&self, unit: &str, user: &str, client: &str) -> Result<()> {
        self.authorize(unit, user, Action::View)?;
        self.0
            .presence
            .lock()
            .map_err(|_| ApiError::internal("Presence owner unavailable."))?
            .remove(&(unit.into(), user.into(), client.into()));
        self.notify(ServerEvent::Presence {
            unit_id: unit.into(),
            user_id: user.into(),
            client_id: client.into(),
            value: Value::Null,
            expires_at: now_ms(),
        });
        Ok(())
    }
    pub fn ticket(&self, unit: &str, user: &str) -> Result<Value> {
        self.authorize(unit, user, Action::View)?;
        let token = format!(
            "{}{}",
            uuid::Uuid::new_v4().simple(),
            uuid::Uuid::new_v4().simple()
        );
        let expires = now_ms() + 30000;
        let connection = self.connection()?;
        connection.execute(
            "DELETE FROM websocket_tickets WHERE expires_at<?",
            [now_ms()],
        )?;
        connection.execute(
            "INSERT INTO websocket_tickets(token_hash,user_id,unit_id,expires_at) VALUES(?,?,?,?)",
            params![digest(token.as_bytes()), user, unit, expires],
        )?;
        Ok(
            json!({"protocolVersion":PROTOCOL_VERSION,"ticket":token,"unitId":unit,"expiresAt":expires}),
        )
    }
    pub fn consume_ticket(&self, unit: &str, token: &str) -> Result<String> {
        let mut connection = self.connection()?;
        let transaction = connection.transaction()?;
        let user:String=transaction.query_row("SELECT user_id FROM websocket_tickets WHERE token_hash=? AND unit_id=? AND expires_at>?",params![digest(token.as_bytes()),unit,now_ms()],|row|row.get(0)).optional()?.ok_or_else(||ApiError::new(401,"INVALID_TICKET","The socket ticket is expired or already used."))?;
        transaction.execute(
            "DELETE FROM websocket_tickets WHERE token_hash=?",
            [digest(token.as_bytes())],
        )?;
        Self::active(&transaction, &user)?;
        permissions::authorize(&transaction, unit, &user, Action::View, &Targets::whole())?;
        transaction.commit()?;
        Ok(user)
    }
}
