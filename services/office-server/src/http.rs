//! HTTP is a transport adapter. Authentication, ACL and confirmation remain in
//! Store; database and job CPU work never runs directly on a ntex I/O worker.
use crate::{
    config::Config,
    error::{ApiError, Result},
    jobs::Workers,
    permissions::Grant,
    protocol::{ChangesetRequest, CreateJob, CreateUnit, PROTOCOL_VERSION},
    store::{CommentWrite, Embedding, RestoreRequest, Store},
};
use ntex::{
    SharedCfg,
    http::{
        StatusCode,
        header::{HeaderName, HeaderValue},
    },
    util::Bytes,
    web::{self, HttpRequest, HttpResponse, WebAppConfig},
};
use serde::Deserialize;
use serde_json::{Value, json};
use std::{collections::BTreeMap, io, sync::Arc};

#[derive(Clone)]
pub struct ServerState {
    store: Store,
    requests: Arc<tokio::sync::Semaphore>,
    polls: Arc<tokio::sync::Semaphore>,
}
impl web::State for ServerState {
    type Error = web::DefaultError;
}
pub async fn run(config: Config, store: Store) -> io::Result<()> {
    let _workers = Workers::start(store.clone()).map_err(io::Error::other)?;
    let state = ServerState {
        store,
        requests: Arc::new(tokio::sync::Semaphore::new(config.workers * 16)),
        polls: Arc::new(tokio::sync::Semaphore::new(config.workers * 8)),
    };
    let bind = config.bind.clone();
    let max_body = config.max_json_bytes.max(config.max_media_bytes);
    let workers = config.workers;
    eprintln!(
        "office-server listening on {bind}; database {}; Office conversion remains in browser WASM",
        config.database().display()
    );
    web::server_with_config(
        async move || Ok::<_, io::Error>(state.clone()),
        async move |_| {
            web::App::<ServerState>::new()
                .with_config(
                    WebAppConfig::new().set_value(web::types::PayloadConfig::new(max_body)),
                )
                .default_service(web::to_with_state(dispatch))
        },
    )
    .workers(workers)
    .bind(bind, SharedCfg::default())?
    .run()
    .await
}
fn header(response: &mut HttpResponse, name: &'static str, value: &str) {
    if let (Ok(name), Ok(value)) = (
        HeaderName::from_bytes(name.as_bytes()),
        HeaderValue::from_str(value),
    ) {
        response.headers_mut().insert(name, value);
    }
}
fn response(result: Result<Output>, origin: Option<&str>) -> HttpResponse {
    let mut response = match result {
        Ok(Output::Json(value)) => HttpResponse::Ok().json(&value),
        Ok(Output::Empty) => HttpResponse::NoContent().build(),
        Ok(Output::Media { mime, hash, bytes }) => {
            let mut response = HttpResponse::Ok().content_type(mime).body(bytes);
            header(&mut response, "etag", &format!("\"{hash}\""));
            response
        }
        Err(error) => HttpResponse::builder(
            StatusCode::from_u16(error.status).unwrap_or(StatusCode::INTERNAL_SERVER_ERROR),
        )
        .json(&json!({"protocolVersion":PROTOCOL_VERSION,"error":error})),
    };
    header(&mut response, "cache-control", "no-store");
    header(&mut response, "x-content-type-options", "nosniff");
    if let Some(origin) = origin {
        header(&mut response, "access-control-allow-origin", origin);
        header(&mut response, "vary", "Origin");
        header(
            &mut response,
            "access-control-allow-methods",
            "GET, POST, PUT, DELETE, OPTIONS",
        );
        header(
            &mut response,
            "access-control-allow-headers",
            "Authorization, Content-Type, X-Media-Name",
        );
        header(&mut response, "access-control-expose-headers", "ETag");
    }
    response
}
fn decode(value: &str, form: bool) -> Result<String> {
    let mut bytes = Vec::with_capacity(value.len());
    let source = value.as_bytes();
    let mut index = 0;
    while index < source.len() {
        if source[index] == b'%' {
            if index + 2 >= source.len() {
                return Err(ApiError::invalid("Invalid URL escape."));
            }
            let digit = |byte: u8| match byte {
                b'0'..=b'9' => Some(byte - b'0'),
                b'a'..=b'f' => Some(byte - b'a' + 10),
                b'A'..=b'F' => Some(byte - b'A' + 10),
                _ => None,
            };
            bytes.push(
                digit(source[index + 1])
                    .and_then(|left| digit(source[index + 2]).map(|right| (left << 4) | right))
                    .ok_or_else(|| ApiError::invalid("Invalid URL escape."))?,
            );
            index += 3;
        } else {
            bytes.push(if form && source[index] == b'+' {
                b' '
            } else {
                source[index]
            });
            index += 1;
        }
    }
    String::from_utf8(bytes).map_err(|_| ApiError::invalid("URL contains invalid UTF-8."))
}
fn query(value: &str) -> Result<BTreeMap<String, String>> {
    let mut result = BTreeMap::new();
    for item in value.split('&').filter(|item| !item.is_empty()) {
        let (key, value) = item.split_once('=').unwrap_or((item, ""));
        let key = decode(key, true)?;
        if result.insert(key, decode(value, true)?).is_some() {
            return Err(ApiError::invalid("Duplicate query parameter."));
        }
    }
    Ok(result)
}
fn number(query: &BTreeMap<String, String>, key: &str) -> Result<Option<u64>> {
    query
        .get(key)
        .map(|value| {
            value
                .parse::<u64>()
                .map_err(|_| ApiError::invalid(format!("Invalid {key}.")))
        })
        .transpose()
}
fn json_body<T: serde::de::DeserializeOwned>(body: &[u8]) -> Result<T> {
    serde_json::from_slice(body).map_err(ApiError::from)
}
enum Output {
    Json(Value),
    Empty,
    Media {
        mime: String,
        hash: String,
        bytes: Vec<u8>,
    },
}
fn output<T: serde::Serialize>(value: T) -> Result<Output> {
    Ok(Output::Json(serde_json::to_value(value)?))
}
struct Request {
    method: String,
    path: String,
    query: String,
    token: String,
    mime: String,
    name: String,
    body: Vec<u8>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct DisplayNameInput {
    protocol_version: u32,
    display_name: String,
}

async fn dispatch(
    state: &ServerState,
    _request_state: (),
    request: HttpRequest,
    body: Bytes,
) -> HttpResponse {
    let configured = state.store.config().allowed_origin.clone();
    let incoming_origin = request
        .headers()
        .get("origin")
        .and_then(|value| value.to_str().ok())
        .map(str::to_owned);
    let allowed = configured
        .as_deref()
        .filter(|origin| incoming_origin.as_deref() == Some(*origin));
    if incoming_origin.is_some() && configured.is_some() && allowed.is_none() {
        return response(
            Err(ApiError::new(
                403,
                "ORIGIN_NOT_ALLOWED",
                "The request origin is not configured for this server.",
            )),
            None,
        );
    }
    if request.method().as_str() == "OPTIONS" {
        return response(
            if allowed.is_some() {
                Ok(Output::Empty)
            } else {
                Err(ApiError::new(
                    403,
                    "ORIGIN_NOT_ALLOWED",
                    "A configured browser origin is required for preflight.",
                ))
            },
            allowed,
        );
    }
    if request.method().as_str() == "GET" && request.path().ends_with("/socket") {
        return socket(state, &request, allowed).await;
    }
    let permit = if request.path().ends_with("/events") {
        state.polls.clone().try_acquire_owned()
    } else {
        state.requests.clone().try_acquire_owned()
    };
    let permit = match permit {
        Ok(permit) => permit,
        Err(_) => {
            return response(
                Err(ApiError::new(
                    429,
                    "REQUEST_CAPACITY",
                    "The bounded request executor is full.",
                )),
                allowed,
            );
        }
    };
    let input = Request {
        method: request.method().as_str().into(),
        path: request.path().into(),
        query: request.query_string().into(),
        token: request
            .headers()
            .get("authorization")
            .and_then(|value| value.to_str().ok())
            .and_then(|value| value.strip_prefix("Bearer "))
            .unwrap_or("")
            .into(),
        mime: request
            .headers()
            .get("content-type")
            .and_then(|value| value.to_str().ok())
            .unwrap_or("application/octet-stream")
            .into(),
        name: request
            .headers()
            .get("x-media-name")
            .and_then(|value| value.to_str().ok())
            .unwrap_or("resource")
            .into(),
        body: body.to_vec(),
    };
    let store = state.store.clone();
    let result = tokio::task::spawn_blocking(move || {
        let _permit = permit;
        route(&store, input)
    })
    .await
    .unwrap_or_else(|_| {
        Err(ApiError::internal(
            "The request persistence task terminated.",
        ))
    });
    response(result, allowed)
}

fn route(store: &Store, request: Request) -> Result<Output> {
    if !request.path.ends_with("/media") && request.body.len() > store.config().max_json_bytes {
        return Err(ApiError::new(
            413,
            "RESOURCE_LIMIT",
            "The request exceeds its JSON byte budget.",
        ));
    }
    if request.method == "GET" && matches!(request.path.as_str(), "/health" | "/api/v1/health") {
        return output(json!({"protocolVersion":PROTOCOL_VERSION,"status":"ready"}));
    }
    if request.method == "POST" && request.path == "/api/v1/access/accept" {
        let input: DisplayNameInput = json_body(&request.body)?;
        super::store::version(input.protocol_version)?;
        let (access, identity) =
            store.accept_external_access(&request.token, &input.display_name)?;
        return output(
            json!({"protocolVersion":PROTOCOL_VERSION,"access":access,"identity":identity}),
        );
    }
    let identity = store.authenticate(&request.token)?;
    let user = identity.user_id.as_str();
    let path = request
        .path
        .strip_prefix("/api/v1/")
        .ok_or_else(ApiError::not_found)?
        .split('/')
        .filter(|part| !part.is_empty())
        .map(|part| decode(part, false))
        .collect::<Result<Vec<_>>>()?;
    let parts = path.iter().map(String::as_str).collect::<Vec<_>>();
    let query = query(&request.query)?;
    let limit = usize::try_from(number(&query, "limit")?.unwrap_or(100))
        .map_err(|_| ApiError::invalid("Limit is out of range."))?;
    match (request.method.as_str(), parts.as_slice()) {
        ("GET", ["me"]) => output(
            json!({"protocolVersion":PROTOCOL_VERSION,"userId":identity.user_id,"displayName":identity.display_name,"externalAccess":store.external_identity(user)?}),
        ),
        ("PUT", ["me", "display-name"]) => {
            let input: DisplayNameInput = json_body(&request.body)?;
            super::store::version(input.protocol_version)?;
            let renamed = store.rename_external_identity(user, &input.display_name)?;
            output(
                json!({"protocolVersion":PROTOCOL_VERSION,"userId":renamed.user_id,"displayName":renamed.display_name,"externalAccess":store.external_identity(user)?}),
            )
        }
        ("GET", ["units", unit, "external-access"]) => {
            let access =
                store.external_access(unit, user, query.get("after").map(String::as_str), limit)?;
            output(
                json!({"protocolVersion":PROTOCOL_VERSION,"unitId":unit,"hasMore":access.len()==limit,"access":access}),
            )
        }
        ("POST", ["units", unit, "external-access"]) => {
            let access = store.create_external_access(unit, user, json_body(&request.body)?)?;
            output(json!({"protocolVersion":PROTOCOL_VERSION,"access":access}))
        }
        ("PUT", ["units", unit, "external-access", access]) => {
            let access =
                store.update_external_access(unit, user, access, json_body(&request.body)?)?;
            output(json!({"protocolVersion":PROTOCOL_VERSION,"access":access}))
        }
        ("POST", ["units", unit, "members"]) => {
            output(store.directory(unit, user, json_body(&request.body)?)?)
        }
        ("GET", ["units"]) => {
            output(store.list_units(user, limit, query.get("after").map(String::as_str))?)
        }
        ("POST", ["units"]) => {
            output(store.create_unit(user, json_body::<CreateUnit>(&request.body)?)?)
        }
        ("POST", ["units", "with-media"]) => output(store.create_unit_with_media(
            user,
            json_body::<crate::store::CreateUnitWithMedia>(&request.body)?,
        )?),
        ("GET", ["units", unit, "snapshot"]) => {
            let revision = number(&query, "revision")?;
            if query
                .get("purpose")
                .is_some_and(|purpose| purpose == "pdf-export")
            {
                output(store.pdf_export_snapshot(unit, user, revision)?)
            } else {
                output(store.snapshot(unit, user, revision)?)
            }
        }
        ("GET", ["units", unit, "changesets"]) => output(store.changesets(
            unit,
            user,
            number(&query, "afterRevision")?.unwrap_or(0),
            limit,
        )?),
        ("POST", ["units", unit, "changesets"]) => {
            output(store.commit(unit, user, json_body::<ChangesetRequest>(&request.body)?)?)
        }
        ("POST", ["linked-changesets"]) => output(store.commit_linked(
            user,
            json_body::<crate::store::LinkedChangesetRequest>(&request.body)?,
        )?),
        ("GET", ["units", unit, "history"]) => {
            output(store.history(unit, user, number(&query, "beforeRevision")?, limit)?)
        }
        ("POST", ["units", unit, "restore"]) => {
            output(store.restore(unit, user, json_body::<RestoreRequest>(&request.body)?)?)
        }
        ("GET", ["units", unit, "permissions"]) => output(store.permission_grants(unit, user)?),
        ("PUT", ["units", unit, "permissions"]) => {
            #[derive(Deserialize)]
            #[serde(rename_all = "camelCase", deny_unknown_fields)]
            struct Input {
                protocol_version: u32,
                expected_generation: u64,
                grants: Vec<Grant>,
            }
            let input: Input = json_body(&request.body)?;
            super::store::version(input.protocol_version)?;
            output(store.set_grants(unit, user, input.expected_generation, input.grants)?)
        }
        ("GET", ["units", unit, "events"]) => output(store.wait_events(
            unit,
            user,
            number(&query, "cursor")?.unwrap_or(0),
            query.get("sessionId").map(String::as_str),
            number(&query, "waitMs")?.unwrap_or(25000),
        )?),
        ("POST", ["units", unit, "socket-ticket"]) => output(store.ticket(unit, user)?),
        ("GET", ["units", unit, "presence"]) => {
            let presence = store.presence(unit, user)?;
            output(json!({
                "protocolVersion": PROTOCOL_VERSION,
                "serverTime": crate::config::now_ms(),
                "presence": presence,
            }))
        }
        ("PUT", ["units", unit, "presence", client]) => {
            output(store.set_presence(unit, user, client, json_body(&request.body)?)?)
        }
        ("DELETE", ["units", unit, "presence", client]) => {
            store.remove_presence(unit, user, client)?;
            Ok(Output::Empty)
        }
        ("GET", ["units", unit, "jobs"]) => {
            output(json!({"protocolVersion":PROTOCOL_VERSION,"jobs":store.jobs(unit,user,limit)?}))
        }
        ("POST", ["units", unit, "jobs"]) => {
            output(store.create_job(unit, user, json_body::<CreateJob>(&request.body)?)?)
        }
        ("GET", ["units", unit, "jobs", job]) => output(store.job(unit, user, job)?),
        ("POST", ["units", unit, "jobs", job, "cancel"]) => {
            output(store.cancel_job(unit, user, job)?)
        }
        ("GET", ["units", unit, "jobs", job, "result"]) => {
            let (media, bytes) = match query.get("download").map(String::as_str) {
                Some("true") => store.download_job_result(unit, user, job)?,
                None | Some("false") => store.job_result(unit, user, job)?,
                _ => {
                    return Err(ApiError::invalid(
                        "The download flag must be true or false.",
                    ));
                }
            };
            Ok(Output::Media {
                mime: media.mime_type,
                hash: media.sha256,
                bytes,
            })
        }
        ("GET", ["units", unit, "media"]) => output(
            json!({"protocolVersion":PROTOCOL_VERSION,"media":store.media_manifest(unit,user)?}),
        ),
        ("POST", ["units", unit, "media"]) => output(store.upload_media(
            unit,
            user,
            &request.mime,
            &decode(&request.name, false)?,
            &request.body,
        )?),
        ("GET", ["units", unit, "media", media]) => {
            let (info, bytes) = store.media(unit, user, media)?;
            Ok(Output::Media {
                mime: info.mime_type,
                hash: info.sha256,
                bytes,
            })
        }
        ("PUT", ["units", unit, "media", media]) => output(store.stage_pdf_media(
            unit,
            user,
            media,
            &request.mime,
            &decode(&request.name, false)?,
            &request.body,
        )?),
        ("DELETE", ["units", unit, "media", media]) => {
            store.delete_media(unit, user, media)?;
            Ok(Output::Empty)
        }
        ("PUT", ["units", unit, "media", media, "references"]) => {
            #[derive(Deserialize)]
            #[serde(rename_all = "camelCase", deny_unknown_fields)]
            struct Input {
                protocol_version: u32,
                references: Vec<String>,
            }
            let input: Input = json_body(&request.body)?;
            super::store::version(input.protocol_version)?;
            output(store.media_references(unit, user, media, input.references)?)
        }
        ("GET", ["units", unit, "comments"]) => output(
            json!({"protocolVersion":PROTOCOL_VERSION,"comments":store.comments(unit,user)?}),
        ),
        ("POST", ["units", unit, "comments"]) => {
            output(store.write_comment(unit, user, json_body::<CommentWrite>(&request.body)?)?)
        }
        ("GET", ["units", unit, "chat"]) => {
            output(store.chat(unit, user, number(&query, "afterSequence")?, limit as u64)?)
        }
        ("POST", ["units", unit, "chat"]) => output(store.send_chat(
            unit,
            user,
            json_body::<crate::store::ChatWrite>(&request.body)?,
        )?),
        ("GET", ["units", unit, "embeddings"]) => output(
            json!({"protocolVersion":PROTOCOL_VERSION,"embeddings":store.embeddings(unit,user)?}),
        ),
        ("GET", ["units", unit, "embedding-catalog"]) => output(json!({
            "protocolVersion": PROTOCOL_VERSION, "embeddings": store.embedding_catalog(unit, user)?,
        })),
        ("GET", ["units", unit, "embeddings", embedding]) => {
            output(store.embedding(unit, user, embedding)?)
        }
        ("GET", ["units", unit, "embeddings", embedding, "display-targets"]) => {
            output(store.embedding_targets(unit, user, embedding)?)
        }
        ("PUT", ["units", unit, "embeddings", embedding]) => {
            let input: Embedding = json_body(&request.body)?;
            if input.embedding_id != *embedding {
                return Err(ApiError::invalid("Embedding path and identity differ."));
            }
            output(store.set_embedding(unit, user, input)?)
        }
        ("DELETE", ["units", unit, "embeddings", embedding]) => {
            store.remove_embedding(unit, user, embedding)?;
            Ok(Output::Empty)
        }
        _ => Err(ApiError::not_found()),
    }
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct SocketPoll {
    cursor: u64,
    #[serde(default)]
    session_id: Option<String>,
    #[serde(default)]
    wait_ms: Option<u64>,
}
async fn socket(state: &ServerState, request: &HttpRequest, origin: Option<&str>) -> HttpResponse {
    let parsed = (|| -> Result<(String, String)> {
        let path = request
            .path()
            .strip_prefix("/api/v1/units/")
            .and_then(|value| value.strip_suffix("/socket"))
            .filter(|value| !value.contains('/'))
            .ok_or_else(ApiError::not_found)?;
        let values = query(request.query_string())?;
        Ok((
            decode(path, false)?,
            values
                .get("ticket")
                .filter(|ticket| ticket.len() <= 512)
                .cloned()
                .ok_or_else(|| {
                    ApiError::new(
                        401,
                        "INVALID_TICKET",
                        "A single-use socket ticket is required.",
                    )
                })?,
        ))
    })();
    let (unit, ticket) = match parsed {
        Ok(value) => value,
        Err(error) => return response(Err(error), origin),
    };
    let store = state.store.clone();
    let owned_unit = unit.clone();
    let authenticated =
        tokio::task::spawn_blocking(move || store.consume_ticket(&owned_unit, &ticket))
            .await
            .unwrap_or_else(|_| Err(ApiError::internal("Socket authentication task terminated.")));
    let user = match authenticated {
        Ok(user) => user,
        Err(error) => return response(Err(error), origin),
    };
    let store = state.store.clone();
    let polls = state.polls.clone();
    let handler=async move|frame:web::ws::Frame|->std::result::Result<Option<web::ws::Message>,io::Error>{
        match frame {
            web::ws::Frame::Text(bytes)=>{
                if bytes.len()>4096{return Ok(Some(web::ws::Message::Close(Some(web::ws::CloseCode::Size.into()))));}
                let input=serde_json::from_slice::<SocketPoll>(&bytes).map_err(ApiError::from);
                let result=match input {Ok(input)=>{let(store,unit,user)=(store.clone(),unit.clone(),user.clone());match polls.clone().try_acquire_owned(){Ok(permit)=>tokio::task::spawn_blocking(move||{let _permit=permit;store.wait_events(&unit,&user,input.cursor,input.session_id.as_deref(),input.wait_ms.unwrap_or(25000))}).await.unwrap_or_else(|_|Err(ApiError::internal("Socket event task terminated."))),Err(_)=>Err(ApiError::new(429,"REQUEST_CAPACITY","The bounded event executor is full."))}},Err(error)=>Err(error)};
                let text=match result {Ok(value)=>serde_json::to_string(&value),Err(error)=>serde_json::to_string(&json!({"protocolVersion":PROTOCOL_VERSION,"error":error}))}.map_err(io::Error::other)?;
                Ok(Some(web::ws::Message::Text(text.into())))
            }
            web::ws::Frame::Ping(bytes)=>Ok(Some(web::ws::Message::Pong(bytes))),
            web::ws::Frame::Pong(_)=>Ok(None),
            web::ws::Frame::Close(reason)=>Ok(Some(web::ws::Message::Close(reason))),
            _=>Ok(Some(web::ws::Message::Close(Some(web::ws::CloseCode::Unsupported.into())))),
        }
    };
    if let Err(error) = web::ws::start(request, None, handler).await {
        eprintln!("office-server socket terminated: {error:?}");
    }
    HttpResponse::NoContent().build()
}
