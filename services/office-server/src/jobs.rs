//! Bounded persistent workers. No Office conversion occurs on this server.
use serde_json::{Value, json};
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering};
use std::thread::{self, JoinHandle};
use std::time::{Duration, Instant};

use crate::error::{ApiError, Result};
use crate::protocol::{Job, JobKind, PROTOCOL_VERSION};
use crate::store::{JobAuthorizationRevision, Store};

pub struct Workers {
    stop: Arc<AtomicBool>,
    threads: Vec<JoinHandle<()>>,
}
impl Workers {
    pub fn start(store: Store) -> Result<Self> {
        let stop = Arc::new(AtomicBool::new(false));
        let mut workers = Self {
            stop: stop.clone(),
            threads: Vec::new(),
        };
        for index in 0..store.config().job_workers {
            let current = store.clone();
            let cancelled = stop.clone();
            let thread = thread::Builder::new()
                .name(format!("office-job-{index}"))
                .spawn(move || {
                    while !cancelled.load(Ordering::Acquire) {
                        match current.claim_job() {
                            Ok(Some(job)) => {
                                let outcome =
                                    std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                                        execute(&current, &job, &cancelled)
                                    }))
                                    .unwrap_or_else(|_| {
                                        Err(ApiError::new(
                                            500,
                                            "JOB_PANIC",
                                            "The job worker terminated unexpectedly.",
                                        ))
                                    });
                                if let Err(error) = current.finish_job(&job, outcome) {
                                    eprintln!(
                                        "Could not persist job {} completion: {}",
                                        job.job_id, error
                                    );
                                }
                            }
                            Ok(None) => thread::park_timeout(Duration::from_millis(200)),
                            Err(error) => {
                                eprintln!("Job queue persistence failed: {error}");
                                thread::park_timeout(Duration::from_secs(1));
                            }
                        }
                    }
                })
                .map_err(ApiError::from)?;
            workers.threads.push(thread);
        }
        Ok(workers)
    }
}
impl Drop for Workers {
    fn drop(&mut self) {
        self.stop.store(true, Ordering::Release);
        for thread in &self.threads {
            thread.thread().unpark();
        }
        for thread in self.threads.drain(..) {
            if thread.join().is_err() {
                eprintln!("An office-server job worker panicked during shutdown.");
            }
        }
    }
}
struct Execution<'store> {
    store: &'store Store,
    job: &'store Job,
    stop: &'store AtomicBool,
    started: Instant,
    visited: u64,
    authorized_revision: Option<JobAuthorizationRevision>,
}

impl Execution<'_> {
    fn check(&mut self, stage: &str, total: Option<u64>) -> Result<()> {
        if self.stop.load(Ordering::Acquire) {
            return Err(ApiError::new(
                503,
                "SERVER_STOPPING",
                "The server is stopping; retry this durable job.",
            ));
        }
        if self.started.elapsed() > Duration::from_secs(self.store.config().job_timeout_seconds) {
            return Err(ApiError::new(
                408,
                "JOB_TIMEOUT",
                "The job exceeded its execution deadline.",
            ));
        }
        self.store.job_checkpoint(
            self.job,
            stage,
            self.visited,
            total,
            &mut self.authorized_revision,
        )
    }
}

fn execute(store: &Store, job: &Job, stop: &AtomicBool) -> Result<Value> {
    let mut execution = Execution {
        store,
        job,
        stop,
        started: Instant::now(),
        visited: 0,
        authorized_revision: None,
    };
    execution.check("reading-confirmed-source", None)?;
    let source = store.snapshot(&job.unit_id, &job.user_id, Some(job.source_revision))?;
    if !matches!(job.kind, JobKind::RevisionDiff { .. }) {
        crate::model_permissions::authorize(
            &source.model,
            &job.user_id,
            &crate::permissions::Action::Export,
            &crate::permissions::Targets::whole(),
        )?;
    }
    execution.visited = 1;
    execution.check("source-read", Some(1))?;
    let output = match job.kind {
        JobKind::Snapshot => {
            json!({"protocolVersion":PROTOCOL_VERSION,"kind":"snapshot","sourceRevision":job.source_revision,"snapshot":source})
        }
        JobKind::MediaManifest => {
            let manifest =
                store.media_manifest_for_snapshot(&job.unit_id, &job.user_id, &source.model)?;
            execution.visited = manifest.len() as u64;
            execution.check("media-index-read", Some(manifest.len() as u64))?;
            json!({"protocolVersion":PROTOCOL_VERSION,"kind":"mediaManifest","unitId":job.unit_id,"sourceRevision":job.source_revision,"media":manifest})
        }
        JobKind::RevisionDiff { from_revision } => {
            let before = store.snapshot(&job.unit_id, &job.user_id, Some(from_revision))?;
            execution.check("comparing", None)?;
            let difference = crate::history_comparison::compare(
                &before.model,
                &source.model,
                store.config().max_media_bytes,
                |visited| {
                    execution.visited = visited;
                    execution.check("comparing", None)
                },
            )?;
            execution.visited = difference.visited;
            json!({
                "protocolVersion": PROTOCOL_VERSION, "kind": "revisionDiff", "unitId": job.unit_id,
                "fromRevision": from_revision, "sourceRevision": job.source_revision,
                "changes": difference.changes, "axisIdentityFallback": difference.axis_identity_fallback,
            })
        }
    };
    execution.check("publishing", Some(execution.visited))?;
    Ok(output)
}
