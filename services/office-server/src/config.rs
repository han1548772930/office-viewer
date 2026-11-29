use std::{path::PathBuf,time::{SystemTime,UNIX_EPOCH}};
use crate::error::{ApiError,Result};

#[derive(Debug,Clone)]
pub struct Config {
    pub bind:String,pub data_dir:PathBuf,pub workers:usize,pub job_workers:usize,
    pub max_json_bytes:usize,pub max_media_bytes:usize,pub max_queue:usize,pub job_timeout_seconds:u64,
    pub allowed_origin:Option<String>,
}
impl Config {
    pub fn from_env()->Result<Self>{
        fn number(key:&str,default:usize,min:usize,max:usize)->Result<usize>{match std::env::var(key){Ok(value)=>value.parse::<usize>().ok().filter(|value|*value>=min&&*value<=max).ok_or_else(||ApiError::invalid(format!("Invalid {key}"))),Err(_)=>Ok(default)}}
        let root=PathBuf::from(env!("CARGO_MANIFEST_DIR"));
        Ok(Self{bind:std::env::var("OFFICE_SERVER_BIND").unwrap_or_else(|_|"127.0.0.1:8790".into()),
            data_dir:std::env::var_os("OFFICE_SERVER_DATA_DIR").map(PathBuf::from).unwrap_or_else(||root.join(".data")),
            workers:number("OFFICE_SERVER_HTTP_WORKERS",2,1,64)?,job_workers:number("OFFICE_SERVER_JOB_WORKERS",2,1,32)?,
            max_json_bytes:number("OFFICE_SERVER_MAX_JSON_BYTES",128*1024*1024,1024,512*1024*1024)?,
            max_media_bytes:number("OFFICE_SERVER_MAX_MEDIA_BYTES",64*1024*1024,1024,512*1024*1024)?,
            max_queue:number("OFFICE_SERVER_MAX_QUEUE",256,1,10000)?,job_timeout_seconds:number("OFFICE_SERVER_JOB_TIMEOUT_SECONDS",180,1,3600)? as u64,
            allowed_origin:std::env::var("OFFICE_SERVER_ORIGIN").ok(),})
    }
    pub fn database(&self)->PathBuf{self.data_dir.join("office.sqlite3")}
}
pub fn now_ms()->i64{SystemTime::now().duration_since(UNIX_EPOCH).unwrap_or_default().as_millis().min(i64::MAX as u128) as i64}

