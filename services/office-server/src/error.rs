use serde::{Serialize,Deserialize};
use serde_json::Value;

#[derive(Debug,Clone,Serialize,Deserialize)]
#[serde(rename_all="camelCase")]
pub struct ApiError {
    pub code:String,
    pub message:String,
    #[serde(skip_serializing_if="Option::is_none")] pub details:Option<Value>,
    pub retryable:bool,
    #[serde(skip,default="internal_status")] pub status:u16,
}
impl ApiError {
    pub fn new(status:u16,code:&str,message:impl Into<String>)->Self{Self{status,code:code.into(),message:message.into(),details:None,retryable:status>=500}}
    pub fn invalid(message:impl Into<String>)->Self{Self::new(400,"INVALID_INPUT",message)}
    pub fn conflict(message:impl Into<String>)->Self{Self::new(409,"REVISION_CONFLICT",message)}
    pub fn forbidden()->Self{Self::new(403,"PERMISSION_DENIED","The requested content or action is not available to this identity.")}
    pub fn not_found()->Self{Self::new(404,"NOT_FOUND","The requested object does not exist.")}
    pub fn internal(message:impl Into<String>)->Self{Self::new(500,"INTERNAL_ERROR",message)}
    pub fn detail(mut self,value:Value)->Self{self.details=Some(value);self}
}
impl std::fmt::Display for ApiError{fn fmt(&self,f:&mut std::fmt::Formatter<'_>)->std::fmt::Result{write!(f,"{}: {}",self.code,self.message)}}
impl std::error::Error for ApiError{}
impl From<rusqlite::Error> for ApiError{fn from(error:rusqlite::Error)->Self{Self::internal(error.to_string())}}
impl From<serde_json::Error> for ApiError{fn from(error:serde_json::Error)->Self{Self::invalid(error.to_string())}}
impl From<std::io::Error> for ApiError{fn from(error:std::io::Error)->Self{Self::internal(error.to_string())}}
pub type Result<T>=std::result::Result<T,ApiError>;
fn internal_status()->u16{500}

