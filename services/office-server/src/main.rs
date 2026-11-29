//! Standalone ntex process. Browser parsing/writing remains in Rust/WASM.
use office_server::{config::Config, error::ApiError, http, store::Store};

#[ntex::main]
async fn main() -> std::io::Result<()> {
    async fn start() -> Result<(), ApiError> {
        let config = Config::from_env()?;
        let store = Store::open(config.clone())?;
        let arguments = std::env::args().skip(1).collect::<Vec<_>>();
        if arguments.first().map(String::as_str) == Some("identity") {
            match arguments.as_slice() {
                [_, command, user, name] if command == "create" => {
                    let token = store.create_identity(user, name)?;
                    println!("{}", serde_json::json!({"userId":user,"token":token}));
                    return Ok(());
                }
                [_, command, user] if command == "disable" => {
                    store.disable_identity(user)?;
                    return Ok(());
                }
                _ => return Err(ApiError::invalid("Usage: office-server identity create USER DISPLAY_NAME | identity disable USER")),
            }
        }
        if !arguments.is_empty() {
            return Err(ApiError::invalid("Unknown server command."));
        }
        http::run(config, store).await.map_err(ApiError::from)
    }
    start().await.map_err(std::io::Error::other)
}
