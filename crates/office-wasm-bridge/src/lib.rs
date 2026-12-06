#[path = "protocol/control.rs"]
mod control;
pub use control::*;
#[path = "memory/buffer_allocator.rs"]
mod buffer_allocator;
#[path = "memory/retained_buffer.rs"]
mod retained_buffer;
pub use buffer_allocator::{
    BufferPoolLimits, BufferPoolStats, WorkerBufferAllocator, buffer_pool_stats,
    set_buffer_pool_limits, trim_buffer_pool,
};
pub use retained_buffer::{BufferElement, RetainedBuffer};

#[cfg(target_arch = "wasm32")]
#[path = "memory/buffers.rs"]
mod buffers;
#[cfg(target_arch = "wasm32")]
#[path = "memory/typed_array_access.rs"]
mod typed_array_access;
#[cfg(target_arch = "wasm32")]
#[path = "browser/dom.rs"]
mod dom;
#[cfg(target_arch = "wasm32")]
#[path = "protocol/dto.rs"]
mod dto;
#[cfg(target_arch = "wasm32")]
#[path = "protocol/strict_dto.rs"]
mod strict_dto;
#[cfg(target_arch = "wasm32")]
#[path = "browser/scheduler.rs"]
mod scheduler;
#[cfg(target_arch = "wasm32")]
#[path = "browser/webgpu_vertices.rs"]
mod webgpu_vertices;

#[cfg(target_arch = "wasm32")]
pub use buffers::*;
#[cfg(target_arch = "wasm32")]
pub use dom::*;
#[cfg(target_arch = "wasm32")]
pub use dto::*;
#[cfg(target_arch = "wasm32")]
pub use scheduler::*;
