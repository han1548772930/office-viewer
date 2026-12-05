mod control;
pub use control::*;
mod buffer_allocator;
mod retained_buffer;
pub use buffer_allocator::{
    BufferPoolLimits, BufferPoolStats, WorkerBufferAllocator, buffer_pool_stats,
    set_buffer_pool_limits, trim_buffer_pool,
};
pub use retained_buffer::{BufferElement, RetainedBuffer};

#[cfg(target_arch = "wasm32")]
mod buffers;
#[cfg(target_arch = "wasm32")]
mod typed_array_access;
#[cfg(target_arch = "wasm32")]
mod dom;
#[cfg(target_arch = "wasm32")]
mod dto;
#[cfg(target_arch = "wasm32")]
mod strict_dto;
#[cfg(target_arch = "wasm32")]
mod scheduler;
#[cfg(target_arch = "wasm32")]
mod webgpu_vertices;

#[cfg(target_arch = "wasm32")]
pub use buffers::*;
#[cfg(target_arch = "wasm32")]
pub use dom::*;
#[cfg(target_arch = "wasm32")]
pub use dto::*;
#[cfg(target_arch = "wasm32")]
pub use scheduler::*;
