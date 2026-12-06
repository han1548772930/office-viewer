//! Typed ownership for bulk ingress using the stable Allocator trait.

use crate::BridgeError;
use crate::buffer_allocator::WorkerBufferAllocator;
use std::alloc::{Allocator, Layout};
use std::fmt;
use std::mem::ManuallyDrop;
#[cfg(target_arch = "wasm32")]
use std::mem::MaybeUninit;
use std::ops::{Deref, DerefMut};
use std::ptr::NonNull;
use std::slice;

mod sealed {
    pub trait BufferElement {}
    impl BufferElement for u8 {}
    impl BufferElement for u16 {}
    impl BufferElement for u32 {}
    impl BufferElement for f64 {}
}

/// Numeric bulk types for which an all-zero representation is valid.
/// Implementations are sealed to keep initialized slice construction sound.
pub trait BufferElement: sealed::BufferElement + Copy + Default {}
impl BufferElement for u8 {}
impl BufferElement for u16 {}
impl BufferElement for u32 {}
impl BufferElement for f64 {}

struct ManagedBuffer<T: BufferElement> {
    pointer: NonNull<T>,
    length: usize,
    layout: Layout,
    allocator: WorkerBufferAllocator,
}

impl<T: BufferElement> ManagedBuffer<T> {
    fn new(length: usize, maximum_bytes: usize) -> Result<Self, BridgeError> {
        let layout = Layout::array::<T>(length).map_err(|_| memory_error())?;
        let allocator = WorkerBufferAllocator::new(maximum_bytes);
        let allocation = allocator
            .allocate_zeroed(layout)
            .map_err(|_| memory_error())?;
        Ok(Self {
            pointer: allocation.cast(),
            length,
            layout,
            allocator,
        })
    }

    fn into_vec(self) -> Vec<T> {
        let owner = ManuallyDrop::new(self);
        owner.allocator.transfer_to_global(owner.layout);
        // SAFETY: sole ownership is transferred from the managed allocation
        // to Vec. Global allocated this exact Layout::array::<T>(length), all
        // elements are initialized and no slice can outlive the consumed owner.
        // The ManuallyDrop prevents the previous owner from deallocating it.
        unsafe { Vec::from_raw_parts(owner.pointer.as_ptr(), owner.length, owner.length) }
    }

    fn as_slice(&self) -> &[T] {
        // SAFETY: initialized, aligned storage belongs to this live owner;
        // the returned slice cannot outlive the borrow.
        unsafe { slice::from_raw_parts(self.pointer.as_ptr(), self.length) }
    }

    fn as_mut_slice(&mut self) -> &mut [T] {
        // SAFETY: the unique owner borrow excludes all other Rust access;
        // storage is initialized and remains fixed for the borrow's lifetime.
        unsafe { slice::from_raw_parts_mut(self.pointer.as_ptr(), self.length) }
    }
}

/// Owns allocated ingress capacity until one complete TypedArray copy initializes it.
#[cfg(target_arch = "wasm32")]
pub(crate) struct UninitializedBuffer<T: BufferElement> {
    storage: ManagedBuffer<T>,
}

#[cfg(target_arch = "wasm32")]
impl<T: BufferElement> UninitializedBuffer<T> {
    pub(crate) fn new(length: usize, maximum_bytes: usize) -> Result<Self, BridgeError> {
        let layout = Layout::array::<T>(length).map_err(|_| memory_error())?;
        let allocator = WorkerBufferAllocator::new(maximum_bytes);
        let allocation = allocator.allocate(layout).map_err(|_| memory_error())?;
        Ok(Self {
            storage: ManagedBuffer {
                pointer: allocation.cast(),
                length,
                layout,
                allocator,
            },
        })
    }

    pub(crate) fn as_mut_slice(&mut self) -> &mut [MaybeUninit<T>] {
        // SAFETY: MaybeUninit permits uninitialized storage. This unique owner
        // supplies aligned capacity for exactly length elements, with no live view.
        unsafe {
            slice::from_raw_parts_mut(self.storage.pointer.as_ptr().cast(), self.storage.length)
        }
    }

    /// Every element must have been initialized before calling this method.
    pub(crate) unsafe fn assume_init(self) -> RetainedBuffer<T> {
        RetainedBuffer {
            storage: BufferStorage::Managed(self.storage),
        }
    }
}

impl<T: BufferElement> Drop for ManagedBuffer<T> {
    fn drop(&mut self) {
        // SAFETY: this is the sole owner of the exact Global-backed layout.
        // Sealed numeric elements have no drop glue; all borrows ended first.
        unsafe { self.allocator.deallocate(self.pointer.cast(), self.layout) };
    }
}

enum BufferStorage<T: BufferElement> {
    Native(Vec<T>),
    Managed(ManagedBuffer<T>),
}

/// One typed buffer owner, without extra copies when passed into a kernel.
///
/// Native Vec inputs retain their original allocation. WASM ingress uses
/// `try_zeroed` and the bounded managed allocator. Both expose the same slices.
pub struct RetainedBuffer<T: BufferElement> {
    storage: BufferStorage<T>,
}

impl<T: BufferElement> RetainedBuffer<T> {
    /// Reserves exactly the initialized payload capacity, or returns a stable
    /// budget error before any partial buffer is exposed.
    pub fn try_zeroed(length: usize, maximum_bytes: usize) -> Result<Self, BridgeError> {
        Ok(Self {
            storage: BufferStorage::Managed(ManagedBuffer::new(length, maximum_bytes)?),
        })
    }

    /// Allocated element capacity, including unused capacity in a native Vec.
    pub fn capacity(&self) -> usize {
        match &self.storage {
            BufferStorage::Native(values) => values.capacity(),
            BufferStorage::Managed(values) => values.length,
        }
    }

    /// Whether this owner contributes to the current thread's pool accounting.
    pub fn is_managed(&self) -> bool {
        matches!(&self.storage, BufferStorage::Managed(_))
    }

    /// Borrows initialized values without copying their storage.
    pub fn as_slice(&self) -> &[T] {
        self
    }

    /// Exclusively borrows initialized values without moving their storage.
    pub fn as_mut_slice(&mut self) -> &mut [T] {
        self
    }

    /// Moves the existing Global-backed allocation into Vec without copying.
    /// Further Vec growth belongs to Global and is outside managed counters.
    pub fn into_vec(self) -> Vec<T> {
        match self.storage {
            BufferStorage::Native(values) => values,
            BufferStorage::Managed(values) => values.into_vec(),
        }
    }
}

impl<T: BufferElement> From<Vec<T>> for RetainedBuffer<T> {
    fn from(values: Vec<T>) -> Self {
        Self {
            storage: BufferStorage::Native(values),
        }
    }
}

impl<T: BufferElement> Default for RetainedBuffer<T> {
    fn default() -> Self {
        Vec::new().into()
    }
}

impl<T: BufferElement> Deref for RetainedBuffer<T> {
    type Target = [T];

    fn deref(&self) -> &[T] {
        match &self.storage {
            BufferStorage::Native(values) => values.as_slice(),
            BufferStorage::Managed(values) => values.as_slice(),
        }
    }
}

impl<T: BufferElement> DerefMut for RetainedBuffer<T> {
    fn deref_mut(&mut self) -> &mut [T] {
        match &mut self.storage {
            BufferStorage::Native(values) => values.as_mut_slice(),
            BufferStorage::Managed(values) => values.as_mut_slice(),
        }
    }
}

impl<T: BufferElement> AsRef<[T]> for RetainedBuffer<T> {
    fn as_ref(&self) -> &[T] {
        self
    }
}

impl<T: BufferElement> AsMut<[T]> for RetainedBuffer<T> {
    fn as_mut(&mut self) -> &mut [T] {
        self
    }
}

impl<T: BufferElement + fmt::Debug> fmt::Debug for RetainedBuffer<T> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        self.deref().fmt(formatter)
    }
}

impl<T: BufferElement + PartialEq> PartialEq for RetainedBuffer<T> {
    fn eq(&self, other: &Self) -> bool {
        self.deref() == other.deref()
    }
}

impl<T: BufferElement + PartialEq> PartialEq<Vec<T>> for RetainedBuffer<T> {
    fn eq(&self, other: &Vec<T>) -> bool {
        self.deref() == other.as_slice()
    }
}

impl<'buffer, T: BufferElement> IntoIterator for &'buffer RetainedBuffer<T> {
    type Item = &'buffer T;
    type IntoIter = slice::Iter<'buffer, T>;

    fn into_iter(self) -> Self::IntoIter {
        self.iter()
    }
}

fn memory_error() -> BridgeError {
    BridgeError::new(
        "WASM_MEMORY_LIMIT",
        "Could not reserve the retained input buffer",
    )
}
