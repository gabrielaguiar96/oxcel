//! What this library gives to JavaScript, in memory that belongs to JavaScript.
//! napi gives the memory of Rust without a copy, and asks Node.js to call it when nobody needs it any more. If the
//! garbage collector finds that out while the process ends, Node.js may look at memory that is gone: 1 of 6,000
//! programs that read many sheets did all their work and then ended with a SIGSEGV. A copy has nothing to call. For
//! small arrays it also takes less time.
use napi::bindgen_prelude::*;
use napi::{check_status, sys};
use std::cell::Cell;
use std::ptr::{copy_nonoverlapping, null_mut};
use std::rc::Rc;

pub trait Number: Copy {
    const KIND: sys::napi_typedarray_type;
}

impl Number for u8 {
    const KIND: sys::napi_typedarray_type = sys::TypedarrayType::uint8_array;
}

impl Number for u32 {
    const KIND: sys::napi_typedarray_type = sys::TypedarrayType::uint32_array;
}

impl Number for f64 {
    const KIND: sys::napi_typedarray_type = sys::TypedarrayType::float64_array;
}

/// Memory for some arrays that JavaScript uses together, such as the columns of a sheet. One is much less work
/// than one for each
#[derive(Default)]
pub struct Shared {
    size: Cell<usize>,
    /// the ArrayBuffer and where its bytes are. The first array to go makes it
    made: Cell<Option<(sys::napi_value, *mut u8)>>,
}

impl Shared {
    /// `list` in this memory
    pub fn place<T: Number>(self: &Rc<Self>, list: Vec<T>) -> Numbers<T> {
        // what JavaScript asks of the place of an f64, for all of them
        let at = self.size.get().next_multiple_of(8);
        self.size.set(at + size_of_val(list.as_slice()));
        Numbers {
            list,
            shared: self.clone(),
            at,
        }
    }

    /// # Safety
    /// `env` is the one of the call that gives all the arrays
    unsafe fn memory(&self, env: sys::napi_env) -> Result<(sys::napi_value, *mut u8)> {
        if let Some(made) = self.made.get() {
            return Ok(made);
        }
        let (mut data, mut buffer) = (null_mut(), null_mut());
        // SAFETY: see above
        check_status!(unsafe { sys::napi_create_arraybuffer(env, self.size.get(), &mut data, &mut buffer) })?;
        let made = (buffer, data.cast());
        self.made.set(Some(made));
        Ok(made)
    }
}

/// a typed array
pub struct Numbers<T> {
    list: Vec<T>,
    shared: Rc<Shared>,
    at: usize,
}

/// with memory of its own
impl<T: Number> From<Vec<T>> for Numbers<T> {
    fn from(list: Vec<T>) -> Self {
        Rc::<Shared>::default().place(list)
    }
}

impl<T: Number> ToNapiValue for Numbers<T> {
    unsafe fn to_napi_value(env: sys::napi_env, numbers: Self) -> Result<sys::napi_value> {
        let Numbers { list, shared, at } = numbers;
        let mut array = null_mut();
        // SAFETY: `env` is the one of this call. `place` kept these bytes for this list alone, and all the lists
        // had their places before the first one goes
        unsafe {
            let (buffer, data) = shared.memory(env)?;
            if !list.is_empty() {
                let size = size_of_val(list.as_slice());
                copy_nonoverlapping(list.as_ptr().cast::<u8>(), data.add(at), size);
            }
            check_status!(sys::napi_create_typedarray(
                env,
                T::KIND,
                list.len(),
                buffer,
                at,
                &mut array
            ))?;
        }
        Ok(array)
    }
}

/// a Buffer
pub struct Bytes(Vec<u8>);

impl From<Vec<u8>> for Bytes {
    fn from(bytes: Vec<u8>) -> Self {
        Bytes(bytes)
    }
}

impl ToNapiValue for Bytes {
    unsafe fn to_napi_value(env: sys::napi_env, Bytes(bytes): Self) -> Result<sys::napi_value> {
        let mut buffer = null_mut();
        // SAFETY: as above. Node.js makes the copy
        unsafe {
            check_status!(sys::napi_create_buffer_copy(
                env,
                bytes.len(),
                bytes.as_ptr().cast(),
                null_mut(),
                &mut buffer
            ))?;
        }
        Ok(buffer)
    }
}

impl TypeName for Bytes {
    fn type_name() -> &'static str {
        "Buffer"
    }

    fn value_type() -> ValueType {
        ValueType::Object
    }
}
