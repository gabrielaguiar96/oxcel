//! Limits for a process that reads the file of a stranger. lib/isolated starts it.
//! The process asks for them itself, before it looks at the file, and cannot take them back.
//!
//! There are two limits. A thread looks at the memory in use every few milliseconds, and ends the
//! process with an exit code that the parent knows. That thread needs a moment, so the system has a
//! limit too, a bit higher, for what is asked for at once.
use napi::bindgen_prelude::*;
use napi_derive::napi;
use std::time::Duration;

const LOOK_EVERY: Duration = Duration::from_millis(5);

/// The exit codes. lib/isolated/protocol.js has them too
const TOO_MUCH_MEMORY: i32 = 86;
const NO_PARENT: i32 = 87;

/// `memory`: the bytes that the process may use, more than now. `reserve`: how many more it may ask
/// the system for. The result says if the system keeps the limit
#[napi]
pub fn confine(memory: f64, reserve: f64) -> Result<bool> {
    system::prepare();
    let Some(now) = system::used() else {
        return Err(Error::from_reason("the memory of the process is not known"));
    };
    let is_kept = system::limit((memory + reserve) as u64);
    let max = now + memory as u64;
    let parent = system::Parent::find();
    std::thread::Builder::new()
        .name("oxcel-limits".into())
        .stack_size(128 * 1024)
        .spawn(move || loop {
            if system::used().is_some_and(|used| used > max) {
                system::exit(TOO_MUCH_MEMORY);
            }
            if parent.is_gone() {
                system::exit(NO_PARENT);
            }
            std::thread::sleep(LOOK_EVERY);
        })
        .map_err(|error| Error::from_reason(error.to_string()))?;
    Ok(is_kept)
}

#[cfg(unix)]
mod system {
    pub fn exit(code: i32) -> ! {
        // no destructors: the other threads are still at work
        unsafe { libc::_exit(code) }
    }

    pub struct Parent(libc::pid_t);

    impl Parent {
        pub fn find() -> Self {
            Parent(unsafe { libc::getppid() })
        }

        /// another process adopts the ones that lose their parent
        pub fn is_gone(&self) -> bool {
            unsafe { libc::getppid() != self.0 }
        }
    }

    pub use os::*;

    #[cfg(any(target_os = "linux", target_os = "android"))]
    mod os {
        use std::fs;

        /// a line of /proc/self/status, in bytes
        fn status(text: &str, name: &str) -> Option<u64> {
            let line = text
                .lines()
                .find_map(|line| line.strip_prefix(name)?.strip_prefix(':'))?;
            Some(
                line.trim()
                    .trim_end_matches("kB")
                    .trim_end()
                    .parse::<u64>()
                    .ok()?
                    * 1024,
            )
        }

        pub fn prepare() {
            let none = libc::rlimit {
                rlim_cur: 0,
                rlim_max: 0,
            };
            // a process that breaks leaves no file with its memory
            unsafe { libc::setrlimit(libc::RLIMIT_CORE, &none) };
            // if the whole machine has no memory left, this process goes first and not the server
            let _ = fs::write("/proc/self/oom_score_adj", "1000");
        }

        /// what is in memory or in the swap. The files that are mapped do not count
        pub fn used() -> Option<u64> {
            let text = fs::read_to_string("/proc/self/status").ok()?;
            let of = |name| status(&text, name);
            Some(of("RssAnon")? + of("RssShmem").unwrap_or(0) + of("VmSwap").unwrap_or(0))
        }

        /// The memory that is private and can be written. Not RLIMIT_AS: JavaScript reserves a lot
        /// of addresses that it never uses
        pub fn limit(more: u64) -> bool {
            let now = fs::read_to_string("/proc/self/status").ok();
            let Some(now) = now.and_then(|text| status(&text, "VmData")) else {
                return false;
            };
            let max = (now + more) as libc::rlim_t;
            let limit = libc::rlimit {
                rlim_cur: max,
                rlim_max: max,
            };
            unsafe { libc::setrlimit(libc::RLIMIT_DATA, &limit) == 0 }
        }
    }

    #[cfg(target_os = "macos")]
    mod os {
        use std::mem;

        pub fn prepare() {
            let none = libc::rlimit {
                rlim_cur: 0,
                rlim_max: 0,
            };
            unsafe { libc::setrlimit(libc::RLIMIT_CORE, &none) };
        }

        /// what the Activity Monitor calls memory. It has the pages that are compressed too
        pub fn used() -> Option<u64> {
            unsafe {
                let mut info: libc::rusage_info_v2 = mem::zeroed();
                let to = &mut info as *mut _ as *mut libc::rusage_info_t;
                (libc::proc_pid_rusage(libc::getpid(), libc::RUSAGE_INFO_V2, to) == 0)
                    .then_some(info.ri_phys_footprint)
            }
        }

        /// The addresses. The system refuses a limit that is lower than what is there, and there are
        /// hundreds of gigabytes that nothing uses, so it starts from them
        pub fn limit(more: u64) -> bool {
            unsafe {
                let mut info: libc::proc_taskinfo = mem::zeroed();
                let size = mem::size_of::<libc::proc_taskinfo>() as i32;
                let to = &mut info as *mut _ as *mut libc::c_void;
                if libc::proc_pidinfo(libc::getpid(), libc::PROC_PIDTASKINFO, 0, to, size) != size {
                    return false;
                }
                let max = info.pti_virtual_size + more;
                let limit = libc::rlimit {
                    rlim_cur: max,
                    rlim_max: max,
                };
                libc::setrlimit(libc::RLIMIT_AS, &limit) == 0
            }
        }
    }

    #[cfg(not(any(target_os = "linux", target_os = "android", target_os = "macos")))]
    mod os {
        pub fn prepare() {}

        pub fn used() -> Option<u64> {
            None
        }

        pub fn limit(_more: u64) -> bool {
            false
        }
    }
}

#[cfg(windows)]
#[allow(non_snake_case, non_camel_case_types)]
mod system {
    use std::ffi::c_void;
    use std::{mem, ptr};

    type HANDLE = *mut c_void;

    #[repr(C)]
    struct MemoryCounters {
        cb: u32,
        PageFaultCount: u32,
        PeakWorkingSetSize: usize,
        WorkingSetSize: usize,
        QuotaPeakPagedPoolUsage: usize,
        QuotaPagedPoolUsage: usize,
        QuotaPeakNonPagedPoolUsage: usize,
        QuotaNonPagedPoolUsage: usize,
        PagefileUsage: usize,
        PeakPagefileUsage: usize,
        PrivateUsage: usize,
    }

    #[repr(C)]
    struct BasicLimits {
        PerProcessUserTimeLimit: i64,
        PerJobUserTimeLimit: i64,
        LimitFlags: u32,
        MinimumWorkingSetSize: usize,
        MaximumWorkingSetSize: usize,
        ActiveProcessLimit: u32,
        Affinity: usize,
        PriorityClass: u32,
        SchedulingClass: u32,
    }

    #[repr(C)]
    struct ExtendedLimits {
        Basic: BasicLimits,
        IoInfo: [u64; 6],
        ProcessMemoryLimit: usize,
        JobMemoryLimit: usize,
        PeakProcessMemoryUsed: usize,
        PeakJobMemoryUsed: usize,
    }

    #[repr(C)]
    struct ProcessBasicInformation {
        ExitStatus: usize,
        PebBaseAddress: *mut c_void,
        AffinityMask: usize,
        BasePriority: usize,
        UniqueProcessId: usize,
        InheritedFromUniqueProcessId: usize,
    }

    #[link(name = "kernel32")]
    extern "system" {
        fn GetCurrentProcess() -> HANDLE;
        fn TerminateProcess(process: HANDLE, code: u32) -> i32;
        fn K32GetProcessMemoryInfo(process: HANDLE, counters: *mut MemoryCounters, size: u32) -> i32;
        fn CreateJobObjectW(attributes: *mut c_void, name: *const u16) -> HANDLE;
        fn SetInformationJobObject(job: HANDLE, class: i32, info: *const c_void, size: u32) -> i32;
        fn AssignProcessToJobObject(job: HANDLE, process: HANDLE) -> i32;
        fn OpenProcess(access: u32, inherit: i32, id: u32) -> HANDLE;
        fn WaitForSingleObject(handle: HANDLE, milliseconds: u32) -> u32;
    }

    #[link(name = "ntdll")]
    extern "system" {
        fn NtQueryInformationProcess(
            process: HANDLE,
            class: i32,
            info: *mut c_void,
            size: u32,
            length: *mut u32,
        ) -> i32;
    }

    const PROCESS_MEMORY: u32 = 0x100;
    const EXTENDED_LIMITS: i32 = 9;
    const SYNCHRONIZE: u32 = 0x0010_0000;

    pub fn prepare() {}

    pub fn exit(code: i32) -> ! {
        unsafe { TerminateProcess(GetCurrentProcess(), code as u32) };
        std::process::abort()
    }

    /// what the process has asked for and got, in memory or in the page file
    pub fn used() -> Option<u64> {
        unsafe {
            let mut counters: MemoryCounters = mem::zeroed();
            let size = mem::size_of::<MemoryCounters>() as u32;
            counters.cb = size;
            (K32GetProcessMemoryInfo(GetCurrentProcess(), &mut counters, size) != 0)
                .then_some(counters.PrivateUsage as u64)
        }
    }

    pub fn limit(more: u64) -> bool {
        let Some(now) = used() else {
            return false;
        };
        unsafe {
            // never closed: the job lives as long as the process
            let job = CreateJobObjectW(ptr::null_mut(), ptr::null());
            if job.is_null() {
                return false;
            }
            let mut limits: ExtendedLimits = mem::zeroed();
            limits.Basic.LimitFlags = PROCESS_MEMORY;
            limits.ProcessMemoryLimit = (now + more) as usize;
            let size = mem::size_of::<ExtendedLimits>() as u32;
            SetInformationJobObject(job, EXTENDED_LIMITS, &limits as *const _ as *const c_void, size) != 0
                && AssignProcessToJobObject(job, GetCurrentProcess()) != 0
        }
    }

    /// The number of a process that ended can go to another one, so this keeps the process itself
    pub struct Parent(usize);

    impl Parent {
        pub fn find() -> Self {
            unsafe {
                let mut info: ProcessBasicInformation = mem::zeroed();
                let size = mem::size_of::<ProcessBasicInformation>() as u32;
                let to = &mut info as *mut _ as *mut c_void;
                if NtQueryInformationProcess(GetCurrentProcess(), 0, to, size, ptr::null_mut()) != 0 {
                    return Parent(0);
                }
                Parent(OpenProcess(SYNCHRONIZE, 0, info.InheritedFromUniqueProcessId as u32) as usize)
            }
        }

        pub fn is_gone(&self) -> bool {
            self.0 != 0 && unsafe { WaitForSingleObject(self.0 as HANDLE, 0) } == 0
        }
    }
}
