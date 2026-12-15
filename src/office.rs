use crate::win32::*;

#[derive(Copy, Clone, PartialEq, Eq, Debug)]
pub enum OfficeKind {
    Word,
    Excel,
    PowerPoint,
}

impl OfficeKind {
    pub fn class_name(&self) -> &'static str {
        match self {
            OfficeKind::Word => "OpusApp",
            OfficeKind::Excel => "XLMAIN",
            OfficeKind::PowerPoint => "PPTFrameClass",
        }
    }

    pub fn accent_color(&self) -> COLORREF {
        match self {
            OfficeKind::Word => rgb(43, 87, 154),       // #2B579A
            OfficeKind::Excel => rgb(33, 115, 70),      // #217346
            OfficeKind::PowerPoint => rgb(210, 71, 38), // #D24726
        }
    }

    pub fn from_class_name(cls: &str) -> Option<Self> {
        match cls {
            "OpusApp" => Some(OfficeKind::Word),
            "XLMAIN" => Some(OfficeKind::Excel),
            "PPTFrameClass" => Some(OfficeKind::PowerPoint),
            _ => None,
        }
    }
}

#[derive(Clone)]
pub struct TabItem {
    pub hwnd: HWND,
    pub title: String,
    pub full_title: String,
    pub full_path: String,
    pub is_active: bool,
}

pub unsafe fn get_window_class(hwnd: HWND) -> String {
    let mut buf = [0u16; 128];
    let len = GetClassNameW(hwnd, buf.as_mut_ptr(), buf.len() as i32);
    if len > 0 {
        String::from_utf16_lossy(&buf[..len as usize])
    } else {
        String::new()
    }
}

pub unsafe fn get_window_title(hwnd: HWND) -> String {
    let mut buf = [0u16; 512];
    let len = GetWindowTextW(hwnd, buf.as_mut_ptr(), buf.len() as i32);
    if len > 0 {
        String::from_utf16_lossy(&buf[..len as usize])
    } else {
        String::new()
    }
}

fn clean_office_title(raw: &str, kind: OfficeKind) -> String {
    let suffixes: &[&str] = match kind {
        OfficeKind::Word => &[" - Word", " - Microsoft Word"],
        OfficeKind::Excel => &[" - Excel", " - Microsoft Excel"],
        OfficeKind::PowerPoint => &[" - PowerPoint", " - Microsoft PowerPoint"],
    };
    let mut t = raw.trim();
    for s in suffixes {
        if let Some(stripped) = t.strip_suffix(s) {
            t = stripped.trim();
            break;
        }
    }
    if t.is_empty() {
        match kind {
            OfficeKind::Word => "Document".to_string(),
            OfficeKind::Excel => "Workbook".to_string(),
            OfficeKind::PowerPoint => "Presentation".to_string(),
        }
    } else {
        t.to_string()
    }
}

struct EnumCtx {
    kind: OfficeKind,
    active_hwnd: HWND,
    tabs: Vec<TabItem>,
}

unsafe extern "system" fn enum_office_windows_proc(hwnd: HWND, lparam: LPARAM) -> BOOL {
    let ctx = &mut *(lparam as *mut EnumCtx);
    if IsWindowVisible(hwnd) == 0 {
        return TRUE;
    }
    let cls = get_window_class(hwnd);
    if cls == ctx.kind.class_name() {
        let raw_title = get_window_title(hwnd);
        let clean = clean_office_title(&raw_title, ctx.kind);
        ctx.tabs.push(TabItem {
            hwnd,
            title: clean,
            full_title: if raw_title.is_empty() { clean_office_title("", ctx.kind) } else { raw_title },
            full_path: String::new(),
            is_active: hwnd == ctx.active_hwnd,
        });
    }
    TRUE
}

pub unsafe fn collect_tabs_for_window(
    active_hwnd: HWND,
    order: &mut Vec<HWND>,
) -> Option<(OfficeKind, Vec<TabItem>)> {
    if active_hwnd.is_null() || IsWindow(active_hwnd) == 0 {
        return None;
    }
    let cls = get_window_class(active_hwnd);
    let kind = OfficeKind::from_class_name(&cls)?;

    let mut ctx = EnumCtx {
        kind,
        active_hwnd,
        tabs: Vec::new(),
    };
    EnumWindows(enum_office_windows_proc, &mut ctx as *mut EnumCtx as LPARAM);

    if ctx.tabs.is_empty() {
        return None;
    }

    // Keep existing order, remove closed windows, append new ones at the end
    order.retain(|&h| ctx.tabs.iter().any(|t| t.hwnd == h));
    for t in &ctx.tabs {
        if !order.contains(&t.hwnd) {
            order.push(t.hwnd);
        }
    }

    let mut ordered_tabs = Vec::with_capacity(ctx.tabs.len());
    for &h in order.iter() {
        if let Some(t) = ctx.tabs.iter().find(|t| t.hwnd == h) {
            ordered_tabs.push(t.clone());
        }
    }

    Some((kind, ordered_tabs))
}

pub unsafe fn resolve_tab_full_path(title: &str, fallback: &str) -> String {
    let mru_paths = get_office_mru_paths();
    if let Some(p) = match_rot_path(title, &mru_paths) {
        return p;
    }
    let rot_paths = get_rot_file_paths();
    match_rot_path(title, &rot_paths).unwrap_or_else(|| fallback.to_string())
}

unsafe fn get_office_mru_paths() -> Vec<String> {
    let mut paths = Vec::new();
    for app in ["Excel", "Word", "PowerPoint"] {
        let base_sub = to_wstring(&format!("Software\\Microsoft\\Office\\16.0\\{}\\User MRU", app));
        let mut hbase: isize = 0;
        if RegOpenKeyExW(HKEY_CURRENT_USER, base_sub.as_ptr(), 0, KEY_READ, &mut hbase) != 0 {
            continue;
        }
        let mut idx: DWORD = 0;
        loop {
            let mut name_buf = [0u16; 256];
            let mut name_len: DWORD = 256;
            if RegEnumKeyExW(
                hbase,
                idx,
                name_buf.as_mut_ptr(),
                &mut name_len,
                std::ptr::null_mut(),
                std::ptr::null_mut(),
                std::ptr::null_mut(),
                std::ptr::null_mut(),
            ) != 0
            {
                break;
            }
            idx += 1;
            let profile = String::from_utf16_lossy(&name_buf[..name_len as usize]);
            let mru_sub = to_wstring(&format!(
                "Software\\Microsoft\\Office\\16.0\\{}\\User MRU\\{}\\File MRU",
                app, profile
            ));
            let mut hmru: isize = 0;
            if RegOpenKeyExW(HKEY_CURRENT_USER, mru_sub.as_ptr(), 0, KEY_READ, &mut hmru) == 0 {
                let mut vidx: DWORD = 0;
                loop {
                    let mut vname = [0u16; 128];
                    let mut vname_len: DWORD = 128;
                    let mut vtype: DWORD = 0;
                    let mut data = [0u16; 1024];
                    let mut data_bytes: DWORD = 2048;
                    if RegEnumValueW(
                        hmru,
                        vidx,
                        vname.as_mut_ptr(),
                        &mut vname_len,
                        std::ptr::null_mut(),
                        &mut vtype,
                        data.as_mut_ptr() as *mut u8,
                        &mut data_bytes,
                    ) != 0
                    {
                        break;
                    }
                    vidx += 1;
                    if vtype == REG_SZ && data_bytes >= 2 {
                        let chars = (data_bytes as usize / 2).saturating_sub(1);
                        let val = String::from_utf16_lossy(&data[..chars]);
                        if let Some(pos) = val.find('*') {
                            let p = val[pos + 1..].trim();
                            if p.contains('\\') || p.contains('/') {
                                paths.push(p.to_string());
                            }
                        }
                    }
                }
                RegCloseKey(hmru);
            }
        }
        RegCloseKey(hbase);
    }
    paths
}

fn match_rot_path(title: &str, rot_paths: &[String]) -> Option<String> {
    let mut clean_name = title.split(" • ").next().unwrap_or(title).trim();
    clean_name = clean_name.split(" [").next().unwrap_or(clean_name).trim();
    for p in rot_paths {
        if let Some(fname_raw) = p.rsplit(['\\', '/']).next() {
            let fname = fname_raw.replace("%20", " ");
            if fname.eq_ignore_ascii_case(clean_name) {
                return Some(p.clone());
            }
            if let Some(stem) = fname.rsplit_once('.').map(|(s, _)| s) {
                if stem.eq_ignore_ascii_case(clean_name) {
                    return Some(p.clone());
                }
            }
        }
    }
    None
}

#[repr(C)]
struct IUnknownVtbl {
    query_interface: usize,
    add_ref: unsafe extern "system" fn(*mut std::ffi::c_void) -> u32,
    release: unsafe extern "system" fn(*mut std::ffi::c_void) -> u32,
}

#[repr(C)]
struct IRunningObjectTableVtbl {
    base: IUnknownVtbl,
    register: usize,
    revoke: usize,
    is_running: usize,
    get_object: usize,
    note_change_time: usize,
    get_time_of_last_change: usize,
    enum_running: unsafe extern "system" fn(*mut std::ffi::c_void, *mut *mut std::ffi::c_void) -> i32,
}

#[repr(C)]
struct IEnumMonikerVtbl {
    base: IUnknownVtbl,
    next: unsafe extern "system" fn(*mut std::ffi::c_void, u32, *mut *mut std::ffi::c_void, *mut u32) -> i32,
    skip: usize,
    reset: usize,
    clone: usize,
}

#[repr(C)]
struct IMonikerVtbl {
    base: IUnknownVtbl,
    get_class_id: usize,
    is_dirty: usize,
    load: usize,
    save: usize,
    get_size_max: usize,
    bind_to_object: usize,
    bind_to_storage: usize,
    reduce: usize,
    compose_with: usize,
    enum_monikers: usize,
    is_equal: usize,
    hash: usize,
    is_running: usize,
    get_time_of_last_change: usize,
    inverse: usize,
    common_prefix_with: usize,
    relative_path_to: usize,
    get_display_name: unsafe extern "system" fn(
        *mut std::ffi::c_void,
        *mut std::ffi::c_void,
        *mut std::ffi::c_void,
        *mut *mut u16,
    ) -> i32,
}

extern "system" {
    fn CoInitializeEx(pvReserved: *mut std::ffi::c_void, dwCoInit: u32) -> i32;
    fn GetRunningObjectTable(reserved: u32, pprot: *mut *mut std::ffi::c_void) -> i32;
    fn CreateBindCtx(reserved: u32, ppbc: *mut *mut std::ffi::c_void) -> i32;
    fn CoTaskMemFree(pv: *mut std::ffi::c_void);
}

unsafe fn get_rot_file_paths() -> Vec<String> {
    let mut paths = Vec::new();
    let _ = CoInitializeEx(std::ptr::null_mut(), 2); // COINIT_APARTMENTTHREADED
    let mut rot: *mut std::ffi::c_void = std::ptr::null_mut();
    if GetRunningObjectTable(0, &mut rot) != 0 || rot.is_null() {
        return paths;
    }
    let rot_vtbl = &*(*(rot as *const *const IRunningObjectTableVtbl));
    let mut enum_mk: *mut std::ffi::c_void = std::ptr::null_mut();
    if (rot_vtbl.enum_running)(rot, &mut enum_mk) == 0 && !enum_mk.is_null() {
        let enum_vtbl = &*(*(enum_mk as *const *const IEnumMonikerVtbl));
        let mut bctx: *mut std::ffi::c_void = std::ptr::null_mut();
        let _ = CreateBindCtx(0, &mut bctx);
        if !bctx.is_null() {
            loop {
                let mut mk: *mut std::ffi::c_void = std::ptr::null_mut();
                let mut fetched: u32 = 0;
                if (enum_vtbl.next)(enum_mk, 1, &mut mk, &mut fetched) != 0 || fetched == 0 || mk.is_null() {
                    break;
                }
                let mk_vtbl = &*(*(mk as *const *const IMonikerVtbl));
                let mut name_ptr: *mut u16 = std::ptr::null_mut();
                if (mk_vtbl.get_display_name)(mk, bctx, std::ptr::null_mut(), &mut name_ptr) == 0 && !name_ptr.is_null() {
                    let mut len = 0usize;
                    while *name_ptr.add(len) != 0 {
                        len += 1;
                    }
                    let s = String::from_utf16_lossy(std::slice::from_raw_parts(name_ptr, len));
                    if s.contains('\\') || s.contains('/') {
                        paths.push(s);
                    }
                    CoTaskMemFree(name_ptr as *mut std::ffi::c_void);
                }
                (mk_vtbl.base.release)(mk);
            }
            let bctx_vtbl = &*(*(bctx as *const *const IUnknownVtbl));
            (bctx_vtbl.release)(bctx);
        }
        (enum_vtbl.base.release)(enum_mk);
    }
    (rot_vtbl.base.release)(rot);
    paths
}

pub unsafe fn activate_tab(hwnd: HWND) {
    if IsWindow(hwnd) == 0 {
        return;
    }
    if IsIconic(hwnd) != 0 {
        ShowWindow(hwnd, SW_RESTORE);
    }
    SetForegroundWindow(hwnd);
}

pub unsafe fn resolve_office_owner(hwnd: HWND) -> Option<(HWND, OfficeKind)> {
    let mut cur = hwnd;
    for _ in 0..8 {
        if cur.is_null() || IsWindow(cur) == 0 {
            break;
        }
        let cls = get_window_class(cur);
        if let Some(kind) = OfficeKind::from_class_name(&cls) {
            return Some((cur, kind));
        }
        let owner = GetWindow(cur, GW_OWNER);
        if !owner.is_null() && owner != cur {
            cur = owner;
            continue;
        }
        let parent = GetParent(cur);
        if !parent.is_null() && parent != cur {
            cur = parent;
            continue;
        }
        break;
    }
    None
}

pub unsafe fn close_tab(hwnd: HWND) {
    if IsWindow(hwnd) != 0 {
        activate_tab(hwnd);
        PostMessageW(hwnd, WM_SYSCOMMAND, SC_CLOSE, 0);
    }
}
