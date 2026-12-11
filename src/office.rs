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
        if !raw_title.is_empty() {
            ctx.tabs.push(TabItem {
                hwnd,
                title: clean_office_title(&raw_title, ctx.kind),
                full_title: raw_title,
                is_active: hwnd == ctx.active_hwnd,
            });
        }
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

pub unsafe fn activate_tab(hwnd: HWND) {
    if IsWindow(hwnd) == 0 {
        return;
    }
    if IsIconic(hwnd) != 0 {
        ShowWindow(hwnd, SW_RESTORE);
    }
    SetForegroundWindow(hwnd);
}

pub unsafe fn close_tab(hwnd: HWND) {
    if IsWindow(hwnd) != 0 {
        PostMessageW(hwnd, WM_CLOSE, 0, 0);
    }
}
