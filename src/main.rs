#![windows_subsystem = "windows"]

mod office;
mod win32;

use office::{activate_tab, close_tab, collect_tabs_for_window, OfficeKind, TabItem};
use std::ptr::null_mut;
use win32::*;

const TAB_BAR_HEIGHT: i32 = 28;
const TAB_MAX_WIDTH: i32 = 210;
const TAB_MIN_WIDTH: i32 = 36;
const CLOSE_BTN_SIZE: i32 = 16;

const WM_TRAYICON: UINT = WM_USER + 1;
const ID_TRAY_EXIT: usize = 1001;
const ID_TRAY_STATUS: usize = 1002;
const ID_CTX_CLOSE: usize = 2001;
const ID_CTX_CLOSE_OTHERS: usize = 2002;
const ID_CTX_CLOSE_ALL: usize = 2003;
const ID_POS_OVERLAY: usize = 2010;
const ID_POS_PUSHDOWN: usize = 2011;
const ID_CTX_TRANSPARENT: usize = 2012;
const ID_CTX_TRIM_RAM: usize = 2013;
const ID_LANG_TOGGLE: usize = 2014;
const ID_STARTUP_TOGGLE: usize = 2015;
const ID_CTX_THEME_TOGGLE: usize = 2016;
const TIMER_SYNC_ID: usize = 1;
const TIMER_TOOLTIP_ID: usize = 2;

#[derive(Copy, Clone, PartialEq, Eq)]
enum ThemeMode {
    Auto,
    Dark,
    Light,
}

#[derive(Copy, Clone, PartialEq, Eq)]
enum Lang {
    Vi,
    En,
}

#[derive(Copy, Clone, PartialEq, Eq)]
enum PositionMode {
    OverlayTitle,
    PushDown,
}

struct AppState {
    hwnd_bar: HWND,
    hwnd_tip: HWND,
    hfont: HFONT,
    hfont_bold: HFONT,
    tabs: Vec<TabItem>,
    tab_orders: [Vec<HWND>; 3],
    kind: Option<OfficeKind>,
    active_office_hwnd: HWND,
    last_active_hwnd: [HWND; 3],
    was_away: bool,
    hover_tab: Option<usize>,
    hover_close: Option<usize>,
    visible: bool,
    dark_mode: bool,
    pos_mode: PositionMode,
    pushed_hwnds: Vec<HWND>,
    drag_idx: Option<usize>,
    drag_start_x: i32,
    is_dragging: bool,
    tip_tab: Option<usize>,
    tip_text: String,
    transparent_mode: bool,
    mouse_inside: bool,
    lang: Lang,
    theme_mode: ThemeMode,
}

static mut STATE: Option<AppState> = None;

fn get_state() -> &'static mut AppState {
    unsafe { STATE.as_mut().expect("AppState not initialized") }
}

fn kind_index(kind: OfficeKind) -> usize {
    match kind {
        OfficeKind::Word => 0,
        OfficeKind::Excel => 1,
        OfficeKind::PowerPoint => 2,
    }
}

unsafe fn compute_tab_rects(bar_width: i32, count: usize) -> Vec<RECT> {
    if count == 0 {
        return Vec::new();
    }
    let avail = (bar_width - 8).max(TAB_MIN_WIDTH);
    let w = (avail / count as i32).clamp(TAB_MIN_WIDTH, TAB_MAX_WIDTH);
    let mut rects = Vec::with_capacity(count);
    let mut x = 4;
    for _ in 0..count {
        let right = (x + w - 2).min(bar_width - 4);
        if right <= x + 4 {
            break;
        }
        rects.push(RECT {
            left: x,
            top: 2,
            right,
            bottom: TAB_BAR_HEIGHT - 1,
        });
        x += w;
    }
    rects
}

unsafe fn close_btn_rect(tab_rc: &RECT) -> Option<RECT> {
    if tab_rc.right - tab_rc.left < 65 {
        return None;
    }
    let cy = (tab_rc.top + tab_rc.bottom) / 2;
    Some(RECT {
        left: tab_rc.right - CLOSE_BTN_SIZE - 4,
        top: cy - CLOSE_BTN_SIZE / 2,
        right: tab_rc.right - 4,
        bottom: cy + CLOSE_BTN_SIZE / 2,
    })
}

unsafe fn point_in_rect(rc: &RECT, x: i32, y: i32) -> bool {
    x >= rc.left && x < rc.right && y >= rc.top && y < rc.bottom
}

unsafe fn hide_tooltip(st: &mut AppState) {
    KillTimer(st.hwnd_bar, TIMER_TOOLTIP_ID);
    if !st.hwnd_tip.is_null() {
        ShowWindow(st.hwnd_tip, SW_HIDE);
    }
    st.tip_tab = None;
}

unsafe fn show_tooltip_for_tab(st: &mut AppState, idx: usize) {
    if idx >= st.tabs.len() || st.hwnd_tip.is_null() {
        return;
    }
    let tab = &mut st.tabs[idx];
    if tab.full_path.is_empty() {
        tab.full_path = office::resolve_tab_full_path(&tab.title, &tab.full_title);
    }
    let text = format!("{}\n{}", tab.title, tab.full_path);
    st.tip_text = text.clone();
    let wtext = to_wstring(&text);

    let hdc = GetDC(st.hwnd_tip);
    let old_font = SelectObject(hdc, st.hfont);
    let mut calc_rc = RECT {
        left: 0,
        top: 0,
        right: 360,
        bottom: 0,
    };
    DrawTextW(hdc, wtext.as_ptr(), -1, &mut calc_rc, DT_LEFT | DT_WORDBREAK | DT_EDITCONTROL | DT_CALCRECT);
    SelectObject(hdc, old_font);
    ReleaseDC(st.hwnd_tip, hdc);

    let tip_w = (calc_rc.right - calc_rc.left + 16).clamp(180, 380);
    let tip_h = (calc_rc.bottom - calc_rc.top + 12).max(36);

    let mut pt = POINT::default();
    GetCursorPos(&mut pt);

    SetWindowPos(
        st.hwnd_tip,
        HWND_TOPMOST,
        pt.x + 8,
        pt.y + 18,
        tip_w,
        tip_h,
        SWP_NOACTIVATE | SWP_SHOWWINDOW,
    );
    InvalidateRect(st.hwnd_tip, null_mut(), FALSE);
}

const REG_DWORD: DWORD = 4;

unsafe fn resolve_dark_mode(mode: ThemeMode) -> bool {
    match mode {
        ThemeMode::Dark => true,
        ThemeMode::Light => false,
        ThemeMode::Auto => is_office_dark_mode().unwrap_or_else(|| is_system_dark_mode()),
    }
}

unsafe fn load_settings() -> (PositionMode, bool, Lang, ThemeMode) {
    let subkey = to_wstring("Software\\OfficeTab_App");
    let mut hkey: isize = 0;
    let mut pos = PositionMode::OverlayTitle;
    let mut trans = false;
    let mut lang = Lang::Vi;
    let mut theme = ThemeMode::Auto;
    if RegOpenKeyExW(HKEY_CURRENT_USER, subkey.as_ptr(), 0, KEY_READ, &mut hkey) == 0 {
        let mut val: DWORD = 0;
        let mut sz: DWORD = std::mem::size_of::<DWORD>() as DWORD;
        if RegQueryValueExW(hkey, to_wstring("PositionMode").as_ptr(), null_mut(), null_mut(), &mut val as *mut DWORD as *mut u8, &mut sz) == 0 && val == 1 {
            pos = PositionMode::PushDown;
        }
        sz = std::mem::size_of::<DWORD>() as DWORD;
        if RegQueryValueExW(hkey, to_wstring("TransparentMode").as_ptr(), null_mut(), null_mut(), &mut val as *mut DWORD as *mut u8, &mut sz) == 0 && val == 1 {
            trans = true;
        }
        sz = std::mem::size_of::<DWORD>() as DWORD;
        if RegQueryValueExW(hkey, to_wstring("Lang").as_ptr(), null_mut(), null_mut(), &mut val as *mut DWORD as *mut u8, &mut sz) == 0 && val == 1 {
            lang = Lang::En;
        }
        sz = std::mem::size_of::<DWORD>() as DWORD;
        if RegQueryValueExW(hkey, to_wstring("ThemeMode").as_ptr(), null_mut(), null_mut(), &mut val as *mut DWORD as *mut u8, &mut sz) == 0 {
            theme = match val {
                1 => ThemeMode::Dark,
                2 => ThemeMode::Light,
                _ => ThemeMode::Auto,
            };
        }
        RegCloseKey(hkey);
    }
    (pos, trans, lang, theme)
}

unsafe fn save_settings(st: &AppState) {
    let subkey = to_wstring("Software\\OfficeTab_App");
    let mut hkey: isize = 0;
    if RegCreateKeyExW(HKEY_CURRENT_USER, subkey.as_ptr(), 0, null_mut(), 0, KEY_WRITE, null_mut(), &mut hkey, null_mut()) == 0 {
        let pos: DWORD = if st.pos_mode == PositionMode::PushDown { 1 } else { 0 };
        let trans: DWORD = if st.transparent_mode { 1 } else { 0 };
        let lang: DWORD = if st.lang == Lang::En { 1 } else { 0 };
        let theme: DWORD = match st.theme_mode {
            ThemeMode::Auto => 0,
            ThemeMode::Dark => 1,
            ThemeMode::Light => 2,
        };
        let sz = std::mem::size_of::<DWORD>() as DWORD;
        RegSetValueExW(hkey, to_wstring("PositionMode").as_ptr(), 0, REG_DWORD, &pos as *const DWORD as *const u8, sz);
        RegSetValueExW(hkey, to_wstring("TransparentMode").as_ptr(), 0, REG_DWORD, &trans as *const DWORD as *const u8, sz);
        RegSetValueExW(hkey, to_wstring("Lang").as_ptr(), 0, REG_DWORD, &lang as *const DWORD as *const u8, sz);
        RegSetValueExW(hkey, to_wstring("ThemeMode").as_ptr(), 0, REG_DWORD, &theme as *const DWORD as *const u8, sz);
        RegCloseKey(hkey);
    }
}

unsafe fn is_startup_enabled() -> bool {
    let subkey = to_wstring("Software\\Microsoft\\Windows\\CurrentVersion\\Run");
    let val_name = to_wstring("OfficeTab_App");
    let mut hkey: isize = 0;
    if RegOpenKeyExW(HKEY_CURRENT_USER, subkey.as_ptr(), 0, KEY_READ, &mut hkey) != 0 {
        return false;
    }
    let mut size: DWORD = 0;
    let res = RegQueryValueExW(
        hkey,
        val_name.as_ptr(),
        null_mut(),
        null_mut(),
        null_mut(),
        &mut size,
    );
    RegCloseKey(hkey);
    res == 0 && size > 0
}

unsafe fn toggle_startup() {
    let subkey = to_wstring("Software\\Microsoft\\Windows\\CurrentVersion\\Run");
    let val_name = to_wstring("OfficeTab_App");
    let mut hkey: isize = 0;
    if RegOpenKeyExW(HKEY_CURRENT_USER, subkey.as_ptr(), 0, KEY_READ | KEY_WRITE, &mut hkey) != 0 {
        return;
    }
    if is_startup_enabled() {
        RegDeleteValueW(hkey, val_name.as_ptr());
    } else {
        let mut path_buf = [0u16; 512];
        let len = GetModuleFileNameW(null_mut(), path_buf.as_mut_ptr(), path_buf.len() as DWORD);
        if len > 0 {
            let exe_path = String::from_utf16_lossy(&path_buf[..len as usize]);
            let quoted = to_wstring(&format!("\"{}\"", exe_path));
            RegSetValueExW(
                hkey,
                val_name.as_ptr(),
                0,
                REG_SZ,
                quoted.as_ptr() as *const u8,
                (quoted.len() * 2) as DWORD,
            );
        }
    }
    RegCloseKey(hkey);
}

unsafe fn update_transparency(st: &AppState) {
    let alpha: u8 = if st.transparent_mode && !st.mouse_inside {
        128
    } else {
        255
    };
    SetLayeredWindowAttributes(st.hwnd_bar, 0, alpha, LWA_ALPHA);
}

unsafe fn trim_office_ram(st: &AppState) {
    let mut pids = Vec::new();
    for t in &st.tabs {
        let mut pid: DWORD = 0;
        GetWindowThreadProcessId(t.hwnd, &mut pid);
        if pid != 0 && !pids.contains(&pid) {
            pids.push(pid);
        }
    }
    for pid in pids {
        let hproc = OpenProcess(PROCESS_SET_QUOTA | PROCESS_QUERY_INFORMATION, FALSE, pid);
        if !hproc.is_null() {
            SetProcessWorkingSetSize(hproc, usize::MAX, usize::MAX);
            CloseHandle(hproc);
        }
    }
}

unsafe fn ensure_office_pushed(st: &mut AppState, fg: HWND, rc: &mut RECT) {
    if st.pos_mode != PositionMode::PushDown {
        return;
    }
    if !st.pushed_hwnds.contains(&fg) {
        if IsZoomed(fg) != 0 {
            ShowWindow(fg, SW_RESTORE);
            let mut wa = RECT::default();
            SystemParametersInfoW(SPI_GETWORKAREA, 0, &mut wa as *mut RECT as *mut std::ffi::c_void, 0);
            SetWindowPos(
                fg,
                null_mut(),
                wa.left,
                wa.top + TAB_BAR_HEIGHT,
                wa.right - wa.left,
                (wa.bottom - wa.top - TAB_BAR_HEIGHT).max(200),
                SWP_NOZORDER | SWP_NOACTIVATE,
            );
        } else {
            let new_top = rc.top + TAB_BAR_HEIGHT;
            let new_h = (rc.bottom - new_top).max(200);
            SetWindowPos(
                fg,
                null_mut(),
                rc.left,
                new_top,
                rc.right - rc.left,
                new_h,
                SWP_NOZORDER | SWP_NOACTIVATE,
            );
        }
        st.pushed_hwnds.push(fg);
        GetWindowRect(fg, rc);
    }
}

unsafe fn sync_with_foreground() {
    let st = get_state();
    st.dark_mode = resolve_dark_mode(st.theme_mode);
    let fg = GetForegroundWindow();

    if fg == st.hwnd_bar || fg == st.hwnd_tip {
        return;
    }

    let (office_hwnd, kind) = match office::resolve_office_owner(fg) {
        Some(pair) => pair,
        None => {
            st.was_away = true;
            PostMessageW(st.hwnd_bar, WM_CANCELMODE, 0, 0);
            hide_bar(st);
            return;
        }
    };

    let kidx = kind_index(kind);
    if st.was_away {
        st.was_away = false;
        let saved = st.last_active_hwnd[kidx];
        if !saved.is_null() && saved != office_hwnd && IsWindow(saved) != 0 && IsIconic(saved) == 0 {
            activate_tab(saved);
            return;
        }
    }
    if IsIconic(office_hwnd) == 0 {
        st.last_active_hwnd[kidx] = office_hwnd;
    }

    if let Some((kind, tabs)) = collect_tabs_for_window(office_hwnd, &mut st.tab_orders[kidx]) {
        if IsIconic(office_hwnd) != 0 {
            hide_bar(st);
            return;
        }

        let mut rc = RECT::default();
        if GetWindowRect(office_hwnd, &mut rc) == 0 {
            hide_bar(st);
            return;
        }

        ensure_office_pushed(st, office_hwnd, &mut rc);

        let win_w = rc.right - rc.left;
        let win_h = rc.bottom - rc.top;
        if win_w < 300 || win_h < 200 {
            hide_bar(st);
            return;
        }

        let (bar_x, bar_y, bar_w) = match st.pos_mode {
            PositionMode::OverlayTitle => (rc.left + 8, rc.top + 2, (win_w - 16).max(200)),
            PositionMode::PushDown => (
                rc.left,
                (rc.top - TAB_BAR_HEIGHT).max(0),
                win_w.max(200),
            ),
        };

        st.kind = Some(kind);
        st.tabs = tabs;
        st.active_office_hwnd = office_hwnd;
        st.visible = true;

        SetWindowPos(
            st.hwnd_bar,
            HWND_TOPMOST,
            bar_x,
            bar_y,
            bar_w,
            TAB_BAR_HEIGHT,
            SWP_NOACTIVATE | SWP_SHOWWINDOW,
        );
        if fg != office_hwnd {
            BringWindowToTop(fg);
        }
        InvalidateRect(st.hwnd_bar, null_mut(), FALSE);
    } else {
        hide_bar(st);
    }
}

unsafe fn hide_bar(st: &mut AppState) {
    if st.visible {
        st.visible = false;
        st.hover_tab = None;
        st.hover_close = None;
        hide_tooltip(st);
        ShowWindow(st.hwnd_bar, SW_HIDE);
    }
}

unsafe extern "system" fn win_event_proc(
    _hook: HWINEVENTHOOK,
    _event: DWORD,
    hwnd: HWND,
    id_object: i32,
    _id_child: i32,
    _id_event_thread: DWORD,
    _dwms_event_time: DWORD,
) {
    if id_object != 0 || hwnd.is_null() {
        return;
    }
    sync_with_foreground();
}

unsafe fn paint_tab_bar(hwnd: HWND) {
    let mut ps = std::mem::zeroed::<PAINTSTRUCT>();
    let hdc = BeginPaint(hwnd, &mut ps);

    let mut client = RECT::default();
    GetWindowRect(hwnd, &mut client);
    let width = client.right - client.left;
    let height = client.bottom - client.top;

    let st = get_state();
    let dark = st.dark_mode;

    let bg_color = if dark { rgb(32, 32, 32) } else { rgb(243, 243, 243) };
    let border_color = if dark { rgb(63, 63, 63) } else { rgb(210, 210, 210) };
    let tab_active_bg = if dark { rgb(48, 48, 48) } else { rgb(255, 255, 255) };
    let tab_hover_bg = if dark { rgb(56, 56, 56) } else { rgb(228, 232, 238) };
    let tab_idle_bg = if dark { rgb(40, 40, 40) } else { rgb(236, 236, 236) };
    let text_active = if dark { rgb(255, 255, 255) } else { rgb(20, 20, 20) };
    let text_idle = if dark { rgb(200, 200, 200) } else { rgb(80, 80, 80) };
    let close_idle = if dark { rgb(180, 180, 180) } else { rgb(120, 120, 120) };

    let bg_rc = RECT {
        left: 0,
        top: 0,
        right: width,
        bottom: height,
    };

    let bg_brush = CreateSolidBrush(bg_color);
    FillRect(hdc, &bg_rc, bg_brush);
    DeleteObject(bg_brush);

    let border_pen = CreatePen(PS_SOLID, 1, border_color);
    let old_pen = SelectObject(hdc, border_pen);
    MoveToEx(hdc, 0, height - 1, null_mut());
    LineTo(hdc, width, height - 1);
    SelectObject(hdc, old_pen);
    DeleteObject(border_pen);

    let accent = st.kind.map(|k| k.accent_color()).unwrap_or(rgb(43, 87, 154));
    let rects = compute_tab_rects(width, st.tabs.len());

    SetBkMode(hdc, TRANSPARENT);

    for (i, tab_rc) in rects.iter().enumerate() {
        let tab = &st.tabs[i];
        let is_hover = st.hover_tab == Some(i);

        let fill_color = if tab.is_active {
            tab_active_bg
        } else if is_hover {
            tab_hover_bg
        } else {
            tab_idle_bg
        };

        let brush = CreateSolidBrush(fill_color);
        FillRect(hdc, tab_rc, brush);
        DeleteObject(brush);

        if tab.is_active {
            let accent_rc = RECT {
                left: tab_rc.left,
                top: tab_rc.top,
                right: tab_rc.right,
                bottom: tab_rc.top + 2,
            };
            let accent_brush = CreateSolidBrush(accent);
            FillRect(hdc, &accent_rc, accent_brush);
            DeleteObject(accent_brush);

            // Red underline under active tab
            let red_rc = RECT {
                left: tab_rc.left + 4,
                top: tab_rc.bottom - 2,
                right: tab_rc.right - 4,
                bottom: tab_rc.bottom,
            };
            let red_brush = CreateSolidBrush(rgb(220, 38, 38));
            FillRect(hdc, &red_rc, red_brush);
            DeleteObject(red_brush);
        }

        let font = if tab.is_active { st.hfont_bold } else { st.hfont };
        let old_font = SelectObject(hdc, font);
        SetTextColor(hdc, if tab.is_active { text_active } else { text_idle });

        let close_rc_opt = close_btn_rect(tab_rc);
        let text_right = match close_rc_opt {
            Some(crc) => crc.left - 4,
            None => tab_rc.right - 4,
        };
        let mut text_rc = RECT {
            left: tab_rc.left + 6,
            top: tab_rc.top + 2,
            right: text_right,
            bottom: tab_rc.bottom - 2,
        };
        let wtitle = to_wstring(&tab.title);
        DrawTextW(
            hdc,
            wtitle.as_ptr(),
            -1,
            &mut text_rc,
            DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS,
        );
        SelectObject(hdc, old_font);

        if let Some(close_rc) = close_rc_opt {
            if st.hover_close == Some(i) {
                let c_brush = CreateSolidBrush(rgb(232, 17, 35));
                FillRect(hdc, &close_rc, c_brush);
                DeleteObject(c_brush);
                SetTextColor(hdc, rgb(255, 255, 255));
            } else {
                SetTextColor(hdc, close_idle);
            }

            let old_font2 = SelectObject(hdc, st.hfont);
            let x_str = to_wstring("×");
            let mut c_rc = close_rc;
            DrawTextW(
                hdc,
                x_str.as_ptr(),
                -1,
                &mut c_rc,
                DT_CENTER | DT_VCENTER | DT_SINGLELINE,
            );
            SelectObject(hdc, old_font2);
        }
    }

    EndPaint(hwnd, &ps);
}

unsafe fn paint_tooltip(hwnd: HWND) {
    let mut ps = std::mem::zeroed::<PAINTSTRUCT>();
    let hdc = BeginPaint(hwnd, &mut ps);

    let mut rc = RECT::default();
    GetWindowRect(hwnd, &mut rc);
    let w = rc.right - rc.left;
    let h = rc.bottom - rc.top;

    let st = get_state();
    let dark = st.dark_mode;
    let bg = if dark { rgb(42, 42, 42) } else { rgb(255, 255, 225) };
    let fg = if dark { rgb(245, 245, 245) } else { rgb(30, 30, 30) };
    let border = if dark { rgb(90, 90, 90) } else { rgb(160, 160, 160) };

    let bg_rc = RECT { left: 0, top: 0, right: w, bottom: h };
    let brush = CreateSolidBrush(bg);
    FillRect(hdc, &bg_rc, brush);
    DeleteObject(brush);

    let pen = CreatePen(PS_SOLID, 1, border);
    let old_pen = SelectObject(hdc, pen);
    MoveToEx(hdc, 0, 0, null_mut());
    LineTo(hdc, w - 1, 0);
    LineTo(hdc, w - 1, h - 1);
    LineTo(hdc, 0, h - 1);
    LineTo(hdc, 0, 0);
    SelectObject(hdc, old_pen);
    DeleteObject(pen);

    if !st.tip_text.is_empty() {
        let wtext = to_wstring(&st.tip_text);
        SetBkMode(hdc, TRANSPARENT);
        SetTextColor(hdc, fg);
        let old_font = SelectObject(hdc, st.hfont);
        let mut trc = RECT {
            left: 8,
            top: 6,
            right: w - 8,
            bottom: h - 6,
        };
        DrawTextW(hdc, wtext.as_ptr(), -1, &mut trc, DT_LEFT | DT_WORDBREAK | DT_EDITCONTROL);
        SelectObject(hdc, old_font);
    }

    EndPaint(hwnd, &ps);
}

unsafe fn show_context_menu(hwnd: HWND, tab_idx: Option<usize>) {
    let st = get_state();
    let menu = CreatePopupMenu();

    let vi = st.lang == Lang::Vi;

    if tab_idx.is_some() {
        let s_close = to_wstring(if vi { "Đóng" } else { "Close" });
        let s_others = to_wstring(if vi { "Đóng các tab khác" } else { "Close Others" });
        let s_all = to_wstring(if vi { "Đóng tất cả" } else { "Close All" });
        AppendMenuW(menu, MF_STRING, ID_CTX_CLOSE, s_close.as_ptr());
        AppendMenuW(menu, MF_STRING, ID_CTX_CLOSE_OTHERS, s_others.as_ptr());
        AppendMenuW(menu, MF_STRING, ID_CTX_CLOSE_ALL, s_all.as_ptr());
        AppendMenuW(menu, MF_SEPARATOR, 0, null_mut());
    }

    let s_overlay = to_wstring(if vi {
        "Vị trí: Ngang mép trên Title Office"
    } else {
        "Position: Overlay Office Title"
    });
    let s_push = to_wstring(if vi {
        "Vị trí: Trên cùng (đẩy cửa sổ Office xuống)"
    } else {
        "Position: Top (push Office window down)"
    });
    AppendMenuW(
        menu,
        MF_STRING
            | if st.pos_mode == PositionMode::OverlayTitle {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_POS_OVERLAY,
        s_overlay.as_ptr(),
    );
    AppendMenuW(
        menu,
        MF_STRING
            | if st.pos_mode == PositionMode::PushDown {
                MF_CHECKED
            } else {
                MF_UNCHECKED
            },
        ID_POS_PUSHDOWN,
        s_push.as_ptr(),
    );

    AppendMenuW(menu, MF_SEPARATOR, 0, null_mut());
    let s_trans = to_wstring(if st.transparent_mode {
        if vi { "Tắt trong suốt" } else { "Disable Transparency" }
    } else {
        if vi { "Bật trong suốt (50%)" } else { "Enable Transparency (50%)" }
    });
    AppendMenuW(menu, MF_STRING, ID_CTX_TRANSPARENT, s_trans.as_ptr());

    let s_theme = to_wstring(if vi { "Giao diện sáng/tối" } else { "Dark Theme" });
    AppendMenuW(
        menu,
        MF_STRING | if st.dark_mode { MF_CHECKED } else { MF_UNCHECKED },
        ID_CTX_THEME_TOGGLE,
        s_theme.as_ptr(),
    );

    let s_ram = to_wstring(if vi {
        "Giải phóng RAM (Word / Excel / PowerPoint)"
    } else {
        "Free RAM (Word / Excel / PowerPoint)"
    });
    AppendMenuW(menu, MF_STRING, ID_CTX_TRIM_RAM, s_ram.as_ptr());

    AppendMenuW(menu, MF_SEPARATOR, 0, null_mut());
    let s_en = to_wstring("English");
    AppendMenuW(
        menu,
        MF_STRING | if !vi { MF_CHECKED } else { MF_UNCHECKED },
        ID_LANG_TOGGLE,
        s_en.as_ptr(),
    );

    let s_startup = to_wstring(if vi { "Chạy khi khởi động" } else { "Run at startup" });
    AppendMenuW(
        menu,
        MF_STRING | if is_startup_enabled() { MF_CHECKED } else { MF_UNCHECKED },
        ID_STARTUP_TOGGLE,
        s_startup.as_ptr(),
    );

    let mut pt = POINT::default();
    GetCursorPos(&mut pt);
    SetForegroundWindow(hwnd);
    let cmd = TrackPopupMenu(
        menu,
        TPM_RIGHTBUTTON | TPM_RETURNCMD,
        pt.x,
        pt.y,
        0,
        hwnd,
        null_mut(),
    );
    PostMessageW(hwnd, WM_NULL, 0, 0);
    DestroyMenu(menu);

    match cmd as usize {
        ID_CTX_CLOSE => {
            if let Some(i) = tab_idx {
                if i < st.tabs.len() {
                    close_tab(st.tabs[i].hwnd);
                }
            }
        }
        ID_CTX_CLOSE_OTHERS => {
            if let Some(i) = tab_idx {
                if i < st.tabs.len() {
                    let keep = st.tabs[i].hwnd;
                    let targets: Vec<HWND> = st
                        .tabs
                        .iter()
                        .filter(|t| t.hwnd != keep)
                        .map(|t| t.hwnd)
                        .collect();
                    for t in targets {
                        close_tab(t);
                    }
                }
            }
        }
        ID_CTX_CLOSE_ALL => {
            let targets: Vec<HWND> = st.tabs.iter().map(|t| t.hwnd).collect();
            for t in targets {
                close_tab(t);
            }
        }
        ID_POS_OVERLAY => {
            st.pos_mode = PositionMode::OverlayTitle;
            st.pushed_hwnds.clear();
            save_settings(st);
            sync_with_foreground();
        }
        ID_POS_PUSHDOWN => {
            st.pos_mode = PositionMode::PushDown;
            save_settings(st);
            sync_with_foreground();
        }
        ID_CTX_TRANSPARENT => {
            st.transparent_mode = !st.transparent_mode;
            save_settings(st);
            update_transparency(st);
        }
        ID_CTX_TRIM_RAM => {
            trim_office_ram(st);
        }
        ID_CTX_THEME_TOGGLE => {
            st.theme_mode = if st.dark_mode { ThemeMode::Light } else { ThemeMode::Dark };
            st.dark_mode = resolve_dark_mode(st.theme_mode);
            save_settings(st);
            InvalidateRect(hwnd, null_mut(), FALSE);
        }
        ID_LANG_TOGGLE => {
            st.lang = if st.lang == Lang::Vi { Lang::En } else { Lang::Vi };
            save_settings(st);
        }
        ID_STARTUP_TOGGLE => {
            toggle_startup();
        }
        _ => {}
    }
}

unsafe fn show_tray_menu(hwnd: HWND) {
    let menu = CreatePopupMenu();
    let s_status = to_wstring("OfficeTab_App v1.0.3");
    let s_exit = to_wstring("Exit");

    AppendMenuW(menu, MF_STRING | MF_GRAYED, ID_TRAY_STATUS, s_status.as_ptr());
    AppendMenuW(menu, MF_SEPARATOR, 0, null_mut());
    AppendMenuW(menu, MF_STRING, ID_TRAY_EXIT, s_exit.as_ptr());

    let mut pt = POINT::default();
    GetCursorPos(&mut pt);
    SetForegroundWindow(hwnd);
    TrackPopupMenu(menu, TPM_RIGHTBUTTON, pt.x, pt.y, 0, hwnd, null_mut());
    DestroyMenu(menu);
}

unsafe extern "system" fn tip_wnd_proc(
    hwnd: HWND,
    msg: UINT,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_ERASEBKGND => 1,
        WM_PAINT => {
            paint_tooltip(hwnd);
            0
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

unsafe fn close_tab_and_focus_next(st: &AppState, idx: usize) {
    if idx >= st.tabs.len() {
        return;
    }
    let target = st.tabs[idx].hwnd;
    let next_hwnd = if st.tabs.len() > 1 {
        if idx + 1 < st.tabs.len() {
            Some(st.tabs[idx + 1].hwnd)
        } else {
            Some(st.tabs[idx - 1].hwnd)
        }
    } else {
        None
    };
    close_tab(target);
    if let Some(nh) = next_hwnd {
        if IsWindow(nh) != 0 {
            activate_tab(nh);
            BringWindowToTop(nh);
        }
    }
}

unsafe extern "system" fn wnd_proc(
    hwnd: HWND,
    msg: UINT,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_ERASEBKGND => 1,
        WM_PAINT => {
            paint_tab_bar(hwnd);
            0
        }
        WM_TIMER => {
            if wparam == TIMER_SYNC_ID {
                sync_with_foreground();
            } else if wparam == TIMER_TOOLTIP_ID {
                KillTimer(hwnd, TIMER_TOOLTIP_ID);
                let st = get_state();
                if let Some(idx) = st.hover_tab {
                    st.tip_tab = Some(idx);
                    show_tooltip_for_tab(st, idx);
                }
            }
            0
        }
        WM_MOUSEMOVE => {
            let x = loword(lparam) as i32;
            let y = hiword(lparam) as i32;
            let mut rc = RECT::default();
            GetWindowRect(hwnd, &mut rc);
            let width = rc.right - rc.left;

            let st = get_state();
            if !st.mouse_inside {
                st.mouse_inside = true;
                if st.transparent_mode {
                    update_transparency(st);
                }
            }
            let rects = compute_tab_rects(width, st.tabs.len());

            if let Some(d_idx) = st.drag_idx {
                if !st.is_dragging && (x - st.drag_start_x).abs() > 6 {
                    st.is_dragging = true;
                    hide_tooltip(st);
                }
                if st.is_dragging {
                    for (i, trc) in rects.iter().enumerate() {
                        if point_in_rect(trc, x, y) && i != d_idx && i < st.tabs.len() {
                            if let Some(kind) = st.kind {
                                let kidx = kind_index(kind);
                                if d_idx < st.tab_orders[kidx].len() && i < st.tab_orders[kidx].len() {
                                    st.tab_orders[kidx].swap(d_idx, i);
                                }
                            }
                            st.tabs.swap(d_idx, i);
                            st.drag_idx = Some(i);
                            st.hover_tab = Some(i);
                            InvalidateRect(hwnd, null_mut(), FALSE);
                            break;
                        }
                    }
                    return 0;
                }
            }

            let mut new_hover_tab = None;
            let mut new_hover_close = None;

            for (i, trc) in rects.iter().enumerate() {
                if point_in_rect(trc, x, y) {
                    new_hover_tab = Some(i);
                    if let Some(crc) = close_btn_rect(trc) {
                        if point_in_rect(&crc, x, y) {
                            new_hover_close = Some(i);
                        }
                    }
                    break;
                }
            }

            if new_hover_tab.is_some() {
                SetCursor(LoadCursorW(null_mut(), IDC_HAND));
            } else {
                SetCursor(LoadCursorW(null_mut(), IDC_ARROW));
            }

            if st.hover_tab != new_hover_tab {
                hide_tooltip(st);
                if new_hover_tab.is_some() {
                    SetTimer(hwnd, TIMER_TOOLTIP_ID, 350, null_mut());
                }
            }

            if st.hover_tab != new_hover_tab || st.hover_close != new_hover_close {
                st.hover_tab = new_hover_tab;
                st.hover_close = new_hover_close;
                InvalidateRect(hwnd, null_mut(), FALSE);
            }

            let mut tme = TRACKMOUSEEVENT {
                cbSize: std::mem::size_of::<TRACKMOUSEEVENT>() as DWORD,
                dwFlags: TME_LEAVE,
                hwndTrack: hwnd,
                dwHoverTime: 0,
            };
            TrackMouseEvent(&mut tme);
            0
        }
        WM_MOUSELEAVE => {
            let st = get_state();
            st.mouse_inside = false;
            if st.transparent_mode {
                update_transparency(st);
            }
            hide_tooltip(st);
            if st.hover_tab.is_some() || st.hover_close.is_some() {
                st.hover_tab = None;
                st.hover_close = None;
                InvalidateRect(hwnd, null_mut(), FALSE);
            }
            0
        }
        WM_LBUTTONDOWN => {
            let x = loword(lparam) as i32;
            let y = hiword(lparam) as i32;
            let mut rc = RECT::default();
            GetWindowRect(hwnd, &mut rc);
            let width = rc.right - rc.left;

            let st = get_state();
            hide_tooltip(st);
            let rects = compute_tab_rects(width, st.tabs.len());
            for (i, trc) in rects.iter().enumerate() {
                if point_in_rect(trc, x, y) {
                    if let Some(crc) = close_btn_rect(trc) {
                        if point_in_rect(&crc, x, y) {
                            close_tab_and_focus_next(st, i);
                            return 0;
                        }
                    }
                    st.drag_idx = Some(i);
                    st.drag_start_x = x;
                    st.is_dragging = false;
                    SetCapture(hwnd);
                    break;
                }
            }
            0
        }
        WM_LBUTTONUP => {
            let st = get_state();
            if let Some(d_idx) = st.drag_idx.take() {
                ReleaseCapture();
                if !st.is_dragging && d_idx < st.tabs.len() {
                    activate_tab(st.tabs[d_idx].hwnd);
                }
                st.is_dragging = false;
            }
            0
        }
        WM_MBUTTONDOWN => {
            let x = loword(lparam) as i32;
            let y = hiword(lparam) as i32;
            let mut rc = RECT::default();
            GetWindowRect(hwnd, &mut rc);
            let width = rc.right - rc.left;

            let st = get_state();
            if !st.mouse_inside {
                st.mouse_inside = true;
                if st.transparent_mode {
                    update_transparency(st);
                }
            }
            let rects = compute_tab_rects(width, st.tabs.len());
            for (i, trc) in rects.iter().enumerate() {
                if point_in_rect(trc, x, y) {
                    close_tab_and_focus_next(st, i);
                    break;
                }
            }
            0
        }
        WM_RBUTTONUP => {
            let x = loword(lparam) as i32;
            let y = hiword(lparam) as i32;
            let mut rc = RECT::default();
            GetWindowRect(hwnd, &mut rc);
            let width = rc.right - rc.left;

            let st = get_state();
            hide_tooltip(st);
            let rects = compute_tab_rects(width, st.tabs.len());
            let mut hit = None;
            for (i, trc) in rects.iter().enumerate() {
                if point_in_rect(trc, x, y) {
                    hit = Some(i);
                    break;
                }
            }
            show_context_menu(hwnd, hit);
            0
        }
        WM_TRAYICON => {
            if lparam as UINT == WM_RBUTTONUP {
                show_tray_menu(hwnd);
            }
            0
        }
        WM_COMMAND => {
            if (wparam & 0xFFFF) == ID_TRAY_EXIT {
                DestroyWindow(hwnd);
            }
            0
        }
        WM_DESTROY => {
            PostQuitMessage(0);
            0
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

fn main() {
    unsafe {
        let mutex_name = to_wstring("Local\\OfficeTab_App_SingleInstance");
        let mutex = CreateMutexW(null_mut(), TRUE, mutex_name.as_ptr());
        if GetLastError() == ERROR_ALREADY_EXISTS {
            if !mutex.is_null() {
                CloseHandle(mutex);
            }
            return;
        }

        let hinstance = GetModuleHandleW(null_mut());
        let class_name = to_wstring("OfficeTabAppBarClass");
        let tip_class = to_wstring("OfficeTabAppTipClass");

        let wcex = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as UINT,
            style: CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS,
            lpfnWndProc: Some(wnd_proc),
            cbClsExtra: 0,
            cbWndExtra: 0,
            hInstance: hinstance,
            hIcon: null_mut(),
            hCursor: LoadCursorW(null_mut(), IDC_ARROW),
            hbrBackground: null_mut(),
            lpszMenuName: null_mut(),
            lpszClassName: class_name.as_ptr(),
            hIconSm: null_mut(),
        };
        RegisterClassExW(&wcex);

        let tip_wcex = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as UINT,
            style: CS_HREDRAW | CS_VREDRAW,
            lpfnWndProc: Some(tip_wnd_proc),
            cbClsExtra: 0,
            cbWndExtra: 0,
            hInstance: hinstance,
            hIcon: null_mut(),
            hCursor: LoadCursorW(null_mut(), IDC_ARROW),
            hbrBackground: null_mut(),
            lpszMenuName: null_mut(),
            lpszClassName: tip_class.as_ptr(),
            hIconSm: null_mut(),
        };
        RegisterClassExW(&tip_wcex);

        let title = to_wstring("OfficeTab_App");
        let hwnd = CreateWindowExW(
            WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TOPMOST | WS_EX_LAYERED,
            class_name.as_ptr(),
            title.as_ptr(),
            WS_POPUP,
            0,
            0,
            400,
            TAB_BAR_HEIGHT,
            null_mut(),
            null_mut(),
            hinstance,
            null_mut(),
        );

        let hwnd_tip = CreateWindowExW(
            WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TOPMOST,
            tip_class.as_ptr(),
            null_mut(),
            WS_POPUP,
            0,
            0,
            200,
            40,
            null_mut(),
            null_mut(),
            hinstance,
            null_mut(),
        );

        let font_face = to_wstring("Segoe UI");
        let hfont = CreateFontW(
            -12, 0, 0, 0, FW_NORMAL, 0, 0, 0, 1, 0, 0, CLEARTYPE_QUALITY, 0, font_face.as_ptr(),
        );
        let hfont_bold = CreateFontW(
            -12, 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, 1, 0, 0, CLEARTYPE_QUALITY, 0, font_face.as_ptr(),
        );

        let (saved_pos, saved_trans, saved_lang, saved_theme) = load_settings();

        STATE = Some(AppState {
            hwnd_bar: hwnd,
            hwnd_tip,
            hfont,
            hfont_bold,
            tabs: Vec::new(),
            tab_orders: [Vec::new(), Vec::new(), Vec::new()],
            kind: None,
            active_office_hwnd: null_mut(),
            last_active_hwnd: [null_mut(), null_mut(), null_mut()],
            was_away: false,
            hover_tab: None,
            hover_close: None,
            visible: false,
            dark_mode: resolve_dark_mode(saved_theme),
            pos_mode: saved_pos,
            pushed_hwnds: Vec::new(),
            drag_idx: None,
            drag_start_x: 0,
            is_dragging: false,
            tip_tab: None,
            tip_text: String::new(),
            transparent_mode: saved_trans,
            mouse_inside: false,
            lang: saved_lang,
            theme_mode: saved_theme,
        });
        let init_alpha: u8 = if saved_trans { 128 } else { 255 };
        SetLayeredWindowAttributes(hwnd, 0, init_alpha, LWA_ALPHA);

        let mut nid = std::mem::zeroed::<NOTIFYICONDATAW>();
        nid.cbSize = std::mem::size_of::<NOTIFYICONDATAW>() as DWORD;
        nid.hWnd = hwnd;
        nid.uID = 1;
        nid.uFlags = NIF_MESSAGE | NIF_ICON | NIF_TIP;
        nid.uCallbackMessage = WM_TRAYICON;
        let app_icon = LoadIconW(hinstance, 1 as *const u16);
        nid.hIcon = if !app_icon.is_null() {
            app_icon
        } else {
            LoadIconW(null_mut(), IDI_APPLICATION)
        };
        let tip = to_wstring("OfficeTab_App");
        for (i, &c) in tip.iter().take(127).enumerate() {
            nid.szTip[i] = c;
        }
        Shell_NotifyIconW(NIM_ADD, &nid);

        let hook_fg = SetWinEventHook(
            EVENT_SYSTEM_FOREGROUND,
            EVENT_SYSTEM_FOREGROUND,
            null_mut(),
            win_event_proc,
            0,
            0,
            WINEVENT_OUTOFCONTEXT,
        );
        let hook_obj = SetWinEventHook(
            EVENT_OBJECT_CREATE,
            EVENT_OBJECT_NAMECHANGE,
            null_mut(),
            win_event_proc,
            0,
            0,
            WINEVENT_OUTOFCONTEXT,
        );

        SetTimer(hwnd, TIMER_SYNC_ID, 400, null_mut());
        sync_with_foreground();

        let mut msg = std::mem::zeroed::<MSG>();
        while GetMessageW(&mut msg, null_mut(), 0, 0) > 0 {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }

        KillTimer(hwnd, TIMER_SYNC_ID);
        UnhookWinEvent(hook_fg);
        UnhookWinEvent(hook_obj);
        Shell_NotifyIconW(NIM_DELETE, &nid);
        DeleteObject(hfont);
        DeleteObject(hfont_bold);
        if !mutex.is_null() {
            CloseHandle(mutex);
        }
    }
}
