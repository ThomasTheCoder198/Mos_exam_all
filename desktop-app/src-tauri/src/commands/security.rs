//! OS-level security commands. All return `Result<T, String>` and never panic.
//!
//! Screenshot blocking uses `SetWindowDisplayAffinity(WDA_EXCLUDEFROMCAPTURE)`.
//! IMPORTANT: this must be applied AFTER the webview has finished loading, not at
//! window init, due to WebView2 bug #841 — the frontend therefore calls
//! `block_screenshot` from the ExamPage `onMounted`/`nextTick`.
//!
//! Keyboard hook (WH_KEYBOARD_LL) is intentionally NOT implemented here: it is
//! broken while a Tauri window is focused (Tauri bug #13919). Hotkey blocking
//! should be handled in the separate GradingAgent/helper process instead.

use tauri::{Manager, Window};

#[cfg(windows)]
use windows::Win32::Foundation::HWND;
#[cfg(windows)]
use windows::Win32::UI::WindowsAndMessaging::{
    SetWindowDisplayAffinity, WDA_EXCLUDEFROMCAPTURE, WDA_NONE,
};

#[cfg(windows)]
fn set_affinity(window: &Window, exclude: bool) -> Result<(), String> {
    let hwnd: HWND = window.hwnd().map_err(|e| e.to_string())?;
    let affinity = if exclude { WDA_EXCLUDEFROMCAPTURE } else { WDA_NONE };
    // SAFETY: hwnd comes from Tauri's valid window handle.
    unsafe {
        SetWindowDisplayAffinity(hwnd, affinity).map_err(|e| e.to_string())?;
    }
    Ok(())
}

#[cfg(not(windows))]
fn set_affinity(_window: &Window, _exclude: bool) -> Result<(), String> {
    Ok(())
}

#[tauri::command]
pub fn block_screenshot(window: Window) -> Result<(), String> {
    set_affinity(&window, true)
}

#[tauri::command]
pub fn unblock_screenshot(window: Window) -> Result<(), String> {
    set_affinity(&window, false)
}

#[tauri::command]
pub fn lock_focus(window: Window) -> Result<(), String> {
    window.set_always_on_top(true).map_err(|e| e.to_string())?;
    // NOTE: keyboard hook deliberately omitted — see module docs (Tauri #13919).
    Ok(())
}

#[tauri::command]
pub fn unlock_focus(window: Window) -> Result<(), String> {
    window.set_always_on_top(false).map_err(|e| e.to_string())?;
    Ok(())
}

#[tauri::command]
pub fn block_clipboard(_window: Window) -> Result<(), String> {
    // Clipboard isolation is enforced at the webview layer (no copy of question
    // text). A native clipboard lock can be added per requirements.
    Ok(())
}

#[tauri::command]
pub fn unblock_clipboard(_window: Window) -> Result<(), String> {
    Ok(())
}

// Keep Manager import used in case future commands need app handle access.
#[allow(dead_code)]
fn _ensure_manager_in_scope<R: tauri::Runtime>(app: &tauri::AppHandle<R>) {
    let _ = app.webview_windows();
}
