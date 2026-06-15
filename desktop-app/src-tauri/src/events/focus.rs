//! Emits a `focus-lost` event when the main window loses focus, so the frontend
//! can log it to the server with a timestamp.

use tauri::{AppHandle, Emitter, Manager, WindowEvent};

pub fn register(app: &AppHandle) {
    if let Some(window) = app.get_webview_window("main") {
        let handle = app.clone();
        window.on_window_event(move |event| {
            if let WindowEvent::Focused(false) = event {
                // Best effort; ignore emit errors.
                let _ = handle.emit("focus-lost", ());
            }
        });
    }
}
