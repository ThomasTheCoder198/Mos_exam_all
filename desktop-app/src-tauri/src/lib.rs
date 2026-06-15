mod commands;
mod events;

use commands::{grading, office, security};

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_shell::init())
        .setup(|app| {
            // Register focus-lost event emission once the app is set up.
            events::focus::register(app.handle());
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            // security
            security::block_screenshot,
            security::unblock_screenshot,
            security::block_clipboard,
            security::unblock_clipboard,
            security::lock_focus,
            security::unlock_focus,
            // office
            office::detect_office_version,
            office::launch_office,
            office::close_office,
            office::save_temp_file,
            // grading
            grading::run_grading,
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
