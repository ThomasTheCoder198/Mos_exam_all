//! Spawns the C# GradingAgent sidecar and returns its JSON stdout.

use tauri::AppHandle;
use tauri_plugin_shell::process::CommandEvent;
use tauri_plugin_shell::ShellExt;

/// Run grading by spawning the `GradingAgent` sidecar with the base64 payload.
/// Returns the agent's JSON stdout string.
///
/// The sidecar is declared in tauri.conf.json `bundle.externalBin` as
/// "binaries/GradingAgent". Build the C# project with:
///   dotnet publish -c Release -r win-x64 -p:PublishSingleFile=true
/// and copy the exe to src-tauri/binaries/GradingAgent-x86_64-pc-windows-msvc.exe
#[tauri::command]
pub async fn run_grading(app: AppHandle, payload: String) -> Result<String, String> {
    let sidecar = app
        .shell()
        .sidecar("GradingAgent")
        .map_err(|e| format!("sidecar resolve failed: {e}"))?
        .args(["--payload", &payload]);

    let (mut rx, _child) = sidecar
        .spawn()
        .map_err(|e| format!("sidecar spawn failed: {e}"))?;

    let mut stdout = String::new();
    let mut stderr = String::new();

    while let Some(event) = rx.recv().await {
        match event {
            CommandEvent::Stdout(bytes) => stdout.push_str(&String::from_utf8_lossy(&bytes)),
            CommandEvent::Stderr(bytes) => stderr.push_str(&String::from_utf8_lossy(&bytes)),
            CommandEvent::Terminated(payload) => {
                if payload.code.unwrap_or(-1) != 0 && stdout.trim().is_empty() {
                    return Err(format!(
                        "GradingAgent exited with code {:?}: {stderr}",
                        payload.code
                    ));
                }
            }
            _ => {}
        }
    }

    if stdout.trim().is_empty() {
        return Err(format!("GradingAgent produced no output. stderr: {stderr}"));
    }

    Ok(stdout.trim().to_string())
}
