//! Office integration: version detection, launch, close, temp-file save.
//! All commands return `Result<T, String>` and never panic.

use std::path::PathBuf;
use std::process::Command;

/// Detect the installed Office version from the registry.
///
/// Primary: HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration,
/// value `VersionToReport`. Build >= 13000 -> "365", else "2019".
/// Fallback: presence of HKLM\SOFTWARE\Microsoft\Office\16.0\Common\InstallRoot
/// -> assume "2019".
#[tauri::command]
pub fn detect_office_version() -> Result<String, String> {
    #[cfg(windows)]
    {
        if let Some(v) = read_clicktorun_version() {
            return Ok(classify_build(&v));
        }
        if install_root_exists() {
            return Ok("2019".to_string());
        }
        Err("Office installation not found in registry".to_string())
    }

    #[cfg(not(windows))]
    {
        Ok("365".to_string())
    }
}

#[cfg(windows)]
fn classify_build(version: &str) -> String {
    // VersionToReport looks like "16.0.13901.20462"; the 3rd component is build.
    let build: u32 = version
        .split('.')
        .nth(2)
        .and_then(|s| s.parse().ok())
        .unwrap_or(0);
    if build >= 13000 {
        "365".to_string()
    } else {
        "2019".to_string()
    }
}

#[cfg(windows)]
fn read_clicktorun_version() -> Option<String> {
    use windows::core::PCWSTR;
    use windows::Win32::Foundation::ERROR_SUCCESS;
    use windows::Win32::System::Registry::{
        RegCloseKey, RegOpenKeyExW, RegQueryValueExW, HKEY, HKEY_LOCAL_MACHINE, KEY_READ,
        REG_VALUE_TYPE,
    };

    let subkey = wide("SOFTWARE\\Microsoft\\Office\\ClickToRun\\Configuration");
    let value = wide("VersionToReport");

    unsafe {
        let mut hkey = HKEY::default();
        if RegOpenKeyExW(
            HKEY_LOCAL_MACHINE,
            PCWSTR(subkey.as_ptr()),
            Some(0),
            KEY_READ,
            &mut hkey,
        ) != ERROR_SUCCESS
        {
            return None;
        }

        let mut buf = [0u16; 256];
        let mut size = (buf.len() * 2) as u32;
        let mut kind = REG_VALUE_TYPE(0);
        let status = RegQueryValueExW(
            hkey,
            PCWSTR(value.as_ptr()),
            None,
            Some(&mut kind),
            Some(buf.as_mut_ptr() as *mut u8),
            Some(&mut size),
        );
        let _ = RegCloseKey(hkey);

        if status != ERROR_SUCCESS {
            return None;
        }
        let len = (size as usize / 2).saturating_sub(1);
        Some(String::from_utf16_lossy(&buf[..len]))
    }
}

#[cfg(windows)]
fn install_root_exists() -> bool {
    use windows::core::PCWSTR;
    use windows::Win32::Foundation::ERROR_SUCCESS;
    use windows::Win32::System::Registry::{
        RegCloseKey, RegOpenKeyExW, HKEY, HKEY_LOCAL_MACHINE, KEY_READ,
    };

    let subkey = wide("SOFTWARE\\Microsoft\\Office\\16.0\\Common\\InstallRoot");
    unsafe {
        let mut hkey = HKEY::default();
        let ok = RegOpenKeyExW(
            HKEY_LOCAL_MACHINE,
            PCWSTR(subkey.as_ptr()),
            Some(0),
            KEY_READ,
            &mut hkey,
        ) == ERROR_SUCCESS;
        if ok {
            let _ = RegCloseKey(hkey);
        }
        ok
    }
}

#[cfg(windows)]
fn wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

/// Open the question file with its default Office application.
#[tauri::command]
pub fn launch_office(app: String, path: String) -> Result<(), String> {
    // app is informational; the OS opens the file with its default handler.
    let _ = app;
    #[cfg(windows)]
    {
        Command::new("cmd")
            .args(["/C", "start", "", &path])
            .spawn()
            .map_err(|e| e.to_string())?;
        Ok(())
    }
    #[cfg(not(windows))]
    {
        let _ = path;
        Ok(())
    }
}

/// Kill running Office processes after submit.
#[tauri::command]
pub fn close_office() -> Result<(), String> {
    #[cfg(windows)]
    {
        for image in ["WINWORD.EXE", "EXCEL.EXE", "POWERPNT.EXE"] {
            // Best effort; ignore failures (process may not be running).
            let _ = Command::new("taskkill").args(["/IM", image, "/F"]).output();
        }
        Ok(())
    }
    #[cfg(not(windows))]
    {
        Ok(())
    }
}

/// Copy the candidate's Office file to %TEMP%\mos_grading\{sessionId}\exam.{ext}
/// for Open XML SDK checkers, returning the absolute temp path.
#[tauri::command]
pub fn save_temp_file(office_path: String, session_id: String) -> Result<String, String> {
    let src = PathBuf::from(&office_path);
    let ext = src
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("docx")
        .to_string();

    let mut dest = std::env::temp_dir();
    dest.push("mos_grading");
    dest.push(&session_id);
    std::fs::create_dir_all(&dest).map_err(|e| e.to_string())?;
    dest.push(format!("exam.{ext}"));

    if src.exists() {
        std::fs::copy(&src, &dest).map_err(|e| e.to_string())?;
    }

    dest.to_str()
        .map(|s| s.to_string())
        .ok_or_else(|| "Invalid temp path".to_string())
}
