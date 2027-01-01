#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use tauri::{ipc, AppHandle, Url, WebviewUrl, WebviewWindowBuilder};
use tauri_plugin_dialog::DialogExt;

fn file_name(encoded: &str) -> String {
    let bytes = encoded.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        let hex = (bytes[i] == b'%')
            .then(|| encoded.get(i + 1..i + 3))
            .flatten()
            .and_then(|pair| u8::from_str_radix(pair, 16).ok());
        out.push(hex.unwrap_or(bytes[i]));
        i += if hex.is_some() { 3 } else { 1 };
    }
    String::from_utf8_lossy(&out)
        .chars()
        .map(|c| if c.is_control() || "\\/:*?\"<>|".contains(c) { '_' } else { c })
        .take(120)
        .collect()
}

#[tauri::command]
async fn save_file(app: AppHandle, request: ipc::Request<'_>) -> Result<bool, String> {
    let ipc::InvokeBody::Raw(bytes) = request.body() else {
        return Err("Expected file bytes".into());
    };
    let header = request.headers().get("x-name").and_then(|value| value.to_str().ok());
    let name = file_name(header.unwrap_or("quoin-export"));
    let Some(target) = app.dialog().file().set_file_name(name).blocking_save_file() else {
        return Ok(false);
    };
    let target = target.into_path().map_err(|e| e.to_string())?;
    std::fs::write(target, bytes).map_err(|e| format!("Cannot save file: {e}"))?;
    Ok(true)
}

fn internal(url: &Url) -> bool {
    url.scheme() == "tauri" || url.scheme() == "blob" || url.host_str() == Some("tauri.localhost")
}

fn main() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .invoke_handler(tauri::generate_handler![save_file])
        .setup(|app| {
            WebviewWindowBuilder::new(app, "main", WebviewUrl::App("index.html".into()))
                .title("Quoin V")
                .inner_size(1280.0, 800.0)
                .min_inner_size(720.0, 520.0)
                .disable_drag_drop_handler()
                .initialization_script(include_str!("bridge.js"))
                .on_navigation(internal)
                .build()?;
            Ok(())
        })
        .run(tauri::generate_context!())
        .expect("Quoin V could not start");
}
