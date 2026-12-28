use std::fs;
#[tauri::command] fn app_version() -> String { env!("CARGO_PKG_VERSION").into() }
#[tauri::command] fn platform_tag() -> String { std::env::consts::OS.into() }
#[tauri::command] fn read_text(path: String) -> Result<String, String> { fs::read_to_string(&path).map_err(|e| e.to_string()) }
#[tauri::command] fn write_text(path: String, data: String) -> Result<(), String> { fs::write(&path, data).map_err(|e| e.to_string()) }
pub fn run(){
  tauri::Builder::default()
    .invoke_handler(tauri::generate_handler![app_version, platform_tag, read_text, write_text])
    .run(tauri::generate_context!())
    .expect("error while running inkcalc");
}
