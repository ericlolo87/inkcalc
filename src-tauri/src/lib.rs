use std::fs;
#[tauri::command] fn app_version() -> String { env!("CARGO_PKG_VERSION").into() }
#[tauri::command] fn platform_tag() -> String { std::env::consts::OS.into() }
#[tauri::command] fn read_text(path: String) -> Result<String, String> { fs::read_to_string(&path).map_err(|e| e.to_string()) }
#[tauri::command] fn write_text(path: String, data: String) -> Result<(), String> { fs::write(&path, data).map_err(|e| e.to_string()) }
pub fn run(){
  tauri::Builder::default()
    .invoke_handler(tauri::generate_handler![
            download_url,
            download_path,
            open_url,
            write_b64,app_version, platform_tag, read_text, write_text])
    .run(tauri::generate_context!())
    .expect("error while running inkcalc");
}

fn b64d(s:&str)->Result<Vec<u8>,String>{
  let mut out=Vec::new();let mut buf:u32=0;let mut n=0;
  for c in s.bytes(){let v=match c{b'A'..=b'Z'=>c-b'A',b'a'..=b'z'=>c-b'a'+26,b'0'..=b'9'=>c-b'0'+52,b'+'=>62,b'/'=>63,_=>continue};
    buf=(buf<<6)|v as u32;n+=6;if(n>=8){n-=8;out.push((buf>>n) as u8);}}
  Ok(out)
}
#[tauri::command] fn write_b64(path:String,data:String)->Result<(),String>{
  let b=b64d(&data)?;std::fs::write(&path,b).map_err(|e|e.to_string())
}

#[tauri::command] fn download_path(name: String) -> Result<String, String> {
    let home = std::env::var("HOME").or_else(|_| std::env::var("USERPROFILE")).map_err(|e| e.to_string())?;
    let d = std::path::PathBuf::from(home).join("Downloads");
    std::fs::create_dir_all(&d).ok();
    Ok(d.join(name).to_string_lossy().to_string())
}
#[tauri::command] fn open_url(url: String) -> Result<(), String> {
    #[cfg(target_os = "linux")] let _ = std::process::Command::new("xdg-open").arg(&url).spawn();
    #[cfg(target_os = "windows")] let _ = std::process::Command::new("cmd").args(["/C", "start", "", &url]).spawn();
    Ok(())
}
#[tauri::command] fn download_url(url:String,path:String)->Result<(),String>{
  let st=std::process::Command::new("curl").args(["-fsSL","-o",&path,&url]).status().map_err(|e|e.to_string())?;
  if st.success(){Ok(())}else{Err("download failed".into())}
}
