fn main() {
    // Remote pages (Outlook web) may only call app commands that have explicit permissions.
    tauri_build::try_build(tauri_build::Attributes::new().app_manifest(
        tauri_build::AppManifest::new().commands(&[
            "claude_state",
            "claude_save_settings",
            "claude_run",
            "claude_chat",
            "claude_connect",
            "claude_open_tone_folder",
        ]),
    ))
    .expect("failed to run tauri-build");
}
