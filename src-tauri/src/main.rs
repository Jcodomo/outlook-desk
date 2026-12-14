#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod claude;
mod claude_code;

use serde::{Deserialize, Serialize};
use std::path::PathBuf;
use tauri::{AppHandle, Manager, WebviewUrl, WebviewWindowBuilder};

const OUTLOOK_URL: &str = "https://outlook.office.com/mail/";
const KEYRING_SERVICE: &str = "outlook-desk-claude";
const KEYRING_USER: &str = "anthropic-api-key";
const DEFAULT_GUIDE: &str = include_str!("../../TONE.md");
const INJECT_JS: &str = include_str!("../inject.js");

#[derive(Serialize, Deserialize, Clone)]
struct Settings {
    model: String,
    tone: String,
    /// "claude_code" (your Claude plan via Claude Code, no key) or "api" (Anthropic API key).
    #[serde(default = "default_backend")]
    backend: String,
}

fn default_backend() -> String {
    "claude_code".into()
}

impl Default for Settings {
    fn default() -> Self {
        Self { model: claude::DEFAULT_MODEL.into(), tone: "C".into(), backend: default_backend() }
    }
}

fn config_dir(app: &AppHandle) -> PathBuf {
    let dir = app.path().app_config_dir().unwrap_or_else(|_| PathBuf::from("."));
    let _ = std::fs::create_dir_all(&dir);
    dir
}

fn load_settings(app: &AppHandle) -> Settings {
    std::fs::read_to_string(config_dir(app).join("settings.json"))
        .ok()
        .and_then(|s| serde_json::from_str(&s).ok())
        .unwrap_or_default()
}

/// A TONE.md in the config folder overrides the built-in guide.
fn load_guide(app: &AppHandle) -> String {
    std::fs::read_to_string(config_dir(app).join("TONE.md")).unwrap_or_else(|_| DEFAULT_GUIDE.to_string())
}

fn key_entry() -> Result<keyring::Entry, String> {
    keyring::Entry::new(KEYRING_SERVICE, KEYRING_USER).map_err(|e| e.to_string())
}

#[derive(Serialize)]
struct UiState {
    has_key: bool,
    claude_code: bool,
    signed_in: bool,
    settings: Settings,
    tones: Vec<(String, String)>,
    models: Vec<String>,
}

#[tauri::command]
fn claude_state(app: AppHandle) -> UiState {
    UiState {
        has_key: key_entry().and_then(|e| e.get_password().map_err(|e| e.to_string())).is_ok(),
        claude_code: claude_code::available(&config_dir(&app)),
        signed_in: claude_code::signed_in(&config_dir(&app)),
        settings: load_settings(&app),
        tones: claude::TONES.iter().map(|t| (t.0.to_string(), t.1.to_string())).collect(),
        models: vec!["claude-opus-5-5".into(), "claude-sonnet-5-5".into(), "claude-haiku-5-5".into()],
    }
}

#[tauri::command]
fn claude_save_settings(app: AppHandle, model: String, tone: String, backend: String, api_key: Option<String>) -> Result<(), String> {
    if let Some(k) = api_key.map(|k| k.trim().to_string()).filter(|k| !k.is_empty()) {
        key_entry()?.set_password(&k).map_err(|e| format!("Could not save the key: {e}"))?;
    }
    let s = Settings { model, tone, backend };
    std::fs::write(config_dir(&app).join("settings.json"), serde_json::to_string_pretty(&s).unwrap())
        .map_err(|e| e.to_string())
}

#[tauri::command]
fn claude_open_tone_folder(app: AppHandle) -> Result<String, String> {
    let dir = config_dir(&app);
    let file = dir.join("TONE.md");
    if !file.exists() {
        std::fs::write(&file, DEFAULT_GUIDE).map_err(|e| e.to_string())?;
    }
    let _ = std::process::Command::new("explorer").arg(&dir).spawn();
    Ok(file.display().to_string())
}

#[tauri::command]
async fn claude_run(app: AppHandle, action: String, tone: String, text: String, instruction: String) -> Result<String, String> {
    if text.trim().is_empty() {
        return Err("There is no text to work with.".into());
    }
    let settings = load_settings(&app);
    // Keep requests a sensible size: long threads are trimmed to the newest part.
    let text: String = text.chars().take(60_000).collect();
    let system = claude::build_system(&action, &tone, &load_guide(&app));
    let user = claude::build_user(&action, &text, &instruction);
    if settings.backend == "api" {
        let key = key_entry()?
            .get_password()
            .map_err(|_| "Add your Anthropic API key in Settings, or switch the connection to your Claude plan.".to_string())?;
        claude::call(&key, &settings.model, &system, &user).await
    } else {
        let dir = config_dir(&app);
        tauri::async_runtime::spawn_blocking(move || claude_code::call(&dir, &settings.model, &system, &user))
            .await
            .map_err(|e| e.to_string())?
    }
}

/// Mailbox chat: the page sends the whole conversation (including tool results) as one transcript.
#[tauri::command]
async fn claude_chat(app: AppHandle, transcript: String) -> Result<String, String> {
    let settings = load_settings(&app);
    let transcript: String = {
        // Keep the newest part if a long conversation grows past ~120k characters.
        let n = transcript.chars().count();
        transcript.chars().skip(n.saturating_sub(120_000)).collect()
    };
    let system = claude::chat_system(&load_guide(&app));
    if settings.backend == "api" {
        let key = key_entry()?
            .get_password()
            .map_err(|_| "Add your Anthropic API key in Settings, or switch the connection to your Claude plan.".to_string())?;
        claude::call(&key, &settings.model, &system, &transcript).await
    } else {
        let dir = config_dir(&app);
        tauri::async_runtime::spawn_blocking(move || claude_code::call(&dir, &settings.model, &system, &transcript))
            .await
            .map_err(|e| e.to_string())?
    }
}

#[tauri::command]
fn claude_connect(app: AppHandle, install: bool) -> Result<(), String> {
    claude_code::connect(&config_dir(&app), install)
}

fn main() {
    tauri::Builder::default()
        .plugin(tauri_plugin_window_state::Builder::default().build())
        .invoke_handler(tauri::generate_handler![claude_state, claude_save_settings, claude_run, claude_chat, claude_connect, claude_open_tone_folder])
        .setup(|app| {
            let window = WebviewWindowBuilder::new(app, "main", WebviewUrl::External(OUTLOOK_URL.parse().unwrap()))
                .title("Outlook")
                .inner_size(1280.0, 860.0)
                .min_inner_size(800.0, 500.0)
                .initialization_script(INJECT_JS)
                // Let Outlook handle dropped files itself (attachments), like in a browser.
                .disable_drag_drop_handler()
                .build()?;
            #[cfg(target_os = "windows")]
            {
                let _ = window_vibrancy::apply_mica(&window, None);
            }
            Ok(())
        })
        .run(tauri::generate_context!())
        .expect("error while running Outlook");
}
