//! Runs Claude through the Claude Code CLI (`claude -p`), which uses the user's own
//! Claude plan sign-in, so no API key is needed. Each PC needs Claude Code installed
//! and signed in once (`claude` then `/login`).

use std::io::Write;
use std::path::Path;
use std::process::{Command, Stdio};

#[cfg(windows)]
use std::os::windows::process::CommandExt;
#[cfg(windows)]
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

/// Claude Code takes model aliases.
fn alias(model: &str) -> &'static str {
    if model.contains("haiku") { "haiku" } else if model.contains("sonnet") { "sonnet" } else { "opus" }
}

fn command(work_dir: &Path) -> Command {
    // On Windows the npm install is `claude.cmd`, which has to run through cmd.
    #[cfg(windows)]
    let mut c = {
        let mut c = Command::new("cmd");
        c.args(["/D", "/C", "claude"]).creation_flags(CREATE_NO_WINDOW);
        c
    };
    #[cfg(not(windows))]
    let mut c = Command::new("claude");
    c.current_dir(work_dir);
    c
}

pub fn available(work_dir: &Path) -> bool {
    command(work_dir).arg("--version").stdout(Stdio::null()).stderr(Stdio::null())
        .status().map(|s| s.success()).unwrap_or(false)
}

pub fn call(work_dir: &Path, model: &str, system: &str, user: &str) -> Result<String, String> {
    let prompt_file = work_dir.join("system-prompt.txt");
    std::fs::write(&prompt_file, system).map_err(|e| e.to_string())?;
    let mut child = command(work_dir)
        .args(["-p", "--output-format", "json", "--no-session-persistence", "--strict-mcp-config",
               "--setting-sources", "", "--tools", "", "--model", alias(model), "--system-prompt-file"])
        .arg(&prompt_file)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .map_err(|_| "Claude Code isn't installed on this PC. Install it, run `claude` once to sign in, then try again.".to_string())?;
    child.stdin.take().unwrap().write_all(user.as_bytes()).map_err(|e| e.to_string())?;
    let out = child.wait_with_output().map_err(|e| e.to_string())?;
    let stdout = String::from_utf8_lossy(&out.stdout);
    let v: serde_json::Value = serde_json::from_str(stdout.trim()).map_err(|_| {
        let err = String::from_utf8_lossy(&out.stderr);
        if err.to_lowercase().contains("login") || stdout.to_lowercase().contains("login") {
            "Claude Code isn't signed in on this PC. Open a terminal, run `claude`, and sign in.".to_string()
        } else {
            format!("Claude Code failed: {}", err.trim().chars().take(300).collect::<String>())
        }
    })?;
    let result = v["result"].as_str().unwrap_or("").trim().to_string();
    if v["is_error"] == true || result.is_empty() {
        return Err(if result.is_empty() { "Claude returned an empty result.".into() } else { result });
    }
    Ok(result)
}
