# Claude in the Outlook desktop app: integration plan

## What exists
- **Installed app:** `outlook-windows-app.exe` v0.2.x. A Tauri 2 (Rust + WebView2) window that loads `https://outlook.office.com/mail/`. It uses the window-state plugin and Mica.
- **GitHub:** `Jcodomo/outlook-desktop-installer` has only a README and the installer releases (v0.1.0 to v0.2.3). **No source code is on GitHub or on this PC.**
- So the wrapper has to be rebuilt as a new source repo, `outlook-desk`. It's small: one Tauri window plus the features below.

## Design
```
Outlook web (WebView2)
  └─ injected script (Tauri initialization_script)
       • "Draft with Claude" button in the reply/compose toolbar
       • Tone picker: C (default) / A / B
       • Reads the open thread text from the page
       → invoke("draft_reply", { thread, tone, instruction })
Rust (src-tauri)
  └─ draft_reply command
       • system prompt = chosen section of TONE.md (bundled resource, editable)
       • POST https://api.anthropic.com/v1/messages (reqwest + serde)
       • API key from Windows Credential Manager (keyring crate), never in files
       → returns draft text
  └─ injected script inserts the draft into the compose box. The user edits and clicks Send. **Never auto-sends.**
```

## Claude API details
Rust has no official Anthropic SDK, so the app calls the API with raw HTTP.
- **Model:** `claude-opus-5-5` with `output_config: { effort: "low" }`, because replies are short. Thinking stays adaptive (it can't be disabled on this model). The model can be switched in Settings.
- **Prompt caching:** `cache_control` on the system prompt (the tone guide), so repeat drafts are cheaper.
- **`max_tokens`:** ~2000, since drafts are short.
- **Refusals:** check `stop_reason` before reading the text, and enable server-side `fallbacks: "default"` (beta `server-side-fallback-2026-07-01`).
- **Headers:** `x-api-key` and `anthropic-version`.
- **Privacy:** the thread text goes to Anthropic only when you click the button. Nothing is sent in the background.

## Build steps
1. Scaffold the Tauri 2 app: one window loading Outlook web, window-state and Mica, matching v0.2.3 behavior.
2. Add the `draft_reply` command, the keyring-backed API key, and a Settings dialog (key, model, default tone).
3. Add the injected script: toolbar button, tone picker, thread extraction and draft insertion.
4. Bundle TONE.md as an editable resource. Optional later: a "Refresh tone" button that rebuilds it from Sent Items.
5. Build the NSIS installer as v0.3.0 and publish it to `outlook-desktop-installer` Releases (only once you approve).

## Risks
- Outlook web's page markup changes often, so the button and thread selectors may need occasional fixes.
- API usage is billed to your Anthropic Console account, separate from Claude.ai.
- Loan details in threads go to the API. Check that this is allowed under NAF policy before using it on borrower mail.
