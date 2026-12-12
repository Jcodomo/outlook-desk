# Outlook (with Claude)

Outlook on the web in a Tauri 2 desktop window, with a faint blue **✦** button (bottom right, or Ctrl+Shift+Space) that opens the Claude panel.

**Quick menu:** select text in a message and a small ✦ appears next to it. Click it for Rewrite in tone, Fix grammar, More/Less direct, vague and relaxed, Shorter/Longer, and Change tone. The result replaces the selection right away (Ctrl+Z undoes it). Outlook's normal right-click menu is unchanged.

- **Rewrite in tone** (main button): rewrites your selected text, or the message above your signature, in the chosen tone.
- **More direct / More vague / More relaxed**: adjust the result one small step at a time. Click again to go further.
- **Draft reply**: reads the open thread and writes a reply.
- **Fix grammar**: smallest-possible fixes. Keeps your wording and tone.
- **Tones**: C team blend (default), A A, B B, Professional, Friendly (borrower), Concise, Firm follow-up.
- Results show in the panel first. **Insert** puts them in the compose box. Nothing is ever sent automatically.

## Setup (each PC)
1. Install Claude Code and run `claude` once in a terminal to sign in with your Claude plan. No API key needed. This is the default connection.
2. Optional: in **Settings** you can switch the connection to an Anthropic API key instead (stored in Windows Credential Manager).
3. Pick the model: Opus by default, or Sonnet / Haiku for faster replies.
3. **Edit tone guide** opens `%APPDATA%\com.jcodomo.outlook-desk\TONE.md`. Edits there override the built-in guide.

## Build
```
cd src-tauri
cargo tauri build      # NSIS installer in target/release/bundle/nsis
```

Source layout: `src-tauri/src/main.rs` (window, commands, settings), `src-tauri/src/claude.rs` (tones, prompts, API call), `src-tauri/inject.js` (panel injected into Outlook), `TONE.md` (built-in guide).
