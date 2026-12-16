// Every tab: snappy, GPU-composited motion. New pages fade in; Outlook dialogs, panels and the
// attachment/PDF previewer open and close in ~120ms instead of Fluent's slower defaults.
(function () {
  if (window.top !== window || window.__claudeMotion) return;
  window.__claudeMotion = true;
  const css = `
    [role="dialog"],[role="alertdialog"],.ms-Modal,.ms-Panel,.ms-Callout,.ms-Layer,.fui-DialogSurface,.fui-Popover,
    [class*="FilePreview"],[class*="filePreview"],[class*="AttachmentPreview"],[data-app-section*="Preview"]{
      animation-duration:.12s!important;transition-duration:.12s!important;animation-delay:0s!important;transition-delay:0s!important;
      will-change:transform,opacity;backface-visibility:hidden}
    [role="dialog"] *,.ms-Modal *,.ms-Panel *,.fui-DialogSurface *{animation-delay:0s!important}
    `;
  const add = () => {
    if (document.getElementById('claude-motion')) return;
    const st = document.createElement('style'); st.id = 'claude-motion'; st.textContent = css;
    (document.head || document.documentElement).appendChild(st);
  };
  if (document.documentElement) add(); else document.addEventListener('readystatechange', add, { once: true });
})();

// Work OneDrive page (https://<org>-my.sharepoint.com/personal/<user>/...): lists folders for the
// attachment picker and uploads files the app queues, using this page's own sign-in.
(function () {
  if (window.top !== window || window.__claudeCloud || !/-my\.sharepoint\.com$/i.test(location.hostname)) return;
  if (!window.__TAURI_INTERNALS__) return;
  window.__claudeCloud = true;
  const invoke = (cmd, args) => window.__TAURI_INTERNALS__.invoke(cmd, args || {});
  let web = '', root = '';
  // The page address may not include /personal/<user>; ask SharePoint for the personal site.
  async function findSite() {
    if (web) return;
    const m = location.pathname.match(/^\/personal\/[^/]+/i);
    let path = m && m[0];
    if (!path) {
      const r = await fetch(location.origin + '/_api/SP.UserProfiles.PeopleManager/GetMyProperties?$select=PersonalUrl',
        { headers: { Accept: 'application/json;odata=nometadata' }, credentials: 'include' });
      const u = r.ok && (await r.json()).PersonalUrl;
      if (!u) throw new Error('no personal site');
      path = new URL(u).pathname.replace(/\/$/, '');
    }
    web = location.origin + path;
    root = path + '/Documents';
  }
  const q = (p) => encodeURIComponent(p.replace(/'/g, "''"));
  const J = { Accept: 'application/json;odata=nometadata' };
  const log = (msg) => invoke('debug_log', { msg: 'onedrive: ' + msg }).catch(() => {});
  // The site a server-relative path belongs to (yours, or a coworker's for shared folders).
  const webOf = (path) => location.origin + ((path.match(/^\/(personal|sites|teams)\/[^/]+/i) || [''])[0]);
  const digests = {};
  async function getDigest(w) {
    const d = digests[w];
    if (d && Date.now() - d.at < 20 * 60e3) return d.v;
    const r = await fetch(w + '/_api/contextinfo', { method: 'POST', headers: J, credentials: 'include' });
    if (!r.ok) throw new Error('sign-in check failed (' + r.status + ')');
    digests[w] = { v: (await r.json()).FormDigestValue, at: Date.now() };
    return digests[w].v;
  }
  async function subfolders(path) {
    const r = await fetch(webOf(path) + "/_api/web/GetFolderByServerRelativeUrl('" + q(path) + "')/Folders?$select=Name,ServerRelativeUrl&$top=5000", { headers: J, credentials: 'include' });
    if (!r.ok) return [];
    const libRoot = /^\/(personal|sites|teams)\/[^/]+\/[^/]+$/i.test(path);
    return ((await r.json()).value || []).filter((f) => !(libRoot && f.Name === 'Forms'));
  }
  // Folders shared with you and added to My files ("Add shortcut to My files").
  async function shortcuts() {
    try {
      const H = { Accept: 'application/json', Prefer: 'Include-Feature=AddToOneDrive' };
      const r = await fetch(web + '/_api/v2.1/drive/root/children?$top=999', { headers: H, credentials: 'include' });
      if (!r.ok) { log('shortcut list ' + r.status); return []; }
      const v = (await r.json()).value || [];
      const out = [];
      for (const i of v.filter((x) => x.remoteItem && x.remoteItem.folder)) {
        let url = i.remoteItem.webUrl;
        const ri = i.remoteItem, drive = ri.parentReference && ri.parentReference.driveId;
        if (!url && drive) {
          // The shortcut doesn't carry the address: ask the shared item itself.
          const t = await fetch(web + '/_api/v2.1/drives/' + encodeURIComponent(drive) + '/items/' + encodeURIComponent(ri.id) + '?$select=webUrl', { headers: H, credentials: 'include' });
          if (t.ok) url = (await t.json()).webUrl;
          else log('shortcut lookup ' + i.name + ' ' + t.status);
        }
        if (url) out.push({ name: i.name.replace(/_'s /, "'s "), path: decodeURIComponent(new URL(url).pathname).replace(/\/$/, '') });
      }
      log('shortcuts ' + out.map((s) => s.name + ' -> ' + s.path).join(' | '));
      return out;
    } catch (e) { log('shortcut error ' + e); return []; }
  }
  async function walk(top, prefix, out) {
    let level = [top];
    for (let depth = 0; depth < 5 && level.length && out.length < 6000; depth++) {
      const next = [];
      for (let i = 0; i < level.length; i += 8) {
        const got = await Promise.all(level.slice(i, i + 8).map(subfolders));
        got.flat().forEach((f) => {
          const rel = f.ServerRelativeUrl.slice(top.length + 1);
          out.push(prefix ? prefix + '/' + rel : rel);
          next.push(f.ServerRelativeUrl);
        });
      }
      level = next;
    }
  }
  async function listFolders() {
    await findSite();
    const out = [];
    await walk(root, '', out);
    const shared = await shortcuts();
    const map = {};
    for (const s of shared) {
      map[s.name] = s.path;
      out.push(s.name);
      await walk(s.path, s.name, out);
    }
    out.sort((a, b) => a.toLowerCase().localeCompare(b.toLowerCase()));
    await invoke('cloud_folders_set', { root, folders: out, shortcuts: map });
    log('folders ' + out.length);
  }
  const suffixed = (name, n) => { const i = name.lastIndexOf('.'); return i > 0 ? name.slice(0, i) + ' (' + n + ')' + name.slice(i) : name + ' (' + n + ')'; };
  async function upload(it) {
    await findSite();
    const body = await invoke('cloud_file', { id: it.id });
    for (let n = 1; n < 50; n++) {
      const name = n === 1 ? it.name : suffixed(it.name, n);
      const w = webOf(it.folder);
      const r = await fetch(w + "/_api/web/GetFolderByServerRelativeUrl('" + q(it.folder) + "')/Files/add(url='" + q(name) + "',overwrite=false)", {
        method: 'POST', credentials: 'include', headers: Object.assign({ 'X-RequestDigest': await getDigest(w) }, J), body,
      });
      if (r.ok) return name;
      const t = await r.text();
      if (!/exist/i.test(t)) throw new Error('upload failed (' + r.status + ') ' + t.slice(0, 160));
    }
    throw new Error('too many files with that name');
  }
  let busy = false;
  setInterval(async () => {
    if (busy) return;
    busy = true;
    try {
      for (let it = await invoke('cloud_next'); it; it = await invoke('cloud_next')) {
        try { const name = await upload(it); await invoke('cloud_result', { id: it.id, ok: true, name, err: '' }); }
        catch (e) { await invoke('cloud_result', { id: it.id, ok: false, name: it.name, err: String(e.message || e) }); }
      }
    } catch (_) {}
    busy = false;
  }, 1500);
  const refresh = () => listFolders().catch(() => {});
  setTimeout(refresh, 3000);
  setInterval(refresh, 10 * 60e3);
})();

// Claude panel injected into Outlook on the web.
// Outlook enforces Trusted Types, so this file never uses innerHTML: DOM APIs and textContent only.
(function () {
  if (window.top !== window || window.__claudePanel || !/(^|\.)outlook\.(office|office365|live|cloud)\./.test(location.hostname + '.')) return;
  window.__claudePanel = true;
  try { window.__TAURI_INTERNALS__.invoke('debug_log', { msg: 'inject start ' + location.href.slice(0, 80) }).catch((e) => console.warn('debug_log', e)); } catch (e) { console.warn(e); }
  window.addEventListener('error', (e) => { try { window.__TAURI_INTERNALS__.invoke('debug_log', { msg: 'page error: ' + e.message + ' @' + e.lineno }); } catch (_) {} });

  const invoke = (cmd, args) => window.__TAURI_INTERNALS__.invoke(cmd, args || {});

  // ---------- Outlook DOM helpers ----------
  const visible = (el) => { const r = el.getBoundingClientRect(); return r.width > 40 && r.height > 20; };
  let lastEditor = null;
  let savedRange = null;

  function editors() {
    return [...document.querySelectorAll('div[contenteditable="true"]')]
      .filter((el) => visible(el) && !el.closest('#claude-host'))
      .filter((el) => /body|message/i.test(el.getAttribute('aria-label') || '') || el.getAttribute('role') === 'textbox');
  }
  function currentEditor() {
    const list = editors();
    if (lastEditor && list.includes(lastEditor)) return lastEditor;
    return list.sort((a, b) => b.clientHeight * b.clientWidth - a.clientHeight * a.clientWidth)[0] || null;
  }
  document.addEventListener('focusin', (e) => {
    const ed = e.target.closest && e.target.closest('div[contenteditable="true"]');
    if (ed && !ed.closest('#claude-host')) lastEditor = ed;
  }, true);
  document.addEventListener('selectionchange', () => {
    const sel = document.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const r = sel.getRangeAt(0);
    const ed = r.commonAncestorContainer.parentElement && r.commonAncestorContainer.parentElement.closest('div[contenteditable="true"]');
    if (ed && !ed.closest('#claude-host')) { lastEditor = ed; savedRange = r.collapsed ? null : r.cloneRange(); }
  });

  // Where the user's own text ends: signature or quoted earlier mail.
  function bodyBoundary(ed) {
    return ed.querySelector('#Signature, [id$="_Signature"], [id="signature"], #appendonsend, #divRplyFwdMsg, hr');
  }
  function bodyRange(ed) {
    const r = document.createRange();
    r.setStart(ed, 0);
    const stop = bodyBoundary(ed);
    if (stop) r.setEndBefore(stop); else r.setEnd(ed, ed.childNodes.length);
    return r;
  }
  function rangeText(r) {
    const box = document.createElement('div');
    box.style.cssText = 'position:fixed;left:-99999px;top:0;white-space:pre-wrap;width:800px';
    box.appendChild(r.cloneContents());
    document.body.appendChild(box);
    const t = box.innerText;
    box.remove();
    return t.trim();
  }
  function threadText() {
    const pane = document.querySelector('[aria-label="Reading Pane"], #ReadingPaneContainerId, [role="main"]') || document.body;
    return pane.innerText.trim();
  }
  function insertInto(range, text) {
    const sel = document.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
    const lines = text.split('\n');
    lines.forEach((line, i) => {
      if (i > 0) document.execCommand('insertParagraph');
      if (line) document.execCommand('insertText', false, line);
    });
  }

  // ---------- UI (shadow DOM so Outlook styles don't leak in) ----------
  const host = document.createElement('div');
  host.id = 'claude-host';
  const root = host.attachShadow({ mode: 'open' });
  const el = (tag, props, ...kids) => {
    const n = document.createElement(tag);
    Object.assign(n, props || {});
    kids.forEach((k) => n.append(k));
    return n;
  };

  const style = el('style');
  style.textContent = `
    :host{all:initial}
    *{box-sizing:border-box;font-family:"Segoe UI",system-ui,sans-serif}
    .fab{position:fixed;right:14px;bottom:14px;z-index:2147483646;width:28px;height:28px;border:0;border-radius:50%;padding:0;
      background:rgba(71,158,245,.10);color:#479ef5;font-size:18px;line-height:28px;cursor:pointer;opacity:.65;transition:opacity .15s,background .15s}
    .fab:hover{opacity:.9;background:rgba(71,158,245,.12)}
    .panel{position:fixed;right:18px;bottom:62px;z-index:2147483647;width:400px;max-height:78vh;overflow:auto;
      background:#fff;color:#1f1f1f;border:1px solid #d6d6d6;border-radius:10px;padding:12px;box-shadow:0 8px 30px rgba(0,0,0,.25);font-size:13px}
    .panel[hidden]{display:none}
    @media (prefers-color-scheme: dark){.panel{background:#252423;color:#f3f2f1;border-color:#484644}
      textarea,input,select{background:#1b1a19!important;color:#f3f2f1!important;border-color:#605e5c!important}
      button.p{background:#0f6cbd;border-color:#0f6cbd;color:#fff}.link{color:#479ef5}}
    .row{display:flex;gap:6px;align-items:center;margin:6px 0}
    .row > *{flex:1}
    h3{margin:0 0 6px;font-size:14px;display:flex;justify-content:space-between;align-items:center}
    label{font-size:12px;opacity:.8}
    select,input,textarea{width:100%;font-size:13px;padding:6px;border:1px solid #c8c6c4;border-radius:6px}
    textarea{min-height:150px;resize:vertical}
    button.b{border:1px solid rgba(128,128,128,.55);background:rgba(128,128,128,.14);color:inherit;border-radius:6px;padding:6px 8px;cursor:pointer;font-size:13px}
    button.p{background:#0f6cbd;border-color:#0f6cbd;color:#fff}
    button.b:disabled{opacity:.5;cursor:default}
    .link{background:none;border:0;color:#0f6cbd;cursor:pointer;font-size:12px;padding:0}
    .status{font-size:12px;min-height:16px;margin:4px 0}
    .err{color:#c50f1f}
    .hint{font-size:11px;opacity:.7}
    .log{height:46vh;overflow:auto;border:1px solid rgba(128,128,128,.35);border-radius:6px;padding:6px;margin:6px 0}
    .msg{white-space:pre-wrap;margin:6px 0;padding:6px 8px;border-radius:6px;font-size:13px;line-height:1.4}
    .msg.u{background:rgba(71,158,245,.16);margin-left:30px}
    .msg.a{background:rgba(128,128,128,.12)}
    .msg.t{font-size:11px;opacity:.65;padding:0 8px;background:none}
    .acts{display:flex;gap:6px;margin-top:4px}
    .acts button{font-size:11px;padding:2px 8px}
  `;

  const fab = el('button', { className: 'fab', textContent: '✦', title: 'Claude (Ctrl+Shift+Space)' });
  const panel = el('div', { className: 'panel', hidden: true });

  // Main view
  const toneSel = el('select');
  const instr = el('input', { placeholder: 'Optional: what to say or change (e.g. "ask for the W2s by Friday")' });
  const bRewrite = el('button', { className: 'b p', textContent: 'Rewrite in tone' });
  const bDraft = el('button', { className: 'b', textContent: 'Draft reply' });
  const bDirect = el('button', { className: 'b', textContent: 'More direct' });
  const bVague = el('button', { className: 'b', textContent: 'More vague' });
  const bRelaxed = el('button', { className: 'b', textContent: 'More relaxed' });
  const bGrammar = el('button', { className: 'b', textContent: 'Fix grammar' });
  const bCheck = el('button', { className: 'b', textContent: 'Checklist', title: 'Make a "- " checklist from the text, in the selected tone' });
  const status = el('div', { className: 'status' });
  const out = el('textarea', { placeholder: 'The result appears here. You can edit it before inserting.' });
  const bInsert = el('button', { className: 'b p', textContent: 'Insert', disabled: true });
  const bCopy = el('button', { className: 'b', textContent: 'Copy', disabled: true });
  const bAgain = el('button', { className: 'b', textContent: 'Try again', disabled: true });
  const gear = el('button', { className: 'link', textContent: 'Settings' });
  const chatLink = el('button', { className: 'link', textContent: 'Chat', style: 'margin-right:12px' });
  const mainView = el('div', {},
    el('h3', {}, el('span', { textContent: 'Claude' }), el('span', {}, chatLink, gear)),
    el('label', { textContent: 'Tone' }), toneSel,
    el('div', { className: 'row' }, bRewrite, bGrammar, bCheck, bDraft),
    instr, status, out,
    el('div', { className: 'row' }, bDirect, bVague, bRelaxed),
    el('div', { className: 'row' }, bInsert, bCopy, bAgain),
    el('div', { className: 'hint', textContent: 'Rewrite and Fix grammar use your selected text in the compose box, or the whole message above your signature. More direct / vague / relaxed adjust the result one step at a time; click again to go further. Nothing is sent: you always click Send yourself.' })
  );

  // Settings view
  const backendSel = el('select');
  const ccState = el('div', { className: 'hint' });
  const keyIn = el('input', { type: 'password', placeholder: 'Paste a new key to replace the saved one', autocomplete: 'off' });
  const keyState = el('div', { className: 'hint' });
  const modelSel = el('select');
  const defTone = el('select');
  const bSave = el('button', { className: 'b p', textContent: 'Save' });
  const bBack = el('button', { className: 'b', textContent: 'Back' });
  const bGuide = el('button', { className: 'link', textContent: 'Edit tone guide (TONE.md)' });
  const setStatus = el('div', { className: 'status' });
  const settingsView = el('div', { hidden: true },
    el('h3', {}, el('span', { textContent: 'Claude settings' })),
    el('label', { textContent: 'Connection' }), backendSel, ccState,
    el('label', { textContent: 'Anthropic API key (only for the API key connection; stored in Windows Credential Manager)' }), keyIn, keyState,
    el('label', { textContent: 'Model' }), modelSel,
    el('label', { textContent: 'Default tone' }), defTone,
    el('div', { className: 'row' }, bGuide),
    setStatus,
    el('div', { className: 'row' }, bSave, bBack)
  );
  // Chat view
  const log = el('div', { className: 'log' });
  const chatIn = el('textarea', { placeholder: 'Ask about your email, e.g. "what do I still owe people today?", "summarize this thread", "find the Lapka lock emails"', style: 'min-height:60px' });
  const bSend = el('button', { className: 'b p', textContent: 'Send' });
  const bClear = el('button', { className: 'b', textContent: 'New chat' });
  const writeLink = el('button', { className: 'link', textContent: 'Write' });
  const chatView = el('div', { hidden: true },
    el('h3', {}, el('span', { textContent: 'Claude chat' }), writeLink),
    log, chatIn,
    el('div', { className: 'row' }, bSend, bClear),
    el('div', { className: 'hint', textContent: 'Claude can read the open email, list, search and open messages. It never sends, deletes or moves anything. Enter sends, Shift+Enter adds a line.' })
  );
  panel.append(mainView, settingsView, chatView);
  root.append(style, fab, panel);

  const fill = (sel, items, value) => {
    sel.replaceChildren(...items.map(([v, label]) => el('option', { value: v, textContent: label })));
    if (value) sel.value = value;
  };

  let state = null;
  async function refresh() {
    state = await invoke('claude_state');
    fill(toneSel, state.tones, toneSel.value || state.settings.tone);
    fill(defTone, state.tones, state.settings.tone);
    fill(modelSel, state.models.map((m) => [m, m]), state.settings.model);
    fill(backendSel, [['claude_code', 'My Claude plan (Claude Code, no API key)'], ['api', 'Anthropic API key']], state.settings.backend);
    ccState.textContent = state.claude_code ? 'Claude Code found on this PC.' : 'Claude Code not found: install it and run `claude` once to sign in.';
    keyState.textContent = state.has_key ? 'A key is saved.' : 'No key saved yet.';
  }

  function showSettings(on) { settingsView.hidden = !on; mainView.hidden = on; if (typeof chatView !== 'undefined') chatView.hidden = true; }
  function say(node, msg, isErr) { node.textContent = msg; node.className = 'status' + (isErr ? ' err' : ''); }

  // ---------- Actions ----------
  let last = null; // { action, range, ed }
  async function run(action) {
    if (!state) await refresh();
    if (state.settings.backend === 'api' && !state.has_key) { showSettings(true); say(setStatus, 'Add your API key, or switch the connection to your Claude plan.', true); return; }
    if (state.settings.backend !== 'api' && !state.claude_code) { showSettings(true); say(setStatus, 'Claude Code is not installed or not on PATH on this PC.', true); return; }
    const ed = currentEditor();
    let text, range = null;
    const adjust = action.startsWith('more_');
    if (adjust && out.value.trim() && last) {
      text = out.value;
      range = last.range; // insert still replaces the original text
    } else if (action === 'draft') {
      text = threadText();
      if (ed) { range = document.createRange(); range.setStart(ed, 0); range.collapse(true); }
    } else {
      if (!ed) { say(status, 'Open a reply or new message first, then try again.', true); return; }
      if (savedRange && ed.contains(savedRange.commonAncestorContainer)) range = savedRange.cloneRange();
      else range = bodyRange(ed);
      text = rangeText(range);
      if (!text) {
        // The boundary may sit before the user's text: fall back to the whole editor minus the signature.
        const stop = bodyBoundary(ed);
        const all = (ed.innerText || '').trim();
        const sig = stop ? (stop.innerText || '').trim() : '';
        const cut = sig && all.endsWith(sig) ? all.slice(0, all.length - sig.length).trim() : (sig && all.indexOf(sig) > 0 ? all.slice(0, all.indexOf(sig)).trim() : '');
        try { invoke('debug_log', { msg: 'empty body: ed ' + ed.tagName + '#' + ed.id + ' len ' + all.length + ' stop ' + (stop ? stop.tagName + '#' + stop.id : 'none') + ' editors ' + editors().length }); } catch (e) {}
        if (cut) { text = cut; range = document.createRange(); range.selectNodeContents(ed); if (stop) range.setEndBefore(stop); }
      }
      if (!text) { say(status, 'The message is empty. Type something first.', true); return; }
    }
    last = { action, range, ed: (adjust && last && out.value.trim()) ? last.ed : ed };
    [bDraft, bRewrite, bGrammar, bCheck, bDirect, bVague, bRelaxed, bInsert, bCopy, bAgain].forEach((b) => (b.disabled = true));
    say(status, action === 'grammar' ? 'Fixing grammar…' : action === 'rewrite' ? 'Rewriting…' : action === 'checklist' ? 'Making a checklist…' : adjust ? 'Adjusting…' : 'Drafting…');
    try {
      out.value = await invoke('claude_run', { action, tone: toneSel.value, text, instruction: instr.value });
      say(status, ed ? 'Done. Review it, then Insert.' : 'Done. Click Reply in Outlook, then Insert, or Copy it.');
      bInsert.disabled = false; bCopy.disabled = false;
    } catch (e) {
      say(status, String(e), true);
    } finally {
      [bDraft, bRewrite, bGrammar, bCheck, bDirect, bVague, bRelaxed].forEach((b) => (b.disabled = false));
      bAgain.disabled = false;
    }
  }

  bDraft.onclick = () => run('draft');
  bRewrite.onclick = () => run('rewrite');
  bGrammar.onclick = () => run('grammar');
  bCheck.onclick = () => run('checklist');
  bDirect.onclick = () => run('more_direct');
  bVague.onclick = () => run('more_vague');
  bRelaxed.onclick = () => run('more_relaxed');
  bAgain.onclick = () => last && run(last.action);
  bCopy.onclick = async () => { await navigator.clipboard.writeText(out.value); say(status, 'Copied.'); };
  bInsert.onclick = () => {
    let ed = last && last.ed && document.contains(last.ed) ? last.ed : currentEditor();
    if (!ed) { say(status, 'Open a reply or new message first.', true); return; }
    let range = last && last.range && last.ed === ed ? last.range : null;
    if (!range) { range = document.createRange(); range.setStart(ed, 0); range.collapse(true); }
    ed.focus();
    insertInto(range, out.value);
    savedRange = null;
    say(status, 'Inserted. Nothing has been sent.');
  };

  // ---------- Chat with mailbox tools ----------
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const cap = (t, n) => (t.length > n ? t.slice(0, n) + '\n[…trimmed]' : t);
  let lastList = [];
  function listMessages() {
    lastList = [...document.querySelectorAll('[role="listbox"] [role="option"]')].filter(visible);
    if (!lastList.length) return 'No messages are visible in the message list.';
    return lastList.slice(0, 40).map((o, i) => (i + 1) + '. ' + o.innerText.replace(/\s*\n\s*/g, ' | ').slice(0, 300)).join('\n');
  }
  async function runTool(t) {
    switch (t.name) {
      case 'read_open_email': {
        const txt = threadText();
        return cap(txt || 'No email is open.', 20000);
      }
      case 'list_messages': return listMessages();
      case 'search': {
        const box = document.querySelector('#topSearchInput, input[aria-label^="Search"], input[placeholder^="Search"]');
        if (!box) return 'Could not find the Outlook search box.';
        box.focus();
        Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(box, String(t.query || ''));
        box.dispatchEvent(new Event('input', { bubbles: true }));
        await sleep(300);
        box.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
        await sleep(3500);
        return 'Search results for "' + t.query + '":\n' + listMessages();
      }
      case 'open_message': {
        const o = lastList[(t.index | 0) - 1];
        if (!o || !document.contains(o)) return 'That message is no longer in the list; list or search again.';
        o.click();
        await sleep(2500);
        return cap(threadText(), 20000);
      }
      case 'open_folder': {
        const want = String(t.folder || '').toLowerCase();
        const f = [...document.querySelectorAll('[role="treeitem"]')].find((n) => (n.innerText.split('\n')[0] || '').trim().toLowerCase() === want);
        if (!f) return 'Folder not found: ' + t.folder;
        (f.querySelector('[role="link"], span') || f).click();
        await sleep(2500);
        return 'Folder ' + t.folder + ':\n' + listMessages();
      }
      default: return 'Unknown tool: ' + t.name;
    }
  }
  const toolLabel = (t) => ({ read_open_email: 'Reading the open email', list_messages: 'Looking at the message list', search: 'Searching "' + t.query + '"', open_message: 'Opening message ' + t.index, open_folder: 'Opening ' + t.folder }[t.name] || t.name);

  let transcript = [];
  function addMsg(kind, text) {
    const m = el('div', { className: 'msg ' + kind, textContent: text });
    if (kind === 'a') {
      const c = el('button', { className: 'b', textContent: 'Copy' });
      c.onclick = () => navigator.clipboard.writeText(text);
      const ins = el('button', { className: 'b', textContent: 'Insert in reply' });
      ins.onclick = () => {
        const ed = currentEditor();
        if (!ed) { ins.textContent = 'Open a reply first'; return; }
        const r = document.createRange(); r.setStart(ed, 0); r.collapse(true);
        ed.focus(); insertInto(r, text); ins.textContent = 'Inserted';
      };
      m.append(el('div', { className: 'acts' }, c, ins));
    }
    log.append(m);
    log.scrollTop = log.scrollHeight;
  }
  let chatBusy = false;
  async function sendChat() {
    const q = chatIn.value.trim();
    if (!q || chatBusy) return;
    if (!state) await refresh();
    if (state.settings.backend === 'api' && !state.has_key) { addMsg('t', 'Add an API key in Settings, or switch to your Claude plan.'); return; }
    chatBusy = true; bSend.disabled = true; chatIn.value = '';
    addMsg('u', q);
    transcript.push('User: ' + q);
    try {
      for (let step = 0; step < 9; step++) {
        addMsg('t', step ? 'Thinking…' : 'Claude is thinking…');
        const reply = (await invoke('claude_chat', { transcript: transcript.join('\n\n') })).trim();
        log.lastChild.remove();
        const m = reply.match(/^TOOL\s*(\{[\s\S]*\})\s*$/);
        if (!m) { transcript.push('Assistant: ' + reply); addMsg('a', reply); break; }
        let tool;
        try { tool = JSON.parse(m[1]); } catch (_) { transcript.push('Assistant: ' + reply, 'Tool result: invalid JSON, try again.'); continue; }
        addMsg('t', '› ' + toolLabel(tool) + '…');
        const result = await runTool(tool);
        transcript.push('Assistant: ' + reply, 'Tool result (' + tool.name + '):\n' + result);
        if (step === 8) addMsg('t', 'Stopped after 8 steps. Ask a narrower question.');
      }
    } catch (e) {
      addMsg('t', String(e));
    } finally {
      chatBusy = false; bSend.disabled = false; chatIn.focus();
    }
  }
  bSend.onclick = sendChat;
  chatIn.addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); sendChat(); } });
  bClear.onclick = () => { transcript = []; log.replaceChildren(); };
  const showChat = (on) => { chatView.hidden = !on; mainView.hidden = on; settingsView.hidden = true; if (on) chatIn.focus(); };
  chatLink.onclick = () => showChat(true);
  writeLink.onclick = () => showChat(false);

  gear.onclick = async () => { await refresh(); showSettings(true); say(setStatus, ''); };
  bBack.onclick = () => showSettings(false);
  bGuide.onclick = async () => {
    try { const p = await invoke('claude_open_tone_folder'); say(setStatus, 'Edit ' + p + ', then save it. Changes apply to the next request.'); }
    catch (e) { say(setStatus, String(e), true); }
  };
  bSave.onclick = async () => {
    try {
      await invoke('claude_save_settings', { model: modelSel.value, tone: defTone.value, backend: backendSel.value, apiKey: keyIn.value || null });
      keyIn.value = '';
      await refresh();
      toneSel.value = defTone.value;
      say(setStatus, 'Saved.');
    } catch (e) { say(setStatus, String(e), true); }
  };

  // ---------- Connect Claude popup (install + sign in on any PC) ----------
  const cTitle = el('div', { style: 'font-weight:600;font-size:14px;margin-bottom:6px' });
  const cText = el('div', { className: 'hint', style: 'font-size:12px;opacity:.85;margin-bottom:10px' });
  const cGo = el('button', { className: 'b p' });
  const cCheck = el('button', { className: 'b', textContent: 'Check again' });
  const cApi = el('button', { className: 'link', textContent: 'Use an API key instead' });
  const connectView = el('div', { hidden: true },
    el('h3', {}, el('span', { textContent: 'Connect Claude' })),
    cTitle, cText, el('div', { className: 'row' }, cGo, cCheck), el('div', { style: 'margin-top:8px' }, cApi));
  panel.append(connectView);
  function needsConnect() {
    return state && state.settings.backend !== 'api' && !(state.claude_code && state.signed_in);
  }
  function showConnect(on) {
    connectView.hidden = !on;
    if (on) { mainView.hidden = true; settingsView.hidden = true; chatView.hidden = true; }
    else if (mainView.hidden && settingsView.hidden && chatView.hidden) mainView.hidden = false;
    if (!on) return;
    const install = !state.claude_code;
    cTitle.textContent = install ? 'Claude Code not installed' : 'Sign in to Claude';
    cText.textContent = install
      ? 'Click below. A window installs Claude Code, then your browser opens to sign in with your Claude account. Takes about a minute.'
      : 'Click below and your browser opens to sign in with your Claude account. Come back and click Check again.';
    cGo.textContent = install ? 'Install and sign in' : 'Sign in';
    cGo.onclick = async () => {
      cGo.disabled = true;
      try { await invoke('claude_connect', { install }); cText.textContent = 'Finish in the window and browser that opened, then click Check again.'; }
      catch (e) { cText.textContent = String(e); }
      cGo.disabled = false;
    };
  }
  cCheck.onclick = async () => {
    cCheck.disabled = true; cCheck.textContent = 'Checking…';
    try { await refresh(); } catch (_) {}
    cCheck.disabled = false; cCheck.textContent = 'Check again';
    if (needsConnect()) { showConnect(true); cText.textContent = 'Not connected yet. ' + cText.textContent; }
    else showConnect(false);
  };
  cApi.onclick = () => { showConnect(false); showSettings(true); };

  const toggle = async () => {
    panel.hidden = !panel.hidden;
    if (!panel.hidden) {
      try { await refresh(); } catch (e) { say(status, String(e), true); }
      showConnect(needsConnect());
    }
  };
  // Keep the compose selection when clicking the button.
  fab.addEventListener('mousedown', (e) => e.preventDefault());
  fab.onclick = toggle;
  document.addEventListener('keydown', (e) => {
    if (e.ctrlKey && e.shiftKey && e.code === 'Space') { e.preventDefault(); toggle(); }
  }, true);

  // ---------- Quick menu on selected text (Outlook's own right-click menu is untouched) ----------
  const qStyle = el('style');
  qStyle.textContent = `
    .chip{position:fixed;z-index:2147483647;border:1px solid #9fc3ea;border-radius:13px;height:26px;padding:0 10px;
      background:#fff;color:#0b5cad;font-size:12px;font-weight:600;cursor:pointer;box-shadow:0 3px 10px rgba(16,32,56,.18);
      animation:cdq .11s cubic-bezier(.2,.8,.2,1)}
    .chip:hover{background:#eef4fb;border-color:#0b5cad}
    .chip[hidden],.qm[hidden],.toast[hidden]{display:none}
    .qm{position:fixed;z-index:2147483647;width:250px;background:rgba(232,242,253,.78);color:#0b2a4a;border:1px solid rgba(71,158,245,.35);border-radius:8px;max-height:75vh;overflow:auto;
      padding:6px;box-shadow:0 8px 24px rgba(15,60,110,.22);font-size:13px;backdrop-filter:blur(14px) saturate(1.3)}
    @media (prefers-color-scheme: dark){.qm{background:rgba(16,38,64,.72);color:#e3efff;border-color:rgba(71,158,245,.4)}}
    .qi{display:block;width:100%;text-align:left;border:0;background:none;color:inherit;padding:6px 8px;border-radius:5px;cursor:pointer;font-size:13px}
    .qi:hover,.qs:hover{background:rgba(71,158,245,.2)}
    .qrow{display:flex;align-items:center;gap:4px;padding:2px 8px}
    .qrow span{flex:1;opacity:.85}
    .qs{border:1px solid rgba(71,158,245,.45);background:none;color:inherit;border-radius:5px;padding:2px 8px;cursor:pointer;font-size:12px}
    .qin{animation:cdq .11s cubic-bezier(.2,.8,.2,1)}
    @keyframes cdq{from{opacity:0;transform:translateY(-4px) scale(.98)}to{opacity:1;transform:none}}
    .qsep{height:1px;background:rgba(71,158,245,.3);margin:4px 0}
    .qhead{font-size:11px;opacity:.65;padding:4px 8px 2px}
    .toast{position:fixed;z-index:2147483647;left:50%;bottom:24px;transform:translateX(-50%);background:#323130;color:#fff;
      padding:7px 14px;border-radius:6px;font-size:12px;box-shadow:0 4px 14px rgba(0,0,0,.3)}
  `;
  const chip = el('button', { className: 'chip', textContent: '✦ Claude', title: 'Claude: rewrite, adjust or fix this text', hidden: true });
  const qm = el('div', { className: 'qm', hidden: true });
  const toast = el('div', { className: 'toast', hidden: true });
  root.append(qStyle, chip, qm, toast);

  let qRange = null, qEditor = null, toastTimer = null;
  const showToast = (msg, ms) => {
    toast.textContent = msg; toast.hidden = false;
    clearTimeout(toastTimer);
    if (ms) toastTimer = setTimeout(() => (toast.hidden = true), ms);
  };
  const hideQuick = () => { chip.hidden = true; qm.hidden = true; };

  async function quick(action, tone) {
    hideQuick();
    if (!qRange || !qEditor) return;
    if (!state) await refresh();
    if (state.settings.backend === 'api' && !state.has_key) { showToast('Add an API key in Claude Settings, or switch to your Claude plan.', 4000); return; }
    const range = qRange.cloneRange(), ed = qEditor;
    const text = rangeText(range);
    if (!text) return;
    showToast('Claude is working…');
    try {
      const result = await invoke('claude_run', { action, tone: tone || toneSel.value || state.settings.tone, text, instruction: '' });
      if (!document.contains(ed)) { await navigator.clipboard.writeText(result); showToast('The message closed, so the result was copied instead.', 4000); return; }
      ed.focus();
      insertInto(range, result);
      showToast('Done. Press Ctrl+Z to undo.', 3000);
    } catch (e) {
      showToast(String(e), 5000);
    }
  }

  const item = (label, fn) => { const b = el('button', { className: 'qi', textContent: label }); b.onclick = fn; return b; };
  const pair = (label, more, less, moreLabel, lessLabel) => {
    const m = el('button', { className: 'qs', textContent: moreLabel || 'More' }); m.onclick = () => quick(more);
    const l = el('button', { className: 'qs', textContent: lessLabel || 'Less' }); l.onclick = () => quick(less);
    return el('div', { className: 'qrow' }, el('span', { textContent: label }), m, l);
  };
  // One menu for everything: selection edits (when text is selected) and the Claude email actions.
  function buildMenu(hasSel) {
    const tones = (state && state.tones) || [];
    const parts = [];
    if (hasSel) {
      parts.push(
        el('div', { className: 'qhead', textContent: 'Rewrite selection' }),
        ...tones.map(([id, label]) => item(label, () => quick('rewrite', id))),
        el('div', { className: 'qsep' }),
        item('Fix grammar', () => quick('grammar')),
        item('Make checklist', () => quick('checklist')),
        el('div', { className: 'qsep' }),
        pair('Direct', 'more_direct', 'less_direct'),
        pair('Vague', 'more_vague', 'less_vague'),
        pair('Relaxed', 'more_relaxed', 'less_relaxed'),
        pair('Length', 'more_short', 'more_long', 'Shorter', 'Longer'),
        el('div', { className: 'qsep' })
      );
    }
    parts.push(
      el('div', { className: 'qhead', textContent: 'This email' }),
      item('Summarize', () => { hideQuick(); askChat('Summarize the open email or thread: the key points, what is being asked of me, deadlines, and any amounts or dates. Keep it short.'); }),
      item('List action items', () => { hideQuick(); askChat('Read the open email or thread and list my action items with owners and deadlines.'); }),
      item('Draft a reply', () => { hideQuick(); askChat('Read the open email and draft a reply from me in the C tone.'); }),
      item('Open chat', () => { hideQuick(); panel.hidden = false; showChat(true); })
    );
    qm.replaceChildren(...parts);
  }
  function placeMenu(r) {
    qm.hidden = false;
    qm.classList.remove('qin'); void qm.offsetWidth; qm.classList.add('qin');
    const h = qm.offsetHeight, w = qm.offsetWidth;
    qm.style.left = Math.max(8, Math.min(r.left, innerWidth - w - 8)) + 'px';
    qm.style.top = (r.bottom + h + 8 < innerHeight ? r.bottom + 4 : Math.max(8, r.top - h - 4)) + 'px';
  }
  // Keep the text selection when clicking anything in the quick menu.
  [chip, qm].forEach((n) => n.addEventListener('mousedown', (e) => e.preventDefault()));
  chip.onclick = async () => {
    if (!state) { try { await refresh(); } catch (e) { showToast(String(e), 4000); return; } }
    buildMenu(true);
    placeMenu(chip.getBoundingClientRect());
  };

  function checkSelection() {
    const sel = document.getSelection();
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) { if (qm.hidden) chip.hidden = true; return; }
    const r = sel.getRangeAt(0);
    const node = r.commonAncestorContainer.nodeType === 1 ? r.commonAncestorContainer : r.commonAncestorContainer.parentElement;
    const ed = node && node.closest('div[contenteditable="true"]');
    if (!ed || ed.closest('#claude-host') || !editors().includes(ed) || !r.toString().trim()) { if (qm.hidden) chip.hidden = true; return; }
    qRange = r.cloneRange(); qEditor = ed;
    const rect = r.getBoundingClientRect();
    chip.style.left = Math.min(rect.right + 4, innerWidth - 90) + 'px';
    // Below the selection: Outlook's own format toolbar sits above it in the browser top layer.
    chip.style.top = Math.min(innerHeight - 30, rect.bottom + 6) + 'px';
    qm.hidden = true;
    chip.hidden = false;
  }
  document.addEventListener('mouseup', (e) => { if (!host.contains(e.target)) setTimeout(checkSelection, 0); }, true);
  document.addEventListener('keyup', (e) => { if (e.shiftKey || e.key === 'Shift' || (e.ctrlKey && e.key === 'a')) setTimeout(checkSelection, 0); }, true);
  document.addEventListener('mousedown', (e) => { if (!e.composedPath().includes(host)) hideQuick(); }, true);
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') hideQuick(); }, true);
  document.addEventListener('scroll', () => hideQuick(), true);

  // ---------- Replace Outlook's Copilot buttons with a muted Claude button ----------
  async function askChat(prompt) {
    panel.hidden = false;
    try { await refresh(); } catch (_) {}
    if (needsConnect()) { showConnect(true); return; }
    showChat(true);
    chatIn.value = prompt;
    sendChat();
  }
  async function openClaudeMenu(anchor) {
    hideQuick();
    if (!state) { try { await refresh(); } catch (_) {} }
    const sel = document.getSelection();
    const hasSel = !!(qRange && qEditor && document.contains(qEditor) && sel && !sel.isCollapsed);
    buildMenu(hasSel);
    placeMenu(anchor.getBoundingClientRect());
  }
  function swapCopilot() {
    const isCopilot = (b) => /copilot/i.test((b.getAttribute('aria-label') || '') + ' ' + (b.getAttribute('title') || '') + ' ' + (b.textContent || '').trim().slice(0, 40));
    const found = [...document.querySelectorAll('button, [role="button"], [role="menuitem"]')]
      .filter((b) => !b.closest('#claude-host') && !b.dataset.claude && isCopilot(b));
    found.forEach((b) => {
      if (b.dataset.claudeHidden) return;
      b.dataset.claudeHidden = '1';
      const mine = document.createElement('button');
      mine.dataset.claude = '1';
      mine.type = 'button';
      mine.title = 'Claude: summarize, action items, draft a reply, chat';
      mine.textContent = '✦ Claude';
      mine.style.cssText = 'display:inline-flex;align-items:center;gap:4px;border:0;background:transparent;color:#5b86b5;opacity:.7;' +
        'font:inherit;font-size:13px;padding:4px 8px;border-radius:4px;cursor:pointer';
      mine.onmouseenter = () => { mine.style.opacity = '1'; mine.style.background = 'rgba(71,158,245,.12)'; };
      mine.onmouseleave = () => { mine.style.opacity = '.7'; mine.style.background = 'transparent'; };
      mine.addEventListener('mousedown', (e) => e.preventDefault());
      mine.onclick = (e) => { e.stopPropagation(); openClaudeMenu(mine); };
      b.style.display = 'none';
      b.insertAdjacentElement('afterend', mine);
    });
  }
  setInterval(swapCopilot, 1500);

  // ---------- Attachments: Zip / Save to a OneDrive folder / Rename & save ----------
  // Sits next to Outlook's own "Download all" (shown when a message has several attachments).
  // Each action tells the app what to do, then clicks Download all; the app catches the zip.
  let folders = null;
  const lastDest = () => localStorage.getItem('claudeDesk.attachDest') || 'downloads';
  async function loadFolders() {
    if (folders) return folders;
    try {
      const r = await invoke('onedrive_folders');
      folders = { label: r.label || 'OneDrive', list: r.folders || [], prefix: r.prefix || 'onedrive:' };
    } catch (_) { folders = { label: 'OneDrive', list: [], prefix: 'onedrive:' }; }
    setTimeout(() => { folders = null; }, 60000); // pick up newly listed folders
    return folders;
  }
  function attachBar(downloadAll) {
    const host = document.createElement('span');
    host.dataset.claudeAttach = '1';
    host.style.cssText = 'display:inline-flex;vertical-align:middle;margin-left:8px';
    const sr = host.attachShadow({ mode: 'open' });
    const st = document.createElement('style');
    st.textContent = '.w{display:inline-flex;gap:4px;align-items:center;font:12px "Segoe UI",sans-serif}' +
      'button,select{font:inherit;height:26px;border:1px solid #b9c6d6;border-radius:5px;background:#ffffff;color:#1b2a3d;padding:0 8px;cursor:pointer}' +
      'button:hover{background:#e8eef6}button:disabled{opacity:.5;cursor:default}' +
      'input{font:inherit;height:24px;width:200px;border:1px solid #b9c6d6;border-radius:5px;background:#ffffff;color:#1b2a3d;padding:0 8px;outline:none}' +
      'input:focus{border-color:#479ef5}' +
      '.pop{position:fixed;z-index:2147483647;max-height:210px;overflow:auto;min-width:280px;background:#ffffff;border:1px solid #b9c6d6;border-radius:6px;box-shadow:0 8px 24px rgba(0,0,0,.25);padding:4px;font:12px "Segoe UI",sans-serif}' +
      '.it{padding:5px 8px;border-radius:4px;color:#1b2a3d;cursor:pointer;white-space:nowrap}.it.on,.it:hover{background:#e8eef6}.it b{color:#0b5cad;font-weight:600}' +
      '.none{padding:6px 8px;color:#7d8a9c}';
    const w = el('span', { className: 'w' });
    const bZip = el('button', { textContent: '⤓ Zip', title: 'Download all attachments as one zip, straight to Downloads' });
    // Searchable folder picker: type part of a folder name, pick from the list.
    const sel = { value: 'downloads' };
    const inp = el('input', { placeholder: 'Search folders…', title: 'Where Save and Rename & save put the files. Type to search your work OneDrive folders.' });
    const pop = el('div', { className: 'pop' });
    pop.style.display = 'none';
    let choices = [{ value: 'downloads', text: 'Downloads' }];
    let shown = [], hi = 0;
    const textOf = (v) => (choices.find((c) => c.value === v) || choices[0]).text;
    const pick = (c) => {
      sel.value = c.value; inp.value = c.text; inp.title = c.text;
      localStorage.setItem('claudeDesk.attachDest', c.value);
      const rec = JSON.parse(localStorage.getItem('claudeDesk.recentDests') || '[]').filter((v) => v !== c.value);
      rec.unshift(c.value); localStorage.setItem('claudeDesk.recentDests', JSON.stringify(rec.slice(0, 8)));
      pop.style.display = 'none'; inp.blur();
      setTimeout(() => { inp.scrollLeft = inp.scrollWidth; }, 0);
    };
    const esc = (s) => s.replace(/[&<>]/g, (m) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[m]));
    const render = (q) => {
      const words = q.toLowerCase().split(/\s+/).filter(Boolean);
      if (!words.length) {
        // Nothing typed: recent folders first, then Downloads.
        const rec = JSON.parse(localStorage.getItem('claudeDesk.recentDests') || '[]');
        shown = rec.map((v) => choices.find((c) => c.value === v)).filter(Boolean);
        if (!shown.some((c) => c.value === 'downloads')) shown.push(choices[0]);
      } else shown = choices.filter((c) => words.every((x) => c.text.toLowerCase().includes(x))).slice(0, 25);
      hi = 0;
      if (!shown.length) { pop.replaceChildren(el('div', { className: 'none', textContent: 'No folder matches' })); return; }
      pop.replaceChildren(...shown.map((c, i) => {
        // Mark matched characters, then build bold/plain runs (no HTML strings).
        const low = c.text.toLowerCase(), mark = new Array(c.text.length).fill(false);
        words.forEach((x) => { for (let p = low.indexOf(x); p >= 0; p = low.indexOf(x, p + 1)) mark.fill(true, p, p + x.length); });
        const d = el('div', { className: 'it' + (i === 0 ? ' on' : '') });
        for (let s = 0; s < c.text.length;) {
          let e = s; while (e < c.text.length && mark[e] === mark[s]) e++;
          d.append(mark[s] ? el('b', { textContent: c.text.slice(s, e) }) : document.createTextNode(c.text.slice(s, e)));
          s = e;
        }
        d.onmousedown = (e) => { e.preventDefault(); pick(c); };
        return d;
      }));
    };
    const open = () => {
      const r = inp.getBoundingClientRect();
      pop.style.left = r.left + 'px'; pop.style.top = (r.bottom + 4) + 'px';
      pop.style.display = 'block';
      render(inp.value === textOf(sel.value) ? '' : inp.value);
    };
    // Outlook's keyboard shortcuts (c = categorize, n = new mail…) listen high up; window
    // capture runs before them, so keys typed in the folder search stay in the box.
    if (!window.__claudeKeyGuard) {
      window.__claudeKeyGuard = true;
      ['keydown', 'keypress', 'keyup'].forEach((t) => window.addEventListener(t, (e) => {
        const p = e.composedPath();
        if (p[0] && p[0].tagName === 'INPUT' && p.some((n) => n.dataset && n.dataset.claudeAttach)) { e.stopImmediatePropagation(); if (t === 'keydown' && p[0].__onKey) p[0].__onKey(e); }
      }, true));
    }
    inp.onfocus = () => { inp.select(); open(); };
    inp.oninput = () => open();
    inp.onblur = () => { pop.style.display = 'none'; inp.value = textOf(sel.value); };
    inp.__onKey = (e) => {
      const items = pop.querySelectorAll('.it');
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault();
        if (!items.length) return;
        items[hi].classList.remove('on');
        hi = (hi + (e.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length;
        items[hi].classList.add('on'); items[hi].scrollIntoView({ block: 'nearest' });
      } else if (e.key === 'Enter') { e.preventDefault(); if (shown[hi]) pick(shown[hi]); }
      else if (e.key === 'Escape') { inp.blur(); }
      e.stopPropagation();
    };
    const bSave = el('button', { textContent: 'Save', title: 'Save every attachment into the chosen folder' });
    const bRen = el('button', { textContent: '✦ Rename & save', title: 'Claude reads each document and renames it with the Doc Organizer rules when it is sure, then saves it into the chosen folder' });
    w.append(bZip, inp, bSave, bRen);
    sr.append(st, w, pop);
    inp.value = 'Downloads';
    loadFolders().then(({ label, list, prefix }) => {
      choices = [{ value: 'downloads', text: 'Downloads' }].concat(
        list.map((f) => ({ value: prefix + f, text: f ? label + ' / ' + f.replace(/\//g, ' / ') : label })));
      const last = lastDest();
      sel.value = choices.some((c) => c.value === last) ? last : 'downloads';
      inp.value = textOf(sel.value); inp.title = inp.value;
    });
    const go = async (mode) => {
      [bZip, bSave, bRen].forEach((b) => (b.disabled = true));
      try {
        const where = await invoke('attach_arm', { mode, dest: sel.value });
        showToast((mode === 'rename' ? 'Downloading, then Claude renames them into ' : 'Saving to ') + where + '…', 0);
        downloadAll.click();
      } catch (e) { showToast(String(e), 6000); }
      setTimeout(() => [bZip, bSave, bRen].forEach((b) => (b.disabled = false)), 3000);
    };
    bZip.onclick = () => go('zip');
    bSave.onclick = () => go('save');
    bRen.onclick = () => go('rename');
    return host;
  }
  // Finds Outlook's "Download all" by its visible text (the button text starts with an icon
  // glyph, so match anywhere), climbing to the clickable element.
  function findDownloadAll() {
    const found = new Set();
    if (!document.body) return [];
    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, {
      acceptNode: (n) => /download all/i.test(n.nodeValue) ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT,
    });
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const host = n.parentElement;
      if (!host || host.closest('[data-claude-attach]')) continue;
      const b = host.closest('button, [role="button"], [role="menuitem"], a') || host;
      found.add(b);
    }
    document.querySelectorAll('[aria-label], [title]').forEach((b) => {
      const label = b.getAttribute('aria-label') || b.getAttribute('title') || '';
      if (/download all/i.test(label) && !b.closest('[data-claude-attach]')) found.add(b.closest('button, [role="button"], a') || b);
    });
    return [...found];
  }
  let lastAttachLog = '';
  function mountAttachBars() {
    const hits = findDownloadAll();
    const sig = hits.length + ':' + hits.map((b) => b.tagName + '|' + (b.getAttribute('aria-label') || '') + '|' + (b.textContent || '').trim().slice(0, 40)).join(';') + '#' + [...document.querySelectorAll('[title]')].filter((n) => /\.(pdf|docx?|xlsx?|jpe?g|png)$/i.test(n.getAttribute('title') || '')).map((n) => n.getAttribute('title')).join(',');
    if (sig !== lastAttachLog) {
      lastAttachLog = sig;
      const near = [...document.querySelectorAll('button,[role="button"]')].filter((b) => /download|onedrive|attachment/i.test((b.getAttribute('aria-label') || '') + ' ' + (b.textContent || ''))).slice(0, 12)
        .map((b) => b.tagName + '[' + (b.getAttribute('aria-label') || '') + '](' + (b.textContent || '').trim().slice(0, 40) + ')').join(' ; ');
      const files = [...document.querySelectorAll('[aria-label],[title]')].filter((n) => /\.(pdf|docx?|xlsx?|jpe?g|png|zip|csv|txt)\b/i.test((n.getAttribute('aria-label') || '') + (n.getAttribute('title') || '')))
        .slice(0, 8).map((n) => n.tagName + ' role=' + n.getAttribute('role') + ' [' + (n.getAttribute('aria-label') || n.getAttribute('title')).slice(0, 60) + '] kids:' +
          [...n.querySelectorAll('button,[role="button"]')].map((b) => b.getAttribute('aria-label') || b.textContent.trim().slice(0, 20)).join('/')).join(' ; ');
      let scope = hits[0];
      while (scope && scope.parentElement && !scope.querySelector('[title$=".pdf"],[title$=".PDF"],[title$=".docx"],[title$=".jpg"],[title$=".png"],[title$=".xlsx"]')) scope = scope.parentElement;
      const main = document.querySelector('[role="main"]');
      const fn = [...document.querySelectorAll('[title]')].filter((n) => /\.(pdf|docx?|xlsx?|jpe?g|png|zip|csv|txt)$/i.test(n.getAttribute('title') || '')).pop();
      let chain = '';
      for (let a = fn, i = 0; a && i < 7; a = a.parentElement, i++) {
        chain += ' ^' + a.tagName + ' role=' + a.getAttribute('role') + ' aria=' + (a.getAttribute('aria-label') || '').slice(0, 50) +
          ' btns=' + [...a.querySelectorAll('button,[role="button"]')].slice(0, 6).map((b) => (b.getAttribute('aria-label') || b.textContent.trim()).slice(0, 30)).join('/');
      }
      invoke('debug_log', { msg: 'attach hits ' + sig + ' || related buttons: ' + near + ' || file nodes: ' + files + ' || chain: ' + chain }).catch(() => {});
    }
    hits.forEach((b) => {
      const next = b.nextElementSibling;
      if (next && next.dataset && next.dataset.claudeAttach) return;
      b.after(attachBar(b));
    });
    // One attachment: Outlook shows no "Download all", so use the card's More actions > Download.
    const cards = [...document.querySelectorAll('[role="option"][aria-label]')]
      .filter((o) => /\.[a-z0-9]{2,5} Open /i.test(o.getAttribute('aria-label')) && o.querySelector('button[aria-label="More actions"]'));
    const groups = new Map();
    cards.forEach((o) => { const g = o.closest('[role="listbox"]') || o.parentElement; groups.set(g, (groups.get(g) || []).concat(o)); });
    groups.forEach((opts, g) => {
      if (opts.length !== 1 || !g || !g.parentElement) return;
      if (g.parentElement.querySelector(':scope > [data-claude-attach]')) return;
      // Skip when this message already has a Download all (several attachments).
      const box = g.parentElement.parentElement || g.parentElement;
      if (hits.some((h) => box.contains(h))) return;
      const card = opts[0];
      const proxy = {
        click: async () => {
          card.querySelector('button[aria-label="More actions"]').click();
          for (let i = 0; i < 25; i++) {
            await new Promise((r) => setTimeout(r, 100));
            const item = [...document.querySelectorAll('[role="menuitem"]')].find((m) => /(^|[^a-z])Download\s*$/i.test(m.textContent.trim()) && !/all/i.test(m.textContent));
            if (item) { item.click(); return; }
          }
          showToast('Couldn’t find Download for this attachment.', 5000);
        },
      };
      const bar = attachBar(proxy);
      bar.style.display = 'flex';
      bar.style.margin = '6px 0';
      g.after(bar);
    });
  }
  // Re-check when Outlook redraws the reading pane, plus a slow timer as a safety net.
  let attachTimer = null;
  // This script runs before the page exists: start watching once the body is there.
  (function watch() {
    if (!document.body) { setTimeout(watch, 200); return; }
    new MutationObserver(() => {
      if (attachTimer) return;
      attachTimer = setTimeout(() => { attachTimer = null; mountAttachBars(); }, 400);
    }).observe(document.body, { childList: true, subtree: true });
  })();
  setInterval(mountAttachBars, 1500);
  try {
    window.__TAURI__.event.listen('attach-status', (e) => {
      const [ok, msg] = e.payload;
      showToast(msg, ok && /^Reading/.test(msg) ? 0 : 9000);
    });
  } catch (_) {}

  // ---------- Saved searches: build a search from parts, save it, run it, newest first ----------
  const SKEY = 'claudeDesk.savedSearches';
  const loadSaved = () => { try { return JSON.parse(localStorage.getItem(SKEY)) || []; } catch (_) { return []; } };
  const storeSaved = (l) => localStorage.setItem(SKEY, JSON.stringify(l));
  if (!localStorage.getItem(SKEY)) storeSaved([
    { name: 'Emails with attachments, last 30 days', parts: { att: true, days: '30' } },
    { name: 'PDFs, last 90 days', parts: { type: 'pdf', att: true, days: '90' } },
    { name: 'Pay stubs', parts: { word: 'paystub OR "pay stub"', att: true } },
    { name: 'Bank statements', parts: { word: '"bank statement"', att: true } },
  ]);
  const fmtDate = (d) => (d.getMonth() + 1) + '/' + d.getDate() + '/' + d.getFullYear();
  const isoToUs = (v) => { const [y, m, d] = v.split('-'); return (+m) + '/' + (+d) + '/' + y; };
  const quote = (v) => (/\s/.test(v) && !/^".*"$/.test(v) ? '"' + v + '"' : v);
  function buildQuery(p) {
    const q = [];
    if (p.word && p.word.trim()) q.push(p.word.trim());
    if (p.from && p.from.trim()) q.push('from:' + quote(p.from.trim()));
    if (p.to && p.to.trim()) q.push('to:' + quote(p.to.trim()));
    if (p.subject && p.subject.trim()) q.push('subject:' + quote(p.subject.trim()));
    if (p.fname && p.fname.trim()) q.push('attachmentnames:' + quote(p.fname.trim()));
    if (p.type) q.push('attachmentnames:' + p.type);
    if (p.att || p.type || p.fname) q.push('hasattachments:yes');
    if (p.days) q.push('received>=' + fmtDate(new Date(Date.now() - (+p.days) * 864e5)));
    if (p.after) q.push('received>=' + isoToUs(p.after));
    if (p.before) q.push('received<=' + isoToUs(p.before));
    return q.join(' ');
  }
  const describe = (p) => [p.word && p.word.trim(), p.from && 'from ' + p.from.trim(), p.to && 'to ' + p.to.trim(),
    p.subject && 'subject "' + p.subject.trim() + '"', p.fname && 'file "' + p.fname.trim() + '"', p.type && p.type.toUpperCase(),
    p.att && !p.type && !p.fname && 'with attachments', p.days && 'last ' + p.days + ' days',
    p.after && 'after ' + isoToUs(p.after), p.before && 'before ' + isoToUs(p.before)].filter(Boolean).join(' · ');
  function outlookSearchBox() {
    return document.querySelector('#topSearchInput') ||
      [...document.querySelectorAll('input')].find((i) => /search/i.test((i.getAttribute('aria-label') || '') + ' ' + (i.placeholder || '')) && i.offsetParent && !i.closest('[data-claude-attach],#claude-host,[data-claude-search]'));
  }
  function runSearch(q) {
    const box = outlookSearchBox();
    if (!box) { showToast('Couldn’t find Outlook’s search box.', 5000); return; }
    box.focus();
    const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    set.call(box, q);
    box.dispatchEvent(new Event('input', { bubbles: true }));
    setTimeout(() => {
      ['keydown', 'keypress', 'keyup'].forEach((t) => box.dispatchEvent(new KeyboardEvent(t, { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true })));
    }, 150);
  }
  // Newest first: Outlook puts a few "Top results" (by relevance) above "All results" (by date).
  const newestFirst = () => localStorage.getItem('claudeDesk.newestFirst') !== '0';
  function applyNewestFirst() {
    if (!document.body) return;
    const heads = [...document.querySelectorAll('div,span,h2,h3')].filter((n) => n.childElementCount === 0 && /^\s*Top results\s*$/i.test(n.textContent));
    heads.forEach((h) => {
      // Climb to the list row that holds the header, then hide rows until "All results".
      let row = h;
      while (row.parentElement && row.parentElement.childElementCount < 3) row = row.parentElement;
      const hide = newestFirst();
      for (let r = row; r; r = r.nextElementSibling) {
        if (r !== row && /^\s*All results\s*$/i.test(r.textContent)) break;
        r.style.display = hide ? 'none' : '';
      }
    });
  }
  setInterval(applyNewestFirst, 800);

  const RKEY = 'claudeDesk.recentSearches';
  const loadRecent = () => { try { return JSON.parse(localStorage.getItem(RKEY)) || []; } catch (_) { return []; } };
  const sHost = document.createElement('div');
  sHost.dataset.claudeSearch = '1';
  sHost.dataset.claudeAttach = '1'; // reuse the key guard so typing stays in our fields
  sHost.style.cssText = 'position:fixed;z-index:2147483646;top:0;left:0';
  const sr2 = sHost.attachShadow({ mode: 'open' });
  const st2 = document.createElement('style');
  st2.textContent = `*{box-sizing:border-box;font:12.5px "Segoe UI",system-ui,sans-serif}
    .btn{height:28px;border:1px solid #c9d4e2;border-radius:6px;background:#fff;color:#1b2a3d;padding:0 11px;cursor:pointer;transition:background .12s,border-color .12s}
    .btn:hover{background:#eef3f9;border-color:#9fb3cc}
    .pop{position:fixed;width:440px;background:#fff;border:1px solid #d5dde8;border-radius:12px;color:#1b2a3d;
      box-shadow:0 18px 48px rgba(16,32,56,.22),0 2px 6px rgba(16,32,56,.08);overflow:hidden;
      animation:sp .13s cubic-bezier(.2,.8,.2,1);will-change:transform,opacity}
    @keyframes sp{from{opacity:0;transform:translateY(-6px) scale(.985)}to{opacity:1;transform:none}}
    .top{padding:12px 12px 8px;border-bottom:1px solid #edf1f6}
    .main{display:flex;align-items:center;gap:8px;border:1.5px solid #c9d4e2;border-radius:9px;padding:0 10px;height:38px;background:#fbfcfe}
    .main:focus-within{border-color:#0b5cad;background:#fff;box-shadow:0 0 0 3px rgba(11,92,173,.12)}
    .main span{color:#6b7c93;font-size:15px}.main input{flex:1;border:0;background:transparent;height:34px;font-size:14px;outline:none;color:#1b2a3d}
    .chips{display:flex;flex-wrap:wrap;gap:6px;margin-top:9px}
    .chip{height:26px;border:1px solid #d5dde8;border-radius:13px;background:#fff;color:#33475f;padding:0 10px;cursor:pointer;transition:all .12s}
    .chip:hover{border-color:#9fb3cc;background:#f3f7fb}.chip.on{background:#0b5cad;border-color:#0b5cad;color:#fff}
    .sep{width:1px;background:#e3e9f1;margin:2px 2px}
    .more{padding:4px 12px 2px}.more summary{cursor:pointer;color:#0b5cad;padding:6px 0;list-style:none;user-select:none}
    .more summary::before{content:'▸ ';display:inline-block;transition:transform .12s}.more[open] summary::before{transform:rotate(90deg)}
    .grid{display:grid;grid-template-columns:70px 1fr;gap:6px 8px;align-items:center;padding:2px 0 8px}
    .grid label{color:#6b7c93}
    input.f{height:28px;border:1px solid #d5dde8;border-radius:6px;background:#fff;color:#1b2a3d;padding:0 8px;outline:none;width:100%}
    input.f:focus{border-color:#0b5cad;box-shadow:0 0 0 3px rgba(11,92,173,.1)}
    .dates{display:flex;gap:6px;align-items:center}.dates input{flex:1}.dates span{color:#6b7c93}
    .q{margin:0 12px;padding:7px 9px;background:#f4f7fb;border-radius:7px;color:#0b5cad;font-family:Consolas,monospace;font-size:11.5px;word-break:break-all;min-height:30px}
    .q.empty{color:#8a99ad;font-family:inherit}
    .acts{display:flex;gap:8px;align-items:center;padding:10px 12px;border-bottom:1px solid #edf1f6}
    .acts .grow{flex:1;display:flex;align-items:center;gap:6px;color:#55677e}
    .go{background:#0b5cad;border-color:#0b5cad;color:#fff;font-weight:600}.go:hover{background:#0a4f95;border-color:#0a4f95}
    .lists{max-height:260px;overflow:auto;padding:6px 6px 8px}
    .h{display:flex;align-items:center;justify-content:space-between;font-size:11px;font-weight:600;letter-spacing:.02em;color:#6b7c93;padding:8px 8px 4px}
    .filter{height:24px;width:150px;border:1px solid #e3e9f1;border-radius:6px;padding:0 7px;outline:none;font-size:11.5px}
    .it{display:flex;align-items:center;gap:8px;padding:7px 8px;border-radius:7px;cursor:pointer;transition:background .1s}
    .it:hover,.it.sel{background:#eef3f9}.it .n{flex:1;min-width:0}.it .n b{display:block;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    .it .n i{display:block;font-style:normal;color:#8a99ad;font-size:11px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    .ic{color:#8a99ad;width:14px;text-align:center}.x{color:#a3b0c2;padding:2px 5px;border-radius:4px;opacity:0}.it:hover .x{opacity:1}.x:hover{color:#c4314b;background:#fde7ea}
    .empty2{color:#8a99ad;padding:4px 8px 8px}
    input[type=checkbox]{accent-color:#0b5cad}`;
  const sBtn = el('button', { className: 'btn', textContent: '⌕ Searches', title: 'Search mail by person, subject, file type and date; save searches' });
  const sPop = el('div', { className: 'pop' });
  sPop.style.display = 'none';
  const f = (ph, type) => el('input', { className: 'f', placeholder: ph || '', type: type || 'text' });
  const fWord = el('input', { placeholder: 'Search words, borrower name, "exact phrase"…' });
  const fFrom = f('Name or email'), fTo = f('Name or email'), fSubj = f('Words in the subject'), fName = f('e.g. paystub, W2, VOE');
  const fAfter = f('', 'date'), fBefore = f('', 'date');
  const sel = { type: '', days: '', att: false };
  const chipBtn = (label, on, click) => { const c = el('button', { className: 'chip' + (on ? ' on' : ''), textContent: label }); c.onclick = click; return c; };
  const chipRow = el('div', { className: 'chips' });
  function drawChips() {
    const types = [['pdf', 'PDF'], ['docx', 'Word'], ['xlsx', 'Excel'], ['jpg', 'Image']];
    const days = [['0', 'Today'], ['7', '7 days'], ['30', '30 days'], ['90', '90 days']];
    chipRow.replaceChildren(
      chipBtn('📎 Attachments', sel.att, () => { sel.att = !sel.att; changed(); }),
      el('span', { className: 'sep' }),
      ...types.map(([v, t]) => chipBtn(t, sel.type === v, () => { sel.type = sel.type === v ? '' : v; changed(); })),
      el('span', { className: 'sep' }),
      ...days.map(([v, t]) => chipBtn(t, sel.days === v, () => { sel.days = sel.days === v ? '' : v; if (sel.days) { fAfter.value = fBefore.value = ''; } changed(); }))
    );
  }
  const fNew = el('input', { type: 'checkbox' });
  fNew.checked = newestFirst();
  fNew.onchange = () => { localStorage.setItem('claudeDesk.newestFirst', fNew.checked ? '1' : '0'); applyNewestFirst(); };
  const qOut = el('div', { className: 'q' });
  const parts = () => ({ word: fWord.value, from: fFrom.value, to: fTo.value, subject: fSubj.value, fname: fName.value,
    type: sel.type, att: sel.att, days: sel.days, after: fAfter.value, before: fBefore.value });
  const setParts = (p) => {
    fWord.value = p.word || ''; fFrom.value = p.from || ''; fTo.value = p.to || ''; fSubj.value = p.subject || ''; fName.value = p.fname || '';
    fAfter.value = p.after || ''; fBefore.value = p.before || ''; sel.type = p.type || ''; sel.days = p.days || ''; sel.att = !!p.att;
    if (p.from || p.to || p.subject || p.fname || p.after || p.before) more.open = true;
    changed();
  };
  function changed() {
    drawChips();
    const q = buildQuery(parts());
    qOut.textContent = q || 'Type above or pick a filter. Enter runs the search.';
    qOut.className = 'q' + (q ? '' : ' empty');
  }
  [fWord, fFrom, fTo, fSubj, fName].forEach((i) => { i.oninput = changed; });
  [fAfter, fBefore].forEach((i) => { i.onchange = () => { if (i.value) sel.days = ''; changed(); }; });
  const bRun = el('button', { className: 'btn go', textContent: 'Search' });
  const bSaveS = el('button', { className: 'btn', textContent: '☆ Save' });
  const bClr = el('button', { className: 'btn', textContent: 'Clear' });
  const more = el('details', { className: 'more' });
  more.append(el('summary', { textContent: 'People, subject, file name & dates' }),
    el('div', { className: 'grid' },
      el('label', { textContent: 'From' }), fFrom, el('label', { textContent: 'To' }), fTo,
      el('label', { textContent: 'Subject' }), fSubj, el('label', { textContent: 'File name' }), fName,
      el('label', { textContent: 'Dates' }), el('div', { className: 'dates' }, fAfter, el('span', { textContent: 'to' }), fBefore)));
  const hide = () => { sPop.style.display = 'none'; };
  function run(p) {
    const q = buildQuery(p); if (!q) return;
    const r = loadRecent().filter((x) => buildQuery(x.parts) !== q); r.unshift({ name: describe(p), parts: p });
    localStorage.setItem(RKEY, JSON.stringify(r.slice(0, 6)));
    hide(); runSearch(q);
  }
  const go = () => run(parts());
  [fWord, fFrom, fTo, fSubj, fName].forEach((i) => { i.__onKey = (e) => { if (e.key === 'Enter') go(); else if (e.key === 'Escape') hide(); }; });
  bRun.onclick = go;
  bClr.onclick = () => { setParts({}); more.open = false; fWord.focus(); };
  bSaveS.onclick = () => {
    const p = parts();
    if (!buildQuery(p)) { showToast('Pick something to search for first.', 3000); return; }
    const name = describe(p);
    const l = loadSaved().filter((x) => buildQuery(x.parts) !== buildQuery(p)); l.unshift({ name, parts: p }); storeSaved(l); drawList();
    showToast('Saved: ' + name, 3000);
  };
  const filt = el('input', { className: 'filter', placeholder: 'Filter saved…' });
  filt.oninput = () => drawList();
  filt.__onKey = (e) => { if (e.key === 'Escape') hide(); };
  const lists = el('div', { className: 'lists' });
  function entry(s, icon, onX) {
    const x = el('span', { className: 'x', textContent: '✕', title: 'Remove' });
    x.onclick = (e) => { e.stopPropagation(); onX(); };
    const it = el('div', { className: 'it', title: 'Click to run · Shift+click to edit' },
      el('span', { className: 'ic', textContent: icon }),
      el('span', { className: 'n' }, el('b', { textContent: s.name }), el('i', { textContent: buildQuery(s.parts) })), x);
    it.onclick = (e) => { if (e.shiftKey) { setParts(s.parts); fWord.focus(); } else run(s.parts); };
    return it;
  }
  function drawList() {
    const term = filt.value.trim().toLowerCase();
    const match = (s) => !term || (s.name + ' ' + buildQuery(s.parts)).toLowerCase().includes(term);
    const saved = loadSaved().map((s, i) => [s, i]).filter(([s]) => match(s));
    const recent = term ? [] : loadRecent();
    const out = [el('div', { className: 'h' }, el('span', { textContent: 'SAVED' }), filt)];
    out.push(...(saved.length ? saved.map(([s, i]) => entry(s, '★', () => { const a = loadSaved(); a.splice(i, 1); storeSaved(a); drawList(); }))
      : [el('div', { className: 'empty2', textContent: term ? 'No saved search matches.' : 'Nothing saved yet. Build a search and click ☆ Save.' })]));
    if (recent.length) {
      out.push(el('div', { className: 'h' }, el('span', { textContent: 'RECENT' })));
      out.push(...recent.map((s, i) => entry(s, '↺', () => { const a = loadRecent(); a.splice(i, 1); localStorage.setItem(RKEY, JSON.stringify(a)); drawList(); })));
    }
    lists.replaceChildren(...out);
  }
  sPop.append(
    el('div', { className: 'top' }, el('div', { className: 'main' }, el('span', { textContent: '⌕' }), fWord), chipRow),
    more, qOut,
    el('div', { className: 'acts' }, el('label', { className: 'grow' }, fNew, el('span', { textContent: 'Newest first' })), bClr, bSaveS, bRun),
    lists);
  sr2.append(st2, sBtn, sPop);
  sBtn.onclick = () => {
    if (sPop.style.display !== 'none') { hide(); return; }
    filt.value = ''; drawList(); changed();
    const r = sBtn.getBoundingClientRect();
    sPop.style.left = Math.max(8, Math.min(r.left, innerWidth - 450)) + 'px'; sPop.style.top = (r.bottom + 6) + 'px';
    sPop.style.display = 'block'; fWord.focus();
  };
  document.addEventListener('mousedown', (e) => { if (!e.composedPath().includes(sHost)) hide(); });
  function placeSearchBtn() {
    if (!document.body) return;
    if (!sHost.isConnected) document.body.appendChild(sHost);
    const box = outlookSearchBox();
    const anchor = box && (box.closest('[role="search"]') || box.parentElement);
    if (!anchor) { sHost.style.display = 'none'; return; }
    const r = anchor.getBoundingClientRect();
    sHost.style.display = '';
    sHost.style.left = (r.right + 8) + 'px';
    sHost.style.top = (r.top + (r.height - 26) / 2) + 'px';
  }
  setInterval(placeSearchBtn, 1000);
  addEventListener('resize', placeSearchBtn);

  const mount = () => { if (document.body && !document.getElementById('claude-host')) document.body.appendChild(host); };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mount); else mount();
  // Outlook re-renders its root occasionally; make sure the button stays.
  setInterval(mount, 3000);
})();
