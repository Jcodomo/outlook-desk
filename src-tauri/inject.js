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

  // Where the user's own text ends: signature or quoted earlier mail. The signature is never sent to Claude.
  const SIG_LINE = /^\s*(--\s*$|[‑–—_-]{1,3}[\s​]*$|_{3,}|James Codomo\b|Yhma Karimy\b|(mortgage\s+)?loan\s+officer\b|loan\s+processor\b|NMLS\b|Sent from (my|Outlook)|Get Outlook for|From:\s|-----\s*Original Message)/im;
  function sigNode(ed) {
    // A block whose first line looks like a signature or quoted header, when Outlook gives it no id.
    for (const n of ed.querySelectorAll('div, p, table')) {
      if (n.closest('#claude-host')) continue;
      const first = ((n.innerText || '').split('\n').find((l) => l.trim()) || '');
      if (first && SIG_LINE.test(first) && !n.querySelector('div, p, table')) return n;
    }
    return null;
  }
  function bodyBoundary(ed) {
    return ed.querySelector('#Signature, [id$="_Signature"], [id*="ignature"], [data-signature], [id="signature"], #appendonsend, #divRplyFwdMsg, #divtagdefaultwrapper hr, hr') || sigNode(ed);
  }
  // Cut a text at the first signature-looking line.
  function stripSig(t) {
    const lines = String(t || '').split('\n');
    const i = lines.findIndex((l, k) => k > 0 && SIG_LINE.test(l));
    return (i > 0 ? lines.slice(0, i) : lines).join('\n').trim();
  }
  // Keep a selection from reaching into the signature.
  function clipRange(r, ed) {
    const stop = ed && bodyBoundary(ed);
    if (!stop || !r.intersectsNode(stop)) return r;
    const c = r.cloneRange();
    try { c.setEndBefore(stop); } catch (_) { return r; }
    return c;
  }
  // Select the message text above the signature.
  function selectBody(ed) {
    ed = ed || currentEditor();
    if (!ed) return false;
    const r = bodyRange(ed);
    const sel = document.getSelection(); sel.removeAllRanges(); sel.addRange(r);
    savedRange = r.cloneRange(); lastEditor = ed;
    return true;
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
    *{box-sizing:border-box;font-family:"Segoe UI Variable Text","Segoe UI",system-ui,sans-serif}
    .panel{--bg:#fff;--fg:#1b2430;--mut:#6b7686;--line:#e2e6ec;--field:#f7f8fa;--btn:#f1f3f6;--btnh:#e6eaf0;--acc:#1f6fd1;--accfg:#fff;--chip:#eef4fc;
      position:fixed;right:18px;bottom:18px;z-index:2147483647;width:420px;max-height:82vh;overflow:auto;
      background:var(--bg);color:var(--fg);border:1px solid var(--line);border-radius:14px;padding:14px 14px 12px;
      box-shadow:0 18px 50px rgba(0,0,0,.28),0 2px 8px rgba(0,0,0,.12);font-size:13px;line-height:1.45;animation:pin .14s cubic-bezier(.2,.8,.2,1)}
    .panel.dk{--bg:#17181b;--fg:#e6e9ee;--mut:#9aa3b1;--line:#2a2d33;--field:#1e2024;--btn:#23262b;--btnh:#2c3036;--acc:#3b82e6;--chip:#1c2633}
    .panel.oled{--bg:#000;--fg:#e8ebf0;--mut:#8c95a3;--line:#1f2125;--field:#0b0b0c;--btn:#111214;--btnh:#1a1c1f;--acc:#3b82e6;--chip:#0d1726}
    @keyframes pin{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}
    .panel[hidden]{display:none}
    .row{display:flex;gap:6px;align-items:center;margin:7px 0}
    .row > *{flex:1}
    h3{margin:0 0 10px;font-size:15px;font-weight:600;display:flex;justify-content:space-between;align-items:center}
    label{font-size:11.5px;color:var(--mut);display:block;margin:2px 0 3px}
    select,input,textarea{width:100%;font-size:13px;padding:7px 9px;border:1px solid var(--line);border-radius:8px;background:var(--field);color:var(--fg);outline:none}
    select:focus,input:focus,textarea:focus{border-color:var(--acc);box-shadow:0 0 0 3px color-mix(in srgb,var(--acc) 22%,transparent)}
    textarea{min-height:150px;resize:vertical;line-height:1.5}
    button.b{border:1px solid var(--line);background:var(--btn);color:var(--fg);border-radius:8px;height:32px;padding:0 10px;cursor:pointer;font-size:12.5px;font-weight:500;transition:background .12s,border-color .12s}
    button.b:hover{background:var(--btnh)}
    button.p{background:var(--acc);border-color:var(--acc);color:var(--accfg)}
    button.p:hover{filter:brightness(1.08);background:var(--acc)}
    button.b:disabled{opacity:.45;cursor:default}
    .link{background:none;border:0;color:var(--acc);cursor:pointer;font-size:12.5px;padding:2px 4px;border-radius:5px}
    .link:hover{background:var(--chip)}
    .status{font-size:12px;min-height:16px;margin:5px 0;color:var(--mut)}
    .err{color:#e5484d}
    .hint{font-size:11px;color:var(--mut);margin-top:6px}
    .log{height:48vh;overflow:auto;border:1px solid var(--line);border-radius:10px;padding:8px;margin:6px 0;background:var(--field)}
    .msg{white-space:pre-wrap;margin:6px 0;padding:8px 10px;border-radius:10px;font-size:13px;line-height:1.45}
    .msg.u{background:var(--chip);margin-left:36px}
    .msg.a{background:var(--bg);border:1px solid var(--line)}
    .msg.t{font-size:11px;color:var(--mut);padding:0 8px;background:none}
    .acts{display:flex;gap:6px;margin-top:6px}
    .acts button{font-size:11px;height:26px;padding:0 8px}
    .hr{display:flex;align-items:center;gap:2px}
    .xbtn{border:0;background:none;color:var(--mut);cursor:pointer;font-size:14px;width:28px;height:28px;border-radius:8px;margin-left:4px}
    .xbtn:hover{color:var(--fg);background:var(--btnh)}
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
  const xBtn = () => { const b = el('button', { className: 'xbtn', textContent: '✕', title: 'Close (Esc)' }); b.onclick = () => { panel.hidden = true; }; return b; };
  const bSelMsg = el('button', { className: 'b', textContent: 'Select all', title: 'Select your message text (never the signature)' });
  const mainView = el('div', {},
    el('h3', {}, el('span', { textContent: 'Claude' }), el('span', { className: 'hr' }, chatLink, gear, xBtn())),
    el('label', { textContent: 'Tone' }), toneSel,
    el('div', { className: 'row' }, bRewrite, bGrammar, bCheck, bDraft),
    el('div', { className: 'row' }, bSelMsg),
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
    el('h3', {}, el('span', { textContent: 'Claude settings' }), xBtn()),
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
  const writeLink = el('button', { className: 'link', textContent: 'Write', style: 'margin-right:12px' });
  const bSelChat = el('button', { className: 'b', textContent: 'Select all' });
  const bCopyChat = el('button', { className: 'b', textContent: 'Copy all' });
  const chatView = el('div', { hidden: true },
    el('h3', {}, el('span', { textContent: 'Claude chat' }), el('span', { className: 'hr' }, writeLink, xBtn())),
    log, chatIn,
    el('div', { className: 'row' }, bSend, bSelChat, bCopyChat, bClear),
    el('div', { className: 'hint', textContent: 'Claude can read the open email, list, search and open messages. It never sends, deletes or moves anything. Enter sends, Shift+Enter adds a line.' })
  );
  panel.append(mainView, settingsView, chatView);
  // Theme (Light / Dark / OLED) is picked in the tab bar. Outlook's own theme is detected and flipped as needed.
  const themeCss = document.createElement('style');
  let themeMode = 'dark';
  // Outlook's own theme: look at the painted background behind a few points of the page (filters don't change computed colors).
  function bgLum(n) {
    for (; n && n !== document.documentElement; n = n.parentElement) {
      if (n.closest && n.closest('[data-claude-search],#claude-host')) return null;
      const c = (getComputedStyle(n).backgroundColor.match(/[\d.]+/g) || []).map(Number);
      if (c.length >= 3 && (c.length < 4 || c[3] > 0.5)) return 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2];
    }
    return null;
  }
  function nativeDark() {
    const pts = [[0.5, 0.5], [0.3, 0.6], [0.75, 0.4], [0.15, 0.8], [0.5, 0.9]];
    let dark = 0, light = 0;
    for (const [x, y] of pts) {
      const l = bgLum(document.elementFromPoint(innerWidth * x, innerHeight * y));
      if (l == null) continue;
      if (l < 110) dark++; else light++;
    }
    return dark >= light;
  }  const effDark = () => themeMode !== 'light';
  let lastThemeKey = '';
  function applyTheme() {
    if (!document.head || !document.body) return;
    if (!themeCss.isConnected) document.head.appendChild(themeCss);
    const nd = nativeDark();
    const key = themeMode + nd;
    if (key === lastThemeKey) return;
    lastThemeKey = key;
    const inv = 'invert(.92) hue-rotate(180deg)';
    let f = '', bg = '';
    if (themeMode === 'light') { f = nd ? inv : ''; bg = '#fff'; }
    else if (themeMode === 'dark') { f = nd ? '' : inv; bg = '#1b1b1d'; }
    else { f = nd ? 'brightness(.8) contrast(1.3)' : 'invert(1) hue-rotate(180deg) contrast(1.1)'; bg = '#000'; }
    const flipped = /invert/.test(f);
    // Inverting: flip the whole page, then flip pictures and our own panels back. Darkening only: filter Outlook's layers, never ours.
    const ours = '#claude-host,[data-claude-search]';
    themeCss.textContent = !f ? '' : flipped
      ? ('html{filter:' + f + ';background:' + (themeMode === 'light' ? '#000' : '#fff') + '!important}' +
         ours.split(',').map((x) => 'html ' + x).join(',') + ',html img,html video,html canvas,html [style*="background-image"]{filter:invert(1) hue-rotate(180deg)}' +
         ':is(#claude-host,[data-claude-search]) :is(img,video,canvas){filter:none}')
      : ('html,body{background:' + bg + '!important}body>*:not(#claude-host):not([data-claude-search]){filter:' + f + '}');    document.documentElement.dataset.claudeTheme = themeMode;
    paintOurs();
  }
  function paintOurs() {
    const dk = effDark(), ol = themeMode === 'oled';
    panel.classList.toggle('dk', dk); panel.classList.toggle('oled', ol);
    qm.classList.toggle('dk', dk); qm.classList.toggle('oled', ol);
    [sBtn, sPop, qBtn, qPop].forEach((n) => { n.classList.toggle('dark', dk); n.classList.toggle('oled', ol); });
  }
  const setTheme = (m) => { themeMode = m || 'dark'; lastThemeKey = ''; applyTheme(); };
  invoke('theme_get').then(setTheme).catch(() => setTheme('dark'));
  try { window.__TAURI__.event.listen('theme', (e) => setTheme(e.payload)); } catch (_) {}
  try { window.__TAURI__.event.listen('claude-toggle', () => toggle()); } catch (_) {}
  setInterval(applyTheme, 2000);
  root.append(style, panel);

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
      if (savedRange && ed.contains(savedRange.commonAncestorContainer)) range = clipRange(savedRange.cloneRange(), ed);
      else range = bodyRange(ed);
      text = stripSig(rangeText(range));
      if (!text) {
        // The boundary may sit before the user's text: fall back to the whole editor minus the signature.
        const stop = bodyBoundary(ed);
        const all = (ed.innerText || '').trim();
        const sig = stop ? (stop.innerText || '').trim() : '';
        const cut = sig && all.endsWith(sig) ? all.slice(0, all.length - sig.length).trim() : (sig && all.indexOf(sig) > 0 ? all.slice(0, all.indexOf(sig)).trim() : '');
        try { invoke('debug_log', { msg: 'empty body: ed ' + ed.tagName + '#' + ed.id + ' len ' + all.length + ' stop ' + (stop ? stop.tagName + '#' + stop.id : 'none') + ' editors ' + editors().length }); } catch (e) {}
        if (cut) { text = stripSig(cut); range = document.createRange(); range.selectNodeContents(ed); if (stop) range.setEndBefore(stop); }
      }
      if (!text) { say(status, 'The message is empty. Type something first.', true); return; }
    }
    last = { action, range, ed: (adjust && last && out.value.trim()) ? last.ed : ed };
    [bDraft, bRewrite, bGrammar, bCheck, bDirect, bVague, bRelaxed, bInsert, bCopy, bAgain].forEach((b) => (b.disabled = true));
    say(status, action === 'grammar' ? 'Fixing grammar…' : action === 'rewrite' ? 'Rewriting…' : action === 'checklist' ? 'Making a checklist…' : adjust ? 'Adjusting…' : 'Drafting…');
    // Show the reply as Claude writes it (Claude plan connection streams; the API key path fills in at the end).
    let unlisten = null, live = '';
    try { unlisten = await window.__TAURI__.event.listen('claude-delta', (e) => { live += e.payload; out.value = live; out.scrollTop = out.scrollHeight; }); } catch (_) {}
    try {
      out.value = '';
      out.value = await invoke('claude_run', { action, tone: toneSel.value, text, instruction: instr.value });
      say(status, ed ? 'Done. Review it, then Insert.' : 'Done. Click Reply in Outlook, then Insert, or Copy it.');
      bInsert.disabled = false; bCopy.disabled = false;
    } catch (e) {
      say(status, String(e), true);
    } finally {
      if (unlisten) unlisten();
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
  bSelChat.onclick = () => { const r = document.createRange(); r.selectNodeContents(log); const s = document.getSelection(); s.removeAllRanges(); s.addRange(r); };
  bCopyChat.onclick = async () => { await navigator.clipboard.writeText([...log.querySelectorAll('.msg.u,.msg.a')].map((m) => (m.classList.contains('u') ? 'Me: ' : 'Claude: ') + (m.firstChild && m.firstChild.nodeType === 3 ? m.firstChild.textContent : m.innerText)).join('\n\n')); bCopyChat.textContent = 'Copied'; setTimeout(() => (bCopyChat.textContent = 'Copy all'), 1500); };
  bSelMsg.onmousedown = (e) => e.preventDefault();
  bSelMsg.onclick = () => say(status, selectBody() ? 'Selected your message text (signature left out). Now pick an action.' : 'Open a reply or new message first.', !currentEditor());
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
    else if (e.key === 'Escape' && !panel.hidden && e.composedPath().includes(host)) panel.hidden = true;
  }, true);

  // ---------- Quick menu on selected text (Outlook's own right-click menu is untouched) ----------
  const qStyle = el('style');
  qStyle.textContent = `
    .chip{position:fixed;z-index:2147483647;border:1px solid #9fc3ea;border-radius:13px;height:26px;padding:0 10px;
      background:#fff;color:#0b5cad;font-size:12px;font-weight:600;cursor:pointer;box-shadow:0 3px 10px rgba(16,32,56,.18);
      animation:cdq .11s cubic-bezier(.2,.8,.2,1)}
    .chip:hover{background:#eef4fb;border-color:#0b5cad}
    .chip[hidden],.qm[hidden],.toast[hidden]{display:none}
    .qm{font-family:'Segoe UI Variable Text','Segoe UI',sans-serif;position:fixed;z-index:2147483647;width:290px;background:rgba(232,242,253,.78);color:#0b2a4a;border:1px solid rgba(71,158,245,.35);border-radius:8px;max-height:75vh;overflow:auto;
      padding:6px;box-shadow:0 8px 24px rgba(15,60,110,.22);font-size:13px;backdrop-filter:blur(14px) saturate(1.3)}
    .qm.dk{background:rgba(23,26,32,.92);color:#e3e9f2;border-color:#2c3340}.qm.oled{background:rgba(0,0,0,.94);border-color:#24272c}
    .qi{display:block;width:100%;text-align:left;border:0;background:none;color:inherit;padding:6px 8px;border-radius:5px;cursor:pointer;font-size:13px}
    .qi:hover,.qs:hover{background:rgba(71,158,245,.2)}
    .qrow{display:flex;align-items:center;gap:4px;padding:2px 8px}
    .qrow span{flex:1;opacity:.85}
    .qs{border:1px solid rgba(71,158,245,.45);background:none;color:inherit;border-radius:5px;padding:2px 8px;cursor:pointer;font-size:12px}
    .qin{animation:cdq .11s cubic-bezier(.2,.8,.2,1)}
    @keyframes cdq{from{opacity:0;transform:translateY(-4px) scale(.98)}to{opacity:1;transform:none}}
    .qsep{height:1px;background:rgba(71,158,245,.3);margin:4px 0}
    .qtop{display:flex;align-items:center;gap:6px;padding:2px 4px 6px 6px;border-bottom:1px solid rgba(71,158,245,.25);margin-bottom:4px}
    .qtop b{font-size:12.5px;color:#0b5cad}.qsp{flex:1}
    .qx{border:0;background:none;color:inherit;opacity:.55;cursor:pointer;width:22px;height:22px;border-radius:5px;font-size:12px}.qx:hover{opacity:1;background:rgba(71,158,245,.2)}
    .qsa{border:1px solid rgba(71,158,245,.45);background:none;color:inherit;border-radius:11px;height:22px;padding:0 9px;cursor:pointer;font-size:11.5px}.qsa:hover{background:rgba(71,158,245,.18)}
    .tgrid{display:flex;flex-wrap:wrap;gap:5px;padding:2px 6px 6px}
    .tc{border:1px solid rgba(71,158,245,.4);background:rgba(255,255,255,.55);color:inherit;border-radius:12px;height:24px;padding:0 10px;cursor:pointer;font-size:12px;transition:background .1s}
    .tc:hover{background:rgba(71,158,245,.22)}.tc.def{border-color:#0b5cad;font-weight:600}.tc.act{border-style:dashed}
    .sgrow{display:flex;align-items:center;padding:2px 8px}.sgrow>span:first-child{flex:1;opacity:.85}
    .sgs{display:inline-flex;border:1px solid rgba(71,158,245,.45);border-radius:6px;overflow:hidden}
    .sg{border:0;background:none;color:inherit;min-width:30px;height:22px;padding:0 8px;cursor:pointer;font-size:12px}.sg+.sg{border-left:1px solid rgba(71,158,245,.45)}.sg:hover{background:rgba(71,158,245,.2)}
    .qi{display:flex!important;align-items:center;gap:8px}.qic{width:16px;text-align:center;opacity:.7}
    .qnote{font-size:11.5px;opacity:.7;padding:4px 8px 6px}
    .qm.dk .tc{background:rgba(255,255,255,.04)}.qm.dk .qtop b{color:#7fb2ee}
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
    const range = clipRange(qRange.cloneRange(), qEditor), ed = qEditor;
    const text = stripSig(rangeText(range));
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

  const item = (label, fn, ico) => { const b = el('button', { className: 'qi' }, el('span', { className: 'qic', textContent: ico || '' }), el('span', { textContent: label })); b.onclick = fn; return b; };
  const tchip = (label, fn, cls) => { const b = el('button', { className: 'tc' + (cls ? ' ' + cls : ''), textContent: label }); b.onclick = fn; return b; };
  const seg = (label, more, less, moreLabel, lessLabel) => {
    const l = el('button', { className: 'sg', textContent: lessLabel || '−', title: 'Less ' + label.toLowerCase() }); l.onclick = () => quick(less);
    const m = el('button', { className: 'sg', textContent: moreLabel || '+', title: 'More ' + label.toLowerCase() }); m.onclick = () => quick(more);
    return el('div', { className: 'sgrow' }, el('span', { textContent: label }), el('span', { className: 'sgs' }, l, m));
  };
  // One menu for everything: selection edits (when text is selected) and the Claude email actions.
  function buildMenu(hasSel) {
    const tones = (state && state.tones) || [];
    const close = el('button', { className: 'qx', textContent: '✕', title: 'Close (Esc)' }); close.onclick = hideQuick;
    const selAll = el('button', { className: 'qsa', textContent: 'Select all', title: 'Select your message text (never the signature)' });
    selAll.onclick = () => { const ed = qEditor && document.contains(qEditor) ? qEditor : currentEditor(); if (!selectBody(ed)) { showToast('Open a reply or new message first.', 3000); return; } qRange = savedRange.cloneRange(); qEditor = ed; buildMenu(true); };
    const parts = [el('div', { className: 'qtop' }, el('b', { textContent: '✦ Claude' }), el('span', { className: 'qsp' }), selAll, close)];
    if (hasSel) {
      parts.push(
        el('div', { className: 'qhead', textContent: 'Rewrite as' }),
        el('div', { className: 'tgrid' }, ...tones.map(([id, label]) => tchip(label.replace(/ \(default\)$/, ''), () => quick('rewrite', id), id === ((state && state.settings.tone) || 'C') ? 'def' : ''))),
        el('div', { className: 'tgrid' },
          tchip('✓ Fix grammar', () => quick('grammar'), 'act'), tchip('☰ Checklist', () => quick('checklist'), 'act')),
        el('div', { className: 'qhead', textContent: 'Adjust' }),
        seg('Direct', 'more_direct', 'less_direct'), seg('Specific', 'less_vague', 'more_vague'),
        seg('Relaxed', 'more_relaxed', 'less_relaxed'), seg('Length', 'more_long', 'more_short', 'Longer', 'Shorter'),
        el('div', { className: 'qsep' })
      );
    } else {
      parts.push(el('div', { className: 'qnote', textContent: 'Select text in a message, or click Select all, to rewrite it.' }));
    }
    parts.push(
      el('div', { className: 'qhead', textContent: 'This email' }),
      item('Summarize', () => { hideQuick(); askChat('Summarize the open email or thread: the key points, what is being asked of me, deadlines, and any amounts or dates. Keep it short.'); }, '≡'),
      item('Action items', () => { hideQuick(); askChat('Read the open email or thread and list my action items with owners and deadlines.'); }, '☐'),
      item('Draft a reply', () => { hideQuick(); askChat('Read the open email and draft a reply from me in the C tone.'); }, '↩'),
      item('Open chat', () => { hideQuick(); panel.hidden = false; showChat(true); }, '💬')
    );
    qm.replaceChildren(...parts);
  }  function placeMenu(r) {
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
  setInterval(swapCopilot, 3000);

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
      if (localStorage.getItem('claudeDesk.debug') === '1') invoke('debug_log', { msg: 'attach hits ' + sig + ' || related buttons: ' + near + ' || file nodes: ' + files + ' || chain: ' + chain }).catch(() => {});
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
  setInterval(mountAttachBars, 4000);
  try {
    window.__TAURI__.event.listen('attach-status', (e) => {
      const [ok, msg] = e.payload;
      showToast(msg, ok && /^Reading/.test(msg) ? 0 : 9000);
    });
  } catch (_) {}

  // Keys typed in our own boxes stay there (Outlook's shortcuts never see them); Enter/Escape/arrows reach our handlers.
  if (!window.__claudeKeyGuard) {
    window.__claudeKeyGuard = true;
    ['keydown', 'keypress', 'keyup'].forEach((t) => window.addEventListener(t, (e) => {
      const p = e.composedPath();
      if (p[0] && p[0].tagName === 'INPUT' && p.some((n) => n.dataset && n.dataset.claudeAttach)) { e.stopImmediatePropagation(); if (t === 'keydown' && p[0].__onKey) p[0].__onKey(e); }
    }, true));
  }  // ---------- Saved searches: build a search from parts, save it, run it, newest first ----------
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
    const lb = document.querySelector('[role="listbox"]');
    if (!lb) return;
    const scope = lb.parentElement || lb;
    const heads = [...scope.querySelectorAll('div,span,h2,h3')].filter((n) => n.childElementCount === 0 && /^\s*Top results\s*$/i.test(n.textContent));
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
  setInterval(applyNewestFirst, 1200);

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
    input[type=checkbox]{accent-color:#0b5cad}
    .dark.btn{background:transparent;border-color:rgba(255,255,255,.16);color:#d3d9e3}
    .dark.btn:hover{background:rgba(255,255,255,.07);border-color:rgba(255,255,255,.32)}
    .dark.btn.ico{font-size:14px;padding:0 9px}
    .pop.dark{background:#141518;border-color:#2a2d33;color:#e4e8ef;box-shadow:0 18px 48px rgba(0,0,0,.7)}
    .pop.oled{background:#000;border-color:#1f2125}.pop.oled .main,.pop.oled input.f,.pop.oled .q{background:#0b0b0c}
    .pop.dark .top,.pop.dark .acts{border-color:#1c1e21}
    .pop.dark .main{background:#121316;border-color:#2c2f34}.pop.dark .main:focus-within{background:#141518;border-color:#3d7fd0;box-shadow:0 0 0 3px rgba(61,127,208,.18)}
    .pop.dark .main input,.pop.dark input.f{color:#e4e8ef;background:transparent}
    .pop.dark input.f,.pop.dark .filter{background:#121316;border-color:#2c2f34;color:#e4e8ef}
    .pop.dark .chip{background:transparent;border-color:#2c2f34;color:#c4ccd8}.pop.dark .chip:hover{background:#17191c}
    .pop.dark .chip.on{background:#2563b8;border-color:#2563b8;color:#fff}
    .pop.dark .q{background:#121316;color:#7fb2ee}.pop.dark .it{border-color:#17191c}
    .pop.dark .it:hover,.pop.dark .it.sel{background:#16181c}
    .pop.dark .btn{background:transparent;border-color:#2c2f34;color:#d3d9e3}.pop.dark .btn:hover{background:#17191c}
    .pop.dark .go{background:#2563b8;border-color:#2563b8;color:#fff}.pop.dark .ai{border-color:#4b3a72;color:#c5b2f0}
    .pop.dark .mb{background:#1d2430;color:#b9c6d8}.pop.dark .mb.nmb{background:#33240c;color:#f0c27a}
    .pop.dark .bw{background:#12301c;color:#7fd49a}.pop.dark .body,.pop.dark .det{border-color:#1c1e21}`;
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

  // ---------- Quick search: live popup over the NMB + NAF backups (borrower first), Enter = live mailbox, Ask Claude ----------
  const qHost = document.createElement('div');
  qHost.dataset.claudeSearch = '1';
  qHost.dataset.claudeAttach = '1';
  qHost.style.cssText = 'position:fixed;z-index:2147483646;top:0;left:0';
  const qr = qHost.attachShadow({ mode: 'open' });
  const qst = document.createElement('style');
  qst.textContent = `*{box-sizing:border-box;font:12.5px "Segoe UI",system-ui,sans-serif}
    .btn{height:28px;border:1px solid #c9d4e2;border-radius:6px;background:#fff;color:#1b2a3d;padding:0 11px;cursor:pointer;transition:background .12s,border-color .12s;white-space:nowrap}
    .btn:hover{background:#eef3f9;border-color:#9fb3cc}.go{background:#0b5cad;border-color:#0b5cad;color:#fff;font-weight:600}.go:hover{background:#0a4f95}
    .ai{border-color:#c8b6e8;color:#5b3aa6}.ai:hover{background:#f4effc;border-color:#a68bd6}
    .pop{position:fixed;width:620px;max-height:78vh;display:flex;flex-direction:column;background:#fff;border:1px solid #d5dde8;border-radius:12px;color:#1b2a3d;
      box-shadow:0 18px 48px rgba(16,32,56,.22),0 2px 6px rgba(16,32,56,.08);overflow:hidden;animation:sp .12s cubic-bezier(.2,.8,.2,1)}
    @keyframes sp{from{opacity:0;transform:translateY(-6px)}to{opacity:1;transform:none}}
    .top{padding:12px 12px 8px;border-bottom:1px solid #edf1f6}
    .main{display:flex;align-items:center;gap:8px;border:1.5px solid #c9d4e2;border-radius:9px;padding:0 10px;height:40px;background:#fbfcfe}
    .main:focus-within{border-color:#0b5cad;background:#fff;box-shadow:0 0 0 3px rgba(11,92,173,.12)}
    .main span{color:#6b7c93;font-size:15px}.main input{flex:1;border:0;background:transparent;height:36px;font-size:14.5px;outline:none;color:#1b2a3d}
    .row{display:flex;gap:8px;align-items:center;margin-top:8px}.row .st{flex:1;color:#6b7c93;font-size:11.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    .list{overflow:auto;padding:4px 6px 8px;flex:1}
    .it{padding:8px 9px;border-radius:8px;cursor:pointer;transition:background .1s;border-bottom:1px solid #f1f4f8}
    .it:hover,.it.sel{background:#eef3f9}
    .l1{display:flex;gap:8px;align-items:baseline}.l1 b{flex:1;min-width:0;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    .l1 .dt{color:#8a99ad;font-size:11px;white-space:nowrap}
    .l2{display:flex;gap:6px;align-items:center;margin-top:2px;color:#55677e;font-size:11.5px;white-space:nowrap;overflow:hidden}
    .l3{color:#8a99ad;font-size:11.5px;margin-top:2px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
    .mb{font-size:10px;font-weight:700;padding:1px 6px;border-radius:9px;background:#e8eef6;color:#33475f}.mb.nmb{background:#fff1dc;color:#8a5300}
    .bw{font-size:10.5px;padding:1px 7px;border-radius:9px;background:#e6f4ea;color:#1e6b34;font-weight:600}
    .empty{color:#8a99ad;padding:14px 10px}
    .det{overflow:auto;padding:12px 14px;flex:1}.det h3{font:600 14px "Segoe UI",sans-serif;margin:6px 0 8px}
    .meta{color:#55677e;font-size:11.5px;line-height:1.6}.body{white-space:pre-wrap;margin-top:10px;line-height:1.5;border-top:1px solid #edf1f6;padding-top:10px}
    .ex{color:#5b3aa6;font-size:11.5px;margin-top:6px}
    .tg{height:24px;border:1px solid #c9d4e2;border-radius:12px;background:transparent;color:#6b7c93;padding:0 10px;cursor:pointer;font-size:11.5px;font-weight:600;transition:all .12s}
    .tg.on{background:#0b5cad;border-color:#0b5cad;color:#fff}
    .pop.dark .tg{border-color:#2c2f34;color:#8c95a3}.pop.dark .tg.on{background:#2563b8;border-color:#2563b8;color:#fff}
    .dark.btn{background:transparent;border-color:rgba(255,255,255,.16);color:#d3d9e3}
    .dark.btn:hover{background:rgba(255,255,255,.07);border-color:rgba(255,255,255,.32)}
    .dark.btn.ico{font-size:14px;padding:0 9px}
    .pop.dark{background:#141518;border-color:#2a2d33;color:#e4e8ef;box-shadow:0 18px 48px rgba(0,0,0,.7)}
    .pop.oled{background:#000;border-color:#1f2125}.pop.oled .main,.pop.oled input.f,.pop.oled .q{background:#0b0b0c}
    .pop.dark .top,.pop.dark .acts{border-color:#1c1e21}
    .pop.dark .main{background:#121316;border-color:#2c2f34}.pop.dark .main:focus-within{background:#141518;border-color:#3d7fd0;box-shadow:0 0 0 3px rgba(61,127,208,.18)}
    .pop.dark .main input,.pop.dark input.f{color:#e4e8ef;background:transparent}
    .pop.dark input.f,.pop.dark .filter{background:#121316;border-color:#2c2f34;color:#e4e8ef}
    .pop.dark .chip{background:transparent;border-color:#2c2f34;color:#c4ccd8}.pop.dark .chip:hover{background:#17191c}
    .pop.dark .chip.on{background:#2563b8;border-color:#2563b8;color:#fff}
    .pop.dark .q{background:#121316;color:#7fb2ee}.pop.dark .it{border-color:#17191c}
    .pop.dark .it:hover,.pop.dark .it.sel{background:#16181c}
    .pop.dark .btn{background:transparent;border-color:#2c2f34;color:#d3d9e3}.pop.dark .btn:hover{background:#17191c}
    .pop.dark .go{background:#2563b8;border-color:#2563b8;color:#fff}.pop.dark .ai{border-color:#4b3a72;color:#c5b2f0}
    .pop.dark .mb{background:#1d2430;color:#b9c6d8}.pop.dark .mb.nmb{background:#33240c;color:#f0c27a}
    .pop.dark .bw{background:#12301c;color:#7fd49a}.pop.dark .body,.pop.dark .det{border-color:#1c1e21}`;
  const qBtn = el('button', { className: 'btn ico', textContent: '⚡', title: 'Quick search old NMB + NAF email, borrower first (Ctrl+Shift+F)' });
  const qPop = el('div', { className: 'pop' });
  qPop.style.display = 'none';
  const qIn = el('input', { placeholder: 'Borrower, name, email, subject…  (Enter = search live mailbox too)' });
  const qSt = el('span', { className: 'st', textContent: '' });
  const qEx = el('div', { className: 'ex' });
  const qLive = el('button', { className: 'btn go', textContent: 'Search live mailbox ↵', title: 'Run these words in Outlook for current email' });
  const qAsk = el('button', { className: 'btn ai', textContent: '✨ Ask Claude', title: 'Describe what you want in plain English; Claude builds the search' });
  const qList = el('div', { className: 'list' });
  // Which backups to search: NAF and NMB toggles (remembered).
  const qScope = { naf: localStorage.getItem('claudeDesk.qNaf') !== '0', nmb: localStorage.getItem('claudeDesk.qNmb') !== '0' };
  const scopeBtn = (k, label) => { const b = el('button', { className: 'tg', textContent: label, title: 'Include ' + label + ' email (click to toggle)' }); b.onmousedown = (e) => e.preventDefault(); b.onclick = () => { qScope[k] = !qScope[k]; if (!qScope.naf && !qScope.nmb) qScope[k === 'naf' ? 'nmb' : 'naf'] = true; localStorage.setItem('claudeDesk.qNaf', qScope.naf ? '1' : '0'); localStorage.setItem('claudeDesk.qNmb', qScope.nmb ? '1' : '0'); drawScope(); qSearch(qIn.value); qIn.focus(); }; return b; };
  const tNaf = scopeBtn('naf', 'NAF'), tNmb = scopeBtn('nmb', 'NMB');
  const drawScope = () => { tNaf.classList.toggle('on', qScope.naf); tNmb.classList.toggle('on', qScope.nmb); };
  drawScope();
  const scoped = (t) => (qScope.naf && qScope.nmb) ? t : (t + ' ' + (qScope.naf ? 'naf' : 'nmb'));
  qPop.append(el('div', { className: 'top' }, el('div', { className: 'main' }, el('span', { textContent: '⚡' }), qIn),
    el('div', { className: 'row' }, tNaf, tNmb, qSt, qAsk, qLive), qEx), qList);
  qr.append(qst, qBtn, qPop);
  let qTimer = null, qSeq = 0, qHits = [], qSel = -1;
  const shortMb = (m) => /nmb/i.test(m) ? 'NMB' : /naf/i.test(m) ? 'NAF' : (m || '').split('@')[0];
  const fmtD = (d) => { const m = /^(\d{4})-(\d\d)-(\d\d)/.exec(d || ''); return m ? (+m[2]) + '/' + (+m[3]) + '/' + m[1] : (d || ''); };
  function drawHits(res) {
    qHits = res.hits || []; qSel = -1;
    const mbs = (res.mailboxes || []).map(shortMb).join(' + ');
    qSt.textContent = res.error ? res.error : (qIn.value.trim() ? (res.total + ' match' + (res.total === 1 ? '' : 'es') + ' in ' + mbs + ' backups' + (res.total > qHits.length ? ' (top ' + qHits.length + ')' : '')) : 'Searching ' + (mbs || 'backups') + ' · borrower matches first');
    if (!qHits.length) { qList.replaceChildren(el('div', { className: 'empty', textContent: qIn.value.trim() ? 'No matches in the backups. Press Enter to search the live mailbox.' : 'Start typing a borrower or name.' })); return; }
    qList.replaceChildren(...qHits.map((h, i) => {
      const mb = shortMb(h.mailbox);
      const it = el('div', { className: 'it' },
        el('div', { className: 'l1' }, el('span', { className: 'mb' + (mb === 'NMB' ? ' nmb' : ''), textContent: mb }), el('b', { textContent: h.subject || '(no subject)' }), el('span', { className: 'dt', textContent: fmtD(h.date) })),
        el('div', { className: 'l2' }, ...(h.borrower ? [el('span', { className: 'bw', textContent: h.borrower })] : []),
          el('span', { textContent: h.from + ' · ' + h.folder + (h.attachments ? ' · 📎' : '') })),
        el('div', { className: 'l3', textContent: h.snippet }));
      it.onclick = () => openHit(i);
      return it;
    }));
  }
  async function qSearch(text) {
    const my = ++qSeq;
    try {
      const res = await invoke('archive_search', { q: text.trim() ? scoped(text) : text });
      if (my !== qSeq) return;
      drawHits(res);
      if (res.error && /^Loading/.test(res.error)) setTimeout(() => { if (my === qSeq) qSearch(text); }, 1200);
    } catch (e) { if (my === qSeq) qSt.textContent = 'Search failed: ' + (e.message || e); }
  }
  async function openHit(i) {
    const h = qHits[i]; if (!h) return;
    const m = await invoke('archive_get', { id: h.id }).catch(() => null);
    if (!m) return;
    const back = el('button', { className: 'btn', textContent: '← Results' });
    back.onclick = () => drawHits({ hits: qHits, total: qHits.length, mailboxes: [] , error: null });
    const find = el('button', { className: 'btn', textContent: 'Find in live mailbox' });
    find.onclick = () => { hideQ(); runSearch('subject:' + quote(m.subject.replace(/^(re|fw|fwd):\s*/i, '').slice(0, 80))); };
    qList.replaceChildren(el('div', { className: 'det' },
      el('div', { className: 'row' }, back, find),
      el('h3', { textContent: m.subject || '(no subject)' }),
      el('div', { className: 'meta' },
        el('div', { textContent: shortMb(m.mailbox) + ' backup · ' + m.folder + ' · ' + fmtD(m.date) }),
        el('div', { textContent: 'From: ' + m.from }), el('div', { textContent: 'To: ' + m.to }),
        ...(m.borrower ? [el('div', { textContent: 'Borrower: ' + m.borrower })] : []),
        ...(m.attachments ? [el('div', { textContent: '📎 ' + m.attachments })] : [])),
      el('div', { className: 'body', textContent: m.body })));
  }
  const hideQ = () => { qPop.style.display = 'none'; };
  function showQ() {
    const r = qBtn.getBoundingClientRect();
    // qPop sits inside qHost, which is already moved next to the button: subtract that offset, keep it on screen.
    const h = qHost.getBoundingClientRect(), w = Math.min(620, innerWidth - 16);
    qPop.style.width = w + 'px';
    qPop.style.left = (Math.max(8, Math.min(r.left - 200, innerWidth - w - 8)) - h.left) + 'px'; qPop.style.top = (r.bottom + 6 - h.top) + 'px';
    qPop.style.display = 'flex'; qIn.focus(); qIn.select(); qSearch(qIn.value);
  }
  const liveSearch = () => { const t = qIn.value.trim(); if (!t) return; hideQ(); runSearch(t); };
  qIn.oninput = () => { clearTimeout(qTimer); qEx.textContent = ''; qTimer = setTimeout(() => qSearch(qIn.value), 110); };
  qIn.__onKey = (e) => {
    if (e.key === 'Escape') hideQ();
    else if (e.key === 'Enter' && (e.ctrlKey || e.altKey)) askClaude();
    else if (e.key === 'Enter') { if (qSel >= 0) openHit(qSel); else liveSearch(); }
    else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      const items = [...qList.querySelectorAll('.it')]; if (!items.length) return;
      qSel = Math.max(0, Math.min(items.length - 1, qSel + (e.key === 'ArrowDown' ? 1 : -1)));
      items.forEach((n, i) => n.classList.toggle('sel', i === qSel)); items[qSel].scrollIntoView({ block: 'nearest' });
      e.preventDefault();
    }
  };
  async function askClaude() {
    const t = qIn.value.trim();
    if (!t) { qEx.textContent = 'Type what you are looking for, e.g. "Rizzolo bank statements since September".'; return; }
    qAsk.disabled = true; qEx.textContent = '✨ Claude is building the search…';
    try {
      const raw = await invoke('claude_search', { question: t });
      const j = JSON.parse((raw.match(/\{[\s\S]*\}/) || ['{}'])[0]);
      qEx.textContent = '✨ ' + (j.explain || 'Search') + (j.outlook ? '  ·  Outlook: ' + j.outlook : '');
      if (j.archive) { qSeq++; const res = await invoke('archive_search', { q: scoped(j.archive) }); drawHits(res); }
      if (j.outlook) runSearch(j.outlook);
    } catch (e) { qEx.textContent = 'Claude search failed: ' + (e.message || e); }
    finally { qAsk.disabled = false; }
  }
  qAsk.onclick = askClaude;
  qLive.onclick = liveSearch;
  qBtn.onclick = () => { if (qPop.style.display !== 'none') hideQ(); else showQ(); };
  document.addEventListener('mousedown', (e) => { if (!e.composedPath().includes(qHost)) hideQ(); });
  document.addEventListener('keydown', (e) => {
    if (e.ctrlKey && e.shiftKey && (e.key === 'F' || e.key === 'f')) { e.preventDefault(); e.stopPropagation(); if (qPop.style.display !== 'none') hideQ(); else showQ(); }
  }, true);
  function placeQuickBtn() {
    if (!document.body) return;
    if (!qHost.isConnected) document.body.appendChild(qHost);
    if (sHost.style.display === 'none' || !sBtn.isConnected) { qHost.style.display = 'none'; return; }
    const r = sBtn.getBoundingClientRect();
    qHost.style.display = '';
    qHost.style.left = (r.right + 6) + 'px';
    qHost.style.top = r.top + 'px';
  }
  setInterval(placeQuickBtn, 1000);
  addEventListener('resize', placeQuickBtn);

  const mount = () => { if (document.body && !document.getElementById('claude-host')) document.body.appendChild(host); };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mount); else mount();
  // Outlook re-renders its root occasionally; make sure the button stays.
  setInterval(mount, 3000);
})();
