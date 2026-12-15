//! In-app tabs: one window, a small tab bar webview on top, and one webview per tab.
//! Links that Outlook opens in a new window (OneDrive, SharePoint, attachments, web links)
//! become new tabs here instead of separate windows. Microsoft sign-in popups stay popups,
//! because they need their opener.

use serde::Serialize;
use std::sync::Mutex;
use tauri::webview::{NewWindowResponse, PageLoadEvent};
use tauri::{
    AppHandle, Emitter, LogicalPosition, LogicalSize, Manager, Url, Webview, WebviewBuilder, WebviewUrl, Window,
};

pub const BAR_HEIGHT: f64 = 36.0;
pub const TABBAR: &str = "tabbar";

#[derive(Clone, Serialize)]
pub struct Tab {
    pub label: String,
    pub title: String,
    pub url: String,
}

#[derive(Default)]
pub struct Tabs {
    pub list: Vec<Tab>,
    pub active: String,
    pub next: u32,
}

pub type TabState = Mutex<Tabs>;

#[derive(Clone, Serialize)]
pub struct TabsView {
    pub tabs: Vec<Tab>,
    pub active: String,
}

/// Sign-in and auth popups must stay real popups so they can talk back to their opener.
pub fn is_auth_popup(url: &Url) -> bool {
    let host = url.host_str().unwrap_or("");
    host.starts_with("login.") || host.contains("login.microsoftonline") || host.contains("login.live")
        || host.starts_with("account.") || url.scheme() == "about"
}

/// Short title for a tab until the page reports its own.
pub fn guess_title(url: &Url) -> String {
    let host = url.host_str().unwrap_or("");
    if host.contains("onedrive") || host.contains("-my.sharepoint") { "OneDrive".into() }
    else if host.contains("sharepoint") { "SharePoint".into() }
    else if host.contains("outlook") { "Outlook".into() }
    else { host.trim_start_matches("www.").to_string() }
}

fn view(state: &Tabs) -> TabsView {
    TabsView { tabs: state.list.clone(), active: state.active.clone() }
}

pub fn emit(app: &AppHandle) {
    let st = app.state::<TabState>();
    let v = view(&st.lock().unwrap());
    let _ = app.emit_to(TABBAR, "tabs-changed", v);
}

/// Places the tab bar and the active tab; hides the rest.
pub fn layout(window: &Window) {
    let app = window.app_handle();
    let Ok(size) = window.inner_size() else { return };
    let scale = window.scale_factor().unwrap_or(1.0);
    let w = size.width as f64 / scale;
    let h = size.height as f64 / scale;
    if let Some(bar) = app.get_webview(TABBAR) {
        let _ = bar.set_position(LogicalPosition::new(0.0, 0.0));
        let _ = bar.set_size(LogicalSize::new(w, BAR_HEIGHT));
    }
    let st = app.state::<TabState>();
    let st = st.lock().unwrap();
    for t in &st.list {
        if let Some(wv) = app.get_webview(&t.label) {
            if t.label == st.active {
                let _ = wv.set_position(LogicalPosition::new(0.0, BAR_HEIGHT));
                let _ = wv.set_size(LogicalSize::new(w, (h - BAR_HEIGHT).max(100.0)));
            } else {
                // Park inactive tabs off-screen instead of hiding them: WebView2 can stay
                // blank after a hide/show cycle, and parked tabs keep their state.
                let _ = wv.set_position(LogicalPosition::new(-20000.0, BAR_HEIGHT));
                let _ = wv.set_size(LogicalSize::new(w, (h - BAR_HEIGHT).max(100.0)));
            }
        }
    }
}

/// Opens `url` in a new tab and switches to it.
pub fn open(app: &AppHandle, url: Url, inject: &'static str) -> Result<String, String> {
    let window = app.get_window("main").ok_or("no main window")?;
    let label = {
        let st = app.state::<TabState>();
        let mut st = st.lock().unwrap();
        st.next += 1;
        let label = format!("tab-{}", st.next);
        st.list.push(Tab { label: label.clone(), title: guess_title(&url), url: url.to_string() });
        st.active = label.clone();
        label
    };
    let app_nw = app.clone();
    let app_title = app.clone();
    let app_load = app.clone();
    let builder = WebviewBuilder::new(&label, WebviewUrl::External(url))
        .initialization_script(inject)
        // Let pages handle dropped files themselves (Outlook attachments), like in a browser.
        .disable_drag_drop_handler()
        .on_new_window(move |u, _features| {
            if is_auth_popup(&u) {
                return NewWindowResponse::Allow;
            }
            let app = app_nw.clone();
            let _ = app_nw.run_on_main_thread(move || { let _ = open(&app, u, inject); });
            NewWindowResponse::Deny
        })
        .on_document_title_changed(move |wv: Webview, title: String| {
            set_title(&app_title, wv.label(), Some(title), None);
        })
        .on_page_load(move |wv, p| {
            if p.event() == PageLoadEvent::Finished {
                set_title(&app_load, wv.label(), None, Some(p.url().to_string()));
            }
        });
    window
        .add_child(builder, LogicalPosition::new(0.0, BAR_HEIGHT), LogicalSize::new(800.0, 600.0))
        .map_err(|e| e.to_string())?;
    layout(&window);
    emit(app);
    Ok(label)
}

fn set_title(app: &AppHandle, label: &str, title: Option<String>, url: Option<String>) {
    {
        let st = app.state::<TabState>();
        let mut st = st.lock().unwrap();
        if let Some(t) = st.list.iter_mut().find(|t| t.label == label) {
            if let Some(title) = title.filter(|s| !s.trim().is_empty()) { t.title = title; }
            if let Some(url) = url { t.url = url; }
        }
    }
    emit(app);
}

pub fn select(app: &AppHandle, label: &str) {
    {
        let st = app.state::<TabState>();
        let mut st = st.lock().unwrap();
        if st.list.iter().any(|t| t.label == label) { st.active = label.to_string(); }
    }
    if let Some(w) = app.get_window("main") { layout(&w); }
    if let Some(wv) = app.get_webview(label) { let _ = wv.set_focus(); }
    emit(app);
}

/// Closes a tab. The first (Outlook) tab can't be closed.
pub fn close(app: &AppHandle, label: &str) {
    let next_active = {
        let st = app.state::<TabState>();
        let mut st = st.lock().unwrap();
        let Some(i) = st.list.iter().position(|t| t.label == label) else { return };
        if i == 0 { return; }
        st.list.remove(i);
        if st.active == label {
            let j = i.min(st.list.len() - 1);
            st.active = st.list[j].label.clone();
        }
        st.active.clone()
    };
    if let Some(wv) = app.get_webview(label) { let _ = wv.close(); }
    select(app, &next_active);
}

pub fn snapshot(app: &AppHandle) -> TabsView {
    view(&app.state::<TabState>().lock().unwrap())
}
