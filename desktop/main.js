// Rivera Quote Studio — Windows desktop app.
// Serves the bundled web app on a private secure scheme (rivera://) so storage,
// file pickers and the Synology folder connection work like in Chrome.
const { app, BrowserWindow, protocol, net, shell, session, Menu, Tray, nativeImage, desktopCapturer } = require("electron");
const path = require("path");
const fs = require("fs");
const { pathToFileURL } = require("url");

protocol.registerSchemesAsPrivileged([
  { scheme: "rivera", privileges: { standard: true, secure: true, supportFetchAPI: true, corsEnabled: true, stream: true } }
]);

const WEB = path.join(__dirname, "web");
let win = null;

function filesFromArgs(argv) {
  return argv.slice(1).filter(a => !a.startsWith("-") && /\.(pdf|xlsx|xlsm|xls|csv|docx|doc|txt|eml|png|jpe?g|webp|json)$/i.test(a) && fs.existsSync(a));
}
function sendFiles(paths) {
  if (!win || !paths.length) return;
  const list = paths.map(p => ({ name: path.basename(p), type: "", b64: fs.readFileSync(p).toString("base64") }));
  win.webContents.executeJavaScript(`window.riveraReceiveFiles && window.riveraReceiveFiles(${JSON.stringify(list)})`).catch(() => {});
}


// Look for rivera-data-pack.json in Dropbox (SALES/Rivera Quote Studio), Downloads, Documents, Desktop or next to the app,
// and hand the newest one to the app so the rate card loads by itself.
const os = require("os");
function dropboxRoots() {
  const out = [];
  for (const base of [process.env.APPDATA, process.env.LOCALAPPDATA].filter(Boolean)) {
    try { const j = JSON.parse(fs.readFileSync(path.join(base, "Dropbox", "info.json"), "utf8")); for (const k of Object.keys(j)) if (j[k] && j[k].path) out.push(j[k].path); } catch (e) {}
  }
  const h = os.homedir();
  try { for (const n of fs.readdirSync(h)) if (/dropbox/i.test(n)) out.push(path.join(h, n)); } catch (e) {}
  return [...new Set(out)];
}
function packCandidates() {
  const h = os.homedir(), c = [];
  for (const r of dropboxRoots()) for (const s of ["RIVERA Team Folder/SALES/Rivera Quote Studio", "SALES/Rivera Quote Studio", "Rivera Quote Studio", ""]) c.push([path.join(r, s), "Dropbox"]);
  for (const [d, l] of [["Downloads", "Downloads"], ["Documents/Rivera Quote Studio", "Documents"], ["Documents", "Documents"], ["Desktop", "Desktop"]]) c.push([path.join(h, d), l]);
  c.push([path.dirname(process.execPath), "the app folder"]);
  if (process.env.PORTABLE_EXECUTABLE_DIR) c.push([process.env.PORTABLE_EXECUTABLE_DIR, "the app folder"]);
  return c;
}
function findPack() {
  let best = null;
  for (const [dir, label] of packCandidates()) {
    let names = []; try { names = fs.readdirSync(dir).filter(n => /^rivera-data-pack.*\.json$/i.test(n)); } catch (e) {}
    for (const n of names) {
      try {
        const f = path.join(dir, n); const st = fs.statSync(f);
        if (!st.isFile() || st.size > 5e6) continue;
        const j = JSON.parse(fs.readFileSync(f, "utf8")); if (j.kind !== "rivera-datapack") continue;
        if (!best || String(j.createdAt || "") > String(best.j.createdAt || "")) best = { j, label };
      } catch (e) {}
    }
  }
  return best;
}

// Scan the synced Dropbox tender folders and send the file list to the app (it classifies and adds new documents).
const SCAN_DIRS = ["RIVERA Team Folder/SALES/RCM", "RIVERA Team Folder/FINANCE/COMPANY DOCUMENTS", "RIVERA Team Folder/OPERATIONS", "RIVERA Team Folder/SALES/Rivera Quote Studio", "RIVERA Team Folder/SALES/COMPANY CREDENTIALS", "RIVERA Team Folder/QUALITY", "RIVERA Team Folder/PURCHASE/10.SUPPLIER REGISTRATION", "RIVERA Team Folder/PURCHASE/SWARNAGIRI COPPER CERTIFICATE"];
function walk(dir, base, out, depth) {
  if (depth > 10 || out.length > 80000) return;
  let ents = []; try { ents = fs.readdirSync(dir, { withFileTypes: true }); } catch (e) { return; }
  for (const e of ents) {
    if (e.name.startsWith(".") || /^RCR\b|^RCR[ _-]|^TRANSFER$|^2025-01-30_OLD DATA$/i.test(e.name)) continue;
    const full = path.join(dir, e.name);
    if (e.isDirectory()) walk(full, base, out, depth + 1);
    else if (/\.(pdf|docx?|xlsx?)$/i.test(e.name)) { try { const st = fs.statSync(full); out.push({ path: "/" + path.relative(base, full).split(path.sep).join("/"), size: st.size, date: st.mtime.toISOString().slice(0, 10) }); } catch (er) {} }
  }
}
function scanDocs() {
  if (!win) return;
  for (const root of dropboxRoots()) {
    const files = [];
    for (const d of SCAN_DIRS) { const full = path.join(root, d); if (fs.existsSync(full)) walk(full, root, files, 0); }
    if (files.length) { win.webContents.executeJavaScript(`window.riveraDocScan && window.riveraDocScan(${JSON.stringify(files)}, ${JSON.stringify(path.basename(root))})`).catch(() => {}); return; }
  }
}

// GeM bids: GeM blocks requests from outside India, so the Windows app on the office PC does the GeM search and hands the rows to the page.
const GEM = { sess: null, at: 0 };
const GEM_UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36";
async function gemSession(force) {
  if (!force && GEM.sess && Date.now() - GEM.at < 15 * 60000) return GEM.sess;
  const r = await fetch("https://bidplus.gem.gov.in/all-bids", { headers: { "User-Agent": GEM_UA } });
  const html = await r.text(), sc = typeof r.headers.getSetCookie === "function" ? r.headers.getSetCookie() : [r.headers.get("set-cookie") || ""];
  const cookies = sc.map(c => String(c).split(";")[0]).filter(Boolean).join("; ");
  const pick = id => (html.match(new RegExp('id=["\']' + id + '["\'][^>]*value=["\']([^"\']+)', "i")) || html.match(new RegExp('value=["\']([^"\']+)["\'][^>]*id=["\']' + id + '["\']', "i")) || [])[1];
  const csrf = pick("chash"), cname = pick("cname") || "csrf_bd_gem_nk";
  if (!csrf) throw new Error("GeM security token not found");
  GEM.sess = { cookies, csrf, cname }; GEM.at = Date.now(); return GEM.sess;
}
async function gemSearch(kw, page, status) {
  for (let attempt = 0; attempt < 2; attempt++) {
    const s = await gemSession(attempt > 0);
    const payload = { page, param: { searchBid: kw, searchType: "fullText" }, filter: { bidStatusType: status || "ongoing_bids", byType: "all", highBidValue: "", byEndDate: { from: "", to: "" }, sort: "Bid-End-Date-Latest" } };
    const body = new URLSearchParams({ payload: JSON.stringify(payload) }); body.set(s.cname, s.csrf);
    const r = await fetch("https://bidplus.gem.gov.in/all-bids-data", { method: "POST", body, headers: { "User-Agent": GEM_UA, "Cookie": s.cookies, "X-Requested-With": "XMLHttpRequest", "Referer": "https://bidplus.gem.gov.in/all-bids", "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8" } });
    const t = await r.text(); let j = null; try { j = JSON.parse(t); } catch (e) { }
    if (j && j.response && j.response.response) return j.response.response;
    GEM.sess = null;
  }
  throw new Error("GeM did not answer the search");
}
// Original tender documents for the bid pack: only PDF / Word files inside the scanned tender folders.
async function dropboxFile(rel) {
  const head = { "access-control-allow-origin": "*" };
  if (!/\.(pdf|docx?)$/i.test(rel)) return new Response("Not allowed", { status: 403, headers: head });
  for (const root of dropboxRoots()) {
    const full = path.normalize(path.join(root, rel)), r = path.relative(root, full).split(path.sep).join("/");
    if (r.startsWith("..") || !SCAN_DIRS.some(d => r.toLowerCase().startsWith(d.toLowerCase() + "/"))) continue;
    if (!fs.existsSync(full)) continue;
    const res = await net.fetch(pathToFileURL(full).toString());
    return new Response(res.body, { headers: { ...head, "content-type": /\.pdf$/i.test(full) ? "application/pdf" : "application/octet-stream" } });
  }
  return new Response("Not found", { status: 404, headers: head });
}
function sendPack() {
  if (!win) return; const b = findPack(); if (!b) return;
  win.webContents.executeJavaScript(`window.riveraReceivePack && window.riveraReceivePack(${JSON.stringify(b.j)}, ${JSON.stringify(b.label)})`).catch(() => {});
}

/* ---- always the newest app: pages come from the live website (kept in a cache for offline use); the bundled copy is the last fallback ---- */
const LIVE = "https://riverasalesindia-del.github.io/rivera-quote-studio";
const LIVE_TYPES = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".css": "text/css", ".json": "application/json", ".webmanifest": "application/manifest+json", ".png": "image/png", ".svg": "image/svg+xml", ".ico": "image/x-icon", ".txt": "text/plain" };
function cacheDir() { const d = path.join(app.getPath("userData"), "webcache"); try { fs.mkdirSync(d, { recursive: true }); } catch (e) {} return d; }
async function liveFile(p, bundled) {
  const ext = path.extname(p).toLowerCase(), type = LIVE_TYPES[ext];
  const cached = path.join(cacheDir(), p.replace(/[^a-z0-9._-]+/gi, "_"));
  if (type && p !== "/sw.js") {
    try {
      const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), ext === ".html" ? 5000 : 8000);
      const r = await fetch(LIVE + p + (ext === ".html" ? "?v=" + Date.now() : ""), { signal: ctl.signal, cache: "no-store" }).finally(() => clearTimeout(t));
      if (r.ok) { const buf = Buffer.from(await r.arrayBuffer()); if (buf.length > 200 || ext !== ".html") { try { fs.writeFileSync(cached, buf); } catch (e) {} return new Response(buf, { headers: { "content-type": type } }); } }
    } catch (e) {}
    try { if (fs.existsSync(cached)) return new Response(fs.readFileSync(cached), { headers: { "content-type": type } }); } catch (e) {}
  }
  return net.fetch(pathToFileURL(bundled).toString());
}
/* ---- the Windows app updates itself from GitHub releases ---- */
function setupAutoUpdate() {
  let au; try { au = require("electron-updater").autoUpdater; } catch (e) { return; }
  au.autoDownload = true; au.autoInstallOnAppQuit = true;
  au.on("update-downloaded", info => {
    if (win && !win.isVisible()) { app.isQuitting = true; au.quitAndInstall(true, true); return; } /* running in the tray: update quietly and come back */
    const { dialog } = require("electron");
    dialog.showMessageBox(win, { type: "info", buttons: ["Restart now", "Later"], defaultId: 0, cancelId: 1, title: "Update ready", message: `Rivera ERP ${info.version} is ready.`, detail: "Restart now to use it, or it will be installed when you close the app." }).then(r => { if (r.response === 0) { app.isQuitting = true; au.quitAndInstall(); } }).catch(() => {});
  });
  au.on("error", () => {});
  const check = () => au.checkForUpdates().catch(() => {});
  setTimeout(check, 8000); setInterval(check, 2 * 3600 * 1000);
}
/* ---- always on: starts with Windows (hidden in the tray) and stays running when the window is closed ---- */
const HIDDEN = process.argv.includes("--hidden");
let tray = null;
function prefsFile() { return path.join(app.getPath("userData"), "prefs.json"); }
function prefs() { try { return JSON.parse(fs.readFileSync(prefsFile(), "utf8")); } catch (e) { return {}; } }
function savePrefs(p) { try { fs.writeFileSync(prefsFile(), JSON.stringify({ ...prefs(), ...p })); } catch (e) {} }
/* p314: 🎥 morning meeting recorder - on the meeting PC (tick in the tray menu, once) the app opens the Rivera Recorder in the
   background at 8:58 Mon–Sat; it records the screen (Google Meet) + system sound + mic from 9:00 to 9:30 by itself, uploads, and
   the server mails everyone the video + transcript + notes. Settings: prefs meetRec, meetS / meetE (HH:MM), meetDays (e.g. "1-6"). */
let recWin = null;
/* p315: no tick needed - the PC where the ERP is signed in as the meeting host (crm@rivera.co.in, or the "meetHost" pref) records by
   itself. A tick in the tray still turns it on for another PC; un-ticking turns it off for good on this PC. */
let hostCheck315 = 0;
async function autoHost315() {
  const P = prefs(); if (P.meetRec !== undefined || !win || win.isDestroyed() || Date.now() - hostCheck315 < 5 * 60000) return;
  hostCheck315 = Date.now();
  try {
    const em = String(await win.webContents.executeJavaScript('(function(){try{return (typeof AUTH!=="undefined"&&AUTH.user&&AUTH.user.email)||""}catch(e){return ""}})()', true) || "").toLowerCase();
    const hosts = String(P.meetHost || "crm@rivera.co.in").toLowerCase().split(/[,\s]+/).filter(Boolean);
    if (em && hosts.includes(em)) { savePrefs({ meetRec: true, meetAuto: em }); try { tray && tray.setContextMenu(trayMenu315()); } catch (e) {} }
  } catch (e) {}
}
let trayMenu315 = () => null;
function meetRecTick(force) {
  try {
    autoHost315();
    const P = prefs(); if (!P.meetRec || P.meetAuto330 !== false) return;   /* p330: "record any Google Meet" replaces the fixed 9:00 slot */
    const now = new Date(), day = now.getDay(), d = String(P.meetDays || "1-6").match(/^(\d)-(\d)$/), days = d ? Array.from({ length: +d[2] - +d[1] + 1 }, (_, i) => (+d[1] + i) % 7) : String(P.meetDays).split(",").map(Number);
    const hm = t => { const [h, m] = String(t).split(":").map(Number); const x = new Date(now); x.setHours(h, m, 0, 0); return x.getTime(); };
    const S = P.meetS || "09:00", E = P.meetE || "09:30", today = now.toISOString().slice(0, 10);
    if (recWin && !recWin.isDestroyed() && now.getTime() > hm(E) + 90 * 60000) { recWin.destroy(); recWin = null; }   /* 1½ h after the end: upload is done */
    if (!days.includes(day) || (recWin && !recWin.isDestroyed())) return;
    if (P.meetLast === today && !force) return;
    const t = now.getTime(); if (!force && !(t >= hm(S) - 3 * 60000 && t < hm(E) - 2 * 60000)) return;
    savePrefs({ meetLast: today });
    recWin = new BrowserWindow({ show: false, width: 1100, height: 800, title: "Rivera Recorder", icon: path.join(__dirname, "icon.png"), webPreferences: { contextIsolation: true, sandbox: true, backgroundThrottling: false } });
    recWin.webContents.setAudioMuted(true);
    recWin.loadURL(`rivera://app/recorder.html?auto=screen&s=${S}&e=${E}&days=${encodeURIComponent(P.meetDays || "1-6")}&t=${encodeURIComponent(P.meetT || "Morning Meeting")}`);
    recWin.on("closed", () => { recWin = null; });
  } catch (e) {}
}
/* p330: any PC, any time - when a Google Meet window is open on this PC the app records it by itself (whole screen + meeting sound
   + mic), and when the Meet has been closed for about 3 minutes it stops and uploads. A tray note says the meeting is being recorded.
   The server mails the video + transcript once per meeting, even if several PCs recorded the same Meet. Tray tick turns it off. */
let meetSeen330 = 0, meetGone330 = 0, meetRec330 = null; const meetOld330 = [];
const meetName330 = n => /meet\.google\.com/i.test(n) || /^\s*Meet\s*[-–—|]/i.test(n) || /\bGoogle Meet\b/i.test(n);
async function meetTick330() {
  try {
    for (let i = meetOld330.length - 1; i >= 0; i--) { const o = meetOld330[i]; if (o.isDestroyed()) meetOld330.splice(i, 1); else if (Date.now() - o._stopped > 75 * 60000) { o.destroy(); meetOld330.splice(i, 1); } }
    if (prefs().meetAuto330 === false) return;
    const src = await desktopCapturer.getSources({ types: ["window"], thumbnailSize: { width: 0, height: 0 }, fetchWindowIcons: false });
    const w = src.find(s => meetName330(s.name || ""));
    if (w) {
      meetGone330 = 0;
      if (meetRec330 && !meetRec330.isDestroyed()) return;
      if (recWin && !recWin.isDestroyed()) return;   /* the old fixed-time recorder is already running */
      if (++meetSeen330 < 2) return;                 /* seen on two checks in a row (about 40 s) */
      const code = (w.name.match(/\b([a-z]{3}-[a-z]{4}-[a-z]{3})\b/i) || [])[1];
      const t = "Google Meet " + (code || w.name.replace(/\s*[-–—]\s*(Google Chrome|Microsoft.? Edge|Brave|Opera|Mozilla Firefox).*$/i, "").replace(/^\s*Meet\s*[-–—|]\s*/i, "").trim().slice(0, 50));
      meetRec330 = new BrowserWindow({ show: false, width: 1100, height: 800, title: "Rivera Recorder", icon: path.join(__dirname, "icon.png"), webPreferences: { contextIsolation: true, sandbox: true, backgroundThrottling: false } });
      meetRec330.webContents.setAudioMuted(true);
      meetRec330.loadURL(`rivera://app/recorder.html?auto=screen&meet=1&mt=${encodeURIComponent(t)}`);
      const me = meetRec330; me.on("closed", () => { if (meetRec330 === me) meetRec330 = null; });
      try { tray && tray.displayBalloon && tray.displayBalloon({ title: "Rivera ERP is recording this meeting", content: "Google Meet is open on this PC, so the meeting is being recorded. It stops by itself when the Meet closes." }); } catch (e) {}
    } else {
      meetSeen330 = 0;
      if (meetRec330 && !meetRec330.isDestroyed() && ++meetGone330 >= 9) {   /* Meet gone for about 3 minutes */
        const me = meetRec330; me._stopped = Date.now(); meetRec330 = null; meetGone330 = 0; meetOld330.push(me);
        me.webContents.executeJavaScript("window.rivStop330 && window.rivStop330()").catch(() => {});
      }
    }
  } catch (e) {}
}
function setAutoStart(on) { try { app.setLoginItemSettings({ openAtLogin: !!on, args: ["--hidden"] }); } catch (e) {} savePrefs({ autoStart: !!on }); }
function showWin() { if (!win) return; if (win.isMinimized()) win.restore(); win.show(); win.focus(); }
function setupTray() {
  try {
    const img = nativeImage.createFromPath(path.join(__dirname, "icon.png")).resize({ width: 16, height: 16 });
    tray = new Tray(img); tray.setToolTip("Rivera ERP — running");
    const menu = () => Menu.buildFromTemplate([
      { label: "Open Rivera ERP", click: showWin },
      { type: "separator" },
      { label: "Record every Google Meet on this PC automatically", type: "checkbox", checked: prefs().meetAuto330 !== false, click: m => { savePrefs({ meetAuto330: m.checked }); tray.setContextMenu(menu()); } },
      { label: "Start with Windows", type: "checkbox", checked: prefs().autoStart !== false, click: m => { setAutoStart(m.checked); tray.setContextMenu(menu()); } },
      { label: "Check for updates", click: () => { try { require("electron-updater").autoUpdater.checkForUpdates(); } catch (e) {} } },
      { type: "separator" },
      { label: "Quit", click: () => { app.isQuitting = true; app.quit(); } }
    ]);
    trayMenu315 = menu; tray.setContextMenu(menu()); tray.on("click", showWin); tray.on("double-click", showWin);
  } catch (e) {}
  if (prefs().autoStart === undefined) setAutoStart(true); else setAutoStart(prefs().autoStart);
}
function createWindow() {
  win = new BrowserWindow({
    width: 1440, height: 920, minWidth: 900, minHeight: 600,
    title: "Rivera ERP", icon: path.join(__dirname, "icon.png"),
    backgroundColor: "#EEF1F0", autoHideMenuBar: true,
    show: !HIDDEN, webPreferences: { contextIsolation: true, sandbox: true, spellcheck: true, backgroundThrottling: false }
  });
  /* closing the window keeps the app running in the tray, so GeM pulls, Synology filing and alerts keep working */
  win.on("close", e => { if (!app.isQuitting) { e.preventDefault(); win.hide(); if (!prefs().trayTold) { savePrefs({ trayTold: true }); try { tray && tray.displayBalloon && tray.displayBalloon({ title: "Rivera Quote Studio is still running", content: "It keeps pulling tenders in the background. Right-click the tray icon to open or quit." }); } catch (er) {} } } });
  win.webContents.setWindowOpenHandler(({ url }) => { shell.openExternal(url); return { action: "deny" }; });
  win.webContents.on("will-navigate", (e, url) => { if (!url.startsWith("rivera://")) { e.preventDefault(); shell.openExternal(url); } });
  win.webContents.on("did-finish-load", () => { sendFiles(filesFromArgs(process.argv)); setTimeout(sendPack, 2500); setTimeout(scanDocs, 9000); });
  setInterval(scanDocs, 30 * 60000);
  win.on("focus", () => { if (Date.now() - (win._pk || 0) > 600000) { win._pk = Date.now(); sendPack(); } });
  win.loadURL("rivera://app/index.html#apps");
}

if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on("second-instance", (_e, argv) => {
    if (win) { showWin(); sendFiles(filesFromArgs(argv)); }
  });
  app.whenReady().then(() => {
    protocol.handle("rivera", req => {
      const u = new URL(req.url);
      let p = decodeURIComponent(u.pathname || "/");
      if (u.host === "dbx") return dropboxFile(p);
      if (u.host === "gem" && p === "/result") return (async () => {
        try { const id = String(u.searchParams.get("id") || "").replace(/[^0-9]/g, ""); if (!id) throw new Error("No bid id");
          const r = await fetch("https://bidplus.gem.gov.in/bidding/bid/getBidResultView/" + id, { headers: { "User-Agent": GEM_UA } });
          return new Response(await r.text(), { status: r.status, headers: { "content-type": "text/html; charset=utf-8" } }); }
        catch (e) { return new Response(String(e && e.message || e), { status: 502 }); }
      })();
      if (u.host === "gem") return (async () => {
        const head = { "content-type": "application/json", "access-control-allow-origin": "*" };
        try { const r = await gemSearch(String(u.searchParams.get("kw") || "").slice(0, 80), Math.max(1, Math.min(500, +u.searchParams.get("page") || 1)), u.searchParams.get("status") || "ongoing_bids"); return new Response(JSON.stringify({ ok: true, numFound: r.numFound || 0, docs: r.docs || [] }), { headers: head }); }
        catch (e) { return new Response(JSON.stringify({ ok: false, error: String(e && e.message || e) }), { status: 502, headers: head }); }
      })();
      /* Tally Prime bridge: the page POSTs Tally XML to rivera://tally?host=…&port=…; only this PC or the office LAN is allowed */
      if (u.host === "tally") return (async () => {
        const head = { "content-type": "text/xml; charset=utf-8", "access-control-allow-origin": "*" };
        try {
          const host = String(u.searchParams.get("host") || "localhost").trim(), port = Math.max(1, Math.min(65535, +u.searchParams.get("port") || 9000));
          if (!/^(localhost|127\.0\.0\.1|10\.\d+\.\d+\.\d+|192\.168\.\d+\.\d+|172\.(1[6-9]|2\d|3[01])\.\d+\.\d+|[a-z0-9-]+)$/i.test(host)) throw new Error("Tally must be on this PC or the office network");
          const body = req.method === "POST" ? await req.text() : "";
          if (body.length > 8e6) throw new Error("Too much at once");
          const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 30000);
          const r = await fetch(`http://${host}:${port}`, { method: "POST", body, headers: { "content-type": "text/xml; charset=utf-8" }, signal: ctl.signal }).finally(() => clearTimeout(t));
          return new Response(await r.text(), { status: r.status, headers: head });
        } catch (e) { return new Response(`<ERROR>${String(e && e.message || e).replace(/[<&]/g, "")}</ERROR>`, { status: 502, headers: head }); }
      })();
      if (p === "/" || p === "") p = "/index.html";
      const file = path.normalize(path.join(WEB, p));
      if (!file.startsWith(WEB)) return new Response("Not allowed", { status: 403 });
      return liveFile(p, file);
    });
    session.defaultSession.setPermissionRequestHandler((_wc, _perm, cb) => cb(true));
    /* p314: screen + this PC's sound for the meeting recorder - no picker, no tap (whole screen, system audio) */
    try { session.defaultSession.setDisplayMediaRequestHandler((_req, cb) => { desktopCapturer.getSources({ types: ["screen"] }).then(src => cb(src[0] ? { video: src[0], audio: "loopback" } : {})).catch(() => cb({})); }); } catch (e) {}
    session.defaultSession.setPermissionCheckHandler(() => true);
    Menu.setApplicationMenu(null);
    createWindow();
    setupTray();
    setInterval(meetRecTick, 30000); setTimeout(meetRecTick, 15000);
    setInterval(meetTick330, 20000); setTimeout(meetTick330, 10000);
    setupAutoUpdate();
  });
  app.on("before-quit", () => { app.isQuitting = true; });
  app.on("window-all-closed", () => { if (app.isQuitting) app.quit(); });
}
