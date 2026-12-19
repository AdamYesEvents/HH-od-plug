/*!
 * HireHop OneDrive Module — files tool
 * Replaces the content of HireHop's Files tab (#files_tab) with a browsable
 * OneDrive/SharePoint folder rooted at /Jobs/{year}/{job_data.ID}. Lazy: nothing
 * happens until the user activates the Files tab.
 *
 * Auth: a popup to the dev-harness page (postMessage bridge). MSAL lives entirely
 * on the harness's origin where PKCE/state/nonce all work; here we just hold the
 * returned access token in memory until it expires, then re-popup.
 *
 * Version: 0.4.0
 */
(function () {
  "use strict";

  var HARNESS_URL = "https://adamyesevents.github.io/HH-od-plug/";
  var HARNESS_ORIGIN = "https://adamyesevents.github.io";
  var SITE_PATH = "/sites/yeseventsltd.sharepoint.com:/sites/YesEventsLtd";
  var GRAPH = "https://graph.microsoft.com/v1.0";

  var accessToken = null;
  var tokenExpiresMs = 0;
  var account = null;
  var siteId = null;
  var jobRootPath = null;
  var mountedFor = null;

  console.log("[HH-OD] files tool v0.4.0 loaded");

  function ensureAuth() {
    if (accessToken && Date.now() < tokenExpiresMs - 60000) return Promise.resolve();
    return new Promise(function (resolve, reject) {
      var url = HARNESS_URL + "?auth=1&origin=" + encodeURIComponent(location.origin);
      var popup = window.open(url, "hhOdAuth", "width=520,height=640");
      if (!popup) { reject(new Error("Popup blocked by browser")); return; }

      var done = false;
      function cleanup() {
        done = true;
        window.removeEventListener("message", onMsg);
        clearInterval(closedCheck);
        clearTimeout(timeout);
      }
      function onMsg(ev) {
        if (ev.origin !== HARNESS_ORIGIN) return;
        if (!ev.data || ev.data.type !== "hh-od-auth") return;
        accessToken = ev.data.accessToken;
        tokenExpiresMs = new Date(ev.data.expiresOn).getTime();
        account = ev.data.account;
        cleanup();
        resolve();
      }
      var closedCheck = setInterval(function () {
        if (popup.closed && !done) { cleanup(); reject(new Error("Sign-in cancelled")); }
      }, 500);
      var timeout = setTimeout(function () {
        if (done) return;
        try { popup.close(); } catch (e) {}
        cleanup(); reject(new Error("Sign-in timed out"));
      }, 180000);
      window.addEventListener("message", onMsg);
    });
  }

  async function getToken() {
    await ensureAuth();
    return accessToken;
  }

  async function graphGet(path) {
    var token = await getToken();
    var r = await fetch(GRAPH + path, { headers: { Authorization: "Bearer " + token } });
    if (r.status === 401) {    // token expired mid-flight
      accessToken = null; tokenExpiresMs = 0;
      token = await getToken();
      r = await fetch(GRAPH + path, { headers: { Authorization: "Bearer " + token } });
    }
    if (!r.ok) throw new Error("Graph " + r.status + ": " + (await r.text()));
    return r.json();
  }

  function computeRootPath() {
    var jd = window.job_data || {};
    var id = jd.ID;
    var year = String(jd.CREATE_DATE || "").substring(0, 4);
    if (!id || year.length !== 4) return null;
    return "/Jobs/" + year + "/" + id;
  }

  async function navigate(path) {
    var ul = document.querySelector("#files_tab .hh-od-list");
    if (!ul) return;
    ul.innerHTML = '<li class="hh-od-status">Loading…</li>';
    renderBreadcrumb(path);
    try {
      if (!siteId) siteId = (await graphGet(SITE_PATH)).id;
      var data = await graphGet("/sites/" + siteId + "/drive/root:" + path + ":/children");
      renderItems(data.value, path);
      if (path === jobRootPath) updateFilesCount(data.value);
    } catch (e) {
      showErr(e.message || String(e));
    }
  }

  function renderItems(items, basePath) {
    var ul = document.querySelector("#files_tab .hh-od-list");
    if (!ul) return;
    ul.innerHTML = "";
    items.sort(function (a, b) {
      var af = !!a.folder, bf = !!b.folder;
      if (af !== bf) return af ? -1 : 1;
      return a.name.localeCompare(b.name);
    });
    if (!items.length) { ul.innerHTML = '<li class="hh-od-status">Empty folder</li>'; return; }
    items.forEach(function (it) {
      var li = document.createElement("li");
      li.className = it.folder ? "hh-od-row hh-od-folder" : "hh-od-row hh-od-file";
      var n = document.createElement("span"); n.className = "hh-od-name"; n.textContent = it.name;
      var m = document.createElement("span"); m.className = "hh-od-mod";
      m.textContent = it.lastModifiedDateTime ? new Date(it.lastModifiedDateTime).toLocaleString() : "";
      li.appendChild(n); li.appendChild(m);
      if (it.folder) li.addEventListener("click", function () { navigate(basePath + "/" + it.name); });
      ul.appendChild(li);
    });
  }

  function renderBreadcrumb(path) {
    var crumb = document.querySelector("#files_tab .hh-od-crumb");
    if (!crumb) return;
    crumb.innerHTML = "";
    var rel = path.indexOf(jobRootPath) === 0 ? path.slice(jobRootPath.length) : "";
    var parts = rel.split("/").filter(Boolean);
    var labels = ["Job files"].concat(parts);
    var paths = [jobRootPath];
    parts.forEach(function (p) { paths.push(paths[paths.length - 1] + "/" + p); });
    labels.forEach(function (label, i) {
      if (i > 0) crumb.appendChild(document.createTextNode(" / "));
      if (i === labels.length - 1) {
        var s = document.createElement("span"); s.className = "hh-od-current"; s.textContent = label;
        crumb.appendChild(s);
      } else {
        var a = document.createElement("a"); a.href = "#"; a.textContent = label;
        var target = paths[i];
        a.addEventListener("click", function (ev) { ev.preventDefault(); navigate(target); });
        crumb.appendChild(a);
      }
    });
  }

  function updateFilesCount(items) {
    // shortcut: overwrite HireHop's tab counter. Upgrade when: HireHop fights us
    // for it on every re-render, in which case wrap in a MutationObserver.
    var span = document.querySelector("span.files_count");
    if (span) span.textContent = "(" + items.length + ")";
  }

  function showErr(msg) {
    var ul = document.querySelector("#files_tab .hh-od-list");
    if (!ul) return;
    ul.innerHTML = "";
    var li = document.createElement("li");
    li.className = "hh-od-status hh-od-err";
    li.textContent = msg;
    ul.appendChild(li);
  }

  function mount() {
    var panel = document.getElementById("files_tab");
    if (!panel || panel.querySelector(".hh-od-view")) return;
    panel.innerHTML = "";
    var wrap = document.createElement("div");
    wrap.className = "hh-od-view";
    wrap.innerHTML =
      '<div class="hh-od-crumb"></div>' +
      '<ul class="hh-od-list"><li class="hh-od-status">Signing in…</li></ul>';
    if (!document.getElementById("hh-od-style")) {
      var st = document.createElement("style");
      st.id = "hh-od-style";
      st.textContent =
        ".hh-od-view{padding:10px 14px;font:14px/1.4 -apple-system,BlinkMacSystemFont,Segoe UI,sans-serif}" +
        ".hh-od-crumb{padding:4px 0 10px;color:#666}" +
        ".hh-od-crumb a{color:#0066cc;text-decoration:none;cursor:pointer}" +
        ".hh-od-crumb a:hover{text-decoration:underline}" +
        ".hh-od-crumb .hh-od-current{font-weight:600;color:#222}" +
        ".hh-od-list{list-style:none;margin:0;padding:0}" +
        ".hh-od-row{display:flex;justify-content:space-between;padding:8px 6px;border-bottom:1px solid #eee}" +
        ".hh-od-folder{cursor:pointer}" +
        ".hh-od-folder:hover{background:#f5f8ff}" +
        ".hh-od-folder .hh-od-name{font-weight:600}" +
        ".hh-od-folder .hh-od-name::before{content:\"\\25B8  \";color:#4a9}" +
        ".hh-od-file .hh-od-name::before{content:\"\\2219  \";color:#888}" +
        ".hh-od-mod{color:#888;font-size:12px}" +
        ".hh-od-status{padding:14px;color:#888;text-align:center}" +
        ".hh-od-err{color:#c00}";
      document.head.appendChild(st);
    }
    panel.appendChild(wrap);
  }

  async function activate() {
    jobRootPath = computeRootPath();
    if (!jobRootPath) return;
    mount();
    try {
      await navigate(jobRootPath);
    } catch (e) {
      showErr(e.message || String(e));
    }
  }

  function filesTabVisible() {
    var panel = document.getElementById("files_tab");
    return !!(panel && panel.offsetParent !== null);
  }

  function boot() {
    try {
      if (window.job_data && filesTabVisible()) {
        var jd = window.job_data;
        var key = String(jd.ID || "");
        var panel = document.getElementById("files_tab");
        if (mountedFor !== key) {
          mountedFor = key; jobRootPath = null;
          activate();
        } else if (panel && !panel.querySelector(".hh-od-view")) {
          mountedFor = null;
        }
      }
    } catch (e) { console.warn("[HH-OD] boot error", e); }
    setTimeout(boot, 1000);
  }
  boot();
})();
