/*!
 * HireHop OneDrive Module — files tool
 * Replaces the content of HireHop's Files tab (#files_tab) with a browsable
 * OneDrive/SharePoint folder rooted at /Jobs/{year}/{job_data.ID}. Lazy: nothing
 * happens until the user activates the Files tab.
 *
 * Auth: MSAL popup, token cached in sessionStorage on myhirehop.com. The popup's
 * redirect target is our GitHub Pages dev-harness page, registered in Entra.
 *
 * Version: 0.2.0
 */
(function () {
  "use strict";

  var MSAL_CDN = "https://cdn.jsdelivr.net/npm/@azure/msal-browser@3/lib/msal-browser.min.js";
  var MSAL_CFG = {
    auth: {
      clientId: "af3baaa3-8a90-41b5-9628-d35686f79ed6",
      authority: "https://login.microsoftonline.com/3f003cd9-904a-4304-b0c1-60f4552277e3",
      redirectUri: "https://adamyesevents.github.io/HH-od-plug/"
    },
    cache: { cacheLocation: "sessionStorage", storeAuthStateInCookie: false }
  };
  var SCOPES = ["Files.ReadWrite.All", "Sites.ReadWrite.All", "User.Read"];
  var SITE_PATH = "/sites/yeseventsltd.sharepoint.com:/sites/YesEventsLtd";
  var GRAPH = "https://graph.microsoft.com/v1.0";

  var msalLoading = null, msalInstance = null, account = null, siteId = null;
  var jobRootPath = null;    // e.g. "/Jobs/2026/9088"
  var mountedFor = null;     // job id we last mounted for

  console.log("[HH-OD] files tool v0.2.0 loaded");

  function loadMsal() {
    if (window.msal) return Promise.resolve();
    if (msalLoading) return msalLoading;
    msalLoading = new Promise(function (res, rej) {
      var s = document.createElement("script");
      s.src = MSAL_CDN; s.async = true;
      s.onload = function () { res(); };
      s.onerror = function () { rej(new Error("Could not load MSAL from " + MSAL_CDN)); };
      document.head.appendChild(s);
    });
    return msalLoading;
  }

  async function ensureAuth() {
    if (!msalInstance) {
      msalInstance = new window.msal.PublicClientApplication(MSAL_CFG);
      await msalInstance.initialize();
      await msalInstance.handleRedirectPromise();
    }
    if (account) return;
    try {
      var r = await msalInstance.ssoSilent({ scopes: SCOPES });
      account = r.account;
    } catch (e) {
      var r2 = await msalInstance.loginPopup({ scopes: SCOPES });
      account = r2.account;
    }
    msalInstance.setActiveAccount(account);
  }

  async function getToken() {
    try {
      var r = await msalInstance.acquireTokenSilent({ scopes: SCOPES, account: account });
      return r.accessToken;
    } catch (e) {
      var r2 = await msalInstance.acquireTokenPopup({ scopes: SCOPES });
      return r2.accessToken;
    }
  }

  async function graphGet(path) {
    var token = await getToken();
    var r = await fetch(GRAPH + path, { headers: { Authorization: "Bearer " + token } });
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
    var parts = rel.split("/").filter(Boolean);           // extra segments below the job root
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
      await loadMsal();
      await ensureAuth();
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
          // HireHop rebuilt the panel after a tab switch — re-mount next tick
          mountedFor = null;
        }
      }
    } catch (e) { console.warn("[HH-OD] boot error", e); }
    setTimeout(boot, 1000);
  }
  boot();
})();
