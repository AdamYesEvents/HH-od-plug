/*!
 * HireHop OneDrive Module — files tool
 * Injects a dedicated "OneDrive" tab into HireHop's tab bar (after the native
 * Files tab) and renders the matching SharePoint folder for the job inside it.
 * HireHop's native Files tab is left alone; its global drag-drop overlay is
 * disabled so files can only be dropped onto OneDrive.
 *
 * Auth: a popup to the dev-harness page (postMessage bridge). MSAL lives on the
 * harness origin where PKCE/state/nonce all work; here we just hold the returned
 * access token in memory until it expires, then re-popup.
 *
 * Version: 1.10.1
 *   (fix: root folder was hardcoded "/Jobs/" everywhere. Demo Flow A
 *   creates under "/Demo-Jobs/" on HirehopTesting. Added `rootFolder`
 *   to COMPANY_CONFIG and threaded it through path construction,
 *   breadcrumb, SharePoint URL, and linked-job parsing.)
 */
(function () {
  "use strict";

  var HARNESS_URL = "https://adamyesevents.github.io/HH-od-plug/";
  var HARNESS_ORIGIN = "https://adamyesevents.github.io";
  var GRAPH = "https://graph.microsoft.com/v1.0";
  var MAX_UPLOAD = 500 * 1024 * 1024;   // 500 MB
  var CHUNK = 5 * 1024 * 1024;           // 5 MB

  // Per-HireHop-company routing. Each company's `sitePath` resolves to a
  // separate Graph site id (cached in siteIdByCompany); each has its own
  // on-demand Create-folder Power Automate flow at `createFlowUrl`; and its
  // own top-level `rootFolder` under which entity folders live (Jobs on
  // live, Demo-Jobs on demo). `spBase` is the SharePoint web URL to the
  // drive root — used for the "Open in SharePoint" button. The &key= is a
  // casual-abuse filter, NOT real auth (loader JS is public).
  var COMPANY_CONFIG = {
    5949: { // live
      sitePath:      "/sites/yeseventsltd.sharepoint.com:/sites/YesEventsLtd",
      spBase:        "https://yeseventsltd.sharepoint.com/sites/YesEventsLtd/Shared%20Documents",
      rootFolder:    "Jobs",
      createFlowUrl: "https://default3f003cd9904a4304b0c160f4552277.e3.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/13/workflows/634322ef109644828084307775a284a5/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=dyTqRzY6-u2qQJX1WqqGuupaubOgaazaP6rrJ8dkHwM"
    },
    8109: { // demo
      sitePath:      "/sites/yeseventsltd.sharepoint.com:/sites/HirehopTesting",
      spBase:        "https://yeseventsltd.sharepoint.com/sites/HirehopTesting/Shared%20Documents",
      rootFolder:    "Demo-Jobs",
      createFlowUrl: "https://default3f003cd9904a4304b0c160f4552277.e3.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/06/workflows/dd4ac60a5ec1468480f6d8e601d39866/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=J1yUbIudjX3pFQdfWACl7b98XpR4OI6cGVxZ3jzEGgs"
    }
  };
  var PA_CREATE_KEY = "hh-od-7fK3qPzLm9";

  var accessToken = null;
  var tokenExpiresMs = 0;
  var account = null;
  var siteIdByCompany = {};      // companyId → Graph site id (resolved once per company per page)
  var rootPath = null;           // /Jobs/{year}/{id} for the current entity
  var currentPath = null;
  var mountedFor = null;
  var fileInput = null;
  var selected = {};             // id → true, for current folder's selection
  var lastAnchorIdx = null;      // index of last plain/ctrl-clicked checkbox

  console.log("[HH-OD] files tool v1.10.1 loaded");

  // sessionStorage key for the auth bridge's cached token. Versioned so a
  // future token-shape change invalidates old entries. sessionStorage (not
  // localStorage) scopes to the HireHop tab — survives page navigation,
  // clears on tab close. Any XSS on myhirehop.com already compromises
  // HireHop, so this doesn't widen the attack surface meaningfully.
  var AUTH_STORAGE_KEY = "hh-od-auth-v1";

  // Create-flow state (both reset on next successful list and on entity change):
  //   createAttempted      — true after a Create POST returns 2xx. Any later
  //                          404 is treated as propagation lag, not an
  //                          un-created folder; we show the propagation-wait
  //                          state and don't offer Create again.
  //   recheckedMissingFor  — rootPath we've already retried once after a 404.
  //                          Guarantees exactly one quiet recheck before the
  //                          Create prompt appears — a lagging index catches
  //                          up silently; a real missing folder still prompts.
  var createAttempted = false;
  var recheckedMissingFor = null;

  // Shortcut id → resolved /Jobs/{year}/{jobId} path. Populated on first click
  // of a linked-job row (reads the .url body and parses the folder path out).
  // Lives for the page's lifetime; the folder path is stable.
  var linkedJobCache = {};

  // Set while the user has drilled into a linked job's folder tree from the
  // project view. Breadcrumb reads it to render "Project files › Job 9088 ›
  // ..." with both parents clickable. Cleared as soon as navigate() leaves
  // the linked job's subtree (back to project root, or into another branch).
  var linkedJobContext = null;    // { projectRootPath, jobId, jobRootPath } | null

  // jQuery UI button classes — reuse HireHop's own stylesheet instead of
  // inventing a look. Applied to every button and button-shaped <a>.
  var UI_BTN = "ui-button ui-corner-all ui-widget";

  // Job and project pages both land here. HireHop uses `window.job_data` for
  // jobs and `window.proj_data` for projects (confirmed by the v1.4.0-probe-b
  // dump: project pages have proj_data.ID + proj_data.CREATE_DATE +
  // proj_data.PROJECT_NAME, same jQuery UI tabs widget, same #files_tab id,
  // same drag overlay). Both map to folders at /Jobs/{year}/{id}.
  function getContext() {
    var jd = window.job_data;
    if (jd && jd.ID) return { mode: "job",     id: jd.ID, createDate: jd.CREATE_DATE, name: jd.JOB_NAME,     companyId: jd.COMPANY_ID };
    var pd = window.proj_data;
    if (pd && pd.ID) return { mode: "project", id: pd.ID, createDate: pd.CREATE_DATE, name: pd.PROJECT_NAME, companyId: pd.COMPANY_ID };
    return null;
  }

  // ---- Auth bridge ---------------------------------------------------------

  function loadCachedAuth() {
    try {
      var raw = sessionStorage.getItem(AUTH_STORAGE_KEY);
      if (!raw) return false;
      var parsed = JSON.parse(raw);
      var exp = parsed && parsed.expiresOn ? new Date(parsed.expiresOn).getTime() : 0;
      if (!parsed.accessToken || !exp || Date.now() >= exp - 60000) {
        sessionStorage.removeItem(AUTH_STORAGE_KEY);
        return false;
      }
      accessToken = parsed.accessToken;
      tokenExpiresMs = exp;
      account = parsed.account || null;
      return true;
    } catch (e) {
      try { sessionStorage.removeItem(AUTH_STORAGE_KEY); } catch (e2) {}
      return false;
    }
  }

  function saveCachedAuth() {
    if (!accessToken) return;
    try {
      sessionStorage.setItem(AUTH_STORAGE_KEY, JSON.stringify({
        accessToken: accessToken,
        expiresOn: new Date(tokenExpiresMs).toISOString(),
        account: account
      }));
    } catch (e) {}
  }

  function clearCachedAuth() {
    try { sessionStorage.removeItem(AUTH_STORAGE_KEY); } catch (e) {}
  }

  function ensureAuth() {
    if (accessToken && Date.now() < tokenExpiresMs - 60000) return Promise.resolve();
    if (loadCachedAuth()) return Promise.resolve();
    return new Promise(function (resolve, reject) {
      var url = HARNESS_URL + "?auth=1&origin=" + encodeURIComponent(location.origin);
      var popup = window.open(url, "hhOdAuth", "width=520,height=640");
      if (!popup) { reject(new Error("Popup blocked by browser")); return; }
      var done = false;
      function cleanup() {
        done = true;
        window.removeEventListener("message", onMsg);
        clearInterval(closedCheck); clearTimeout(timeout);
      }
      function onMsg(ev) {
        if (ev.origin !== HARNESS_ORIGIN) return;
        if (!ev.data || ev.data.type !== "hh-od-auth") return;
        accessToken = ev.data.accessToken;
        tokenExpiresMs = new Date(ev.data.expiresOn).getTime();
        account = ev.data.account;
        saveCachedAuth();
        cleanup(); resolve();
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

  async function getToken() { await ensureAuth(); return accessToken; }

  async function graphFetch(method, path, body, contentType) {
    var token = await getToken();
    var headers = { Authorization: "Bearer " + token };
    if (contentType) headers["Content-Type"] = contentType;
    var r = await fetch(GRAPH + path, { method: method, headers: headers, body: body });
    if (r.status === 401) {
      accessToken = null; tokenExpiresMs = 0;
      clearCachedAuth();              // don't let a revoked token sit in storage
      token = await getToken();
      headers.Authorization = "Bearer " + token;
      r = await fetch(GRAPH + path, { method: method, headers: headers, body: body });
    }
    if (!r.ok) {
      var gerr = new Error("Graph " + r.status + ": " + (await r.text()));
      gerr.status = r.status;
      throw gerr;
    }
    var ct = r.headers.get("content-type") || "";
    return ct.indexOf("application/json") === 0 ? r.json() : null;
  }
  var graphGet = function (p) { return graphFetch("GET", p); };

  // ---- Paths + rendering ---------------------------------------------------

  function computeRootPath(ctx) {
    if (!ctx) ctx = getContext();
    if (!ctx) return null;
    var cfg = COMPANY_CONFIG[ctx.companyId];
    if (!cfg) return null;
    var year = String(ctx.createDate || "").substring(0, 4);
    if (!ctx.id || year.length !== 4) return null;
    return "/" + cfg.rootFolder + "/" + year + "/" + ctx.id;
  }

  function sharepointUrlFor(path) {
    var ctx = getContext();
    var cfg = ctx && COMPANY_CONFIG[ctx.companyId];
    if (!cfg) return "#";
    var segs = path.split("/").filter(Boolean).map(encodeURIComponent).join("/");
    return cfg.spBase + "/" + segs;
  }

  async function navigate(path) {
    currentPath = path;
    selected = {};                // selection resets on any folder change
    lastAnchorIdx = null;
    // Leaving the linked-job subtree (back to project root, or anywhere else)
    // clears the linked-job breadcrumb state.
    if (linkedJobContext && path.indexOf(linkedJobContext.jobRootPath) !== 0) {
      linkedJobContext = null;
    }
    var ul = document.querySelector("#onedrive_tab .hh-od-list");
    if (!ul) return;
    // Terminal error up-front if this HireHop company isn't mapped to a
    // SharePoint site — no Graph call, no auth popup.
    var ctx = getContext();
    if (ctx && !COMPANY_CONFIG[ctx.companyId]) {
      showErr("OneDrive isn't configured for company " + ctx.companyId + ". Contact admin.");
      return;
    }
    ul.innerHTML = '<li class="hh-od-status">Loading…</li>';
    renderBreadcrumb(path);
    updateSpLink(path);
    try {
      var siteId = await ensureSiteId();
      var data = await graphGet("/sites/" + siteId + "/drive/root:" + path + ":/children");
      recheckedMissingFor = null; createAttempted = false;   // folder exists; clear create-flow state
      renderItems(data.value, path);
      updateSelectionUI();
    } catch (e) {
      // Entity root not found → maybe genuinely missing, maybe just an
      // indexing lag. Retry once before offering Create.
      if (e.status === 404 && path === rootPath) {
        if (createAttempted) {
          // User already POSTed Create this page — SharePoint is still
          // catching up. Don't re-POST; show the "Refresh in a moment" state.
          showPropagationWait();
        } else if (recheckedMissingFor === rootPath) {
          // Already retried once, still 404 — folder really isn't there.
          showCreateFolderPrompt(getContext());
        } else {
          // First 404: silent recheck in 1s. "Loading…" stays up meanwhile.
          recheckedMissingFor = rootPath;
          setTimeout(function () { navigate(rootPath); }, 1000);
        }
      } else {
        showErr(e.message || String(e));
      }
    }
  }

  // Power Automate creates Link to job - {jobId}.url shortcut files in each
  // project folder when a job is assigned to the project.
  var LINKED_JOB_RE = /^Link to job - (\d+)\.url$/i;

  function renderItems(items, basePath) {
    var ul = document.querySelector("#onedrive_tab .hh-od-list");
    if (!ul) return;
    ul.classList.remove("hh-od-has-selection");
    ul.innerHTML = "";

    // Linked-jobs: on the project ROOT only, pull shortcut .url files out of
    // the main list and render them at the bottom under a divider. Elsewhere
    // (drilled sub-folders, jobs) they stay as regular file rows.
    var ctx = getContext();
    var isProjectRoot = ctx && ctx.mode === "project" && basePath === rootPath;
    var shortcuts = [];
    if (isProjectRoot) {
      var remainder = [];
      items.forEach(function (it) {
        var m = !it.folder && it.name && it.name.match(LINKED_JOB_RE);
        if (m) { it._linkedJobId = m[1]; shortcuts.push(it); }
        else { remainder.push(it); }
      });
      items = remainder;
    }

    items.sort(function (a, b) {
      var af = !!a.folder, bf = !!b.folder;
      if (af !== bf) return af ? -1 : 1;
      return a.name.localeCompare(b.name);
    });

    if (!items.length && !shortcuts.length) {
      ul.innerHTML = '<li class="hh-od-status">Empty folder</li>'; return;
    }

    items.forEach(function (it, idx) {
      var li = document.createElement("li");
      li.className = it.folder ? "hh-od-row hh-od-folder" : "hh-od-row hh-od-file";
      li._item = it;

      var left = document.createElement("span"); left.className = "hh-od-left";
      var cb = document.createElement("input");
      cb.type = "checkbox"; cb.className = "hh-od-check";
      cb.addEventListener("click", function (ev) { handleCheckboxClick(ev, idx); });
      var n = document.createElement("span"); n.className = "hh-od-name"; n.textContent = it.name;
      left.appendChild(cb); left.appendChild(n);

      var m = document.createElement("span"); m.className = "hh-od-mod";
      m.textContent = it.lastModifiedDateTime ? new Date(it.lastModifiedDateTime).toLocaleString() : "";

      li.appendChild(left); li.appendChild(m);
      if (it.folder) {
        li.addEventListener("click", function () { navigate(basePath + "/" + it.name); });
      } else {
        li.style.cursor = "pointer";
        li.addEventListener("click", function () { openFile(it); });
      }
      ul.appendChild(li);
    });

    if (shortcuts.length) {
      shortcuts.sort(function (a, b) { return Number(a._linkedJobId) - Number(b._linkedJobId); });
      var divider = document.createElement("li");
      divider.className = "hh-od-divider";
      divider.textContent = "Linked jobs";
      ul.appendChild(divider);
      shortcuts.forEach(function (sc) { ul.appendChild(buildLinkedJobRow(sc)); });
    }
  }

  function buildLinkedJobRow(shortcut) {
    // No checkbox: shortcuts are managed by Power Automate (job.updated on
    // assignment/un-assignment), not by hand. Rename/delete here would be
    // meaningless or get re-created.
    var li = document.createElement("li");
    li.className = "hh-od-row hh-od-folder hh-od-linked-job";
    var left = document.createElement("span"); left.className = "hh-od-left";
    var n = document.createElement("span"); n.className = "hh-od-name";
    n.textContent = "Job " + shortcut._linkedJobId;
    left.appendChild(n);
    var mod = document.createElement("span"); mod.className = "hh-od-mod"; mod.textContent = "";
    li.appendChild(left); li.appendChild(mod);
    li.addEventListener("click", function () { openLinkedJob(shortcut); });
    return li;
  }

  function enterLinkedJob(jobId, jobRootPath) {
    linkedJobContext = {
      projectRootPath: rootPath,
      jobId: jobId,
      jobRootPath: jobRootPath
    };
    navigate(jobRootPath);
  }

  async function openLinkedJob(shortcut) {
    var jobId = shortcut._linkedJobId;
    var cached = linkedJobCache[shortcut.id];
    if (cached) { enterLinkedJob(jobId, cached); return; }

    var ctx = getContext();
    var cfg = ctx && COMPANY_CONFIG[ctx.companyId];
    // Match any configured root folder (Jobs, Demo-Jobs, ...). Fall back
    // to the live "Jobs" literal if we somehow have no config — safer than
    // a regex that trips on `(\w+)` and grabs the wrong path segment.
    var rootFolder = (cfg && cfg.rootFolder) || "Jobs";
    var rootRe = new RegExp("\\/" + rootFolder.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "\\/(\\d{4})\\/(\\d+)", "i");

    // Parse the shortcut's URL= line out of its .url body. downloadUrl is
    // pre-signed, so no auth header needed on this fetch.
    try {
      var dl = shortcut["@microsoft.graph.downloadUrl"];
      if (dl) {
        var body = await (await fetch(dl)).text();
        var urlMatch = body.match(/URL\s*=\s*(\S+)/i);
        if (urlMatch) {
          // SharePoint shortcut URLs look like
          //   https://{tenant}.sharepoint.com/sites/.../Shared%20Documents/<rootFolder>/2026/9088
          var decoded = decodeURIComponent(urlMatch[1]);
          var pathMatch = decoded.match(rootRe);
          if (pathMatch) {
            var path = "/" + rootFolder + "/" + pathMatch[1] + "/" + pathMatch[2];
            linkedJobCache[shortcut.id] = path;
            enterLinkedJob(jobId, path);
            return;
          }
        }
      }
    } catch (e) {
      console.warn("[HH-OD] linked-job URL parse failed, using project-year fallback", e);
    }

    // Fallback: assume same year as the project (correct most of the time).
    var year = ctx && ctx.createDate ? String(ctx.createDate).substring(0, 4) : null;
    if (year && year.length === 4) {
      var fbPath = "/" + rootFolder + "/" + year + "/" + jobId;
      linkedJobCache[shortcut.id] = fbPath;
      enterLinkedJob(jobId, fbPath);
    } else {
      alert("Can't resolve linked job folder year. Try opening the shortcut in SharePoint.");
    }
  }

  // ---- Selection -----------------------------------------------------------

  function handleCheckboxClick(ev, idx) {
    ev.stopPropagation();
    var ul = document.querySelector("#onedrive_tab .hh-od-list");
    if (!ul) return;
    var rows = [].slice.call(ul.querySelectorAll(".hh-od-row"));
    if (ev.shiftKey && lastAnchorIdx !== null) {
      var newState = rows[idx].querySelector(".hh-od-check").checked;  // after browser default
      var a = Math.min(lastAnchorIdx, idx), b = Math.max(lastAnchorIdx, idx);
      for (var i = a; i <= b; i++) {
        var c = rows[i].querySelector(".hh-od-check");
        if (c) c.checked = newState;
      }
    } else {
      lastAnchorIdx = idx;
    }
    syncSelectionFromDom();
    updateSelectionUI();
  }

  function syncSelectionFromDom() {
    selected = {};
    var ul = document.querySelector("#onedrive_tab .hh-od-list");
    if (!ul) return;
    var rows = ul.querySelectorAll(".hh-od-row");
    for (var i = 0; i < rows.length; i++) {
      var cb = rows[i].querySelector(".hh-od-check");
      if (cb && cb.checked && rows[i]._item) selected[rows[i]._item.id] = true;
    }
  }

  function selectedItems() {
    var ul = document.querySelector("#onedrive_tab .hh-od-list");
    if (!ul) return [];
    var out = [];
    var rows = ul.querySelectorAll(".hh-od-row");
    for (var i = 0; i < rows.length; i++) {
      var cb = rows[i].querySelector(".hh-od-check");
      if (cb && cb.checked && rows[i]._item) out.push(rows[i]._item);
    }
    return out;
  }

  function selectionCount() {
    var n = 0; for (var k in selected) if (selected.hasOwnProperty(k)) n++; return n;
  }

  function updateSelectionUI() {
    var ul = document.querySelector("#onedrive_tab .hh-od-list");
    if (!ul) return;
    var n = selectionCount();
    if (n > 0) ul.classList.add("hh-od-has-selection");
    else ul.classList.remove("hh-od-has-selection");
    var renBtn = document.querySelector("#onedrive_tab .hh-od-rename-btn");
    if (renBtn) {
      renBtn.disabled = n !== 1;
      renBtn.textContent = n === 1 ? "Rename (1)" : "Rename";
    }
    var delBtn = document.querySelector("#onedrive_tab .hh-od-del-btn");
    if (delBtn) {
      delBtn.disabled = n === 0;
      delBtn.textContent = n > 0 ? "Delete (" + n + ")" : "Delete";
    }
  }

  function renderBreadcrumb(path) {
    var crumb = document.querySelector("#onedrive_tab .hh-od-crumb");
    if (!crumb) return;
    crumb.innerHTML = "";

    var labels, paths;
    if (linkedJobContext && path.indexOf(linkedJobContext.jobRootPath) === 0) {
      // Inside a linked job: "Project files › Job 9088 › sub-parts…"
      var relLJ = path.slice(linkedJobContext.jobRootPath.length);
      var partsLJ = relLJ.split("/").filter(Boolean);
      labels = ["Project files", "Job " + linkedJobContext.jobId].concat(partsLJ);
      paths  = [linkedJobContext.projectRootPath, linkedJobContext.jobRootPath];
      partsLJ.forEach(function (p) { paths.push(paths[paths.length - 1] + "/" + p); });
    } else {
      // Normal: "Project files" or "Job files" root + sub-parts
      var rel = path.indexOf(rootPath) === 0 ? path.slice(rootPath.length) : "";
      var parts = rel.split("/").filter(Boolean);
      var ctx = getContext();
      var rootLabel = ctx && ctx.mode === "project" ? "Project files" : "Job files";
      labels = [rootLabel].concat(parts);
      paths  = [rootPath];
      parts.forEach(function (p) { paths.push(paths[paths.length - 1] + "/" + p); });
    }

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

  function updateSpLink(path) {
    var a = document.querySelector("#onedrive_tab .hh-od-sp-link");
    if (a) a.href = sharepointUrlFor(path);
  }

  function showErr(msg) {
    var ul = document.querySelector("#onedrive_tab .hh-od-list");
    if (!ul) return;
    ul.innerHTML = "";
    var li = document.createElement("li");
    li.className = "hh-od-status hh-od-err";
    li.textContent = msg;
    ul.appendChild(li);
  }

  // ---- Missing-folder flow -------------------------------------------------
  // On the entity's root 404, show a friendly empty state with a Create
  // button that pokes the Power Automate HTTP flow to build the folder on
  // demand. Deeper 404s are still red errors (see navigate's catch).

  function showCreateFolderPrompt(ctx) {
    var ul = document.querySelector("#onedrive_tab .hh-od-list");
    if (!ul || !ctx) return;
    ul.innerHTML = "";
    var li = document.createElement("li");
    li.className = "hh-od-empty";
    var who = ctx.mode === "project" ? "project" : "job";
    var msg = document.createElement("div");
    msg.className = "hh-od-empty-msg";
    msg.textContent = "This " + who + "'s OneDrive folder hasn't been set up yet.";
    var hint = document.createElement("div");
    hint.className = "hh-od-empty-path";
    hint.textContent = "This will create " + rootPath + " in SharePoint.";
    var btn = document.createElement("button");
    btn.type = "button";
    btn.className = "hh-od-btn hh-od-create-btn " + UI_BTN;
    btn.textContent = "Create folder";
    btn.addEventListener("click", function () { createFolderAndReload(ctx, btn, li); });
    li.appendChild(msg); li.appendChild(hint); li.appendChild(btn);
    ul.appendChild(li);
  }

  async function createFolderAndReload(ctx, btn, li) {
    btn.disabled = true; btn.textContent = "Creating…";
    var prevErr = li.querySelector(".hh-od-empty-err");
    if (prevErr) prevErr.parentNode.removeChild(prevErr);
    try {
      var cfg = COMPANY_CONFIG[ctx.companyId];
      if (!cfg) throw new Error("Company " + ctx.companyId + " is not configured");
      var r = await fetch(cfg.createFlowUrl + "&key=" + encodeURIComponent(PA_CREATE_KEY), {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          mode: ctx.mode, id: ctx.id, createDate: ctx.createDate, name: ctx.name
        })
      });
      if (!r.ok) {
        var body = await r.text();
        throw new Error("Flow " + r.status + ": " + (body || "no response body"));
      }
      // SharePoint→Graph indexing can lag ~1-3s. Pause before re-navigating
      // so the first re-list has a decent chance of succeeding.
      await new Promise(function (res) { setTimeout(res, 1000); });
      createAttempted = true;         // navigate's catch reads this on any later 404
      await navigate(rootPath);
    } catch (e) {
      console.error("[HH-OD] create folder failed", e);
      btn.disabled = false; btn.textContent = "Retry";
      var err = document.createElement("div");
      err.className = "hh-od-empty-err";
      err.textContent = e.message || String(e);
      li.appendChild(err);
    }
  }

  function showPropagationWait() {
    var ul = document.querySelector("#onedrive_tab .hh-od-list");
    if (!ul) return;
    ul.innerHTML = "";
    var li = document.createElement("li");
    li.className = "hh-od-empty";
    var msg = document.createElement("div");
    msg.className = "hh-od-empty-msg";
    msg.textContent = "Folder created. SharePoint is still catching up — click Refresh in a moment.";
    var btn = document.createElement("button");
    btn.type = "button";
    btn.className = "hh-od-btn " + UI_BTN;
    btn.textContent = "Refresh";
    btn.addEventListener("click", function () { navigate(rootPath); });
    li.appendChild(msg); li.appendChild(btn);
    ul.appendChild(li);
  }

  // ---- Upload --------------------------------------------------------------

  function addProgressRow(name) {
    var ul = document.querySelector("#onedrive_tab .hh-od-list");
    if (!ul) return null;
    var li = document.createElement("li");
    li.className = "hh-od-row hh-od-upload";
    var n = document.createElement("span"); n.className = "hh-od-name"; n.textContent = "Uploading " + name;
    var bar = document.createElement("span"); bar.className = "hh-od-bar";
    var fill = document.createElement("span"); fill.className = "hh-od-bar-fill";
    bar.appendChild(fill);
    li.appendChild(n); li.appendChild(bar);
    ul.appendChild(li);
    return { li: li, fill: fill, name: n };
  }
  function updateProgress(row, frac) { if (row && row.fill) row.fill.style.width = Math.round(frac * 100) + "%"; }
  function removeProgress(row) { if (row && row.li && row.li.parentNode) row.li.parentNode.removeChild(row.li); }
  function failProgress(row, msg) {
    if (!row || !row.li) return;
    row.li.className = "hh-od-row hh-od-upload hh-od-err-row";
    row.name.textContent = "Failed: " + msg;
    if (row.fill && row.fill.parentNode) row.fill.parentNode.style.display = "none";
  }

  async function uploadOne(file, destPath, onProgress) {
    var siteId = await ensureSiteId();
    console.log("[HH-OD] upload start", { name: file.name, size: file.size, dest: destPath, siteId: siteId });
    if (file.size > MAX_UPLOAD) {
      throw new Error("Too large (" + Math.round(file.size / 1024 / 1024) + " MB, max " + (MAX_UPLOAD / 1024 / 1024) + " MB). Use OneDrive directly.");
    }
    if (file.size === 0) throw new Error("Empty file");
    var session = await graphFetch(
      "POST",
      "/sites/" + siteId + "/drive/root:" + destPath + "/" + encodeURIComponent(file.name) + ":/createUploadSession",
      JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "rename" } }),
      "application/json"
    );
    var uploadUrl = session.uploadUrl;
    for (var start = 0; start < file.size; start += CHUNK) {
      var end = Math.min(start + CHUNK, file.size);
      var chunk = file.slice(start, end);
      var r = await fetch(uploadUrl, {
        method: "PUT",
        headers: { "Content-Range": "bytes " + start + "-" + (end - 1) + "/" + file.size },
        body: chunk
      });
      if (r.status !== 200 && r.status !== 201 && r.status !== 202) {
        throw new Error("Chunk failed: " + r.status + " " + (await r.text()).slice(0, 200));
      }
      if (onProgress) onProgress(end / file.size);
    }
  }

  async function uploadAll(files, inTray) {
    console.log("[HH-OD] uploadAll", { count: files && files.length, currentPath: currentPath, rootPath: rootPath, inTray: !!inTray });
    if (!files || !files.length) return;
    var add = inTray ? addTrayRow : addProgressRow;
    var update = inTray ? updateTrayProgress : updateProgress;
    var remove = inTray ? removeTrayRow : removeProgress;
    var fail = inTray ? failTrayRow : failProgress;
    try { await ensureSiteId(); }
    catch (e) {
      console.error("[HH-OD] site resolve failed", e);
      if (inTray) { var r = add("—"); fail(r, "Sign-in / site-resolve failed: " + e.message); }
      else showErr("Could not resolve site: " + e.message);
      return;
    }
    var dest = currentPath || rootPath;
    var list = Array.prototype.slice.call(files);
    var rows = list.map(function (f) { return add(f.name); });
    var anyOk = false;
    for (var i = 0; i < list.length; i++) {
      try {
        await uploadOne(list[i], dest, (function (row) { return function (frac) { update(row, frac); }; })(rows[i]));
        console.log("[HH-OD] upload done", list[i].name);
        remove(rows[i]); anyOk = true;
      } catch (e) {
        console.error("[HH-OD] upload failed", list[i].name, e);
        fail(rows[i], e.message || String(e));
      }
    }
    // navigate() is a no-op if the panel isn't mounted — safe to call either way.
    if (anyOk && dest === currentPath) navigate(dest);
  }

  // ---- Delete / Rename ----------------------------------------------------

  function confirmDelete(items) {
    var msg;
    if (items.length === 1) {
      msg = 'Delete "' + items[0].name + '"?\n\nThis cannot be undone.';
    } else if (items.length <= 3) {
      msg = 'Delete ' + items.length + ' items?\n\n' +
            items.map(function (i) { return '  ' + i.name; }).join('\n') +
            '\n\nThis cannot be undone.';
    } else {
      msg = 'Delete ' + items.length + ' items?\n\nThis cannot be undone.';
    }
    return confirm(msg);
  }

  async function deleteSelected() {
    var items = selectedItems();
    if (!items.length) return;
    if (!confirmDelete(items)) return;
    var siteId;
    try { siteId = await ensureSiteId(); }
    catch (e) { alert("Sign-in / site-resolve failed: " + e.message); return; }
    var errors = [];
    for (var i = 0; i < items.length; i++) {
      try { await graphFetch("DELETE", "/sites/" + siteId + "/drive/items/" + items[i].id); }
      catch (e) {
        console.error("[HH-OD] delete failed", items[i].name, e);
        errors.push({ name: items[i].name, err: e.message || String(e) });
      }
    }
    await navigate(currentPath);  // clears selection + refreshes listing
    errors.forEach(function (x) { failProgress(addProgressRow(x.name), x.err); });
  }

  // Split by the LAST dot (Explorer/Finder behaviour) — `backup.tar.gz` → stem
  // `backup.tar`, ext `.gz`. Folders have no ext.
  function nameExtension(name) {
    var dot = name.lastIndexOf(".");
    return dot > 0 ? name.slice(dot) : "";
  }
  function nameStem(name) {
    var dot = name.lastIndexOf(".");
    return dot > 0 ? name.slice(0, dot) : name;
  }
  function validateName(name) {
    if (!name || !name.trim()) return "Name can't be empty.";
    if (/[\\\/:*?"<>|]/.test(name)) return "Name can't contain / \\ : * ? \" < > |";
    return null;
  }

  async function renameSelected() {
    var items = selectedItems();
    if (items.length !== 1) return;
    var item = items[0];
    var oldName = item.name;
    var isFolder = !!item.folder;
    // Lock extension: prompt the stem only, re-append on the way out. User can't
    // break the file type.
    var ext = isFolder ? "" : nameExtension(oldName);
    var stem = isFolder ? oldName : nameStem(oldName);
    var raw = prompt("Rename to:" + (ext ? "  (keeping " + ext + ")" : ""), stem);
    if (raw === null) return;
    var newStem = raw.trim();
    if (!newStem) { alert("Name can't be empty."); return; }
    var newName = newStem + ext;
    if (newName === oldName) return;
    var err = validateName(newName);
    if (err) { alert(err); return; }
    var siteId;
    try { siteId = await ensureSiteId(); }
    catch (e) { alert("Sign-in / site-resolve failed: " + e.message); return; }
    try {
      await graphFetch("PATCH", "/sites/" + siteId + "/drive/items/" + item.id,
        JSON.stringify({ name: newName }), "application/json");
      await navigate(currentPath);
    } catch (e) {
      console.error("[HH-OD] rename failed", e);
      alert("Rename failed: " + (e.message || String(e)));
    }
  }

  // ---- File preview modal -------------------------------------------------
  // PDFs and Office docs go through Graph's /preview endpoint — a direct-URL
  // iframe of the pre-signed downloadUrl is blocked by X-Frame-Options and/or
  // Content-Disposition: attachment, so we ask Graph for its own viewer URL.
  // HEIC can't render natively in browsers, so we pull a server-rendered JPG
  // thumbnail. The rest of the images use their downloadUrl directly.
  // Office files additionally get an "Open in Office" header button that
  // bounces to item.webUrl for full editing.

  var IMAGE_EXTS   = { ".jpg":1, ".jpeg":1, ".png":1, ".gif":1, ".webp":1, ".svg":1, ".bmp":1 };
  var OFFICE_EXTS  = { ".docx":1, ".xlsx":1, ".pptx":1, ".doc":1, ".xls":1, ".ppt":1, ".one":1 };

  // Resolve + cache the Graph site id for the current HireHop context's company.
  // Throws if the context's companyId isn't in COMPANY_CONFIG; callers should
  // have gated on that themselves (navigate does so up-front) before coming
  // here, but we throw rather than silently route to the wrong site.
  async function ensureSiteId() {
    var ctx = getContext();
    if (!ctx) throw new Error("No HireHop context");
    var cfg = COMPANY_CONFIG[ctx.companyId];
    if (!cfg) throw new Error("Company " + ctx.companyId + " is not configured");
    if (siteIdByCompany[ctx.companyId]) return siteIdByCompany[ctx.companyId];
    var r = await graphGet(cfg.sitePath);
    siteIdByCompany[ctx.companyId] = r.id;
    return r.id;
  }
  async function getPreviewUrl(item) {
    var siteId = await ensureSiteId();
    var res = await graphFetch("POST", "/sites/" + siteId + "/drive/items/" + item.id + "/preview",
      "{}", "application/json");
    if (!res || !res.getUrl) throw new Error("No preview URL returned");
    return res.getUrl;
  }
  async function getThumbnailUrl(item) {
    var siteId = await ensureSiteId();
    var res = await graphGet("/sites/" + siteId + "/drive/items/" + item.id + "/thumbnails/0/large");
    if (!res || !res.url) throw new Error("No thumbnail URL returned");
    return res.url;
  }

  async function openFile(item) {
    var ext = nameExtension(item.name).toLowerCase();
    var dl = item["@microsoft.graph.downloadUrl"];
    var isOffice = !!OFFICE_EXTS[ext];

    // Direct-image fast path — no round-trip, no spinner.
    if (IMAGE_EXTS[ext] && dl) {
      var img = document.createElement("img");
      img.className = "hh-od-modal-img"; img.src = dl; img.alt = item.name;
      openModal({ title: item.name, body: img, downloadUrl: dl });
      return;
    }

    // Everything that needs a Graph call gets a modal with a loading state so
    // the click feels instant.
    if (ext === ".heic") {
      openModal({ title: item.name, body: loadingNode(), downloadUrl: dl });
      try {
        var tu = await getThumbnailUrl(item);
        var hi = document.createElement("img");
        hi.className = "hh-od-modal-img"; hi.src = tu; hi.alt = item.name;
        replaceModalBody(hi);
      } catch (e) { replaceModalBody(errorNode("Preview failed: " + (e.message || e))); }
      return;
    }
    if (ext === ".pdf" || isOffice) {
      openModal({
        title: item.name,
        body: loadingNode(),
        downloadUrl: dl,
        officeUrl: isOffice ? item.webUrl : null
      });
      try {
        var pu = await getPreviewUrl(item);
        var ifr = document.createElement("iframe");
        ifr.className = "hh-od-modal-iframe"; ifr.src = pu;
        replaceModalBody(ifr);
      } catch (e) { replaceModalBody(errorNode("Preview failed: " + (e.message || e))); }
      return;
    }

    // Fallback: no preview path — let the browser decide (preview or save).
    if (dl) window.open(dl, "_blank", "noopener");
  }

  function openModal(opts) {
    closeModal();
    var modal = document.createElement("div");
    modal.id = "hh-od-modal"; modal.className = "hh-od-modal";
    modal.addEventListener("click", function (e) { if (e.target === modal) closeModal(); });

    var panel = document.createElement("div"); panel.className = "hh-od-modal-panel";

    var hdr = document.createElement("div"); hdr.className = "hh-od-modal-header";
    var tt = document.createElement("span"); tt.className = "hh-od-modal-title"; tt.textContent = opts.title;
    var actions = document.createElement("span"); actions.className = "hh-od-modal-actions";
    if (opts.officeUrl) {
      var oa = document.createElement("a");
      oa.className = "hh-od-btn " + UI_BTN; oa.href = opts.officeUrl;
      oa.target = "_blank"; oa.rel = "noopener";
      oa.textContent = "Open in Office";
      actions.appendChild(oa);
    }
    if (opts.downloadUrl) {
      var dla = document.createElement("a");
      dla.className = "hh-od-btn " + UI_BTN; dla.href = opts.downloadUrl;
      dla.setAttribute("download", opts.title);
      dla.target = "_blank"; dla.rel = "noopener";
      dla.textContent = "Download";
      actions.appendChild(dla);
    }
    var cls = document.createElement("button");
    cls.type = "button"; cls.className = "hh-od-btn " + UI_BTN; cls.textContent = "Close";
    cls.addEventListener("click", closeModal);
    actions.appendChild(cls);
    hdr.appendChild(tt); hdr.appendChild(actions);

    var body = document.createElement("div"); body.className = "hh-od-modal-body";
    if (opts.body) body.appendChild(opts.body);

    panel.appendChild(hdr); panel.appendChild(body);
    modal.appendChild(panel);
    document.body.appendChild(modal);
    document.addEventListener("keydown", modalKeyHandler);
  }

  function replaceModalBody(contentEl) {
    var modal = document.getElementById("hh-od-modal");
    if (!modal) return;  // user closed before the fetch returned
    var body = modal.querySelector(".hh-od-modal-body");
    if (!body) return;
    body.innerHTML = "";
    body.appendChild(contentEl);
  }

  function loadingNode() {
    var d = document.createElement("div");
    d.className = "hh-od-modal-status";
    d.textContent = "Loading preview…";
    return d;
  }
  function errorNode(msg) {
    var d = document.createElement("div");
    d.className = "hh-od-modal-status hh-od-modal-err";
    d.textContent = msg;
    return d;
  }

  function closeModal() {
    var m = document.getElementById("hh-od-modal");
    if (m && m.parentNode) m.parentNode.removeChild(m);
    document.removeEventListener("keydown", modalKeyHandler);
  }

  function modalKeyHandler(e) { if (e.key === "Escape") closeModal(); }

  function openPicker() {
    console.log("[HH-OD] upload button clicked");
    if (!fileInput) {
      fileInput = document.createElement("input");
      fileInput.type = "file"; fileInput.multiple = true; fileInput.style.display = "none";
      fileInput.addEventListener("change", function () {
        // Snapshot before clearing — fileInput.files is a LIVE reference that
        // input.value = "" empties, so you must copy first or uploadAll gets 0.
        var files = Array.prototype.slice.call(fileInput.files);
        console.log("[HH-OD] picker change (snapshotted)", files.length);
        fileInput.value = "";
        uploadAll(files);
      });
      document.body.appendChild(fileInput);
    }
    fileInput.click();
  }

  // ---- OneDrive tab injection + HireHop drag-drop kill ---------------------

  function injectOneDriveTab() {
    if (document.getElementById("onedrive_tab")) return true;
    var filesPanel = document.getElementById("files_tab");
    if (!filesPanel) return false;
    var tabsWidget = filesPanel.closest(".ui-tabs");
    if (!tabsWidget) return false;
    var nav = tabsWidget.querySelector(".ui-tabs-nav");
    if (!nav) return false;
    var filesAnchor = nav.querySelector("a[href='#files_tab']");
    if (!filesAnchor) return false;
    var filesLi = filesAnchor.closest("li");

    var newLi = document.createElement("li");
    // Copy jQuery UI's structural tab classes (ui-state-default, ui-corner-top,
    // ui-tab) but strip anything that would make us look selected/hovered —
    // tabs("refresh") re-applies those later on the right tab.
    newLi.className = filesLi.className
      .replace(/\bui-(state-active|state-hover|state-focus|tabs-active)\b/g, "")
      .replace(/\s+/g, " ").trim();
    var a = document.createElement("a");
    a.href = "#onedrive_tab"; a.className = filesAnchor.className; a.textContent = "OneDrive";
    newLi.appendChild(a);
    if (filesLi.nextSibling) nav.insertBefore(newLi, filesLi.nextSibling);
    else nav.appendChild(newLi);

    var newPanel = document.createElement("div");
    newPanel.id = "onedrive_tab";
    newPanel.className = filesPanel.className;  // ui-tabs-panel, etc.
    newPanel.style.display = "none";            // jQuery UI will show on activation
    filesPanel.parentNode.insertBefore(newPanel, filesPanel.nextSibling);

    if (window.jQuery) {
      try { window.jQuery(tabsWidget).tabs("refresh"); }
      catch (e) { console.warn("[HH-OD] jQuery UI tabs refresh failed", e); }
    }
    return true;
  }

  function ensureStyles() {
    if (document.getElementById("hh-od-style")) return;
    var st = document.createElement("style");
    st.id = "hh-od-style";
    // HireHop tokens: Open Sans 13.2px, #004276 primary, #cc0000 accent,
    // #362b36 text, #d8dcdf borders, 6px radius, 3px 3px 6px 0 #bbb shadow.
    // Buttons carry `ui-button ui-corner-all ui-widget` so HireHop's own
    // jQuery UI theme paints them — we only override what's specific to us
    // (destructive text colour on Delete).
    st.textContent =
      ".hh-od-view{padding:10px 14px;font:13.2px/1.5 'Open Sans',sans-serif;color:#362b36;position:relative}" +
      ".hh-od-view.hh-od-drop{outline:2px dashed #004276;outline-offset:-6px;background:rgba(0,66,118,.05)}" +
      ".hh-od-toolbar{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:4px 0 10px;flex-wrap:wrap}" +
      ".hh-od-crumb{color:#666;flex:1;min-width:0}" +
      ".hh-od-crumb a{color:#004276;text-decoration:none;cursor:pointer}" +
      ".hh-od-crumb a:hover{text-decoration:underline}" +
      ".hh-od-crumb .hh-od-current{font-weight:600;color:#362b36}" +
      ".hh-od-actions{display:flex;gap:6px;align-items:center}" +
      // Delete: no red border/background — just accent-coloured text when live.
      ".hh-od-del-btn.ui-button:not([disabled]){color:#cc0000}" +
      ".hh-od-list{list-style:none;margin:0;padding:0}" +
      ".hh-od-row{display:flex;justify-content:space-between;align-items:center;gap:10px;padding:8px 6px;border-bottom:1px solid #d8dcdf}" +
      ".hh-od-divider{padding:14px 6px 6px;color:#666;font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.06em;border-top:1px solid #d8dcdf;margin-top:8px;list-style:none}" +
      ".hh-od-left{display:flex;align-items:center;gap:6px;min-width:0;flex:1}" +
      ".hh-od-left .hh-od-name{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}" +
      ".hh-od-check{margin:0;cursor:pointer;opacity:0;transition:opacity .15s}" +
      ".hh-od-row:hover .hh-od-check{opacity:1}" +
      ".hh-od-list.hh-od-has-selection .hh-od-check{opacity:1}" +
      ".hh-od-folder{cursor:pointer}" +
      ".hh-od-folder:hover,.hh-od-file:hover{background:#f5f8fb}" +
      ".hh-od-folder .hh-od-name{font-weight:600}" +
      ".hh-od-folder .hh-od-name::before{content:\"\\25B8  \";color:#004276}" +
      ".hh-od-file .hh-od-name::before{content:\"\\2219  \";color:#666}" +
      ".hh-od-mod{color:#666;font-size:12px;white-space:nowrap}" +
      ".hh-od-bar{flex:0 0 140px;height:6px;background:#d8dcdf;border-radius:3px;overflow:hidden}" +
      ".hh-od-bar-fill{display:block;height:100%;background:#004276;width:0;transition:width .2s}" +
      ".hh-od-upload .hh-od-name{color:#004276}" +
      ".hh-od-upload.hh-od-err-row .hh-od-name{color:#cc0000}" +
      ".hh-od-status{padding:14px;color:#666;text-align:center}" +
      ".hh-od-err{color:#cc0000}" +
      ".hh-od-empty{padding:40px 20px;text-align:center;list-style:none}" +
      ".hh-od-empty-msg{color:#362b36;font-size:14px;margin-bottom:6px}" +
      ".hh-od-empty-path{color:#666;font-size:12px;margin-bottom:20px;font-family:monospace}" +
      ".hh-od-empty-err{color:#cc0000;font-size:12px;margin-top:14px}" +
      "#hh-od-drop-banner{position:fixed;top:0;left:0;right:0;z-index:100000;background:#004276;color:#fff;padding:14px;font:600 16px/1 'Open Sans',sans-serif;text-align:center;pointer-events:none;box-shadow:3px 3px 6px 0 #bbb}" +
      "#hh-od-tray{position:fixed;bottom:0;left:0;right:0;z-index:99999;background:#fff;color:#362b36;font:13.2px/1.4 'Open Sans',sans-serif;border-top:1px solid #d8dcdf;box-shadow:0 -3px 6px 0 #bbb;max-height:40vh;overflow-y:auto}" +
      ".hh-od-tray-row{display:flex;align-items:center;gap:10px;padding:8px 14px;border-top:1px solid #d8dcdf}" +
      ".hh-od-tray-row:first-child{border-top:0}" +
      ".hh-od-tray-name{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}" +
      ".hh-od-tray-bar{flex:0 0 160px;height:4px;background:#d8dcdf;border-radius:2px;overflow:hidden}" +
      ".hh-od-tray-fill{display:block;height:100%;background:#004276;width:0;transition:width .2s}" +
      ".hh-od-tray-pct{flex:0 0 40px;text-align:right;color:#666;font-variant-numeric:tabular-nums}" +
      ".hh-od-tray-err{background:#fde0e0}" +
      ".hh-od-tray-err .hh-od-tray-name{color:#cc0000}" +
      ".hh-od-modal{position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,.75);z-index:100001;display:flex;align-items:center;justify-content:center;padding:4vh 4vw}" +
      ".hh-od-modal-panel{background:#fff;border:1px solid #d8dcdf;border-radius:6px;box-shadow:3px 3px 6px 0 #bbb;max-width:100%;max-height:100%;width:1000px;display:flex;flex-direction:column;overflow:hidden;font:13.2px/1.5 'Open Sans',sans-serif;color:#362b36}" +
      ".hh-od-modal-header{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:10px 14px;border-bottom:1px solid #d8dcdf;background:#fafafa}" +
      ".hh-od-modal-title{font:600 14px/1.2 'Open Sans',sans-serif;color:#362b36;flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}" +
      ".hh-od-modal-actions{display:flex;gap:6px;flex-shrink:0}" +
      ".hh-od-modal-body{flex:1;min-height:0;display:flex;align-items:center;justify-content:center;background:#f5f5f5;overflow:auto}" +
      ".hh-od-modal-img{max-width:100%;max-height:100%;display:block;object-fit:contain}" +
      ".hh-od-modal-iframe{width:100%;height:100%;min-height:70vh;border:0;background:#fff}" +
      ".hh-od-modal-status{padding:40px;color:#666;font:13.2px/1.5 'Open Sans',sans-serif;text-align:center}" +
      ".hh-od-modal-err{color:#cc0000}";
    document.head.appendChild(st);
  }

  var bannerHideTimer = null;
  function showDropBanner() {
    ensureStyles();
    var b = document.getElementById("hh-od-drop-banner");
    if (!b) {
      b = document.createElement("div");
      b.id = "hh-od-drop-banner";
      b.textContent = "Drop to upload to OneDrive";
      document.body.appendChild(b);
    }
    clearTimeout(bannerHideTimer);
    bannerHideTimer = setTimeout(hideDropBanner, 250);
  }
  function hideDropBanner() {
    clearTimeout(bannerHideTimer); bannerHideTimer = null;
    var b = document.getElementById("hh-od-drop-banner");
    if (b && b.parentNode) b.parentNode.removeChild(b);
  }

  // Bottom progress tray for uploads triggered from outside the OneDrive tab.
  // Stays where the user already is — no tab switch — so a fixed-position row
  // at the bottom is the only place they can actually see the progress.
  function ensureTray() {
    var tray = document.getElementById("hh-od-tray");
    if (tray) return tray;
    tray = document.createElement("div");
    tray.id = "hh-od-tray";
    document.body.appendChild(tray);
    return tray;
  }
  function addTrayRow(name) {
    ensureStyles();
    var tray = ensureTray();
    var row = document.createElement("div");
    row.className = "hh-od-tray-row";
    row._filename = name;
    var n = document.createElement("span"); n.className = "hh-od-tray-name"; n.textContent = name;
    var bar = document.createElement("span"); bar.className = "hh-od-tray-bar";
    var fill = document.createElement("span"); fill.className = "hh-od-tray-fill"; bar.appendChild(fill);
    var pct = document.createElement("span"); pct.className = "hh-od-tray-pct"; pct.textContent = "0%";
    row.appendChild(n); row.appendChild(bar); row.appendChild(pct);
    tray.appendChild(row);
    return { row: row, fill: fill, pct: pct, name: n };
  }
  function updateTrayProgress(row, frac) {
    if (!row) return;
    var p = Math.round(frac * 100);
    row.fill.style.width = p + "%";
    row.pct.textContent = p + "%";
  }
  function removeTrayRow(row) {
    if (!row || !row.row) return;
    if (row.row.parentNode) row.row.parentNode.removeChild(row.row);
    var tray = document.getElementById("hh-od-tray");
    if (tray && !tray.childElementCount && tray.parentNode) tray.parentNode.removeChild(tray);
  }
  function failTrayRow(row, msg) {
    if (!row || !row.row) return;
    row.row.classList.add("hh-od-tray-err");
    row.name.textContent = row.row._filename + " — " + msg;
    setTimeout(function () { removeTrayRow(row); }, 5000);
  }

  function rerouteDropToEntityRoot(fileList) {
    rootPath = rootPath || computeRootPath();
    if (!rootPath) return;
    currentPath = rootPath;         // so refresh-after-upload targets root if the panel exists
    uploadAll(fileList, true);      // true = render progress in the bottom tray
  }

  function killHireHopDragDrop() {
    ensureStyles();
    var ov = document.getElementById("hh_file_drag_overlay");
    if (ov && ov.style.display !== "none") ov.style.display = "none";
    var st = document.getElementById("hh_file_drag_overlay_style");
    if (st && !st.disabled) st.disabled = true;
    if (window.__hhOdDropBlockerInstalled) return;
    window.__hhOdDropBlockerInstalled = true;
    function isFileDrag(e) {
      var t = e.dataTransfer && e.dataTransfer.types;
      if (!t) return false;
      for (var i = 0; i < t.length; i++) if (t[i] === "Files") return true;
      return false;
    }
    function inOurTab(e) {
      return !!(e.target && e.target.closest && e.target.closest("#onedrive_tab"));
    }
    ["dragenter", "dragover"].forEach(function (name) {
      document.addEventListener(name, function (e) {
        if (!isFileDrag(e)) return;
        if (inOurTab(e)) return;      // our own listeners handle it
        e.preventDefault(); e.stopPropagation();
        if (getContext()) showDropBanner();
      }, true);                       // capture — see it before HireHop
    });
    document.addEventListener("drop", function (e) {
      if (!isFileDrag(e)) return;
      if (inOurTab(e)) return;
      e.preventDefault(); e.stopPropagation();
      hideDropBanner();
      if (!getContext()) return;      // not on a job/project page: just block
      var files = e.dataTransfer && e.dataTransfer.files;
      if (!files || !files.length) return;
      rerouteDropToEntityRoot(Array.prototype.slice.call(files));
    }, true);
  }

  function mount() {
    var panel = document.getElementById("onedrive_tab");
    if (!panel || panel.querySelector(".hh-od-view")) return;

    var wrap = document.createElement("div");
    wrap.className = "hh-od-view";
    wrap.innerHTML =
      '<div class="hh-od-toolbar">' +
        '<div class="hh-od-crumb"></div>' +
        '<div class="hh-od-actions">' +
          '<button type="button" class="hh-od-btn hh-od-refresh-btn ' + UI_BTN + '">Refresh</button>' +
          '<button type="button" class="hh-od-btn hh-od-up-btn ' + UI_BTN + '">+ Upload</button>' +
          '<button type="button" class="hh-od-btn hh-od-rename-btn ' + UI_BTN + '" disabled>Rename</button>' +
          '<button type="button" class="hh-od-btn hh-od-del-btn ' + UI_BTN + '" disabled>Delete</button>' +
          '<a class="hh-od-btn hh-od-sp-link ' + UI_BTN + '" target="_blank" rel="noopener">Open in SharePoint</a>' +
        '</div>' +
      '</div>' +
      '<ul class="hh-od-list"><li class="hh-od-status">Signing in…</li></ul>';

    ensureStyles();

    panel.appendChild(wrap);
    wrap.querySelector(".hh-od-up-btn").addEventListener("click", openPicker);
    wrap.querySelector(".hh-od-refresh-btn").addEventListener("click", function () {
      if (currentPath) navigate(currentPath);
    });
    wrap.querySelector(".hh-od-rename-btn").addEventListener("click", renameSelected);
    wrap.querySelector(".hh-od-del-btn").addEventListener("click", deleteSelected);

    function swallow(e) { e.preventDefault(); e.stopPropagation(); }
    wrap.addEventListener("dragenter", function (e) { swallow(e); wrap.classList.add("hh-od-drop"); });
    wrap.addEventListener("dragover",  function (e) { swallow(e); wrap.classList.add("hh-od-drop"); });
    wrap.addEventListener("dragleave", function (e) { if (e.target === wrap) wrap.classList.remove("hh-od-drop"); });
    wrap.addEventListener("drop", function (e) {
      swallow(e); wrap.classList.remove("hh-od-drop");
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
        uploadAll(Array.prototype.slice.call(e.dataTransfer.files));
      }
    });
  }

  async function activate(ctx) {
    rootPath = computeRootPath(ctx);
    if (!rootPath) return;
    mount();
    try { await navigate(rootPath); }
    catch (e) { showErr(e.message || String(e)); }
  }

  // Hide the native Files tab on job AND project pages (OneDrive replaces its
  // purpose). Re-query each tick — if HireHop re-renders the tabs widget, a
  // stale DOM ref would miss the new li/panel.
  function hideNativeFiles() {
    var panel = document.getElementById("files_tab");
    if (panel && panel.style.display !== "none") panel.style.display = "none";
    var a = document.querySelector('a[href="#files_tab"]');
    if (a) {
      var li = a.closest("li");
      if (li && li.style.display !== "none") li.style.display = "none";
    }
  }

  function boot() {
    try {
      var ctx = getContext();
      if (ctx) {
        killHireHopDragDrop();
        if (injectOneDriveTab()) {
          hideNativeFiles();          // every tick, in case HireHop re-renders
          var key = ctx.mode + ":" + ctx.id;
          var panel = document.getElementById("onedrive_tab");
          if (mountedFor !== key) {
            mountedFor = key; rootPath = null; currentPath = null; linkedJobContext = null; createAttempted = false; recheckedMissingFor = null;
            // Do NOT switch to OneDrive — leave HireHop's default tab (Job)
            // active. User clicks OneDrive when they want it. We still
            // mount() + navigate() so the panel is ready when they do.
            activate(ctx);
          } else if (panel && !panel.querySelector(".hh-od-view")) {
            mountedFor = null;        // HireHop blew the panel away; re-mount next tick
          }
        }
      }
    } catch (e) { console.warn("[HH-OD] boot error", e); }
    setTimeout(boot, 1000);
  }
  boot();
})();
