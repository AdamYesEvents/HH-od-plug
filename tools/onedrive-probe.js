/*!
 * HireHop OneDrive Module — probe
 * Logs HireHop's job/project context + Files-tab DOM candidates once, to the
 * browser console. No Graph calls, no DOM mutation. Discovery only — read the
 * output, decide the next tool's selectors, retire this.
 * Version: 0.1.0
 */
(function () {
  "use strict";
  var LOGGED = false;

  function brief(n) {
    return (n.tagName.toLowerCase()
      + (n.id ? "#" + n.id : "")
      + (n.className ? "." + String(n.className).trim().replace(/\s+/g, ".") : "")
    ).slice(0, 140);
  }

  function filesTabCandidates() {
    var selectors = [
      "#job_info_files", "#files", "#job_files", "#job_file_tab", "#tab_files",
      '[id*="file" i]', '[class*="file" i]',
      '[id*="document" i]', '[class*="document" i]'
    ];
    var out = {};
    selectors.forEach(function (s) {
      var nodes;
      try { nodes = [].slice.call(document.querySelectorAll(s)); } catch (e) { return; }
      if (nodes.length) out[s] = nodes.slice(0, 5).map(brief);
    });
    return out;
  }

  function dump() {
    if (LOGGED) return;
    var jd = window.job_data;
    if (!jd) return;
    LOGGED = true;
    var info = {
      note: "Copy this whole object back to the plugin build session.",
      url: location.href,
      job_data_top_keys: Object.keys(jd).sort(),
      candidate_ids: {
        JOB:         jd.JOB_ID || jd.JOB || jd.ID || jd.job_id || null,
        TYPE:        jd.TYPE || jd.JOB_TYPE || jd.STATUS_TYPE || null,
        STATUS:      jd.STATUS || null,
        CREATE_DATE: jd.CREATE_DATE || jd.CREATED || jd.DATE_CREATED || jd.CREATEDATE || null
      },
      files_tab_candidates: filesTabCandidates(),
      tabs_seen: [].slice.call(document.querySelectorAll('.ui-tabs-anchor, .tab, [role="tab"]'))
        .slice(0, 20)
        .map(function (n) { return (n.textContent || "").trim().slice(0, 40); })
        .filter(Boolean)
    };
    console.log("[HH-OD] probe v0.1.0 context dump:", info);
  }

  console.log("[HH-OD] probe v0.1.0 loaded");
  function boot() {
    try { dump(); } catch (e) { console.warn("[HH-OD] probe error", e); }
    if (!LOGGED) setTimeout(boot, 1000);
  }
  boot();
})();
