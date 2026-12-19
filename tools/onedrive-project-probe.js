/*!
 * HireHop OneDrive Module — project-page probe
 * One-shot console dump of a HireHop project page's context: `proj_data`,
 * tabs widget shape, Files-tab candidates, jQuery version. No Graph calls, no
 * DOM mutation. Read the dump, pick selectors, retire.
 *
 * Shipped alongside v1.3.0 onedrive-files via the v1.4.0-probe-b loader —
 * on job pages this tool no-ops (no proj_data) and onedrive-files does its
 * normal thing; on project pages it dumps and goes quiet.
 *
 * Version: 0.2.0
 *   v0.1.0 read window.project_data (nonexistent on HireHop project pages);
 *   v0.2.0 reads window.proj_data (confirmed via console grep), falls back
 *   to window.project_id for the ID if proj_data is empty.
 */
(function () {
  "use strict";
  var LOGGED = false;

  function brief(n) {
    if (!n || !n.tagName) return String(n);
    return (n.tagName.toLowerCase()
      + (n.id ? "#" + n.id : "")
      + (n.className ? "." + String(n.className).trim().replace(/\s+/g, ".") : "")
    ).slice(0, 180);
  }

  function filesTabCandidates() {
    // Reuse v0.1.0 job-probe selectors + the id job pages confirmed (#files_tab)
    // so we can see whether project pages reuse the same id.
    var selectors = [
      "#files_tab", "#files_tab_li",
      "#job_info_files", "#files", "#project_files", "#project_file_tab", "#tab_files",
      'a[href="#files_tab"]',
      '[id*="file" i]', '[class*="file" i]'
    ];
    var out = {};
    selectors.forEach(function (s) {
      var nodes;
      try { nodes = [].slice.call(document.querySelectorAll(s)); } catch (e) { return; }
      if (nodes.length) out[s] = nodes.slice(0, 8).map(brief);
    });
    return out;
  }

  function dumpTabsWidgets() {
    var widgets = [].slice.call(document.querySelectorAll(".ui-tabs"));
    return widgets.slice(0, 5).map(function (w) {
      var nav = w.querySelector(".ui-tabs-nav");
      var navLis = nav ? [].slice.call(nav.querySelectorAll(":scope > li")) : [];
      var panels = [].slice.call(w.querySelectorAll(":scope > .ui-tabs-panel"));
      return {
        widget: brief(w),
        nav: nav ? brief(nav) : null,
        tabs: navLis.slice(0, 20).map(function (li) {
          var a = li.querySelector("a");
          return {
            li: brief(li),
            anchor_href: a ? a.getAttribute("href") : null,
            anchor_text: a ? (a.textContent || "").trim().slice(0, 60) : null,
            anchor_class: a ? a.className : null
          };
        }),
        panels: panels.slice(0, 20).map(function (p) {
          return { id: p.id || null, class: p.className || null };
        })
      };
    });
  }

  function dump() {
    if (LOGGED) return;
    var pd = window.proj_data;
    if (!pd) return;        // only fires on project pages
    LOGGED = true;

    var candidateId   = pd.ID || pd.PROJECT_ID || pd.PROJECT || pd.id || window.project_id || null;
    var candidateDate = pd.CREATE_DATE || pd.CREATED || pd.DATE_CREATED || null;
    var candidateName = pd.NAME || pd.PROJECT_NAME || pd.TITLE || null;
    var candidateYear = String(candidateDate || "").substring(0, 4);
    var candidatePath = (candidateId && candidateYear.length === 4)
      ? "/Jobs/" + candidateYear + "/" + candidateId
      : null;

    var info = {
      note: "Copy this whole object back to the plugin build session.",
      url: location.href,
      is_project_page: /project\.php/i.test(location.pathname),
      proj_data_top_keys: Object.keys(pd).sort(),
      window_project_id: window.project_id || null,
      candidate_fields: {
        ID:          candidateId,
        CREATE_DATE: candidateDate,
        NAME:        candidateName
      },
      derived_folder_path: candidatePath,
      jQuery_version: (window.jQuery && window.jQuery.fn && window.jQuery.fn.jquery) || null,
      jQueryUI_version: (window.jQuery && window.jQuery.ui && window.jQuery.ui.version) || null,
      tabs_widgets: dumpTabsWidgets(),
      files_tab_candidates: filesTabCandidates(),
      hh_drag_overlay_present: !!document.getElementById("hh_file_drag_overlay"),
      hh_drag_style_present:   !!document.getElementById("hh_file_drag_overlay_style"),
      job_data_also_present:   !!window.job_data   // sanity: should be false on project.php
    };
    console.log("[HH-OD] project-probe v0.2.0 context dump:", info);
  }

  console.log("[HH-OD] project-probe v0.2.0 loaded");
  function boot() {
    try { dump(); } catch (e) { console.warn("[HH-OD] project-probe error", e); }
    if (!LOGGED) setTimeout(boot, 1000);
  }
  boot();
})();
