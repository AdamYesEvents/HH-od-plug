/*!
 * HireHop OneDrive Module — loader
 * Paste the tagged jsDelivr URL of THIS file into HireHop:
 *   Settings -> Company Settings -> Plugins
 *   https://cdn.jsdelivr.net/gh/AdamYesEvents/HH-od-plug@v1.6.1/loader.js
 *
 * The loader URL is pinned to a tag (hard versioning) so HireHop always loads a
 * fixed loader. Each tool is pinned to a tag too so the CDN never serves a stale
 * cached copy — every release is a brand-new URL.
 *
 * Load via jsDelivr (serves application/javascript), NOT raw.githubusercontent.com
 * (text/plain + nosniff, will not execute).
 *
 * Version: 1.6.1
 */
(function () {
  var REPO = "AdamYesEvents/HH-od-plug";
  var TOOLS = {
    "onedrive-probe":         { on: false, ref: "v0.1.0" },         // historical job probe
    "onedrive-project-probe": { on: false, ref: "v1.4.0-probe-b" }, // one-shot project-page probe, retired
    "onedrive-files":         { on: true,  ref: "v1.6.1" }          // jobs + projects + linked-jobs breadcrumb
  };
  console.log("[HH-OD] loader v1.6.1 loaded");
  Object.keys(TOOLS).forEach(function (name) {
    var cfg = TOOLS[name];
    if (!cfg || !cfg.on) return;
    var s = document.createElement("script");
    s.src = "https://cdn.jsdelivr.net/gh/" + REPO + "@" + cfg.ref + "/tools/" + name + ".js";
    s.async = true;
    document.head.appendChild(s);
  });
})();
