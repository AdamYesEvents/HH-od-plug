/*!
 * HireHop OneDrive Module — loader
 * Paste the tagged jsDelivr URL of THIS file into HireHop:
 *   Settings -> Company Settings -> Plugins
 *   https://cdn.jsdelivr.net/gh/AdamYesEvents/HH-od-plug@v0.1.0/loader.js
 *
 * The loader URL is pinned to a tag (hard versioning) so HireHop always loads a
 * fixed loader. Each tool is pinned to a tag `ref` too so the CDN can never serve
 * a stale cached copy — every release is a brand-new URL.
 *
 * Load via jsDelivr (serves application/javascript), NOT raw.githubusercontent.com
 * (text/plain + nosniff, will not execute).
 *
 * Version: 0.1.0
 */
(function () {
  var REPO = "AdamYesEvents/HH-od-plug";
  var TOOLS = {
    "onedrive-probe": { on: true, ref: "v0.1.0" }
  };
  console.log("[HH-OD] loader v0.1.0 loaded");
  Object.keys(TOOLS).forEach(function (name) {
    var cfg = TOOLS[name];
    if (!cfg || !cfg.on) return;
    var s = document.createElement("script");
    s.src = "https://cdn.jsdelivr.net/gh/" + REPO + "@" + cfg.ref + "/tools/" + name + ".js";
    s.async = true;
    document.head.appendChild(s);
  });
})();
