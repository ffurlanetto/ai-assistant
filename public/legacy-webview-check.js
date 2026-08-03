/* Unsupported-webview fallback.
 *
 * Fluent UI v9 uses modern JavaScript syntax that Trident (Internet Explorer)
 * and EdgeHTML (Edge Legacy) cannot parse, so on those webviews the React
 * bundle never runs and the task pane would stay blank. This file swaps in an
 * explanatory message instead.
 *
 * It lives outside the webpack entry graph on purpose, and is copied verbatim
 * into dist/ rather than bundled, for two reasons:
 *   1. It must be ES5 with no webpack runtime wrapper — webpack 5 emits arrow
 *      functions in its runtime, which is itself a syntax error on the very
 *      webviews this check exists to serve.
 *   2. It must not be inline. The deployed CSP is `script-src 'self'
 *      https://appsforoffice.microsoft.com` (docker/nginx.conf.template), which
 *      blocks inline scripts — an inline version of this check was blocked at
 *      runtime and never executed.
 * Referenced from taskpane.html with a root-relative src so html-loader leaves
 * it alone.
 */
(function () {
  var ua = navigator.userAgent;
  // "Edge" matches EdgeHTML only; Chromium-based Edge reports "Edg/".
  if (ua.indexOf("Trident") === -1 && ua.indexOf("Edge") === -1) {
    return;
  }
  var message = document.getElementById("tridentmessage");
  var container = document.getElementById("container");
  if (message) {
    message.style.display = "block";
  }
  if (container) {
    container.style.display = "none";
  }
})();
