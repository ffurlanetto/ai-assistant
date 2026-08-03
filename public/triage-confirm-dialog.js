/* Behaviour for triage-confirm-dialog.html.
 *
 * External, not inline: the dialog is opened by displayDialogAsync from the
 * add-in's own origin, so it inherits the deployed CSP
 * (`script-src 'self' https://appsforoffice.microsoft.com`,
 * docker/nginx.conf.template). As an inline script it was blocked, leaving the
 * dialog with an empty message and two buttons that did nothing. Copied
 * verbatim into dist/ rather than bundled — the dialog is a standalone page
 * with no bundle of its own.
 */
Office.onReady(function () {
  var params = new URLSearchParams(window.location.search);
  document.getElementById("message").textContent =
    params.get("message") || "Apply this triage action?";
  document.getElementById("confirm").addEventListener("click", function () {
    Office.context.ui.messageParent(JSON.stringify({ confirmed: true }));
  });
  document.getElementById("cancel").addEventListener("click", function () {
    Office.context.ui.messageParent(JSON.stringify({ confirmed: false }));
  });
});
