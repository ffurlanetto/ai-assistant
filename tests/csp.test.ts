import { describe, it, expect } from "vitest";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";

/**
 * The deployed CSP (docker/nginx.conf.template) sets `script-src 'self'
 * https://appsforoffice.microsoft.com` with no nonce or hash, so any inline
 * <script> in a page we serve is blocked at runtime — silently, with nothing
 * but a console error to show for it. That regression shipped twice: the
 * unsupported-webview check in taskpane.html never ran, and the triage confirm
 * dialog rendered dead buttons. Adding an inline script is easy and nothing
 * else would catch it, so guard the templates directly.
 */

const ROOT = resolve(__dirname, "..");

const HTML_TEMPLATES = [
  "src/taskpane/taskpane.html",
  "src/commands/commands.html",
  "src/taskpane/triage-confirm-dialog.html",
];

/** The full deployed CSP header value. Read from the `add_header` line
 * specifically — the surrounding comments discuss the directives by name, so a
 * naive whole-file match picks up prose. */
function deployedCsp(): string {
  const conf = readFileSync(resolve(ROOT, "docker/nginx.conf.template"), "utf8");
  const header = /add_header Content-Security-Policy "([^"]+)"/.exec(conf)?.[1];
  expect(header, "no Content-Security-Policy add_header found").toBeDefined();
  return header ?? "";
}

/** The `script-src` directive from the deployed CSP header. */
function deployedScriptSrc(): string {
  const directive = deployedCsp()
    .split(";")
    .map((part) => part.trim())
    .find((part) => part.startsWith("script-src "));
  expect(directive, "no script-src directive in the CSP").toBeDefined();
  return directive ?? "";
}

/** Every <script ...> opening tag in the given HTML. */
function scriptTags(html: string): string[] {
  return html.match(/<script\b[^>]*>/gi) ?? [];
}

describe("Content-Security-Policy compliance", () => {
  it.each(HTML_TEMPLATES)("%s_HasNoInlineScript_SatisfiesScriptSrcSelf", (template) => {
    const html = readFileSync(resolve(ROOT, template), "utf8");
    const inline = scriptTags(html).filter((tag) => !/\ssrc\s*=/i.test(tag));
    expect(inline).toEqual([]);
  });

  /**
   * Office.js requires inline script execution and we cannot change that.
   * Its bundled MicrosoftAjax builds script elements carrying `.text` rather
   * than `src` (`Sys._ScriptLoader._createScriptElement`, then `appendChild`
   * onto <head>). Under `script-src 'self'` those are blocked, `Sys.Res` never
   * gets populated, and Office.js init dies with an opaque
   * `Cannot read properties of undefined (reading 'cannotDeserializeInvalidJson')`
   * in microsoftajax.js — nothing in our own code appears in the stack.
   *
   * So this asserts the *presence* of 'unsafe-inline', inverting the guard
   * this test originally carried. Tightening the directive back looks like a
   * security improvement and silently breaks the add-in in production, which
   * is exactly the regression worth a test.
   *
   * Note this must stay the only exception in the directive: adding a nonce or
   * a hash to `script-src` makes browsers ignore 'unsafe-inline' entirely
   * (CSP spec), re-breaking Office.js.
   */
  it("NginxCsp_ScriptSrc_AllowsUnsafeInline_ForOfficeJsInjectedScripts", () => {
    const scriptSrc = deployedScriptSrc();
    expect(scriptSrc).toContain("'unsafe-inline'");
    expect(scriptSrc, "a nonce/hash in script-src voids 'unsafe-inline'").not.toMatch(
      /'nonce-|'sha(256|384|512)-/
    );
  });

  /**
   * Outlook on the web frames the task pane from `https://outlook.cloud.microsoft`
   * since Microsoft's consolidation onto `*.cloud.microsoft`. A frame-ancestors
   * list without it produces `Refused to load … because it does not appear in
   * the frame-ancestors directive` and a blank task pane — nothing renders, and
   * no add-in code runs to report it.
   *
   * Microsoft's guidance is to add `*.cloud.microsoft` while retaining the
   * legacy origins for backward compatibility during the migration, so this
   * asserts both. The `-sdf` origins are the preview rings, which fail the
   * same way when missing.
   */
  const REQUIRED_FRAME_ANCESTORS = [
    "https://*.cloud.microsoft",
    "https://outlook.office.com",
    "https://outlook.office365.com",
    "https://outlook-sdf.office.com",
    "https://outlook-sdf.office365.com",
    "https://outlook.live.com",
  ];

  it.each(REQUIRED_FRAME_ANCESTORS)("NginxCsp_FrameAncestors_Allows_%s", (origin) => {
    const header = deployedCsp();
    const directive = header
      .split(";")
      .map((p) => p.trim())
      .find((p) => p.startsWith("frame-ancestors "));
    expect(directive, "no frame-ancestors directive in the CSP").toBeDefined();
    expect(directive).toContain(origin);
  });

  it("ExternalScriptSources_AreServedByUsOrAllowlisted_NotBlockedByScriptSrc", () => {
    const scriptSrc = deployedScriptSrc();

    for (const template of HTML_TEMPLATES) {
      const html = readFileSync(resolve(ROOT, template), "utf8");
      for (const tag of scriptTags(html)) {
        const src = /\ssrc\s*=\s*"([^"]+)"/i.exec(tag)?.[1];
        if (!src || !/^https?:\/\//i.test(src)) {
          continue; // same-origin path — covered by 'self'
        }
        const origin = new URL(src).origin;
        expect(scriptSrc, `${template} loads ${origin}`).toContain(origin);
      }
    }
  });
});
