import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

/**
 * The deployed CSP (docker/nginx.conf.template) sets `script-src 'self'
 * https://appsforoffice.microsoft.com` with no nonce or hash, so any inline
 * <script> in a page we serve is blocked at runtime — silently, with nothing
 * but a console error to show for it. That regression shipped twice: the
 * unsupported-webview check in taskpane.html never ran, and the triage confirm
 * dialog rendered dead buttons. Adding an inline script is easy and nothing
 * else would catch it, so guard the templates directly.
 */

const ROOT = resolve(__dirname, '..');

const HTML_TEMPLATES = [
  'src/taskpane/taskpane.html',
  'src/commands/commands.html',
  'src/taskpane/triage-confirm-dialog.html',
];

/** The `script-src` directive from the deployed CSP header. Read from the
 * `add_header` line specifically — the surrounding comments discuss the
 * directives by name, so a naive whole-file match picks up prose. */
function deployedScriptSrc(): string {
  const conf = readFileSync(resolve(ROOT, 'docker/nginx.conf.template'), 'utf8');
  const header = /add_header Content-Security-Policy "([^"]+)"/.exec(conf)?.[1];
  expect(header, 'no Content-Security-Policy add_header found').toBeDefined();
  const directive = (header ?? '')
    .split(';')
    .map((part) => part.trim())
    .find((part) => part.startsWith('script-src '));
  expect(directive, 'no script-src directive in the CSP').toBeDefined();
  return directive ?? '';
}

/** Every <script ...> opening tag in the given HTML. */
function scriptTags(html: string): string[] {
  return html.match(/<script\b[^>]*>/gi) ?? [];
}

describe('Content-Security-Policy compliance', () => {
  it.each(HTML_TEMPLATES)('%s_HasNoInlineScript_SatisfiesScriptSrcSelf', (template) => {
    const html = readFileSync(resolve(ROOT, template), 'utf8');
    const inline = scriptTags(html).filter((tag) => !/\ssrc\s*=/i.test(tag));
    expect(inline).toEqual([]);
  });

  it('NginxCsp_ScriptSrc_DoesNotAllowUnsafeInline', () => {
    expect(deployedScriptSrc()).not.toContain('unsafe-inline');
  });

  it('ExternalScriptSources_AreServedByUsOrAllowlisted_NotBlockedByScriptSrc', () => {
    const scriptSrc = deployedScriptSrc();

    for (const template of HTML_TEMPLATES) {
      const html = readFileSync(resolve(ROOT, template), 'utf8');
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
