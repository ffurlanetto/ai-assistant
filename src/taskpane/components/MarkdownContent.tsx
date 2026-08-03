// Sanitized Markdown renderer for assistant messages — loaded lazily.
//
// The Markdown toolchain (react-markdown + remark-gfm + rehype-sanitize, and
// the micromark/mdast/unified stack underneath) is ~155 KiB of the task pane
// bundle. It is only ever needed once the assistant produces its first answer,
// which is always at least one network round-trip away, so ChatMessage pulls
// this module in through React.lazy and renders escaped plain text until the
// chunk lands (CLAUDE.md A10).
//
// Nothing here may be imported statically from a module on the initial render
// path, or webpack folds the chunk back into taskpane.js and the split is lost
// silently — see the same warning in telemetry.ts.

import React from "react";
import { tokens } from "@fluentui/react-components";
import ReactMarkdown from "react-markdown";
import remarkGfm from "remark-gfm";
import rehypeSanitize, { defaultSchema } from "rehype-sanitize";
import type { Components } from "react-markdown";

/**
 * Sanitization schema for the assistant's Markdown output (see A5 / XSS in CLAUDE.md and
 * docs/superpowers/plans/2026-07-02-gap-3-streaming-citations-richtext.md). Extends
 * rehype-sanitize's default schema — which already restricts to a safe tag/attribute
 * allowlist and drops raw `<script>`/event-handler HTML — with a strict scheme allowlist:
 * links only ever resolve to `https:`, images to `https:` or `data:` (further narrowed to
 * image MIME types by `isAllowedImageSrc` below, since rehype-sanitize only checks the
 * `data:` prefix, not the payload's declared MIME type).
 */
const markdownSchema = {
  ...defaultSchema,
  protocols: {
    ...defaultSchema.protocols,
    href: ["https"],
    src: ["https", "data"],
  },
};

/** Image MIME types allowed in `data:` URLs. Deliberately excludes `svg+xml` — inline SVG can carry `<script>`. */
const ALLOWED_DATA_IMAGE_MIME = /^data:image\/(png|jpeg|jpg|gif|webp);base64,/i;

function isAllowedImageSrc(src: string | undefined): src is string {
  if (!src) return false;
  if (/^https:\/\//i.test(src)) return true;
  return ALLOWED_DATA_IMAGE_MIME.test(src);
}

/**
 * react-markdown's own built-in `defaultUrlTransform` strips any URL scheme it doesn't
 * recognize (notably `data:`) before rehype-sanitize ever sees it — so the `data:` image
 * allowlist has to be enforced here too, not just in `markdownSchema`/`isAllowedImageSrc`.
 * Links (`href`) stay https-only; `data:` is only ever let through for `src` (images), and
 * `isAllowedImageSrc`/the `img` component still do the final MIME-type check.
 */
function urlTransform(value: string, key: string): string {
  if (key === "src" && ALLOWED_DATA_IMAGE_MIME.test(value)) {
    return value;
  }
  return /^https:\/\//i.test(value) ? value : "";
}

const markdownComponents: Components = {
  a: ({ node: _node, children, ...props }) => (
    <a {...props} target="_blank" rel="noopener noreferrer">
      {children}
    </a>
  ),
  img: ({ node: _node, src, alt, ...props }) => {
    if (!isAllowedImageSrc(typeof src === "string" ? src : undefined)) {
      return alt ? <span>{alt}</span> : null;
    }
    return <img {...props} src={src} alt={alt} style={{ maxWidth: "100%" }} />;
  },
  table: ({ node: _node, children, ...props }) => (
    <table {...props} style={{ borderCollapse: "collapse", width: "100%", fontSize: 13 }}>
      {children}
    </table>
  ),
  th: ({ node: _node, children, ...props }) => (
    <th
      {...props}
      style={{
        border: `1px solid ${tokens.colorNeutralStroke2}`,
        padding: "4px 8px",
        textAlign: "left",
        backgroundColor: tokens.colorNeutralBackground3,
      }}
    >
      {children}
    </th>
  ),
  td: ({ node: _node, children, ...props }) => (
    <td {...props} style={{ border: `1px solid ${tokens.colorNeutralStroke2}`, padding: "4px 8px" }}>
      {children}
    </td>
  ),
  code: ({ node: _node, className: _className, children, ...props }) => (
    <code
      {...props}
      style={{
        backgroundColor: tokens.colorNeutralBackground3,
        borderRadius: 4,
        padding: "1px 4px",
        fontFamily: "Consolas, monospace",
        fontSize: 13,
      }}
    >
      {children}
    </code>
  ),
  pre: ({ node: _node, children, ...props }) => (
    <pre
      {...props}
      style={{
        backgroundColor: tokens.colorNeutralBackground3,
        borderRadius: 6,
        padding: "8px 10px",
        overflowX: "auto",
      }}
    >
      {children}
    </pre>
  ),
};

/** Renders `content` as sanitized Markdown. Default export so React.lazy can
 * consume this module directly. */
export default function MarkdownContent({ content }: { content: string }) {
  // The testid marks the boundary between the plain-text Suspense fallback and
  // the real rendered Markdown, so tests can wait for the chunk instead of
  // asserting against the fallback and silently passing.
  return (
    <div data-testid="markdown-content">
      <ReactMarkdown
        remarkPlugins={[remarkGfm]}
        rehypePlugins={[[rehypeSanitize, markdownSchema]]}
        urlTransform={urlTransform}
        components={markdownComponents}
      >
        {content}
      </ReactMarkdown>
    </div>
  );
}
