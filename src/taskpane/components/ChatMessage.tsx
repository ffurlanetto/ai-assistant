import React from "react";
import { Button, tokens } from "@fluentui/react-components";
import ReactMarkdown from "react-markdown";
import remarkGfm from "remark-gfm";
import rehypeSanitize, { defaultSchema } from "rehype-sanitize";
import type { Components } from "react-markdown";

interface ChatMessageProps {
  role: "user" | "assistant";
  content: string;
  isTyping?: boolean;
  isToolStatus?: boolean;
  /** When set, renders an "Insert into email" action under the bubble — used
   * in compose mode to push this message's text into the draft body. */
  onInsert?: () => void;
}

/**
 * Reduces Markdown to plain text for insertion into the compose body via
 * `Office.CoercionType.Text` (see `insertReplyBody` in office-mail.ts) —
 * without this, literal `**`/`#`/`-`/`[]()` markers would show up in the
 * draft.
 */
export function stripMarkdownToPlainText(md: string): string {
  return md
    .replace(/^#{1,6}\s+/gm, "")
    .replace(/\[([^\]]*)\]\([^)]*\)/g, "$1")
    .replace(/(\*\*\*|___)(.+?)\1/g, "$2")
    .replace(/(\*\*|__)(.+?)\1/g, "$2")
    .replace(/(\*|_)(.+?)\1/g, "$2")
    .replace(/^[ \t]*[-*+]\s+/gm, "")
    .replace(/^[ \t]*\d+\.\s+/gm, "");
}

/**
 * Picks out the text to insert into the compose draft from an assistant
 * message. In compose mode the system prompt (see `renderComposeModeBlock`
 * in agent-loop.ts) instructs the model to put a complete, ready-to-use
 * draft — and nothing else — inside a single fenced code block, so the rest
 * of the message (commentary, a list of what changed, etc.) is never
 * inserted. Falls back to the whole message, plain-texted, for replies that
 * don't follow that convention (e.g. free-form chat with no code block).
 */
export function extractEmailBodyForInsert(markdown: string): string {
  const codeBlock = markdown.match(/```[a-zA-Z]*\n?([\s\S]*?)```/);
  return stripMarkdownToPlainText((codeBlock ? codeBlock[1] : markdown).trim());
}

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
    <table
      {...props}
      style={{ borderCollapse: "collapse", width: "100%", fontSize: 13 }}
    >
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

export function ChatMessage({ role, content, isTyping, isToolStatus, onInsert }: ChatMessageProps) {
  const isUser = role === "user";

  const bubbleStyle: React.CSSProperties = {
    maxWidth: "85%",
    padding: "8px 12px",
    borderRadius: 12,
    wordBreak: "break-word",
    backgroundColor: isUser
      ? tokens.colorBrandBackground
      : isToolStatus
        ? "transparent"
        : tokens.colorNeutralBackground3,
    color: isUser ? tokens.colorNeutralForegroundOnBrand : tokens.colorNeutralForeground1,
    alignSelf: isUser ? "flex-end" : "flex-start",
    fontStyle: isToolStatus ? "italic" : "normal",
    fontSize: isToolStatus ? 12 : 14,
  };

  if (isTyping) {
    return (
      <div style={{ alignSelf: "flex-start" }}>
        <div data-testid="typing-indicator" style={{ ...bubbleStyle, display: "flex", gap: 4, alignItems: "center" }}>
          {[0, 1, 2].map(i => (
            <span
              key={i}
              style={{
                width: 6,
                height: 6,
                borderRadius: "50%",
                backgroundColor: tokens.colorNeutralForeground3,
                display: "inline-block",
                animation: `bounce 1.2s ease-in-out ${i * 0.2}s infinite`,
              }}
            />
          ))}
        </div>
      </div>
    );
  }

  // Tool status lines and user input stay as plain, pre-wrapped text — only the
  // assistant's final answer is rendered as sanitized Markdown.
  if (isToolStatus || isUser) {
    return (
      <div style={{ alignSelf: isUser ? "flex-end" : "flex-start" }}>
        <div style={{ ...bubbleStyle, whiteSpace: "pre-wrap" }}>{content}</div>
      </div>
    );
  }

  return (
    <div style={{ alignSelf: "flex-start" }}>
      <div style={bubbleStyle}>
        <ReactMarkdown
          remarkPlugins={[remarkGfm]}
          rehypePlugins={[[rehypeSanitize, markdownSchema]]}
          urlTransform={urlTransform}
          components={markdownComponents}
        >
          {content}
        </ReactMarkdown>
      </div>
      {onInsert && (
        <Button size="small" appearance="subtle" onClick={onInsert} style={{ marginTop: 4 }}>
          Insert into email
        </Button>
      )}
    </div>
  );
}
