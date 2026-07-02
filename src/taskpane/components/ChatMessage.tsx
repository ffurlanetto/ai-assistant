import React from "react";
import { Text, tokens } from "@fluentui/react-components";

interface ChatMessageProps {
  role: "user" | "assistant";
  content: string;
  isTyping?: boolean;
  isToolStatus?: boolean;
}

export function ChatMessage({ role, content, isTyping, isToolStatus }: ChatMessageProps) {
  const isUser = role === "user";

  const bubbleStyle: React.CSSProperties = {
    maxWidth: "85%",
    padding: "8px 12px",
    borderRadius: 12,
    whiteSpace: "pre-wrap",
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

  return (
    <div style={{ alignSelf: isUser ? "flex-end" : "flex-start" }}>
      <div style={bubbleStyle}>
        <Text
          style={{
            whiteSpace: "pre-wrap",
            color: bubbleStyle.color,
            fontStyle: bubbleStyle.fontStyle,
            fontSize: bubbleStyle.fontSize,
          }}
        >
          {content}
        </Text>
      </div>
    </div>
  );
}
