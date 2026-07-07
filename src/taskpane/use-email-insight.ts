import { useCallback, useEffect, useRef, useState } from "react";
import { classifyEmail, type EmailInsight } from "./insights";
import type { EmailContext } from "./office-mail";
import type { AddinSettings } from "./settings";
import { debugLog } from "./debug";

export type InsightState = "idle" | "loading" | "error";

export interface UseEmailInsight {
  insight: EmailInsight | null;
  state: InsightState;
  analyze: () => void;
  refresh: () => void;
}

/** Session-scoped identity key for an open email. EmailContext has no id, so a
 * from+subject composite distinguishes the open message within a session. */
function keyOf(context: EmailContext): string {
  return `${context.from} ${context.subject}`;
}

/**
 * Classifies the open email into an `EmailInsight`, caching per-email for the
 * session. Auto-runs on context change only when `autoAnalyze` is true; otherwise
 * classification is manual via `analyze()`. `refresh()` bypasses the cache.
 * Failures set `state="error"` and are logged (never the body) — never thrown.
 */
export function useEmailInsight(
  context: EmailContext | null,
  settings: AddinSettings,
  autoAnalyze: boolean
): UseEmailInsight {
  const cache = useRef<Map<string, EmailInsight>>(new Map());
  const [insight, setInsight] = useState<EmailInsight | null>(null);
  const [state, setState] = useState<InsightState>("idle");

  const run = useCallback(
    async (ctx: EmailContext, force: boolean) => {
      const key = keyOf(ctx);
      if (!force && cache.current.has(key)) {
        setInsight(cache.current.get(key)!);
        setState("idle");
        return;
      }
      setState("loading");
      try {
        const result = await classifyEmail(ctx, settings);
        cache.current.set(key, result);
        setInsight(result);
        setState("idle");
      } catch (error) {
        // Never log the body/PII — only that classification failed.
        debugLog("insight:classify-failed", { error: String(error) });
        setState("error");
      }
    },
    [settings]
  );

  // Auto-classify on context change when opted in; cache hit avoids a re-call.
  useEffect(() => {
    if (!autoAnalyze || !context) return;
    const key = keyOf(context);
    if (cache.current.has(key)) {
      setInsight(cache.current.get(key)!);
      setState("idle");
      return;
    }
    void run(context, false);
  }, [context, autoAnalyze, run]);

  const analyze = useCallback(() => {
    if (context) void run(context, false);
  }, [context, run]);

  const refresh = useCallback(() => {
    if (context) {
      cache.current.delete(keyOf(context));
      void run(context, true);
    }
  }, [context, run]);

  return { insight, state, analyze, refresh };
}
