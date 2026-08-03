// OTel Web SDK implementation behind the telemetry.ts facade (ADR-006).
//
// This module is the ONLY place in src/ that imports `@opentelemetry/*`, and
// nothing imports it statically — telemetry.ts pulls it in with a dynamic
// `import()` when, and only when, the user has opted telemetry on. That keeps
// the ~52 KiB SDK out of the initial task pane chunk for the default-off case
// (CLAUDE.md A10). Adding a static import of this module anywhere would
// silently undo that; import the facade instead.
//
// The privacy contract lives in the facade's signatures — see telemetry.ts.

import {
  trace,
  context,
  SpanKind,
  SpanStatusCode,
  type Span,
  type Tracer,
} from "@opentelemetry/api";
import { WebTracerProvider, SimpleSpanProcessor } from "@opentelemetry/sdk-trace-web";
import { OTLPTraceExporter } from "@opentelemetry/exporter-trace-otlp-http";
import { resourceFromAttributes } from "@opentelemetry/resources";
import { ATTR_SERVICE_NAME } from "@opentelemetry/semantic-conventions";
import { AddinSettings } from "./settings";
import { debugLog } from "./debug";
import type { TelemetrySpan } from "./telemetry";

// Defined locally rather than imported from
// `@opentelemetry/semantic-conventions/incubating`: the GenAI semantic
// conventions are still experimental upstream and this project only needs a
// handful of stable-enough names (see ADR-006 References).
const ATTR_GEN_AI_OPERATION_NAME = "gen_ai.operation.name";
const ATTR_GEN_AI_REQUEST_MODEL = "gen_ai.request.model";
const ATTR_GEN_AI_USAGE_INPUT_TOKENS = "gen_ai.usage.input_tokens";
const ATTR_GEN_AI_USAGE_OUTPUT_TOKENS = "gen_ai.usage.output_tokens";

const SERVICE_NAME = "ai-assistant";
const TRACER_NAME = "ai-assistant";

let tracer: Tracer | null = null;

export function isTelemetryInitialized(): boolean {
  return tracer !== null;
}

/**
 * Initializes the OTel Web SDK and registers a tracer, if and only if
 * `settings.telemetryEnabled` is true and `settings.telemetryEndpoint` is
 * set. Idempotent — a second call is a no-op once a tracer is registered.
 * Never throws: a misconfigured endpoint (invalid URL, etc.) degrades to
 * "telemetry stays off" rather than breaking the add-in; export-time
 * failures (unreachable endpoint) are handled internally by the span
 * processor, which drops/retries rather than throwing.
 */
export function initTelemetry(settings: AddinSettings): void {
  if (tracer) return;
  if (!settings.telemetryEnabled || !settings.telemetryEndpoint) return;

  try {
    const exporter = new OTLPTraceExporter({
      url: settings.telemetryEndpoint,
      headers: settings.telemetryToken ? { Authorization: settings.telemetryToken } : {},
    });
    // SimpleSpanProcessor (exports each span immediately on `.end()`) rather
    // than BatchSpanProcessor: this app emits a handful of spans per user
    // action (one turn, a few tool calls, one or two LLM calls) — batching's
    // throughput benefit doesn't apply, and immediate export keeps behavior
    // simple to reason about and test (no flush-timing to manage).
    const provider = new WebTracerProvider({
      resource: resourceFromAttributes({ [ATTR_SERVICE_NAME]: SERVICE_NAME }),
      spanProcessors: [new SimpleSpanProcessor(exporter)],
    });
    provider.register();
    tracer = trace.getTracer(TRACER_NAME);
  } catch (e) {
    debugLog("telemetry:init-failed", e instanceof Error ? e.name : "unknown");
    tracer = null;
  }
}

/** Test-only: resets the module-level tracer AND the OTel API's global
 * tracer-provider registration (`trace.disable()`), so `initTelemetry()` can
 * be re-exercised across test cases — the API otherwise refuses a second
 * `register()` once one provider has registered for the process. */
export function resetTelemetryForTests(): void {
  tracer = null;
  trace.disable();
}

function childContext(parent: TelemetrySpan) {
  return parent ? trace.setSpan(context.active(), parent) : context.active();
}

function applyOutcome(span: Span, success: boolean, errorClass: string | undefined): void {
  span.setStatus({ code: success ? SpanStatusCode.OK : SpanStatusCode.ERROR });
  if (errorClass) {
    span.setAttribute("error.type", errorClass);
  }
}

/** Starts a span covering one `runAgentLoop` turn (see agent-loop.ts). */
export function startAgentTurnSpan(): TelemetrySpan {
  if (!tracer) return null;
  return tracer.startSpan("agent_loop.turn", { kind: SpanKind.CLIENT });
}

export function endAgentTurnSpan(
  span: TelemetrySpan,
  attrs: { toolCallCount: number; success: boolean; errorClass?: string }
): void {
  if (!span) return;
  span.setAttribute("agent_loop.tool_call_count", attrs.toolCallCount);
  applyOutcome(span, attrs.success, attrs.errorClass);
  span.end();
}

/** Starts a span for one tool-call execution within an agent turn. `toolName`
 * must be an internal tool identifier (e.g. `"list_emails"`), never
 * user/email-derived content. */
export function startToolCallSpan(parent: TelemetrySpan, toolName: string): TelemetrySpan {
  if (!tracer) return null;
  return tracer.startSpan(
    `tool_call.${toolName}`,
    { kind: SpanKind.CLIENT, attributes: { "tool.name": toolName } },
    childContext(parent)
  );
}

export function endToolCallSpan(
  span: TelemetrySpan,
  attrs: { success: boolean; errorClass?: string }
): void {
  if (!span) return;
  applyOutcome(span, attrs.success, attrs.errorClass);
  span.end();
}

/** Starts a span for one LLM provider call (see ai-client.ts `sendChat`/
 * `sendChatStream`). `model` is the configured model identifier, not
 * request/response content. */
export function startLlmCallSpan(
  parent: TelemetrySpan,
  attrs: { model: string; streaming: boolean }
): TelemetrySpan {
  if (!tracer) return null;
  return tracer.startSpan(
    "gen_ai.chat",
    {
      kind: SpanKind.CLIENT,
      attributes: {
        [ATTR_GEN_AI_OPERATION_NAME]: "chat",
        [ATTR_GEN_AI_REQUEST_MODEL]: attrs.model,
        "gen_ai.request.streaming": attrs.streaming,
      },
    },
    childContext(parent)
  );
}

export function endLlmCallSpan(
  span: TelemetrySpan,
  attrs: {
    success: boolean;
    inputTokens?: number;
    outputTokens?: number;
    errorClass?: string;
  }
): void {
  if (!span) return;
  if (attrs.inputTokens !== undefined) {
    span.setAttribute(ATTR_GEN_AI_USAGE_INPUT_TOKENS, attrs.inputTokens);
  }
  if (attrs.outputTokens !== undefined) {
    span.setAttribute(ATTR_GEN_AI_USAGE_OUTPUT_TOKENS, attrs.outputTokens);
  }
  applyOutcome(span, attrs.success, attrs.errorClass);
  span.end();
}
