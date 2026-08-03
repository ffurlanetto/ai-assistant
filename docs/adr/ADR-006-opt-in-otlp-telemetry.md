# ADR-006: Opt-in OTLP telemetry to a user/org-configured, self-hosted-by-default endpoint

**Date:** 2026-07-23
**Status:** Accepted
**Deciders:** ffurlanetto
**Component(s):** new `src/taskpane/telemetry.ts`, `config.ts`, `settings.ts`, `policy.ts`, `agent-loop.ts`, `ai-client.ts`, `index.tsx`/`App.tsx`, `SettingsPanel.tsx`, `public/config.json.example`

---

## Context

CLAUDE.md A8 requires OpenTelemetry-based tracing, metrics, and structured logging. This add-in is client-only (B2: "Backend: N/A — no server"), so the literal wording of A8 — HTTP entry points to instrument, a Prometheus `/metrics` endpoint to scrape — doesn't map onto a browser-only application: there is no server process to expose a pull surface, and this project isn't adding one.

The organization wants operational visibility into the agent loop (tool calls, LLM latency, token usage, error rates) without giving up data control: no automatic collection, no third-party SaaS chosen on their behalf, self-hosted by default.

An initial design considered routing browser-pushed telemetry through a new relay component (an OTel Collector we would host), needed to hide a shared ingestion secret from the shipped bundle. That reasoning doesn't hold once the endpoint and credential are treated as **user/org-configured settings** rather than a project-wide embedded secret — this project already has exactly that pattern for the AI provider itself (`baseUrl`/`apiKey`/`model` in `settings.ts`, overridable via `config.json` in `policy.ts`), including its own documented caveat that an org-imposed `config.json` value is a "deployment convenience, not a protected secret." Reusing that same mechanism for telemetry avoids introducing this project's first backend-side component.

## Decision

1. Add `src/taskpane/telemetry.ts`, a boundary module wrapping the OpenTelemetry Web SDK (`WebTracerProvider` + `BatchSpanProcessor` + `OTLPTraceExporter`), pushing spans directly from the browser to a **user/org-configured OTLP/HTTP endpoint** — no vendor hardcoded. Self-hosted Langfuse is the intended default target (its OTLP endpoint accepts `Authorization: Basic base64(publicKey:secretKey)`), but any OTLP-compatible backend that authenticates via a single `Authorization` header value works identically.
2. Add three settings, following the exact `baseUrl`/`apiKey`/`model` pattern: `telemetryEnabled: boolean` (default `false`), `telemetryEndpoint: string` (default `""`), `telemetryToken: string` (default `""`, sent verbatim as the `Authorization` header). All three are stored in `roamingSettings` (`settings.ts`) and imposable/lockable/hideable via `config.json` (`policy.ts`), exactly like the AI provider fields.
3. Telemetry defaults to **off**. Nothing is exported until a user enables it in Settings or an org imposes `telemetryEnabled: true` via `config.json`.
4. Instrument `agent-loop.ts` (one span per turn, one child span per tool call) and `ai-client.ts` (`gen_ai.*`-style attributes on each `sendChat`/`sendChatStream` call: model, token usage, duration, error class). Span-creation helpers in `telemetry.ts` accept only structural, typed fields — tool name, duration, token counts, model name, HTTP status/error class — never a parameter shape that could carry free text, so email/prompt/completion content cannot reach a span by construction.
5. SDK initialization is deferred (dynamic `import()` after first paint), gated by the resolved effective settings, to protect the ≤500ms task-pane load target (B3).
6. No Prometheus. There is no `/metrics` pull surface in this design, and none is planned — OTLP-exported trace data, viewed in whatever backend the org points at (Langfuse's own dashboards compute latency percentiles, error rate, and volume from traces), is the sole telemetry channel.

## Rationale

- Reusing the existing `config.json`/`OrgPolicy`/`roamingSettings` channel avoids a second configuration mechanism and a new backend component — consistent with how this project already treats the AI provider endpoint.
- Opt-in by default and a fully user/org-configured endpoint directly satisfy the stated data-control requirement: nothing is collected, and nothing is sent anywhere the organization didn't choose.
- A relay component was rejected (see Alternatives) because, once the credential is user-supplied rather than embedded in the shipped bundle, it solves a problem that no longer exists — it would only add operational surface (a container to run, a second deploy pipeline) for no additional safety.
- An attribute allowlist enforced by type signature (rather than a redaction pass over free text) is a stronger guarantee: there is no string field for email content to hide inside, so there is nothing for a redaction filter to miss.
- Treating A8's Prometheus wording as inapplicable rather than working around it with a parallel metrics pipeline avoids adding infrastructure whose only purpose would be nominal compliance with a requirement written for a server-backed architecture this project doesn't have.

## Consequences

### Positive
- Zero new backend components; B2's "no server" premise is unchanged.
- Full data control: self-hosted by default, opt-in, endpoint/token entirely configurable, no vendor hardcoded.
- Span attributes are structurally incapable of carrying email/AI content — enforced by the module's type signatures, not by a best-effort scrub.
- Reuses well-tested, already-shipped configuration plumbing (`settings.ts`/`policy.ts`) rather than inventing new plumbing.

### Negative / Trade-offs
- Direct browser→endpoint push requires the target OTLP endpoint to have CORS enabled for the add-in's origin (including the `Authorization` header on preflight) — an operational prerequisite on the endpoint side, outside this repo's control, though this is the same requirement class already accepted for the user-configured AI provider endpoint.
- An org that imposes `telemetryToken` via `config.json` exposes that token to anyone who can load the task pane — the same already-accepted exposure class as an org-imposed `apiKey` today. Organizations that want a private token should let each user configure their own instead.
- v1 supports only a single `Authorization` header; an OTLP-compatible backend that requires a different header name isn't supported without a code change.
- No literal Prometheus/pull-metrics surface exists; an operator who specifically needs a `/metrics` scrape target (e.g. for an existing Grafana/Prometheus stack) isn't served by this design as-is.

### Neutral
- No new Graph scope or manifest permission is required.
- Bundle size grows with the OTel Web SDK; deferred initialization and omitting `context-zone`/zone.js limit but don't eliminate the cost, and it stacks on top of the already-accepted A10 bundle-size exception.

## Alternatives considered

### OTel Collector relay, holding Langfuse credentials server-side
- Description: browser pushes unauthenticated OTLP to a collector this project hosts and deploys (new Docker image, new CI/CD workflow, new Scaleway Serverless Container); the collector injects the real Langfuse credential before forwarding.
- Rejected because: it was designed to solve "a shared secret can't live in the shipped bundle" — a non-issue once the credential is user/org-supplied configuration instead of an embedded project secret. It would add a new backend component, a new deploy pipeline, and new operational burden for no remaining safety benefit.

### Langfuse Cloud
- Description: use Langfuse's managed SaaS instead of self-hosting.
- Rejected because: the organization explicitly requires data control — self-hosted is the stated requirement, not a preference.

### A parallel Prometheus/OTel-Collector metrics pipeline alongside Langfuse
- Description: run a second, generic OTel Collector exposing a `/metrics` scrape endpoint (e.g. to Grafana/Prometheus) in addition to the Langfuse-bound trace export, to satisfy A8's literal wording.
- Rejected because: this project has no backend to scrape from and isn't adding one; the organization's ask was full reliance on Langfuse/OTLP, not a dual-track observability stack. Latency/error-rate/volume are available through Langfuse's own trace-derived views instead.

## Implementation

- [ ] `config.ts` — `DEFAULT_TELEMETRY_ENDPOINT = ""`
- [ ] `settings.ts` — `telemetryEnabled` (default `false`), `telemetryEndpoint`, `telemetryToken`; load/save
- [ ] `policy.ts` — `telemetryEnabled`, `telemetryEndpoint`, `telemetryToken` on `PolicyField`/`OrgPolicy`, wired into `applyPolicy`/`isPolicyActive`
- [ ] `src/taskpane/telemetry.ts` — SDK setup, typed span helpers, no-op when disabled/unconfigured
- [ ] `agent-loop.ts` — span per turn, span per tool call
- [ ] `ai-client.ts` — `gen_ai.*`-style span attributes per `sendChat`/`sendChatStream` call
- [ ] `index.tsx`/`App.tsx` — deferred SDK init gated by resolved settings
- [ ] `SettingsPanel.tsx` — Advanced tab: enabled toggle, endpoint field, masked token field, respecting policy lock/hide
- [ ] `public/config.json.example` — document the new optional fields
- [ ] Unit tests (`telemetry.test.ts` + extensions to `settings.test.ts`, `policy.test.ts`, `agent-loop.test.ts`, `ai-client.test.ts`, `SettingsPanel.test.tsx`), ≥80% coverage on the new boundary module

## Implementation note (2026-08-03)

`telemetry.ts` was later split into a facade + implementation pair, without changing this
decision or the privacy contract above:

- `telemetry.ts` — the public API described here (typed span helpers, no-op when disabled).
  Holds **no `@opentelemetry/*` runtime import**; the `Span` type is `import type` only.
- `telemetry-otel.ts` — the SDK setup, loaded via dynamic `import()` from `initTelemetry()`, and
  only when telemetry is actually enabled.

Reason: opt-in-and-off-by-default telemetry must not cost anything in the default case, and the
SDK is ~52 KiB of the task pane bundle. The original single-module form was statically imported by
`ai-client.ts` and `agent-loop.ts`, so the SDK shipped in the initial chunk for every user whether
or not they had enabled telemetry. The facade makes "off" mean "not downloaded".

Consequence: `initTelemetry()` is now `async`. Spans requested before it resolves are `null` and
are dropped — acceptable for opt-in telemetry, and preferable to blocking first render.

## References

- Related ADR: [ADR-005](ADR-005-ai-egress-sensitivity-classification.md) (established the `config.json`/`OrgPolicy` imposed-field pattern this decision reuses)
- [OpenTelemetry GenAI semantic conventions](https://opentelemetry.io/docs/specs/semconv/gen-ai/) — attribute naming reference for `ai-client.ts` instrumentation
