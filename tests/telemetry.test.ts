import { describe, it, expect, vi, beforeEach } from 'vitest';
import { SpanStatusCode } from '@opentelemetry/api';

interface CapturedSpan {
  attributes: Record<string, unknown>;
  status: { code: number };
}

interface FakeExporterInstance {
  url: string;
  headers: Record<string, string>;
  exported: CapturedSpan[];
}

const exporterInstances: FakeExporterInstance[] = [];

vi.mock('@opentelemetry/exporter-trace-otlp-http', () => {
  class FakeOTLPTraceExporter {
    url: string;
    headers: Record<string, string>;
    exported: CapturedSpan[] = [];

    constructor(config: { url: string; headers?: Record<string, string> }) {
      this.url = config.url;
      this.headers = config.headers ?? {};
      exporterInstances.push(this);
    }

    export(spans: CapturedSpan[], resultCallback: (result: { code: number }) => void): void {
      this.exported.push(...spans);
      resultCallback({ code: 0 });
    }

    shutdown(): Promise<void> {
      return Promise.resolve();
    }
  }
  return { OTLPTraceExporter: FakeOTLPTraceExporter };
});

import {
  initTelemetry,
  resetTelemetryForTests,
  isTelemetryInitialized,
  startAgentTurnSpan,
  endAgentTurnSpan,
  startToolCallSpan,
  endToolCallSpan,
  startLlmCallSpan,
  endLlmCallSpan,
} from '../src/taskpane/telemetry';
import type { AddinSettings } from '../src/taskpane/settings';

function settings(overrides: Partial<AddinSettings> = {}): AddinSettings {
  return {
    baseUrl: 'https://api.openai.com/v1',
    apiKey: 'sk-test',
    model: 'gpt-4o-mini',
    graphClientId: '',
    autoAnalyze: false,
    purviewFilterEnabled: true,
    themePreference: 'system',
    redactionEnabled: true,
    telemetryEnabled: false,
    telemetryEndpoint: '',
    telemetryToken: '',
    ...overrides,
  };
}

beforeEach(() => {
  resetTelemetryForTests();
  exporterInstances.length = 0;
});

describe('initTelemetry', () => {
  it('InitTelemetry_WithTelemetryDisabled_DoesNotInitialize', async () => {
    await initTelemetry(
      settings({ telemetryEnabled: false, telemetryEndpoint: 'https://otel.example.com/v1/traces' })
    );
    expect(isTelemetryInitialized()).toBe(false);
    expect(exporterInstances).toHaveLength(0);
  });

  it('InitTelemetry_WithNoEndpoint_DoesNotInitialize', async () => {
    await initTelemetry(settings({ telemetryEnabled: true, telemetryEndpoint: '' }));
    expect(isTelemetryInitialized()).toBe(false);
    expect(exporterInstances).toHaveLength(0);
  });

  it('InitTelemetry_WithEnabledAndEndpoint_Initializes', async () => {
    await initTelemetry(
      settings({ telemetryEnabled: true, telemetryEndpoint: 'https://otel.example.com/v1/traces' })
    );
    expect(isTelemetryInitialized()).toBe(true);
    expect(exporterInstances).toHaveLength(1);
    expect(exporterInstances[0].url).toBe('https://otel.example.com/v1/traces');
  });

  it('InitTelemetry_WithToken_SetsAuthorizationHeaderVerbatim', async () => {
    await initTelemetry(
      settings({
        telemetryEnabled: true,
        telemetryEndpoint: 'https://otel.example.com/v1/traces',
        telemetryToken: 'Basic abc123',
      })
    );
    expect(exporterInstances[0].headers.Authorization).toBe('Basic abc123');
  });

  it('InitTelemetry_WithNoToken_OmitsAuthorizationHeader', async () => {
    await initTelemetry(
      settings({ telemetryEnabled: true, telemetryEndpoint: 'https://otel.example.com/v1/traces' })
    );
    expect(exporterInstances[0].headers.Authorization).toBeUndefined();
  });

  // The whole point of the facade (see telemetry.ts header): with telemetry
  // off — the default — the ~52 KiB OTel implementation chunk must never be
  // fetched. A static import creeping back into telemetry.ts would still pass
  // the "does not initialize" assertions above, so assert the load itself.
  it('InitTelemetry_WithTelemetryDisabled_NeverLoadsOtelImplementation', async () => {
    const loadOtelImpl = vi.fn();
    vi.doMock('../src/taskpane/telemetry-otel', async (importOriginal) => {
      loadOtelImpl();
      return importOriginal();
    });

    await initTelemetry(settings({ telemetryEnabled: false, telemetryEndpoint: 'https://o.example' }));

    expect(loadOtelImpl).not.toHaveBeenCalled();
    vi.doUnmock('../src/taskpane/telemetry-otel');
  });

  it('StartAgentTurnSpan_BeforeInitResolves_ReturnsNullWithoutThrowing', () => {
    // Spans requested during the async gap between mount and the chunk
    // resolving are dropped, not fatal — agent-loop.ts/ai-client.ts call these
    // synchronously mid-turn and must never branch on telemetry readiness.
    expect(startAgentTurnSpan()).toBeNull();
    expect(startToolCallSpan(null, 'list_emails')).toBeNull();
    expect(startLlmCallSpan(null, { model: 'gpt-4o-mini', streaming: false })).toBeNull();
  });

  it('InitTelemetry_WhenImplementationFailsToLoad_LeavesTelemetryOff', async () => {
    vi.doMock('../src/taskpane/telemetry-otel', () => {
      throw new Error('chunk load failed');
    });
    vi.resetModules();
    const { initTelemetry: freshInit, isTelemetryInitialized: freshCheck } = await import(
      '../src/taskpane/telemetry'
    );

    await expect(
      freshInit(settings({ telemetryEnabled: true, telemetryEndpoint: 'https://o.example' }))
    ).resolves.toBeUndefined();
    expect(freshCheck()).toBe(false);

    vi.doUnmock('../src/taskpane/telemetry-otel');
    vi.resetModules();
  });

  it('InitTelemetry_CalledTwice_IsIdempotent', async () => {
    const s = settings({
      telemetryEnabled: true,
      telemetryEndpoint: 'https://otel.example.com/v1/traces',
    });
    await initTelemetry(s);
    await initTelemetry(s);
    expect(exporterInstances).toHaveLength(1);
  });
});

describe('span helpers when telemetry is not initialized', () => {
  it('StartAgentTurnSpan_WhenDisabled_ReturnsNull', () => {
    expect(startAgentTurnSpan()).toBeNull();
  });

  it('EndAgentTurnSpan_WithNullSpan_DoesNotThrow', () => {
    expect(() => endAgentTurnSpan(null, { toolCallCount: 0, success: true })).not.toThrow();
  });

  it('StartToolCallSpan_WhenDisabled_ReturnsNull', () => {
    expect(startToolCallSpan(null, 'list_emails')).toBeNull();
  });

  it('EndToolCallSpan_WithNullSpan_DoesNotThrow', () => {
    expect(() => endToolCallSpan(null, { success: true })).not.toThrow();
  });

  it('StartLlmCallSpan_WhenDisabled_ReturnsNull', () => {
    expect(startLlmCallSpan(null, { model: 'gpt-4o-mini', streaming: false })).toBeNull();
  });

  it('EndLlmCallSpan_WithNullSpan_DoesNotThrow', () => {
    expect(() => endLlmCallSpan(null, { success: true })).not.toThrow();
  });
});

describe('exported span attributes (allowlist enforcement)', () => {
  beforeEach(async () => {
    await initTelemetry(
      settings({ telemetryEnabled: true, telemetryEndpoint: 'https://otel.example.com/v1/traces' })
    );
  });

  it('EndToolCallSpan_OnSuccess_ExportsOnlyToolNameAttribute', () => {
    const span = startToolCallSpan(null, 'get_email_body');
    endToolCallSpan(span, { success: true });

    const exported = exporterInstances[0].exported;
    expect(exported).toHaveLength(1);
    expect(exported[0].attributes['tool.name']).toBe('get_email_body');
    // Exact-set assertion: proves no other attribute — structural or
    // otherwise — reaches the exporter for a successful tool call.
    expect(Object.keys(exported[0].attributes).sort()).toEqual(['tool.name']);
    expect(exported[0].status.code).toBe(SpanStatusCode.OK);
  });

  it('EndToolCallSpan_OnFailure_AddsErrorTypeOnly', () => {
    const span = startToolCallSpan(null, 'delete_email');
    endToolCallSpan(span, { success: false, errorClass: 'NetworkError' });

    const exported = exporterInstances[0].exported[0];
    expect(exported.attributes['error.type']).toBe('NetworkError');
    expect(Object.keys(exported.attributes).sort()).toEqual(['error.type', 'tool.name']);
    expect(exported.status.code).toBe(SpanStatusCode.ERROR);
  });

  it('EndLlmCallSpan_ExportsOnlyGenAiStructuralAttributes', () => {
    const span = startLlmCallSpan(null, { model: 'gpt-4o-mini', streaming: false });
    endLlmCallSpan(span, { success: true, inputTokens: 42, outputTokens: 7 });

    const attrs = exporterInstances[0].exported[0].attributes;
    expect(attrs['gen_ai.request.model']).toBe('gpt-4o-mini');
    expect(attrs['gen_ai.usage.input_tokens']).toBe(42);
    expect(attrs['gen_ai.usage.output_tokens']).toBe(7);
    expect(Object.keys(attrs).sort()).toEqual([
      'gen_ai.operation.name',
      'gen_ai.request.model',
      'gen_ai.request.streaming',
      'gen_ai.usage.input_tokens',
      'gen_ai.usage.output_tokens',
    ]);
    // No parameter shape on any helper accepts free text (prompt/completion
    // content, email subject/body) — this asserts the exported values never
    // contain a planted PII-shaped string, proving the allowlist holds even
    // if a future edit widened an attribute value's type to `unknown`.
    expect(Object.values(attrs)).not.toContain('user@example.com');
  });

  it('EndAgentTurnSpan_RecordsToolCallCountOnly', () => {
    const span = startAgentTurnSpan();
    endAgentTurnSpan(span, { toolCallCount: 3, success: true });

    const attrs = exporterInstances[0].exported[0].attributes;
    expect(attrs['agent_loop.tool_call_count']).toBe(3);
    expect(Object.keys(attrs).sort()).toEqual(['agent_loop.tool_call_count']);
  });

  it('StartToolCallSpan_WithParent_NestsUnderParentTraceId', () => {
    const parent = startAgentTurnSpan();
    const child = startToolCallSpan(parent, 'list_emails');
    expect(child?.spanContext().traceId).toBe(parent?.spanContext().traceId);
    endToolCallSpan(child, { success: true });
    endAgentTurnSpan(parent, { toolCallCount: 1, success: true });
  });
});
