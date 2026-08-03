# Error codes

When the add-in can't complete something, it shows a short explanation and, in brackets, a code
like `(NETWORK_UNREACHABLE)`. This page is what those codes mean.

The codes are stable identifiers — safe to quote in a bug report or search for here. They carry no
information about the content of your mailbox: the message shown to you is always written by the
add-in, never a raw error from a server or the model (CLAUDE.md A3/B3).

> Adding a code to `src/taskpane/error-codes.ts` without adding a row here fails
> `tests/error-codes.test.ts`, and vice versa. Keep the two in step.

## Codes

| Code | What happened | What to do |
|---|---|---|
| `NO_API_KEY` | No API key is set, and the endpoint isn't a local (loopback) address that would work without one. | Open **Settings → AI Model** and enter an API key. A local model server (Ollama, LM Studio) needs no key — check the Base URL is `http://localhost:…` if you meant to use one. |
| `NETWORK_UNREACHABLE` | The request never reached the provider at all — the connection was refused, DNS failed, CORS rejected it, or the browser blocked it. | Check the Base URL and your network. **If the add-in is hosted and the Base URL points at your own machine, this will always fail**: browsers block a public site from reaching your loopback, and no setting in the add-in can change that. Use an HTTPS-reachable endpoint, or run the add-in locally. See [deployment.md](deployment.md). |
| `PROVIDER_HTTP_ERROR` | The provider answered with an HTTP error status. | The bracketed status tells you which. `401`/`403` → the API key. `404` → the Base URL (it should end in `/v1`, with no trailing slash) or a model name the server doesn't have. `429` → rate limited, wait and retry. |
| `PROVIDER_EMPTY_RESPONSE` | The provider returned success but no message. | Usually a provider-side hiccup — retry. If it persists, the endpoint may not be OpenAI-compatible in the way the add-in expects. |
| `PROVIDER_NOT_STREAMABLE` | The response had no readable body to stream. | Usually a proxy or gateway buffering the response. Retry; if it persists, check anything sitting between the add-in and the provider. |
| `INSIGHT_INVALID_JSON` | Email analysis asks the model to reply with a JSON object, and it replied with something else. | Retry — this is often transient. If it keeps happening, switch to a larger or instruction-tuned model; small models frequently ignore format instructions. |
| `NEEDS_CONSENT` | A Microsoft Graph permission hasn't been consented to yet. | Use the **Grant permission** button shown with the message. If it fails, your tenant may require an administrator to consent — see the admin-consent step in [deployment.md](deployment.md). |

## Codes and telemetry

If telemetry is enabled (it is **off by default**, ADR-006), the same code is recorded as the
`errorClass` attribute on the failing span. So a code from a screenshot and a spike on a dashboard
refer to the same thing, without any email or AI content being involved in either.

## No code shown?

If the message reads "Couldn't analyze this email." with no code, the failure wasn't one the
add-in recognizes — an internal bug rather than a configuration or provider problem. Its details
are deliberately kept out of the UI. To capture them, open the task pane's developer console, run:

```js
localStorage.aiAssistantDebug = "1"
```

then retry the action and include the `[ai-assistant:…]` output in your report.
