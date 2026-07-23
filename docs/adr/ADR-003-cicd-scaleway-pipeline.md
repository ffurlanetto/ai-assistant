# ADR-003: GitHub Actions CI/CD to Scaleway (Container Registry + Serverless Containers)

**Date:** 2026-07-07
**Status:** Accepted (amended 2026-07-22)
**Deciders:** ffurlanetto
**Component(s):** `.github/workflows/quality-gate.yml`, `docker.yml`,
`deploy-scaleway.yml`, `release.yml`, `docs/deployment-scaleway.md`

---

## Amendment (2026-07-22)

Two points of the original Decision/Rationale below were deliberately reversed, to align this
project's CI/CD structure with the sibling `ffurlanetto/hydra` project's already-established
pattern:

- **Registry**: `docker-publish.yml` (renamed `docker.yml`) now builds **once, multi-arch
  (linux/amd64 + linux/arm64), to GHCR** instead of building directly into Scaleway Container
  Registry. `deploy-scaleway.yml` retags/re-pushes that already-built GHCR image into Scaleway —
  no second build. This also removes the Scaleway-credentials-not-configured graceful-skip logic
  from the build workflow entirely, since GHCR push only needs the built-in `GITHUB_TOKEN`.
- **Deploy trigger**: `deploy-scaleway.yml` now triggers via **`workflow_run`** (watching
  `docker.yml`'s completion) instead of being invoked directly via `workflow_call`. This is an
  explicit, deliberate reversal of this ADR's original Rationale (below), which argued
  `workflow_call` avoids "the ambiguity of parsing `workflow_run.head_branch`." That ambiguity is
  real but manageable — `head_branch` reliably reports the tag name for a tag-triggered run — and
  matching `hydra`'s pattern was judged more valuable than avoiding it.
- Deploy is still gated to version tags only (`startsWith(head_branch, 'v')` in the `if:`
  condition) — the "deploy only on tags, not every `main` push" principle from the original
  Rationale is **unchanged**, unlike `hydra`'s own `deploy-scaleway.yml`, which deploys on every
  successful `main` build. That's a deliberate divergence *from* hydra, kept to preserve this
  project's existing manual-release-gesture semantics (see `production` environment, below).
- The "Risks & known gaps" bullet about the unverified `scw container container update|deploy`
  commands is resolved: `deploy-scaleway.yml` now uses a single `update` call (confirmed via
  `hydra`'s own working deploy workflow to trigger a redeploy on its own, no separate `deploy`
  call), plus a readiness poll and a job-summary URL report that didn't exist before.

The rest of this ADR's Decision/Rationale/Alternatives reflects the original 2026-07-07 design and
is left as-is for historical accuracy.

---

## Context

`quality-gate.yml` already gates every PR/push to `main` on tests/lint/typecheck/build. We now need
the rest of the pipeline: publish the Docker image (ADR-002) to a registry, deploy it, and produce
a distributable release artifact — without ever storing Scaleway credentials in the repository.

Target platform: **Scaleway Serverless Containers** (chosen over Kubernetes Kapsule or a
standing Container Instance — scale-to-zero and automatic HTTPS fit a low/bursty-traffic static
add-in better than operating a cluster or paying for an always-on instance).

## Decision

1. **`quality-gate.yml`** gains two steps: `gitleaks/gitleaks-action@v2` (secret scan, using the
   repo's `.gitleaks.toml` allowlist for the one known-public Entra client ID) and
   `npm audit --audit-level=critical` (blocks only on a *critical* advisory — the existing
   high/moderate findings are dev-tooling-only and documented as accepted debt in CLAUDE.md A5).
2. **`docker-publish.yml`**: on every push to `main` (tagged `edge` in the registry) and every
   `vX.Y.Z` tag, builds the image and pushes it to Scaleway Container Registry
   (`docker/login-action` with `username: nologin` / `password: ${{ secrets.SCW_SECRET_KEY }}`,
   Scaleway's documented registry-auth convention).
3. **`deploy-scaleway.yml`** is a **reusable workflow** (`workflow_call`), invoked by
   `docker-publish.yml` only when the ref is a tag (`startsWith(github.ref, 'refs/tags/v')`) —
   never on a plain `main` push. It's also independently `workflow_dispatch`-able to redeploy an
   already-published tag (rollback, or retry a failed rollout) without rebuilding. Gated by a
   `production` GitHub Environment so required-reviewer approval can be turned on without code
   changes (Settings → Environments).
4. **`release.yml`**: on every `vX.Y.Z` tag, runs the test suite, builds `dist/`, and publishes it
   as a GitHub Release artifact — for anyone consuming the static bundle directly, independent of
   the Docker path.
5. All Scaleway credentials (`SCW_ACCESS_KEY`, `SCW_SECRET_KEY`, `SCW_DEFAULT_PROJECT_ID`,
   `SCW_DEFAULT_REGION`, `SCW_CONTAINER_REGISTRY_ENDPOINT`, `SCW_CONTAINER_ID`) live only as GitHub
   Actions repository secrets — provisioned manually (docs/deployment-scaleway.md), never
   generated or stored by these workflows.
6. Every workflow keeps `permissions:` to the minimum the job needs (`contents: read` by default;
   `contents: write` only on the `release` job, to create the Release) and never interpolates
   `${{ github.event.* }}` directly inside a `run:` block (see the safety banner already in
   `quality-gate.yml`) — user-controlled ref names go through `env:`/`$GITHUB_REF_NAME` instead.

## Rationale

- **Reusable workflow (`workflow_call`)** over a separate `workflow_run`-triggered file: avoids the
  ambiguity of parsing `workflow_run.head_branch` for a tag push, and guarantees the deploy only
  ever runs against the image that was *just* pushed by the same run — no race condition between
  "image pushed" and "deploy triggered."
- **Environment protection** (`production`) is the built-in GitHub mechanism for a manual approval
  gate — no custom approval bot/step needed.
- **`edge` on every `main` push, deploy only on tags**: keeps "always have a fresh image to poke at
  manually" separate from "what's actually live," matching the semantic-versioning release flow
  already implied by `manifest.json`'s `version` field (docs/deployment.md).

## Risks & known gaps

- The exact `scw container container update|deploy` CLI subcommands in `deploy-scaleway.yml` were
  authored from documented Scaleway CLI conventions **without live access to verify them** against
  the pinned CLI version in this sandbox (Scaleway's API/CLI is blocked by this environment's
  egress policy, same as Docker Hub — see ADR-002's validation note). This is called out explicitly
  in `docs/deployment-scaleway.md` — verify against `scw container container --help` before the
  first real run.
- Deploying to Scaleway requires the one-time manual setup in
  `docs/deployment-scaleway.md` (project, registry namespace, container, IAM key) — not automated
  by these workflows by design (provisioning cloud resources from CI on first use is out of scope
  and a bigger blast-radius decision than this ADR covers).

## Alternatives considered

- **Terraform/Pulumi-provisioned Scaleway resources from CI** — rejected for now: adds a second
  tool and state-management surface for a single container + registry; revisit if the deployment
  topology grows (multiple environments, more Scaleway resources).
- **Single combined workflow file** instead of `docker-publish.yml` + `deploy-scaleway.yml` — the
  plan approved by the user called for build/test/package/docker/deploy as distinguishable stages;
  splitting them also lets `deploy-scaleway.yml` be re-run independently (rollback) without
  rebuilding.
