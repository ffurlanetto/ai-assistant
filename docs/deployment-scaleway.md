# Deploying via Docker to Scaleway Serverless Containers

This complements [`docs/deployment.md`](deployment.md) (generic HTTPS static
hosting) with the Docker/Scaleway-specific path: `Dockerfile` → GitHub
Container Registry (GHCR) → retagged into Scaleway Container Registry →
Scaleway Serverless Containers, wired through `.github/workflows/docker.yml`,
`deploy-scaleway.yml`, and `release.yml`.

The image is built **once**, to GHCR, on every push to `main` and every
`vX.Y.Z` tag; the Scaleway path only re-tags and re-pushes that already-built
image (no second build) when an actual release tag lands. This mirrors the
same pattern used by the sibling `hydra` project.

> The add-in is a static SPA (no backend). The container is `nginx` serving
> the webpack `dist/` output — see the `Dockerfile` and
> `docker/nginx.conf.template`. TLS termination happens at Scaleway's edge,
> not in the container.

---

## One-time manual setup (not automated by CI)

These are provisioned once, outside of GitHub Actions:

1. **Scaleway project** — an existing project ID (`SCW_DEFAULT_PROJECT_ID`).
2. **Container Registry namespace** (region `fr-par` or your choice) —
   gives you the registry endpoint, e.g. `rg.fr-par.scw.cloud/ai-assistant`.
3. **Serverless Containers namespace + container** — create a container
   pointing at any placeholder image initially (the first real image is
   pushed by CI); note its **Container ID**.
4. **IAM API key** (access key + secret key) scoped at minimum to:
   `ContainerRegistryFullAccess` (push images) and
   `FunctionsAndContainersFullAccess` (or narrower, container-only, if your
   Scaleway IAM setup supports it) — least privilege (CLAUDE.md A5).

## Required GitHub repository secrets

Settings → Secrets and variables → Actions → New repository secret:

| Secret | Example value | Used by |
|---|---|---|
| `SCW_ACCESS_KEY` | `SCWXXXXXXXXXXXXXXXXX` | `deploy-scaleway.yml` |
| `SCW_SECRET_KEY` | (UUID) | `deploy-scaleway.yml` (registry login + CLI auth) |
| `SCW_DEFAULT_PROJECT_ID` | (UUID) | `deploy-scaleway.yml` |
| `SCW_DEFAULT_REGION` | `fr-par` | `deploy-scaleway.yml` |
| `SCW_CONTAINER_REGISTRY_ENDPOINT` | `rg.fr-par.scw.cloud/ai-assistant` | `deploy-scaleway.yml` |
| `SCW_CONTAINER_ID` | (UUID) | `deploy-scaleway.yml` |

None of these are read by application code or baked into the image — they
exist only in the GitHub Actions runner environment for the duration of a
workflow run. `docker.yml` needs none of them — it only pushes to GHCR,
authenticated with the built-in `GITHUB_TOKEN` (make sure the repository's
Settings → Actions → General → Workflow permissions allows packages to be
written, or explicitly grant `packages: write`, which this workflow already
requests). The Scaleway secrets above are only exercised once
`deploy-scaleway.yml` actually runs — i.e. once a `vX.Y.Z` tag is pushed, or
the workflow is dispatched manually.

## What each workflow does

- **`docker.yml`** — on every push to `main`, every `vX.Y.Z` tag, or a
  manual dispatch: builds the image from `Dockerfile` for `linux/amd64` and
  `linux/arm64`, and pushes it to **GHCR** (`ghcr.io/ffurlanetto/ai-assistant`)
  tagged by branch name, semver, and short SHA. Never touches Scaleway.
- **`deploy-scaleway.yml`** — triggered by `workflow_run` once `docker.yml`
  finishes, but only actually deploys when the triggering run's source was a
  version tag (`v*`) — a plain push to `main` builds and publishes to GHCR
  but does **not** trigger a Scaleway rollout. Pulls the matching image from
  GHCR, retags and pushes it into the Scaleway Container Registry (no
  rebuild), then points the Serverless Container at it and polls until it
  reports `ready`. Gated by the `production` GitHub Environment — add
  required reviewers there (Settings → Environments → production) if you
  want a manual approval step before every production rollout. Can also be
  run manually (`workflow_dispatch`) to redeploy an already-published GHCR
  tag without rebuilding.
- **`release.yml`** — on every `vX.Y.Z` tag: runs the test suite, builds
  `dist/`, packages it as a tarball, and publishes a GitHub Release with
  that artifact attached (for anyone who wants the static bundle without
  Docker).

This structure mirrors the sibling `hydra` project's CI/CD (build once to
GHCR, retag into Scaleway, `workflow_run`-triggered deploy) — see that
repo's `.github/workflows/docker.yml` / `deploy-scaleway.yml` for reference
if either workflow here needs further changes.

## First real run

`deploy-scaleway.yml`'s `scw container container update ... image=...`
command (Scaleway CLI, installed via the official `get.sh` script) is a
single call — `update` alone triggers a redeploy, no separate `deploy` call
needed. This matches a confirmed-working pattern from the `hydra` project's
own deploy workflow, unlike an earlier version of this file which called an
unverified second command. Still worth a first live test end-to-end
(`gh workflow run deploy-scaleway.yml -f image_tag=<a-real-ghcr-tag>`) before
relying on it for an actual release, since it hasn't been exercised against
a real Scaleway container from this repo yet.

## Local Docker testing

```bash
docker build -t ai-assistant:local .
docker run --rm -p 8080:8080 ai-assistant:local
curl http://localhost:8080/health/live
curl http://localhost:8080/taskpane.html
```

To apply an organization policy (`config.json`, see `docs/deployment.md`)
without rebuilding the image, mount it over the built-in placeholder:

```bash
docker run --rm -p 8080:8080 \
  -v "$(pwd)/config.json:/usr/share/nginx/html/config.json:ro" \
  ai-assistant:local
```

## Rollback

Redeploy a previous tag without rebuilding:

```bash
gh workflow run deploy-scaleway.yml -f image_tag=v1.2.2
```

(or trigger it manually from the Actions tab with the previous tag as input).

## Production domain

Scaleway assigns the container a `*.functions.fnc.fr-par.scw.cloud`-style
HTTPS URL by default; you can attach a custom domain in the container's
Scaleway console settings. Whichever domain you land on, remember to also
update (per `docs/deployment.md`, Step 3): `manifest.json`'s
`sourceLocation`/icon URLs and `validDomains`, `webpack.config.js`'s
`urlProd`, and the Entra app's SPA redirect URIs — none of that is
automated by these workflows.
