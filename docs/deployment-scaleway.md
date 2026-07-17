# Deploying via Docker to Scaleway Serverless Containers

This complements [`docs/deployment.md`](deployment.md) (generic HTTPS static
hosting) with the Docker/Scaleway-specific path: `Dockerfile` → Scaleway
Container Registry → Scaleway Serverless Containers, wired through
`.github/workflows/docker-publish.yml`, `deploy-scaleway.yml`, and
`release.yml`.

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
| `SCW_SECRET_KEY` | (UUID) | `docker-publish.yml` (registry login), `deploy-scaleway.yml` |
| `SCW_DEFAULT_PROJECT_ID` | (UUID) | `deploy-scaleway.yml` |
| `SCW_DEFAULT_REGION` | `fr-par` | `deploy-scaleway.yml` |
| `SCW_CONTAINER_REGISTRY_ENDPOINT` | `rg.fr-par.scw.cloud/ai-assistant` | `docker-publish.yml`, `deploy-scaleway.yml` |
| `SCW_CONTAINER_ID` | (UUID) | `deploy-scaleway.yml` |

None of these are read by application code or baked into the image — they
exist only in the GitHub Actions runner environment for the duration of a
workflow run.

**Before these secrets are provisioned**, `docker-publish.yml`'s login/build/push
steps skip cleanly (with a `::warning::` annotation pointing back here)
instead of failing — a bare `docker/login-action` with an empty `registry`
input would otherwise silently fall back to Docker Hub and fail with a
confusing "docker.io unauthorized" error. Once all of the secrets above are
set, the workflow builds and pushes normally with no further changes needed.

## What each workflow does

- **`docker-publish.yml`** — on every push to `main` (tag `edge`) and on
  every `vX.Y.Z` tag: builds the image from `Dockerfile` and pushes it to
  the Scaleway Container Registry. On a tag push, it then calls
  `deploy-scaleway.yml` with the new tag.
- **`deploy-scaleway.yml`** — reusable workflow; points the existing
  Scaleway Serverless Container at the new image and redeploys it. Gated by
  the `production` GitHub Environment — add required reviewers there
  (Settings → Environments → production) if you want a manual approval
  step before every production rollout. Can also be run manually
  (`workflow_dispatch`) to redeploy an already-published tag.
- **`release.yml`** — on every `vX.Y.Z` tag: runs the test suite, builds
  `dist/`, packages it as a tarball, and publishes a GitHub Release with
  that artifact attached (for anyone who wants the static bundle without
  Docker).

## First real run — verify the Scaleway CLI commands

`deploy-scaleway.yml` calls `scw container container update` and
`scw container container deploy`. These were authored from documented
Scaleway CLI conventions without live access to verify the exact flags
against the pinned CLI version — **before relying on this workflow**, run
`scw container container --help` (matching the `version:` pinned in the
workflow) once and confirm the subcommand names and flags still match; adjust
the `run:` step if the CLI has changed.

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
