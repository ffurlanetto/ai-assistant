---
description: Generate minimal working starter code — project structure, config files, health check, hello world endpoint, and passing tests
---

Bootstrap a minimal working application for this project.

**Absolute rules:**
- Use the stack, versions, and commands defined in Part B (B2, B3, B4) of CLAUDE.md
- Follow the directory structure from the preset (B3)
- Write real, working code — no placeholder comments, no TODOs, no stub functions
- The app must compile, start, and pass tests immediately after generation
- Follow all conventions from A3 (error handling, logging, separation of concerns)

---

## What to generate

### 1. Project configuration and tooling

Generate the dependency manifest and tooling config for this stack. Use the baseline from the preset (B3). Versions must match what is specified in B2.

Examples by stack:
- Python/FastAPI → `pyproject.toml` (uv), `src/<project>/` package structure
- Go → `go.mod`, `go.sum` (initialize with `go mod tidy`)
- Java/Spring → `pom.xml` or `build.gradle.kts` from the preset baseline
- Node.js/NestJS → `package.json`, `tsconfig.json`
- Rust → `Cargo.toml`
- Rails → `Gemfile`
- Flutter → `pubspec.yaml`
- .NET → `<Project>.sln`, `.csproj` files per layer
- SRE → skip code bootstrap; generate `terraform init`-ready module skeleton instead

Also generate: `.env.example` with documented variables (no actual secrets).

### 2. Application entry point

Minimal server/app startup following the preset's typical structure:
- Configuration read from environment variables (not hardcoded)
- Structured logging configured from startup (JSON in production, human-readable in dev)
- Graceful shutdown handled

### 3. Two endpoints

```
GET /health/live   → 200 {"status": "ok"}
GET /hello         → 200 {"message": "Hello, <project-name>!", "version": "0.1.0"}
```

- `/health/live` must not call external dependencies (pure process check)
- Both endpoints must follow the error handling conventions from A3

### 4. Tests — one per endpoint

Write tests that actually run against the generated code:
- `GET /health/live` → assert 200 + body
- `GET /hello` → assert 200 + body fields

Naming convention: `[Endpoint]_[Scenario]_[ExpectedResult]` (A4)

### 5. README.md for the project

Generate a project-specific README (not a copy of the template README) with:
```markdown
# <project-name>

<description from B1>

## Prerequisites
<tools + versions from B2>

## Setup
<commands from B4: install → run>

## Available endpoints
GET /health/live — liveness check
GET /hello       — smoke test

## Development
<test, lint, build commands from B4>
```

---

## Acceptance criteria

After generation, all of the following must pass:

```bash
<install_cmd>   # zero errors
<test_cmd>      # zero failures
<lint_cmd>      # zero warnings
<dev_cmd>       # app starts, no errors in logs
```

Manual smoke test (run once app is started):
```bash
curl http://localhost:<port>/health/live   # → {"status":"ok"}
curl http://localhost:<port>/hello         # → {"message":"Hello, <project-name>!","version":"0.1.0"}
```

---

## Checklist before declaring done

- [ ] All configuration files generated (no `<angle brackets>` remaining)
- [ ] App compiles / starts without error
- [ ] `<test_cmd>` passes with zero failures
- [ ] `<lint_cmd>` passes with zero warnings
- [ ] `/health/live` returns 200
- [ ] `/hello` returns 200
- [ ] `.env.example` documents all required variables
- [ ] `README.md` covers setup, run, and development commands

---

Scope or additional instructions: $ARGUMENTS
