# Preset B3 — Monorepo (Nx)

> Copy-paste this block into the **B3** section of CLAUDE.md, then adapt.
> Recommended for complex / enterprise monorepos with multiple apps and shared libraries.

---

### Code conventions

- Each app and library has a `project.json` defining its targets (`build`, `test`, `lint`)
- **Mandatory tags** on every project in `project.json`: `type:app`, `type:lib`, `scope:<domain>`
- **Boundary rules** via `@nx/enforce-module-boundaries`: an app cannot import from another app
- Public libraries export only via their `index.ts` — no internal path imports
- `nx affected` to limit CI operations to projects impacted by a change
- No relative imports between projects — use TypeScript path aliases defined in `tsconfig.base.json`
- Nx generators (`nx generate`) to create all new artifacts — never by hand

### Tests

- Each project has its own test target — run with `npx nx test <project>`
- `nx affected --target=test` in CI — only test what changed
- Minimum coverage: 80% per project
- Naming pattern: `[Subject]_[Scenario]_[Result]`

### Lint & Quality

- ESLint with `@typescript-eslint/recommended` — per-project or shared config
- `@nx/enforce-module-boundaries` rule enforces dependency graph constraints
- Zero warnings in CI

### Commands (B4)

```bash
# Install
npm install

# Test — affected projects only (CI)
npx nx affected --target=test --base=main

# Test — specific project
npx nx test <project-name>

# Lint — affected projects only
npx nx affected --target=lint --base=main

# Build — affected projects only
npx nx affected --target=build --base=main

# Build — specific app
npx nx build <app-name>

# Dependency graph
npx nx graph

# Dev — specific app
npx nx serve <app-name>

# Generate new library
npx nx generate @nx/js:library libs/<domain>/<name> --tags "type:lib,scope:<domain>"
```

### Typical structure

```
<monorepo>/
├── nx.json                           # Nx config (task runners, affected, remote cache)
├── tsconfig.base.json                # Shared path aliases
├── apps/
│   ├── <web-app>/                   # Frontend application
│   ├── <api-app>/                   # Backend application
│   └── <mobile-app>/                # Mobile application
├── libs/
│   ├── shared/
│   │   ├── ui/                      # Shared UI components (type:lib, scope:shared)
│   │   ├── utils/                   # Pure utilities
│   │   └── types/                   # Shared TypeScript types
│   ├── <domain>/
│   │   ├── data-access/             # API calls, stores (type:lib, scope:<domain>)
│   │   ├── feature-<feature>/       # Smart components with logic
│   │   └── ui/                      # Domain dumb components
│   └── backend/
│       ├── <module>/                # Shared NestJS modules
│       └── database/                # Database access
└── tools/
    └── generators/                   # Custom Nx generators
```

### .tool-versions (asdf)

```
nodejs 22.11.0
```

```bash
asdf plugin add nodejs && asdf install
```

### nx.json baseline

```json
{
  "$schema": "./node_modules/nx/schemas/nx-schema.json",
  "defaultBase": "main",
  "nxCloudAccessToken": "<token>",
  "targetDefaults": {
    "build": { "dependsOn": ["^build"], "cache": true },
    "test":  { "cache": true },
    "lint":  { "cache": true }
  }
}
```

### Golden rule

> An app cannot import from another app.
> Every shared piece of logic belongs in a library with a clear `scope` tag.
> If two libraries always change together, they should probably be merged into one.
