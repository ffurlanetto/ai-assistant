# Preset B3 — Monorepo (Turborepo)

> Copy-paste this block into the **B3** section of CLAUDE.md, then adapt.
> Recommended for frontend / npm workspace monorepos (Next.js, Vite, React, etc.).

---

### Code conventions

- Each package has its own `package.json` with standardized scripts (`build`, `test`, `lint`, `dev`)
- `turbo.json` defines the pipeline: task dependencies, what is cacheable
- Internal packages prefixed with `@<org>/` (e.g. `@acme/ui`, `@acme/utils`)
- No direct imports of internal paths — use exports declared in `package.json`
- `workspace:*` in internal dependencies (pnpm) or `*` (npm/yarn workspaces)
- Versioning with `changesets` — never manual version bumps

### Tests

- Each package runs its own test suite — `pnpm turbo test --filter=<package>`
- `turbo test` in CI — runs in parallel, skips unchanged packages via cache
- Minimum coverage: 80% per package
- Naming pattern: `[component/hook]_[scenario]_[result]`

### Lint & Quality

- Shared ESLint config in `packages/config-eslint/`
- Each package extends the shared config
- Zero warnings in CI

### Commands (B4)

```bash
# Install (pnpm recommended with Turborepo)
pnpm install

# Test — all packages in parallel
pnpm turbo test

# Test — specific package
pnpm turbo test --filter=<package-name>

# Lint
pnpm turbo lint

# Build (respects pipeline dependencies)
pnpm turbo build

# Build — package and its dependencies only
pnpm turbo build --filter=<app-name>...

# Dev — all apps
pnpm turbo dev

# Dev — specific app
pnpm turbo dev --filter=<app-name>
```

### Typical structure

```
<monorepo>/
├── turbo.json                        # Task pipeline + cache configuration
├── package.json                      # Root workspace
├── pnpm-workspace.yaml               # pnpm workspaces
├── apps/
│   ├── web/                         # Next.js / Vite app
│   │   ├── src/
│   │   └── package.json
│   └── api/                         # Backend app
│       └── package.json
└── packages/
    ├── ui/                           # @<org>/ui — shared components
    │   ├── src/
    │   ├── package.json
    │   └── tsconfig.json
    ├── utils/                        # @<org>/utils — pure utilities
    ├── config-typescript/            # Shared base tsconfig
    ├── config-eslint/                # Shared ESLint config
    └── config-tailwind/              # Shared Tailwind config (if applicable)
```

### turbo.json baseline

```json
{
  "$schema": "https://turbo.build/schema.json",
  "remoteCache": { "enabled": true },
  "tasks": {
    "build": {
      "dependsOn": ["^build"],
      "outputs": [".next/**", "dist/**"]
    },
    "test": {
      "dependsOn": ["^build"],
      "cache": true
    },
    "lint": { "cache": true },
    "dev": {
      "cache": false,
      "persistent": true
    }
  }
}
```

### .tool-versions (asdf)

```
nodejs 22.11.0
```

```bash
asdf plugin add nodejs && asdf install
```

### Version management

- Semantic versioning with **Changesets** (`@changesets/cli`)
- One changelog per publishable package
- Automated release PR via GitHub Actions + Changesets bot

```bash
# Create a changeset for your changes
pnpm changeset

# Version packages (CI / release workflow)
pnpm changeset version

# Publish
pnpm changeset publish
```

### Golden rule

> A monorepo is not an excuse to mix everything together.
> Each package must have a single responsibility and clear boundaries.
> If two packages always change together, they should probably be merged into one.
