# Preset B3 — Angular 17+

> Copy-paste this block into the **B3** section of CLAUDE.md, then adapt.

---

### Code conventions

- Standalone components only (no NgModules unless strictly necessary)
- Signals for reactive local state — RxJS only for complex async streams
- `inject()` for dependency injection — not constructor DI
- Smart / dumb components: pages are smart, UI components are dumb
- No TypeScript `any` — `strict: true` in tsconfig
- One component = one responsibility — split if > 200 lines
- No HTTP calls in components — use services injected via `inject()`

### Tests

- Framework: Jest + Angular Testing Library
- Minimal `TestBed` usage — prefer pure unit tests for services
- Minimum coverage: 80% on services and smart components
- Naming pattern: `[Subject]_[Scenario]_[Result]`

### Lint & Quality

- ESLint with `@angular-eslint/recommended` — zero warnings
- Prettier for formatting
- `tsc --noEmit` — zero type errors
- `ng build --configuration production` must pass without warnings

### Commands (B4)

```bash
# Install
npm install

# Test
npm run test               # Jest

# Lint
npm run lint               # ESLint + Angular ESLint

# Type check
npx tsc --noEmit

# Build
npm run build              # ng build --configuration production

# Dev
npm run start              # ng serve
```

### Typical structure

```
src/
├── main.ts
├── app/
│   ├── app.config.ts          # Providers, router, HTTP client
│   ├── app.routes.ts          # Route definitions
│   ├── core/
│   │   ├── auth/              # Auth service, guards
│   │   ├── http/              # HTTP interceptors
│   │   └── layout/            # Shell components
│   ├── shared/
│   │   ├── components/        # Dumb UI components
│   │   └── pipes/
│   └── features/
│       └── <feature>/
│           ├── <feature>.routes.ts
│           ├── <feature>.service.ts
│           ├── components/
│           │   ├── <feature>-page/   # Smart component
│           │   └── <feature>-form/   # Dumb component
│           └── models/
└── environments/
    ├── environment.ts
    └── environment.production.ts
```

### .tool-versions (asdf)

```
nodejs 22.11.0
```

```bash
asdf plugin add nodejs && asdf install
```

### Recommended dependencies

```bash
# Scaffold
ng new my-app --standalone --routing --style=scss

# HTTP client (built-in) — configure in app.config.ts
# import { provideHttpClient } from '@angular/common/http'

# State management (if needed beyond signals)
npm install @ngrx/signals    # NgRx SignalStore (lightweight)
# npm install @ngrx/store    # Full NgRx store (complex apps)

# UI library (choose one)
npm install @angular/material  # Angular Material
# npm install primeng           # PrimeNG
```
