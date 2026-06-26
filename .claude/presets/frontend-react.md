# Preset B3 — React 18+

> Copy-paste this block into the **B3** section of CLAUDE.md, then adapt.

---

### Code conventions

- Functional components only — no class components
- No TypeScript `any` — `strict: true` in tsconfig
- Global state: Zustand (lightweight client state) or React Query / TanStack Query (server state)
- `use*` hooks for all reusable logic
- Avoid unnecessary `useEffect` — prefer derivations
- One component = one responsibility — split if > 150 lines
- No HTTP requests directly in components — use React Query or a dedicated hook

### Tests

- Framework: Vitest + React Testing Library
- Test behavior (what the user sees), not implementation details
- Minimum coverage: 80% on hooks and utilities
- Naming pattern: `[component/hook]_[scenario]_[result]`

### Lint & Quality

- ESLint with `@typescript-eslint/recommended` + `eslint-plugin-react-hooks` — zero warnings
- Prettier for formatting
- `tsc --noEmit` — zero type errors

### Commands (B4)

```bash
# Install
npm install

# Test
npm run test               # Vitest

# Lint
npm run lint               # ESLint

# Type check
npm run type-check         # tsc --noEmit

# Build
npm run build              # Vite / Next build

# Dev
npm run dev                # Dev server
```

### Typical structure

```
src/
├── main.tsx               # or app/layout.tsx for Next.js
├── App.tsx
├── components/            # Shared / dumb components
│   └── <Component>/
│       ├── index.tsx
│       └── <Component>.test.tsx
├── features/              # Feature-scoped code
│   └── <feature>/
│       ├── components/
│       ├── hooks/
│       └── api/
├── hooks/                 # Shared use*.ts hooks
├── stores/                # Zustand stores
│   └── <feature>.store.ts
├── api/                   # React Query hooks / fetch layer
│   └── <resource>.api.ts
└── types/                 # Shared TypeScript types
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
npm create vite@latest my-app -- --template react-ts
# or Next.js: npx create-next-app@latest

# Server state
npm install @tanstack/react-query

# Client state
npm install zustand

# Routing (Vite only — Next.js has built-in routing)
npm install react-router-dom

# UI library (choose one)
npm install @shadcn/ui     # Shadcn/ui (Tailwind-based)
# npm install @mui/material  # Material UI
```
