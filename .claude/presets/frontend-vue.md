# Preset B3 — Vue 3

> Copy-paste this block into the **B3** section of CLAUDE.md, then adapt.

---

### Code conventions

- Composition API required: `<script setup lang="ts">` on all components
- State management: Pinia only — no Vuex, no deep props drilling
- No TypeScript `any` — explicit types or strict inference
- Composables (`use*.ts`) for all reusable logic
- One component = one responsibility — split if > 200 lines
- Components do not make HTTP requests directly — go through a store or composable

### Tests

- Framework: Vitest + Vue Test Utils + Testing Library
- Minimum coverage: 80% on composables and stores
- Naming pattern: `[component/composable]_[scenario]_[result]`

### Lint & Quality

- ESLint with `@typescript-eslint/recommended` + `plugin:vue/vue3-recommended` — zero warnings
- Prettier for formatting
- `tsc --noEmit` — zero type errors

### Commands (B4)

```bash
# Install
npm install

# Test
npm run test:unit          # Vitest

# Lint
npm run lint               # ESLint

# Type check
npm run type-check         # tsc --noEmit

# Build
npm run build              # Vite build

# Dev
npm run dev                # Dev server
```

### Typical structure

```
src/
├── main.ts
├── App.vue
├── router/
│   └── index.ts
├── stores/                # Pinia stores
│   └── <feature>.store.ts
├── composables/           # use*.ts — reusable logic
│   └── use<Feature>.ts
├── components/            # Shared / dumb components
│   └── <Component>/
│       ├── <Component>.vue
│       └── <Component>.test.ts
├── views/                 # Page-level smart components
│   └── <Feature>View.vue
├── api/                   # HTTP layer
│   └── <resource>.api.ts
└── types/                 # Shared TypeScript types
tests/
└── unit/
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
npm create vue@latest       # Vue 3 + Vite scaffold (Pinia, Router, TypeScript, ESLint, Vitest)

# UI library (choose one)
npm install vuetify@next    # Vuetify 3
# npm install @headlessui/vue  # Headless UI

# HTTP
npm install axios           # or use native fetch
```
