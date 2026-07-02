# Plan — Corporate look & feel (BNP Paribas color theme)

> Goal: give the add-in a corporate identity by theming Fluent UI v9 on **BNP Paribas green**
> and replacing hardcoded colors with Fluent tokens. Decisions made:
> **theme + tokenization** (no layout redesign) · **light theme only**.
>
> Nature: UI. Each task = edit + green Vitest tests + manual visual check (sideload).
> `npm run test` + `npx tsc --noEmit` + `npm run lint` green before each commit.

## Brand palette

Primary green **BNP Paribas #00965E** (secondary: white), green family #008755 / #007348.
The green is used as the *key color* of the Fluent brand ramp (`BrandVariants`).
Color sources: see bottom of plan.

## Current state

- `src/taskpane/App.tsx`: `FluentProvider theme={webLightTheme}` (default Fluent blue #0078d4).
- **Hardcoded** colors in components (not themable):
  - `ChatMessage.tsx`: `#0078d4` (user bubble), `#f3f2f1` (assistant bubble), `#323130`, `#ffffff`, `#605e5c`.
  - `ChatPanel.tsx`: `#e0e0e0` (borders ×3), `#f3f2f1` (context pill), `#d0d0d0` (textarea border).
- No centralized theme file.

---

### Task 1 — Establish the brand theme

**Files:**
- Create: `src/taskpane/theme.ts`
- Modify: `src/taskpane/App.tsx`
- Test: `tests/theme.test.ts`

**Interfaces:**
- Produces: `bnpBrand: BrandVariants`, `bnpLightTheme: Theme` (from `./theme`).

- [ ] **Step 1: Write the failing test** (`tests/theme.test.ts`)

```typescript
import { describe, it, expect } from 'vitest';
import { bnpBrand, bnpLightTheme } from '../src/taskpane/theme';

describe('bnp theme', () => {
  it('BnpBrand_PrimaryShade_IsBnpGreen', () => {
    // The brand seed color (#00965E) must appear in the ramp.
    const values = Object.values(bnpBrand).map(v => v.toLowerCase());
    expect(values).toContain('#00965e');
  });

  it('BnpLightTheme_BrandBackground_IsDefined', () => {
    expect(bnpLightTheme.colorBrandBackground).toBeTruthy();
  });
});
```

- [ ] **Step 2: Run, verify failure**

Run: `npm run test -- tests/theme.test.ts`
Expected: FAIL — `theme` module not found.

- [ ] **Step 3: Create `src/taskpane/theme.ts`**

The ramp below is a starting point seeded on `#00965E`. **Regenerate/validate** with the
Fluent UI Theme Designer (key color `#00965E`) and paste the exact `BrandVariants` output; keep
`#00965e` as the value of one of the shades (≈ shade 80) to satisfy the test.

```typescript
import { BrandVariants, createLightTheme, Theme } from "@fluentui/react-components";

// BNP Paribas green (#00965E) as the key color. Ramp generated with the Fluent UI
// Theme Designer; regenerate here if the brand color changes.
export const bnpBrand: BrandVariants = {
  10: "#020403",
  20: "#101F18",
  30: "#123528",
  40: "#134534",
  50: "#135640",
  60: "#12684D",
  70: "#0F7A5A",
  80: "#00965e",
  90: "#33A87D",
  100: "#57B892",
  110: "#75C6A6",
  120: "#92D4BB",
  130: "#AFE1CF",
  140: "#CCEEE4",
  150: "#E5F7F0",
  160: "#F3FBF8",
};

/** Corporate light theme. Single theme (light mode only). */
export const bnpLightTheme: Theme = createLightTheme(bnpBrand);
```

- [ ] **Step 4: Wire the theme into `App.tsx`**

Replace the import and usage of `webLightTheme`:

```typescript
import { FluentProvider } from "@fluentui/react-components";
import { bnpLightTheme } from "./theme";
```

and `<FluentProvider theme={webLightTheme}>` → `<FluentProvider theme={bnpLightTheme}>`.

- [ ] **Step 5: Run tests + tsc + lint**

Run: `npm run test -- tests/theme.test.ts && npx tsc --noEmit && npm run lint`
Expected: 2 tests green, zero type errors, zero warnings.

- [ ] **Step 6: Commit**

```bash
git add src/taskpane/theme.ts src/taskpane/App.tsx tests/theme.test.ts
git commit -m "feat: BNP Paribas green brand theme for Fluent provider

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 2 — Tokenize hardcoded colors

**Files:**
- Modify: `src/taskpane/components/ChatMessage.tsx`
- Modify: `src/taskpane/components/ChatPanel.tsx`
- (Also scan all of `src/taskpane/**/*.tsx` for other hex values — see Step 1.)
- Test: `tests/components/ChatMessage.test.tsx`, `tests/components/ChatPanel.test.tsx` (non-regression).

**Interfaces:**
- Consumes: `tokens` (`@fluentui/react-components`), `bnpLightTheme` (via `FluentProvider`).

- [ ] **Step 1: Inventory the remaining hex values**

Run: `grep -rnoE "#[0-9a-fA-F]{6}" src/taskpane` (excluding `theme.ts`).
Handle each occurrence via the mapping table below.

- [ ] **Step 2: Replace hex values with Fluent tokens**

Add `import { tokens } from "@fluentui/react-components";` to each affected file, then
apply the mapping (tokens are CSS var strings, usable in inline style):

| Hardcoded hex | Role | Fluent token |
|---|---|---|
| `#0078d4` | user bubble background / accent | `tokens.colorBrandBackground` |
| `#ffffff` (text on accent) | user bubble text | `tokens.colorNeutralForegroundOnBrand` |
| `#f3f2f1` | assistant bubble background / context pill | `tokens.colorNeutralBackground3` |
| `#323130` | main text | `tokens.colorNeutralForeground1` |
| `#605e5c` | secondary text / timestamp | `tokens.colorNeutralForeground3` |
| `#e0e0e0` | borders (header, lists, input area) | `tokens.colorNeutralStroke2` |
| `#d0d0d0` | textarea border | `tokens.colorNeutralStroke1` |

Example (`ChatMessage.tsx`, bubble) — replace:

```tsx
background: isUser ? "#0078d4" : "#f3f2f1",
color: isUser ? "#ffffff" : "#323130",
```

with:

```tsx
background: isUser ? tokens.colorBrandBackground : tokens.colorNeutralBackground3,
color: isUser ? tokens.colorNeutralForegroundOnBrand : tokens.colorNeutralForeground1,
```

Apply the same logic to `ChatPanel.tsx`'s borders/pill and to any occurrence found in
Step 1.

- [ ] **Step 3: Align the test harness with the real theme** (optional but recommended)

In the component tests' `wrap(...)` helpers, replace `webLightTheme` with `bnpLightTheme`
(imported from `../../src/taskpane/theme`) so tests render under the production theme.

- [ ] **Step 4: Non-regression + hex check**

Run: `npm run test && npx tsc --noEmit && npm run lint`
Expected: the whole suite is green (tests assert roles/text, not colors → unchanged).
Run: `grep -rnoE "#[0-9a-fA-F]{6}" src/taskpane | grep -v theme.ts`
Expected: 0 results (no more hardcoded colors outside `theme.ts`).

- [ ] **Step 5: Manual visual check**

`npm run start`, sideload Outlook: verify that accents (user bubbles, primary buttons,
badge) are BNP Paribas green and text contrast stays readable.

- [ ] **Step 6: Commit**

```bash
git add src/taskpane/components/ tests/components/
git commit -m "refactor: replace hardcoded colors with Fluent theme tokens

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

## Points of attention

- **Brand ramp**: the plan's ramp is a starter; the official Fluent UI Theme
  Designer output (key color `#00965E`) takes priority — paste it as-is, keeping `#00965e` in one shade.
- **YAGNI** (out of scope, decided): dark / high-contrast theme, header restyle,
  BNP Paribas wordmark/logo, typography and layout changes.
- **Brand**: using the green and the BNP Paribas name assumes internal authorization (brand guidelines). This
  plan does not provide logo assets; it only themes the colors.
- Fluent buttons (`appearance="primary"`), badges, and MessageBar automatically inherit the
  `colorBrand*` — no component change needed for them.

## Order

Task 1 (establish the theme) → Task 2 (tokenize). Task 1 alone already gives green accents on
native Fluent components; Task 2 extends it to the rest.

## Color sources

- BNP Paribas green #00965E — schemecolor.com/bnp-paribas-logo-colors.php
- Palette (Vibrant Emerald #008755, Deep Sea Green #007348) — seekcolors.com/brand/bnp-paribas
- encycolorpedia.com/companies/france/bnp-paribas
