# Design: BDD / TDD Support

**Date:** 2026-06-26
**Status:** Approved
**Scope:** vibe-template — all stacks

---

## Context

The template currently favors a waterfall deployment model: a single GitHub Actions job runs install → test → lint → build sequentially. Tests are documented per-stack in presets but no BDD tooling or TDD workflow guidance exists anywhere. This design adds BDD/TDD support across three layers — presets, slash commands, and bootstrap — without forcing their adoption.

---

## Goals

- Suggest BDD and TDD practices; never impose them
- Cover all 21 stacks in one pass
- Follow existing template patterns (presets / commands / bootstrap)
- Keep the CI pipeline simple by default, with a documented path to parallelization

---

## Section 1 — Presets: BDD/TDD section

### What changes

Every `.claude/presets/<stack>.md` gains a `### BDD / TDD` section placed immediately after the existing `### Tests` section.

### Content structure

```markdown
### BDD / TDD

**TDD — Red → Green → Refactor**
- Use the test framework already defined above
- Write the failing test first; commit at each green
- Name tests intent-first: `test_<what>_should_<result>` (or stack convention)
- Never write more production code than needed to make the test pass

**BDD — Specification by Example**
- Framework: <stack-specific framework>
- Feature files: `<location in project tree>`
- Step definitions: `<location in project tree>`
- Run BDD scenarios: `<bdd_test_cmd>`

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

### Stack → BDD framework mapping

| Stack | BDD Framework | Feature file location | Step definition location |
|---|---|---|---|
| java-spring | Cucumber + JUnit 5 | `src/test/resources/features/` | `src/test/java/.../steps/` |
| java-spring-gradle | Cucumber + JUnit 5 | `src/test/resources/features/` | `src/test/java/.../steps/` |
| java-quarkus | Cucumber + Quarkus | `src/test/resources/features/` | `src/test/java/.../steps/` |
| dotnet-aspnet | SpecFlow + xUnit | `Features/` | `StepDefinitions/` |
| python-fastapi | pytest-bdd | `tests/bdd/features/` | `tests/bdd/steps/` |
| go | Godog | `features/` | `features/steps_test.go` |
| nestjs | jest-cucumber | `test/features/` | `test/steps/` |
| rust | cucumber-rs | `tests/features/` | `tests/steps/` |
| rails | RSpec + Cucumber | `features/` | `features/step_definitions/` |
| react-native | Detox + Gherkin (E2E) | `e2e/features/` | `e2e/steps/` |
| flutter | BDD Widget Test / Gherkin | `integration_test/features/` | `integration_test/steps/` |
| frontend-react | Playwright + Gherkin | `e2e/features/` | `e2e/steps/` |
| frontend-vue | Playwright + Gherkin | `e2e/features/` | `e2e/steps/` |
| frontend-angular | Playwright + Gherkin | `e2e/features/` | `e2e/steps/` |
| frontend | Playwright + Gherkin | `e2e/features/` | `e2e/steps/` |
| monorepo-nx | Playwright + Gherkin (per app) | `apps/<app>/e2e/features/` | `apps/<app>/e2e/steps/` |
| monorepo-turborepo | Playwright + Gherkin (per app) | `apps/<app>/e2e/features/` | `apps/<app>/e2e/steps/` |
| monorepo | Playwright + Gherkin (per app) | `apps/<app>/e2e/features/` | `apps/<app>/e2e/steps/` |
| sre | N/A — use Terratest for infra tests | `test/` | `test/*_test.go` |
| k8s-operator | Envtest + Ginkgo | `test/e2e/` | `test/e2e/*_test.go` |
| office-addin | jest-cucumber | `test/features/` | `test/steps/` |

---

## Section 2 — Slash commands: `/tdd` and `/bdd`

### `/tdd [subject]`

File: `.claude/commands/tdd.md`

Guides the red→green→refactor cycle for a specific unit (function, method, class).

**Workflow enforced by the command:**
1. Write only the failing test (red) — using the framework and naming convention from B3
2. Write the minimal production code to make it pass (green) — no more than necessary
3. Propose refactor if applicable; verify tests remain green
4. Final checklist: coverage, lint, atomic commit

The command reads B2/B3 to infer the active stack and emits stack-specific test code.

### `/bdd [feature or scenario]`

File: `.claude/commands/bdd.md`

Generates the BDD structure for a feature.

**Workflow enforced by the command:**
1. Generate a `.feature` file with Gherkin syntax (`Given / When / Then`) for the subject
2. Generate step definition skeletons in the correct location (from B3)
3. Confirm the scenario is failing (red BDD) and invite implementation
4. Remind to link the scenario to a story or ticket (`# relates to <PROJ-XXX>`)

Both commands are stack-agnostic in form, stack-aware in generated content.

---

## Section 3 — `/bootstrap` update

### What changes

`.claude/commands/bootstrap.md` gains a **"5. BDD starter"** section after the existing 4 sections.

### What is generated

- A `.feature` file with a minimal passing Gherkin scenario for each bootstrapped endpoint:

```gherkin
Feature: Hello endpoint
  Scenario: Nominal call returns greeting
    Given the application is running
    When I call GET /hello
    Then the response status is 200
    And the body contains "Hello, <project-name>!"
```

- Matching step definitions, implemented and **passing immediately** — bootstrap generates green, not red
- Files placed in the stack-specific locations defined in Section 1

### Acceptance criteria added to bootstrap

- [ ] `<bdd_test_cmd>` passes with zero failing scenarios
- [ ] `.feature` files are in the correct directory (from B3)

The existing unit test section is untouched. BDD is additive.

---

## Section 4 — CI/CD: `quality-gate.yml`

### What changes

The `quality-gate.yml` generated by `init.sh` goes from 1 job to 2 sequential jobs.

### Target structure

```yaml
jobs:
  unit-tests:
    name: Tests · Lint · Build
    runs-on: ubuntu-latest
    steps:
      # existing steps, unchanged

  bdd-scenarios:
    name: BDD Scenarios
    runs-on: ubuntu-latest
    needs: unit-tests   # sequential — remove this line to parallelize (see comment below)
    # To run BDD scenarios in parallel with unit tests, remove the `needs` line above.
    # Recommended once the project has stable unit tests and BDD coverage.
    steps:
      - uses: actions/checkout@v4
      - name: Install dependencies
        run: echo "Replace with <install_cmd> from section B4"
      - name: Run BDD scenarios
        run: echo "Replace with <bdd_test_cmd> from section B4"
```

### CLAUDE.md B4 addition

The `<bdd_test_cmd>` placeholder is added to the B4 commands block in `CLAUDE.md`.

---

## Files changed

| File | Change |
|---|---|
| `.claude/presets/java-spring.md` | Add `### BDD / TDD` section |
| `.claude/presets/java-spring-gradle.md` | Add `### BDD / TDD` section |
| `.claude/presets/java-quarkus.md` | Add `### BDD / TDD` section |
| `.claude/presets/dotnet-aspnet.md` | Add `### BDD / TDD` section |
| `.claude/presets/python-fastapi.md` | Add `### BDD / TDD` section |
| `.claude/presets/go.md` | Add `### BDD / TDD` section |
| `.claude/presets/nestjs.md` | Add `### BDD / TDD` section |
| `.claude/presets/rust.md` | Add `### BDD / TDD` section |
| `.claude/presets/rails.md` | Add `### BDD / TDD` section |
| `.claude/presets/react-native.md` | Add `### BDD / TDD` section |
| `.claude/presets/flutter.md` | Add `### BDD / TDD` section |
| `.claude/presets/frontend-react.md` | Add `### BDD / TDD` section |
| `.claude/presets/frontend-vue.md` | Add `### BDD / TDD` section |
| `.claude/presets/frontend-angular.md` | Add `### BDD / TDD` section |
| `.claude/presets/frontend.md` | Add `### BDD / TDD` section |
| `.claude/presets/monorepo-nx.md` | Add `### BDD / TDD` section |
| `.claude/presets/monorepo-turborepo.md` | Add `### BDD / TDD` section |
| `.claude/presets/monorepo.md` | Add `### BDD / TDD` section |
| `.claude/presets/sre.md` | Add `### BDD / TDD` section (Terratest note) |
| `.claude/presets/k8s-operator.md` | Add `### BDD / TDD` section (Ginkgo note) |
| `.claude/presets/office-addin.md` | Add `### BDD / TDD` section |
| `.claude/commands/tdd.md` | New file |
| `.claude/commands/bdd.md` | New file |
| `.claude/commands/bootstrap.md` | Add section 5 (BDD starter) |
| `CLAUDE.md` | Add `<bdd_test_cmd>` to B4 block; add `/tdd` and `/bdd` to A7 commands table |
| `init.sh` | Update `quality-gate.yml` template to 2 sequential jobs |

---

## Non-goals

- Forcing BDD or TDD adoption
- Changing the test framework for any stack
- Adding BDD to the waterfall acceptance criteria in A4 (A4 stays as-is; BDD is additive)

---

## Migration path: sequential → parallel CI

Remove `needs: unit-tests` from the `bdd-scenarios` job. The two jobs will then run in parallel as GitHub Actions sibling jobs. Recommended once unit test suite is stable (< 5% flakiness) and BDD coverage exceeds 10 scenarios.
