# BDD / TDD Support Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add BDD and TDD tooling, conventions, and slash commands to all 21 stacks in vibe-template — suggested, never forced.

**Architecture:** Three-layer addition: (1) each preset gains a `### BDD / TDD` section with stack-specific frameworks and commands; (2) two new slash commands `/tdd` and `/bdd` guide the respective workflows; (3) `/bootstrap` generates a passing BDD starter scenario, and `init.sh` splits the CI pipeline into sequential `unit-tests` + `bdd-scenarios` jobs.

**Tech Stack:** Markdown editing only (no code compilation). Verification via `grep`. All files are in `.claude/presets/`, `.claude/commands/`, `CLAUDE.md`, and `init.sh`.

## Global Constraints

- All BDD/TDD sections are **suggestions, not requirements** — every section ends with: `> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.`
- Section placement: `### BDD / TDD` goes immediately after the existing `### Tests` section in each preset
- No existing content is modified — only additions
- `<bdd_test_cmd>` is the placeholder for the BDD run command (mirrors `<test_cmd>` pattern in B4)
- Commit after each task

---

### Task 1: Update CLAUDE.md template — B4 and A7

**Files:**
- Modify: `CLAUDE.md:122-132` (A7 commands table)
- Modify: `CLAUDE.md` B4 section (add `<bdd_test_cmd>`)

**Interfaces:**
- Produces: `/tdd` and `/bdd` entries visible in A7; `<bdd_test_cmd>` placeholder in B4

- [ ] **Step 1: Add `/tdd` and `/bdd` to the A7 commands table**

In `CLAUDE.md`, find the A7 table (around line 124) and replace:

```markdown
| `/debug [problem]` | Systematic debugging: reproduce → isolate → fix |
```

with:

```markdown
| `/debug [problem]` | Systematic debugging: reproduce → isolate → fix |
| `/tdd [subject]` | TDD red→green→refactor cycle for a function, method, or class |
| `/bdd [feature]` | Generate a BDD `.feature` file and step definitions skeleton |
```

- [ ] **Step 2: Add `<bdd_test_cmd>` to the B4 commands block**

In `CLAUDE.md`, find the B4 section and replace:

```markdown
<dev_cmd>         # run locally
```

with:

```markdown
<bdd_test_cmd>    # run BDD scenarios only
<dev_cmd>         # run locally
```

- [ ] **Step 3: Verify**

```bash
grep -n "bdd" CLAUDE.md
```

Expected output includes lines mentioning `/bdd`, `/tdd`, and `<bdd_test_cmd>`.

- [ ] **Step 4: Commit**

```bash
git add CLAUDE.md
git commit -m "feat(template): add /tdd, /bdd commands and bdd_test_cmd to CLAUDE.md"
```

---

### Task 2: Update init.sh — split quality-gate.yml into 2 sequential jobs

**Files:**
- Modify: `init.sh:217-250` (the quality-gate.yml heredoc)

**Interfaces:**
- Produces: generated projects have a 2-job CI pipeline: `unit-tests` → `bdd-scenarios`

- [ ] **Step 1: Replace the quality-gate.yml heredoc in init.sh**

Find the block starting at `cat > "$DEST/.github/workflows/quality-gate.yml" <<YAML` and replace the entire YAML content with:

```yaml
name: Quality Gate

on:
  pull_request:
    branches: [main, master, develop]
  push:
    branches: [main, master]

jobs:
  unit-tests:
    name: Tests · Lint · Build
    runs-on: ubuntu-latest
    permissions:
      contents: read
    steps:
      - uses: actions/checkout@v4

      # Adapt steps below to your stack (see B4 in CLAUDE.md)
      - name: Install dependencies
        run: echo "Replace with <install_cmd> from section B4"

      - name: Run tests
        run: echo "Replace with <test_cmd> from section B4"

      - name: Lint
        run: echo "Replace with <lint_cmd> from section B4"

      - name: Build
        run: echo "Replace with <build_cmd> from section B4"

  bdd-scenarios:
    name: BDD Scenarios
    runs-on: ubuntu-latest
    needs: unit-tests
    # To run BDD scenarios in parallel with unit tests, remove the 'needs' line above.
    # Recommended once unit tests are stable (< 5% flakiness) and BDD coverage > 10 scenarios.
    steps:
      - uses: actions/checkout@v4

      - name: Install dependencies
        run: echo "Replace with <install_cmd> from section B4"

      - name: Run BDD scenarios
        run: echo "Replace with <bdd_test_cmd> from section B4"
```

- [ ] **Step 2: Verify**

```bash
grep -n "bdd-scenarios\|unit-tests\|needs:" init.sh
```

Expected: lines showing both job names and the `needs: unit-tests` dependency.

- [ ] **Step 3: Commit**

```bash
git add init.sh
git commit -m "feat(ci): split quality-gate into unit-tests + bdd-scenarios sequential jobs"
```

---

### Task 3: Create `/tdd` slash command

**Files:**
- Create: `.claude/commands/tdd.md`

**Interfaces:**
- Produces: `/tdd [subject]` command guiding red→green→refactor

- [ ] **Step 1: Create `.claude/commands/tdd.md`**

```markdown
---
description: Guide the TDD red→green→refactor cycle for a specific unit
---

Apply TDD to implement `$ARGUMENTS`.

**Absolute rules:**
- Write the failing test FIRST — no production code before a red test
- Implement ONLY the minimal code to make the test pass — no more
- Refactor only when tests are green — never while red
- Use the test framework and naming conventions defined in B3

---

## Cycle

### Step 1 — RED: Write the failing test

Write a test for `$ARGUMENTS` following the naming convention from B3:
- Java / Kotlin: `[Subject]_[Scenario]_[ExpectedResult]`
- Python: `test_[subject]_[scenario]_[result]`
- Go: `Test[Function]_[Scenario]_[Result]`
- JavaScript / TypeScript: `[subject] should [result] when [scenario]`
- Ruby: `describe [Subject] > context [Scenario] > it [result]`
- Rust: `test_[function]_[scenario]_[result]`
- Other stacks: follow B3 convention

The test must:
- Reference a function / method / class that does NOT yet exist
- Assert the exact expected behavior (not just "no exception")
- Be deterministic — no random data, no time dependency, no sleep

Run the test and confirm it **fails** with a meaningful error (not a syntax error).

### Step 2 — GREEN: Write minimal production code

Write the simplest code that makes the test pass. Forbidden:
- Adding parameters or branches not covered by the current test
- Handling edge cases not yet tested
- Premature abstractions or design patterns

Run the test and confirm it **passes**.

### Step 3 — REFACTOR: Clean up

With tests green, improve the code if needed:
- Remove duplication
- Clarify naming
- Improve structure

Run the full test suite after every change to confirm nothing regresses.

### Step 4 — Commit

```bash
git add <test file> <implementation file>
git commit -m "test(<scope>): [what behavior is now covered]"
```

Repeat the cycle for the next behavior. Each commit is one red→green→refactor cycle.

---

## Checklist

- [ ] Test written before implementation
- [ ] Test failed for the right reason (not a compilation / syntax error)
- [ ] Minimal implementation only — no extra logic
- [ ] Tests pass after implementation
- [ ] Refactor complete, tests still green
- [ ] `<lint_cmd>` clean
- [ ] Atomic commit made

---

Subject: $ARGUMENTS
```

- [ ] **Step 2: Verify**

```bash
grep -n "RED\|GREEN\|REFACTOR" .claude/commands/tdd.md
```

Expected: three lines with the cycle steps.

- [ ] **Step 3: Commit**

```bash
git add .claude/commands/tdd.md
git commit -m "feat(commands): add /tdd red-green-refactor workflow command"
```

---

### Task 4: Create `/bdd` slash command

**Files:**
- Create: `.claude/commands/bdd.md`

**Interfaces:**
- Produces: `/bdd [feature]` command generating `.feature` files + step definitions

- [ ] **Step 1: Create `.claude/commands/bdd.md`**

```markdown
---
description: Generate a BDD feature file and step definition skeletons for a feature or scenario
---

Generate BDD specification for `$ARGUMENTS`.

**Absolute rules:**
- Use the BDD framework defined in B3 `### BDD / TDD`
- Feature files go in the location defined in B3
- Step definitions go in the location defined in B3
- Link every scenario to a ticket: `# relates to <PROJ-XXX>`
- The scenario must be **failing** before you implement — BDD is red first

---

## Step 1 — Write the Feature file

Create a `.feature` file at the location specified in B3 for the active stack.

Gherkin structure:

```gherkin
Feature: [Name of the feature — the capability it represents]
  As a [role]
  I want to [action]
  So that [business value]

  Background:
    Given [shared precondition applicable to all scenarios below]

  Scenario: [Nominal case — happy path]
    Given [initial context]
    When [action performed]
    Then [expected observable outcome]
    And [additional assertion if needed]

  Scenario: [Edge case or error case]
    Given [different initial context]
    When [same or different action]
    Then [different expected outcome]
```

Rules for valid Gherkin:
- One `Feature` per file — one file per functional capability
- Scenarios are fully independent — no shared mutable state between them
- `Then` steps assert **observable outputs** (HTTP status, UI text, returned value) — never internal state
- Avoid technical details in Gherkin (no SQL, no JSON, no class names, no database IDs)
- Use the `Background` block for context shared by ALL scenarios in the file

## Step 2 — Generate step definition skeletons

Create step definitions at the location specified in B3. One method per unique Gherkin step.

**Python (pytest-bdd):**
```python
from pytest_bdd import given, when, then, scenarios

scenarios("../features/<feature>.feature")

@given("[initial context]")
def setup():
    pass  # implement here

@when("[action performed]")
def action():
    pass  # implement here

@then("[expected observable outcome]")
def assertion():
    pass  # implement here
```

**Java (Cucumber + JUnit 5):**
```java
public class <Feature>Steps {
    @Given("[initial context]")
    public void setup() {
        // implement here
    }

    @When("[action performed]")
    public void action() {
        // implement here
    }

    @Then("[expected observable outcome]")
    public void assertion() {
        // implement here
    }
}
```

**Go (Godog):**
```go
func InitializeScenario(ctx *godog.ScenarioContext) {
    ctx.Step(`^[initial context]$`, setup)
    ctx.Step(`^[action performed]$`, action)
    ctx.Step(`^[expected observable outcome]$`, assertion)
}

func setup() error { return godog.ErrPending }
func action() error { return godog.ErrPending }
func assertion() error { return godog.ErrPending }
```

**Ruby (Cucumber):**
```ruby
Given("[initial context]") do
  pending # implement here
end

When("[action performed]") do
  pending # implement here
end

Then("[expected observable outcome]") do
  pending # implement here
end
```

**JavaScript / TypeScript (jest-cucumber):**
```typescript
import { defineFeature, loadFeature } from "jest-cucumber";
const feature = loadFeature("test/features/<feature>.feature");

defineFeature(feature, (test) => {
  test("Nominal case — happy path", ({ given, when, then }) => {
    given("[initial context]", () => { /* implement */ });
    when("[action performed]", () => { /* implement */ });
    then("[expected observable outcome]", () => { /* implement */ });
  });
});
```

## Step 3 — Verify the scenario is red

Run the BDD command from B3 and confirm the scenarios **fail** with "pending" or "undefined step".

## Step 4 — Implement step by step

Implement each step definition in order. After each step:
- Run the BDD suite with `<bdd_test_cmd>`
- Confirm progress (more steps passing, none regressing)

## Step 5 — Commit

```bash
git add <feature file> <step definitions>
git commit -m "feat(<scope>): [scenario description] — BDD green  # relates to <PROJ-XXX>"
```

---

## Checklist

- [ ] Feature file uses valid Gherkin syntax (one `Feature` per file)
- [ ] Scenarios are fully independent (no shared mutable state)
- [ ] Step definitions are in the location defined in B3
- [ ] Ticket reference added: `# relates to <PROJ-XXX>`
- [ ] Scenario was **red** before implementation
- [ ] All scenarios **green** after implementation
- [ ] `<bdd_test_cmd>` passes with zero failures
- [ ] Atomic commit made

---

Feature or scenario: $ARGUMENTS
```

- [ ] **Step 2: Verify**

```bash
grep -n "Feature\|Scenario\|Given\|When\|Then" .claude/commands/bdd.md | head -10
```

Expected: lines showing Gherkin keywords present in the command.

- [ ] **Step 3: Commit**

```bash
git add .claude/commands/bdd.md
git commit -m "feat(commands): add /bdd Gherkin feature + step definition generator command"
```

---

### Task 5: Update `/bootstrap` — add BDD starter section

**Files:**
- Modify: `.claude/commands/bootstrap.md` (append section 5 after the existing 4 sections)

**Interfaces:**
- Consumes: B3 `### BDD / TDD` section (framework + file locations)
- Produces: bootstrapped projects include a passing BDD scenario for each generated endpoint

- [ ] **Step 1: Add section 5 to `.claude/commands/bootstrap.md`**

Find the `## Acceptance criteria` section in `bootstrap.md`. Insert the following **before** it:

```markdown
### 5. BDD starter

Generate a `.feature` file with one passing Gherkin scenario per bootstrapped endpoint. Use the framework and file locations from B3 `### BDD / TDD`.

**Feature file** (at the location defined in B3):

```gherkin
Feature: Hello endpoint
  As a developer
  I want to call the hello endpoint
  So that I can confirm the application is running correctly

  Scenario: Nominal call returns greeting
    Given the application is running
    When I call GET /hello
    Then the response status is 200
    And the body contains "Hello, <project-name>!"

Feature: Liveness check
  Scenario: Health endpoint confirms process is alive
    Given the application is running
    When I call GET /health/live
    Then the response status is 200
    And the body contains "ok"
```

**Step definitions**: generate implemented (not pending) step definitions so the scenarios **pass immediately** after bootstrap. Bootstrap generates green — not red.

Place step definitions at the location defined in B3 `### BDD / TDD`.
```

- [ ] **Step 2: Add BDD acceptance criteria to the bootstrap checklist**

Find the existing `## Acceptance criteria` block and add after the last `- [ ]` item:

```markdown
- [ ] `<bdd_test_cmd>` passes with zero failing scenarios
- [ ] `.feature` files are in the directory defined in B3 `### BDD / TDD`
```

- [ ] **Step 3: Verify**

```bash
grep -n "BDD\|bdd\|feature\|gherkin\|Scenario" .claude/commands/bootstrap.md
```

Expected: multiple lines confirming the new section is present.

- [ ] **Step 4: Commit**

```bash
git add .claude/commands/bootstrap.md
git commit -m "feat(bootstrap): add BDD starter section with passing hello + health scenarios"
```

---

### Task 6: BDD/TDD section — JVM presets (java-spring, java-spring-gradle, java-quarkus)

**Files:**
- Modify: `.claude/presets/java-spring.md` (after line 26 `### Tests`)
- Modify: `.claude/presets/java-spring-gradle.md` (after `### Tests`)
- Modify: `.claude/presets/java-quarkus.md` (after `### Tests`)

**Interfaces:**
- Produces: JVM developers see Cucumber + JUnit 5 as the BDD recommendation

- [ ] **Step 1: Add BDD/TDD section to `java-spring.md`**

After the `### Tests` block (ending with `- Naming pattern: ...`), insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use JUnit 5 + Mockito (already configured above)
- Write the failing test first; commit at each green
- Never write more production code than needed to make the test pass

**BDD — Specification by Example**
- Framework: Cucumber 7 + JUnit 5 Platform Suite
- Maven dependency: `io.cucumber:cucumber-spring` + `io.cucumber:cucumber-junit-platform-engine`
- Feature files: `src/test/resources/features/`
- Step definitions: `src/test/java/<package>/steps/`
- Runner class: annotate with `@Suite @SelectClasspathResource("features") @ConfigurationParameter(key = GLUE_PROPERTY_NAME, value = "<package>.steps")`
- Run BDD scenarios:
  ```bash
  mvn test -Dcucumber.filter.tags="not @wip"
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 2: Add BDD/TDD section to `java-spring-gradle.md`**

After the `### Tests` block, insert (identical content, Gradle command variant):

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use JUnit 5 + Mockito (already configured above)
- Write the failing test first; commit at each green
- Never write more production code than needed to make the test pass

**BDD — Specification by Example**
- Framework: Cucumber 7 + JUnit 5 Platform Suite
- Gradle dependency: `testImplementation("io.cucumber:cucumber-spring")` + `testImplementation("io.cucumber:cucumber-junit-platform-engine")`
- Feature files: `src/test/resources/features/`
- Step definitions: `src/test/java/<package>/steps/`
- Runner class: annotate with `@Suite @SelectClasspathResource("features") @ConfigurationParameter(key = GLUE_PROPERTY_NAME, value = "<package>.steps")`
- Run BDD scenarios:
  ```bash
  ./gradlew test --tests "*CucumberRunner"
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 3: Add BDD/TDD section to `java-quarkus.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use JUnit 5 + Mockito / Quarkus test support (already configured above)
- Write the failing test first; commit at each green
- Never write more production code than needed to make the test pass

**BDD — Specification by Example**
- Framework: Cucumber 7 + Quarkus Cucumber extension
- Maven dependency: `io.quarkiverse.cucumber:quarkus-cucumber`
- Feature files: `src/test/resources/features/`
- Step definitions: `src/test/java/<package>/steps/`
- Run BDD scenarios:
  ```bash
  mvn test -Dcucumber.filter.tags="not @wip"
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 4: Verify all three files**

```bash
grep -n "### BDD / TDD" .claude/presets/java-spring.md .claude/presets/java-spring-gradle.md .claude/presets/java-quarkus.md
```

Expected: one match per file.

- [ ] **Step 5: Commit**

```bash
git add .claude/presets/java-spring.md .claude/presets/java-spring-gradle.md .claude/presets/java-quarkus.md
git commit -m "feat(presets): add BDD/TDD section to JVM presets (spring, spring-gradle, quarkus)"
```

---

### Task 7: BDD/TDD section — dotnet-aspnet and nestjs presets

**Files:**
- Modify: `.claude/presets/dotnet-aspnet.md` (after `### Tests`)
- Modify: `.claude/presets/nestjs.md` (after `### Tests`)

- [ ] **Step 1: Add BDD/TDD section to `dotnet-aspnet.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use xUnit + FluentAssertions (already configured above)
- Write the failing test first; commit at each green
- Never write more production code than needed to make the test pass

**BDD — Specification by Example**
- Framework: SpecFlow 4 + SpecFlow.xUnit
- NuGet packages: `SpecFlow`, `SpecFlow.xUnit`, `SpecFlow.Plus.LivingDocPlugin`
- Feature files: `Features/` (project root of the test project)
- Step definitions: `StepDefinitions/`
- Run BDD scenarios:
  ```bash
  dotnet test --filter "Category=BDD"
  # or run all (unit + BDD):
  dotnet test
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 2: Add BDD/TDD section to `nestjs.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use Jest (already configured above)
- Write the failing test first; commit at each green
- Never write more production code than needed to make the test pass

**BDD — Specification by Example**
- Framework: jest-cucumber
- Install: `npm install --save-dev jest-cucumber`
- Feature files: `test/features/`
- Step definitions: `test/steps/`
- Add to `package.json`:
  ```json
  "test:bdd": "jest --testPathPattern=test/steps"
  ```
- Run BDD scenarios:
  ```bash
  npm run test:bdd
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 3: Verify**

```bash
grep -n "### BDD / TDD" .claude/presets/dotnet-aspnet.md .claude/presets/nestjs.md
```

Expected: one match per file.

- [ ] **Step 4: Commit**

```bash
git add .claude/presets/dotnet-aspnet.md .claude/presets/nestjs.md
git commit -m "feat(presets): add BDD/TDD section to dotnet-aspnet and nestjs presets"
```

---

### Task 8: BDD/TDD section — python-fastapi and go presets

**Files:**
- Modify: `.claude/presets/python-fastapi.md` (after `### Tests`)
- Modify: `.claude/presets/go.md` (after `### Tests`)

- [ ] **Step 1: Add BDD/TDD section to `python-fastapi.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use pytest (already configured above)
- Write the failing test first; commit at each green
- Never write more production code than needed to make the test pass

**BDD — Specification by Example**
- Framework: pytest-bdd
- Install: add `pytest-bdd>=7` to `[dependency-groups] dev` in `pyproject.toml`
- Feature files: `tests/bdd/features/`
- Step definitions: `tests/bdd/steps/`
- Run BDD scenarios:
  ```bash
  uv run pytest tests/bdd/ -v
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 2: Add BDD/TDD section to `go.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use `testing` + `testify` (already configured above)
- Write the failing test first; commit at each green
- Never write more production code than needed to make the test pass

**BDD — Specification by Example**
- Framework: Godog
- Install: `go get github.com/cucumber/godog/cmd/godog@latest`
- Feature files: `features/`
- Step definitions: `features/steps_test.go`
- Run BDD scenarios:
  ```bash
  go test ./features/... -v
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 3: Verify**

```bash
grep -n "### BDD / TDD" .claude/presets/python-fastapi.md .claude/presets/go.md
```

Expected: one match per file.

- [ ] **Step 4: Commit**

```bash
git add .claude/presets/python-fastapi.md .claude/presets/go.md
git commit -m "feat(presets): add BDD/TDD section to python-fastapi and go presets"
```

---

### Task 9: BDD/TDD section — rails and rust presets

**Files:**
- Modify: `.claude/presets/rails.md` (after `### Tests`)
- Modify: `.claude/presets/rust.md` (after `### Tests`)

- [ ] **Step 1: Add BDD/TDD section to `rails.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use RSpec (already configured above)
- Write the failing spec first; commit at each green
- Follow the RSpec naming: `describe` → `context` → `it "should ..."`
- Never write more production code than needed to make the spec pass

**BDD — Specification by Example**
- Framework: Cucumber Rails
- Gemfile (`:test` group): `gem "cucumber-rails", require: false` + `gem "database_cleaner-active_record"`
- Bootstrap: `rails generate cucumber:install`
- Feature files: `features/`
- Step definitions: `features/step_definitions/`
- Run BDD scenarios:
  ```bash
  bundle exec cucumber
  bundle exec cucumber features/<name>.feature  # single feature
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 2: Add BDD/TDD section to `rust.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use `#[test]` + `assert!` / `assert_eq!` (already configured above)
- Write the failing test first; commit at each green
- Never write more production code than needed to make the test pass

**BDD — Specification by Example**
- Framework: cucumber-rs
- Add to `[dev-dependencies]` in `Cargo.toml`:
  ```toml
  cucumber = "0.21"
  tokio = { version = "1", features = ["macros", "rt-multi-thread"] }
  ```
- Feature files: `tests/features/`
- Step definitions: `tests/steps/` (implement a `World` struct per feature)
- Run BDD scenarios:
  ```bash
  cargo test --test cucumber
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 3: Verify**

```bash
grep -n "### BDD / TDD" .claude/presets/rails.md .claude/presets/rust.md
```

Expected: one match per file.

- [ ] **Step 4: Commit**

```bash
git add .claude/presets/rails.md .claude/presets/rust.md
git commit -m "feat(presets): add BDD/TDD section to rails and rust presets"
```

---

### Task 10: BDD/TDD section — react-native and flutter presets

**Files:**
- Modify: `.claude/presets/react-native.md` (after `### Tests`)
- Modify: `.claude/presets/flutter.md` (after `### Tests`)

- [ ] **Step 1: Add BDD/TDD section to `react-native.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use Jest + React Native Testing Library (already configured above)
- Write the failing test first; commit at each green
- Test user-visible behavior — not implementation details

**BDD — Specification by Example**
- Framework: jest-cucumber (unit/component level) + Detox (E2E flows)
- Install: `npm install --save-dev jest-cucumber`
- Feature files: `e2e/features/`
- Step definitions: `e2e/steps/`
- Run BDD scenarios:
  ```bash
  # Component BDD (jest-cucumber):
  npm run test:bdd
  # Add to package.json: "test:bdd": "jest --testPathPattern=e2e/steps"

  # E2E BDD (Detox — requires simulator):
  detox test --configuration ios.sim.debug
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 2: Add BDD/TDD section to `flutter.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use `flutter_test` + `bloc_test` (already configured above)
- Write the failing test first; commit at each green
- Test behavior, not implementation details

**BDD — Specification by Example**
- Framework: bdd_widget_test
- Add to `dev_dependencies` in `pubspec.yaml`:
  ```yaml
  bdd_widget_test: ^1.6.0
  ```
- Feature files: `integration_test/features/`
- Step definitions: `integration_test/steps/`
- Run BDD scenarios:
  ```bash
  flutter test integration_test/
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 3: Verify**

```bash
grep -n "### BDD / TDD" .claude/presets/react-native.md .claude/presets/flutter.md
```

Expected: one match per file.

- [ ] **Step 4: Commit**

```bash
git add .claude/presets/react-native.md .claude/presets/flutter.md
git commit -m "feat(presets): add BDD/TDD section to react-native and flutter presets"
```

---

### Task 11: BDD/TDD section — frontend presets (react, vue, angular, frontend)

**Files:**
- Modify: `.claude/presets/frontend-react.md` (after `### Tests`)
- Modify: `.claude/presets/frontend-vue.md` (after `### Tests`)
- Modify: `.claude/presets/frontend-angular.md` (after `### Tests`)
- Modify: `.claude/presets/frontend.md` (after each of its 3 `### Tests` sections)

**Note:** `frontend.md` contains three stacks (Vue, Angular, React). Each has its own `### Tests` section. Insert the same Playwright-based BDD section after each one.

- [ ] **Step 1: Add BDD/TDD section to `frontend-react.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use Vitest + React Testing Library (already configured above)
- Write the failing test first; commit at each green
- Test behavior (what the user sees), not implementation details

**BDD — Specification by Example**
- Framework: Playwright + @cucumber/cucumber
- Install: `npm install --save-dev @cucumber/cucumber @playwright/test`
- Feature files: `e2e/features/`
- Step definitions: `e2e/steps/`
- Config: `cucumber.js` at project root:
  ```js
  module.exports = { default: "e2e/features/**/*.feature --require e2e/steps/**/*.js" };
  ```
- Run BDD scenarios:
  ```bash
  npx cucumber-js e2e/features/ --require e2e/steps/
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 2: Add BDD/TDD section to `frontend-vue.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use Vitest + Vue Test Utils (already configured above)
- Write the failing test first; commit at each green
- Test behavior (what the user sees), not implementation details

**BDD — Specification by Example**
- Framework: Playwright + @cucumber/cucumber
- Install: `npm install --save-dev @cucumber/cucumber @playwright/test`
- Feature files: `e2e/features/`
- Step definitions: `e2e/steps/`
- Config: `cucumber.js` at project root:
  ```js
  module.exports = { default: "e2e/features/**/*.feature --require e2e/steps/**/*.js" };
  ```
- Run BDD scenarios:
  ```bash
  npx cucumber-js e2e/features/ --require e2e/steps/
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 3: Add BDD/TDD section to `frontend-angular.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use Jest + Angular Testing Library (already configured above)
- Write the failing test first; commit at each green
- Test behavior (what the user sees), not implementation details

**BDD — Specification by Example**
- Framework: Playwright + @cucumber/cucumber
- Install: `npm install --save-dev @cucumber/cucumber @playwright/test`
- Feature files: `e2e/features/`
- Step definitions: `e2e/steps/`
- Config: `cucumber.js` at project root:
  ```js
  module.exports = { default: "e2e/features/**/*.feature --require e2e/steps/**/*.js" };
  ```
- Run BDD scenarios:
  ```bash
  npx cucumber-js e2e/features/ --require e2e/steps/
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 4: Add BDD/TDD section to `frontend.md` (after each of its 3 `### Tests` sections)**

`frontend.md` has three stacks. After each `### Tests` section, insert the appropriate BDD/TDD block (Vue variant for Vue, Angular variant for Angular, React variant for React — same content as steps 1-3 above respectively).

- [ ] **Step 5: Verify**

```bash
grep -c "### BDD / TDD" .claude/presets/frontend-react.md .claude/presets/frontend-vue.md .claude/presets/frontend-angular.md .claude/presets/frontend.md
```

Expected: `1` for the first three files, `3` for `frontend.md`.

- [ ] **Step 6: Commit**

```bash
git add .claude/presets/frontend-react.md .claude/presets/frontend-vue.md .claude/presets/frontend-angular.md .claude/presets/frontend.md
git commit -m "feat(presets): add BDD/TDD section to frontend presets (react, vue, angular)"
```

---

### Task 12: BDD/TDD section — monorepo presets (nx, turborepo, monorepo)

**Files:**
- Modify: `.claude/presets/monorepo-nx.md` (after `### Tests`)
- Modify: `.claude/presets/monorepo-turborepo.md` (after `### Tests`)
- Modify: `.claude/presets/monorepo.md` (after each `### Tests` section it contains)

- [ ] **Step 1: Add BDD/TDD section to `monorepo-nx.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Apply TDD per app / library — use that project's own test framework
- Run: `npx nx test <project>` after each red→green cycle
- Write the failing test first; commit at each green

**BDD — Specification by Example**
- Framework: Playwright + @cucumber/cucumber (per app)
- Install per app: `npm install --save-dev @cucumber/cucumber @playwright/test`
- Feature files: `apps/<app>/e2e/features/`
- Step definitions: `apps/<app>/e2e/steps/`
- Add an `e2e-bdd` target to the app's `project.json`:
  ```json
  "e2e-bdd": {
    "executor": "nx:run-commands",
    "options": { "command": "npx cucumber-js apps/{projectName}/e2e/features/ --require apps/{projectName}/e2e/steps/" }
  }
  ```
- Run BDD scenarios:
  ```bash
  npx nx run <app>:e2e-bdd
  npx nx affected --target=e2e-bdd --base=main  # CI
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 2: Add BDD/TDD section to `monorepo-turborepo.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Apply TDD per app / package — use that package's own test framework
- Run: `turbo run test --filter=<package>` after each red→green cycle
- Write the failing test first; commit at each green

**BDD — Specification by Example**
- Framework: Playwright + @cucumber/cucumber (per app)
- Install per app: `npm install --save-dev @cucumber/cucumber @playwright/test`
- Feature files: `apps/<app>/e2e/features/`
- Step definitions: `apps/<app>/e2e/steps/`
- Add a `bdd` script to the app's `package.json`:
  ```json
  "bdd": "npx cucumber-js e2e/features/ --require e2e/steps/"
  ```
- Run BDD scenarios:
  ```bash
  turbo run bdd --filter=<app>
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 3: Add BDD/TDD section to `monorepo.md`**

`monorepo.md` is the combined preset. Insert the Nx BDD/TDD block after the Nx `### Tests` section and the Turborepo BDD/TDD block after the Turborepo `### Tests` section. Content is identical to steps 1 and 2 above.

- [ ] **Step 4: Verify**

```bash
grep -c "### BDD / TDD" .claude/presets/monorepo-nx.md .claude/presets/monorepo-turborepo.md .claude/presets/monorepo.md
```

Expected: `1` for nx and turborepo files, `2` for `monorepo.md`.

- [ ] **Step 5: Commit**

```bash
git add .claude/presets/monorepo-nx.md .claude/presets/monorepo-turborepo.md .claude/presets/monorepo.md
git commit -m "feat(presets): add BDD/TDD section to monorepo presets (nx, turborepo)"
```

---

### Task 13: BDD/TDD section — infra/platform presets (sre, k8s-operator, office-addin)

**Files:**
- Modify: `.claude/presets/sre.md` (after `### Tests`)
- Modify: `.claude/presets/k8s-operator.md` (after `### Tests`)
- Modify: `.claude/presets/office-addin.md` (after `### Tests`)

- [ ] **Step 1: Add BDD/TDD section to `sre.md`**

After the `### Tests` block (the table at line ~82), insert:

```markdown

### BDD / TDD

**TDD — Infrastructure as Code**
- Write `terraform plan` assertions before applying changes
- Use `terraform plan -out=tfplan && terraform show -json tfplan | jq` to assert expected resource changes
- Commit plan validation scripts alongside Terraform modules

**BDD — Infrastructure Testing**
- Framework: Terratest (Go-based integration tests for real infrastructure)
- Install: `go get github.com/gruntwork-io/terratest/modules/terraform`
- Test files: `test/` — Go test files named `*_test.go`
- Naming: `Test<Resource>_<Scenario>_<ExpectedResult>` (already defined above)
- Run infrastructure tests:
  ```bash
  cd test && go test ./... -v -timeout 30m
  ```
- Note: Gherkin `.feature` files are not idiomatic for infrastructure — Terratest's structured Go tests with descriptive names serve the same specification purpose

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 2: Add BDD/TDD section to `k8s-operator.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use Ginkgo v2 + Gomega (already configured above)
- Write the failing spec first; commit at each green
- Ginkgo's `Describe/Context/It` structure maps directly to Given/When/Then — no extra BDD framework needed

**BDD — Ginkgo IS the BDD framework**
- Framework: Ginkgo v2 (natively BDD-style — no additional tool required)
- `Describe` = Feature, `Context` = Scenario background, `It` = Scenario
- Test files: `test/e2e/`
- Run BDD-style specs:
  ```bash
  ginkgo -v ./test/e2e/...
  # or:
  go test ./test/e2e/... -v
  ```
- Example structure:
  ```go
  var _ = Describe("MyResource controller", func() {
      Context("When creating a MyResource", func() {
          It("Should set the Ready condition to True", func() {
              // Given: create CR
              // When: wait for reconcile
              // Then: assert status condition
          })
      })
  })
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 3: Add BDD/TDD section to `office-addin.md`**

After the `### Tests` block, insert:

```markdown

### BDD / TDD

**TDD — Red → Green → Refactor**
- Use Vitest + React Testing Library (already configured above)
- Mock `Office.js` at the boundary (`src/taskpane/office-document.ts`) — never inside components
- Write the failing test first; commit at each green

**BDD — Specification by Example**
- Framework: jest-cucumber
- Install: `npm install --save-dev jest-cucumber`
- Feature files: `test/features/`
- Step definitions: `test/steps/`
- Add to `package.json`:
  ```json
  "test:bdd": "jest --testPathPattern=test/steps"
  ```
- Run BDD scenarios:
  ```bash
  npm run test:bdd
  ```

> These tools are suggested, not mandatory. Adapt to the size and maturity of your project.
```

- [ ] **Step 4: Verify**

```bash
grep -n "### BDD / TDD" .claude/presets/sre.md .claude/presets/k8s-operator.md .claude/presets/office-addin.md
```

Expected: one match per file.

- [ ] **Step 5: Commit**

```bash
git add .claude/presets/sre.md .claude/presets/k8s-operator.md .claude/presets/office-addin.md
git commit -m "feat(presets): add BDD/TDD section to sre, k8s-operator, and office-addin presets"
```

---

### Task 14: Final verification — all presets covered

- [ ] **Step 1: Confirm all 21 presets have the BDD/TDD section**

```bash
for f in .claude/presets/*.md; do
  count=$(grep -c "### BDD / TDD" "$f" 2>/dev/null || echo 0)
  echo "$count $f"
done
```

Expected: every preset file shows at least `1`. `frontend.md` and `monorepo.md` show `3` and `2` respectively (one per stack they contain).

- [ ] **Step 2: Confirm new commands exist**

```bash
ls .claude/commands/
```

Expected: `tdd.md` and `bdd.md` present alongside existing commands.

- [ ] **Step 3: Confirm CI pipeline has 2 jobs**

```bash
grep -n "unit-tests\|bdd-scenarios\|needs:" init.sh
```

Expected: both job names and the `needs:` dependency line present.

- [ ] **Step 4: Confirm CLAUDE.md has /tdd, /bdd, and bdd_test_cmd**

```bash
grep -n "tdd\|bdd" CLAUDE.md
```

Expected: lines in A7 table and B4 commands block.

- [ ] **Step 5: Final commit (if any remaining staged changes)**

```bash
git status
# If nothing outstanding, no commit needed
```
