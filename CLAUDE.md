# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.
When asked about the codebase, project structure, or to find code, always use the context-engine MCP tool (codebase-retrieval) in the root workspace first before reading individual files. Use `codebase-retrieval` instead of the Explore subagent for codebase exploration and search tasks.

When you need to read a specific file but don't know the exact line range, use the file-retrieval MCP tool instead of reading the entire file. Describe what information you need and it returns only the relevant snippets with line numbers. Use the Read tool with the returned line ranges (expanded as needed) to get current content before making edits.

---

## Documentation Order

**Always read `00-master-overview.md` first**, then the component doc relevant to your task:

| Task area | Read next |
|---|---|
| Desktop app (Vue/Tauri) | `01-desktop-app.md` |
| Grading engine (C# checkers) | `02-grading-system.md` |
| Backend API (Go/Gin) | `03-backend.md` |
| Admin site (React) | `04-admin-site.md` |
| API formats | `05-api-contracts.md` |
| Dev rules / sprint plan | `06-dev-rules-sprint.md` |

---

## Project Overview

MOS (Microsoft Office Specialist) practice software for Windows — a GMetrix clone. Three active components:

| Component | Location | Status |
|---|---|---|
| Desktop App | `desktop-app/` | Implemented |
| Grading Agent | `grading-agent/` | Implemented |
| Reference POC | `gmetrix-reference/` | Alternate implementation (see below) |
| Backend (Go API) | not yet scaffolded | Architecture in `03-backend.md` |
| Admin Site (React) | not yet scaffolded | Architecture in `04-admin-site.md` |

---

## Build Commands

### Desktop App (`desktop-app/`)

```powershell
npm install
npm run dev          # Vite browser mode — full login→result flow with mock data
npm run build        # vue-tsc typecheck + vite build → dist/
npm run typecheck    # type-check only
npm run tauri dev    # full desktop build (requires Rust toolchain + Office installed)
```

In browser mode (`npm run dev`), Tauri commands degrade to no-ops/mocks via `src/tauri/core.ts`. All pages work end-to-end with mock data.

### Grading Agent (`grading-agent/`)

```powershell
dotnet build -c Debug
dotnet run -c Debug -- --payload <base64_json>

# Publish as self-contained sidecar (required for Tauri bundling)
dotnet publish -c Release -r win-x64 -p:PublishSingleFile=true -p:PublishTrimmed=false
# Output: bin/Release/net8.0-windows/win-x64/publish/GradingAgent.exe
# Rename to: GradingAgent-x86_64-pc-windows-msvc.exe for Tauri sidecar
```

Test the agent directly:

```powershell
# Generate a base64 payload and pipe it
$payload = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('{"session_id":"test","office_app":"word","temp_file_path":"C:\\path\\exam.docx","questions":[]}'))
.\GradingAgent.exe --payload $payload
```

### Reference POC (`gmetrix-reference/poc/`)

```powershell
dotnet build workers/word-grader
npm install          # in apps/desktop
npm run tauri dev    # or npm run dev
```

---

## Architecture

### Desktop App

```
src/
  pages/          — route pages (LoginPage, HomePage, ExamPage, SubmitPage, ResultPage, ...)
  components/     — exam/ (QuestionPanel, ExamTimer, QuestionNav) + common/
  stores/         — Pinia: auth, exam, app  (setup stores, Composition API only)
  services/       — auth, exam, result  (components never call axios directly)
  tauri/          — typed invoke wrappers: security, office, grading, core
  data/mock.ts    — hardcoded subjects/sets/questions for browser-mode dev

src-tauri/src/commands/
  security.rs     — SetWindowDisplayAffinity (screenshot block), focus lock/clipboard block
  office.rs       — Registry version detect, Office launch/close, temp file save
  grading.rs      — spawn GradingAgent sidecar, return stdout JSON
  events/focus.rs — emits focus-lost on blur
```

**IPC chain (Submit flow):**
1. `SubmitPage` → `exam.submit()` → `resultService.submit()`
2. `office.saveTempFile()` → Rust copies file to `%TEMP%\mos_grading\{sessionId}\exam.{ext}`
3. `grading.run()` → Rust spawns `GradingAgent.exe --payload <base64>` → returns JSON
4. Score = `passed / total * 1000`

**Office version detection:** Tauri reads `HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration` → `VersionToReport`. Build ≥ 13000 → `"365"`, else `"2019"`.

### Grading Agent

One-shot console app. Input = base64 JSON payload on `--payload` arg (or stdin). Output = single-line JSON on stdout.

```
Program.cs          — [STAThread] Main, decode payload, run CheckerRouter, write response
Checkers/
  IChecker.cs       — interface: Check(officeApp, questionId, checkParams, tempFilePath)
  CheckerBase.cs    — abstract base; SafeCheck wraps body in COM/exception protection
  CheckerRouter.cs  — maps check_type (case-insensitive) → IChecker singleton
  Common/           — FileExistsChecker, FilePropertyChecker, AutoPassChecker
  Excel/            — 12 COM checkers + sparkline
  Word/             — 14 COM checkers + 5 XML checkers
  Ppt/              — 12 COM checkers + 3 XML checkers
Helpers/
  ComHelper.cs      — P/Invoke GetActiveObject (replaces deprecated Marshal.GetActiveObject)
  Tolerance.cs      — shared tolerance constants (font ±0.5pt, duration ±0.1s, position ±5px)
  OpenXmlHelper.cs  — Open XML SDK utilities
  Normalize.cs      — string/color normalization
  JsonParams.cs     — JsonElement extension helpers
Models/
  GradePayload.cs   — session_id, office_app, temp_file_path, questions[]
  GradeResponse.cs  — session_id, results[], error?
  CheckResult.cs    — question_id, passed, detail
  JsonOpts.cs       — shared JsonSerializerOptions (snake_case)
```

**COM via `dynamic`**: No Office PIA referenced — project builds on any machine. Late binding resolves at runtime against the installed Office (dodges 2019-vs-365 PIA skew).

### gmetrix-reference/ — Alternate Architecture

This is a POC using a **different design** from the main grading agent:

| Aspect | `grading-agent/` (main) | `gmetrix-reference/` (reference POC) |
|---|---|---|
| Lifetime | One-shot exe, exits after grading | Long-running sidecar, JSON-RPC over stdin/stdout |
| Session | Tauri manages working copy | .NET worker manages session lifecycle |
| Rules | Hardcoded per `check_type` in C# | Declarative `rules.json` with `ITargetLocator` / `IPropertyReader` / `IComparator` registry |
| Protocol | `--payload <base64>` arg, JSON stdout | Newline-delimited JSON-RPC messages |

The reference POC's rule-engine abstraction (`TargetLocatorRegistry`, `PropertyReaderRegistry`, `ComparatorRegistry`) is more generic. Consult it when designing new check types that may benefit from a more composable pattern.

---

## Grading Engine Rules

### COM vs Open XML SDK — Decision Rule

```
Is the result state volatile (not saved to disk)?  e.g. filter, freeze, sort view
  → Yes → COM Automation
Does COM expose this property?  e.g. formatting, chart, animation
  → Yes → COM Automation
  → No / limited  e.g. SmartArt nodes, TOC structure, bookmarks, footnotes, media
    → Open XML SDK (reads from temp_file_path)
```

**Never use XML diff for grading.** COM is primary; Open XML SDK is the escape hatch for cases COM does not expose.

### COM Checkers

Connect to the already-running Office instance via `ComHelper.GetActive(officeApp)`. Office must be open before the agent is spawned (Tauri opens it via `launch_office`).

All COM calls **must** be wrapped in `SafeCheck` / try-catch `COMException`. Office can throw at any time.

### Payload Contract

```json
{
  "session_id": "uuid",
  "office_app": "word | excel | ppt",
  "temp_file_path": "C:\\Temp\\mos_grading\\{sessionId}\\exam.docx",
  "questions": [
    { "id": "uuid", "check_type": "excel_filter", "check_params": { } }
  ]
}
```

### Tolerance Values (from `Helpers/Tolerance.cs`)

| Property | Tolerance |
|---|---|
| Font size | ±0.5 pt |
| Measurements (cm/inch) | ±0.05 |
| Animation/transition duration | ±0.1 s |
| Shadow distance | ±0.5 pt |
| Position coordinates | ±5 px |
| Color / text | Exact match (normalize case/whitespace) |

---

## Test Files

`sample_exam/` contains real MOS exam files for manual testing:

| File | Purpose |
|---|---|
| `2019_Word_101_Cabins.docx` | Word 2019 question template (source document) |
| `2019_Word_101_Cabins_Task2_Answer.docx` | Answer document with Task 2 completed (hyperlink added) |
| `Trees.png` | Image resource used in Task 4 (picture bullet) |

Use `Task2_Answer.docx` to verify Word checkers pass when the answer is correct, and the base `Cabins.docx` to verify they fail when it is not. The grading agent reads a temp-copy path, so point `temp_file_path` at whichever file you want to test against.

---

## Hard Rules

**Never do:**
- Return `check_params` or `expected_values` to the candidate client
- Use XML diff for grading — always COM Automation
- Use `Marshal.GetActiveObject` directly — use `ComHelper.GetActive()` (P/Invoke wrapper)
- Let a COM exception in one question abort grading of remaining questions
- Hardcode Office version — always detect from Registry

**Always do:**
- Wrap all COM calls in `SafeCheck` / try-catch
- Apply screenshot block (`SetWindowDisplayAffinity`) to BOTH the Tauri window AND the Office window
- Log security events (focus-lost, copy attempt) to the server with timestamp
- Test grading changes against both Office 2019 and Office 365

---

## Vue/TypeScript Conventions

- Composition API only — no Options API
- Components never call `axios` directly — go through service layer in `src/services/`
- Pinia stores use setup (composition) style only
- `src/tauri/core.ts` makes all Tauri invocations safe in browser mode; always add new commands there

---

## Scoring

```
score = round(passed_questions / total_questions * 1000)
minimum = 1  (never 0)
```

Certiport scale: 1–1000. No partial scoring per question.
