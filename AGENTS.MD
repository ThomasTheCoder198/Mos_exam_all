# Repository Guidelines

## Project Structure & Module Organization

This repository is a Windows MOS practice system. Read `00-master-overview.md` first, then the component document for your task: `01-desktop-app.md`, `02-grading-system.md`, `03-backend.md`, `04-admin-site.md`, `05-api-contracts.md`, or `06-dev-rules-sprint.md`.

- `desktop-app/`: Vue 3 + TypeScript candidate app in a Tauri 2 shell. Frontend code lives in `src/`; Rust commands live in `src-tauri/src/commands/`.
- `grading-agent/`: .NET 8 Windows console sidecar for local Office grading. Checkers are grouped under `Checkers/Common`, `Checkers/Word`, `Checkers/Excel`, and `Checkers/Ppt`.
- `gmetrix-reference/`: alternate reference implementation and research POC. Treat it as guidance, not the main architecture. Its grading approach is different: longer-lived worker, JSON-RPC, and more declarative rule registries.
- `sample_exam/`: source DOCX sample files and image resources for manual grading tests.

## Build, Test, and Development Commands

Desktop app:

```powershell
cd desktop-app
npm install
npm run dev        # Vite browser mode with mocked Tauri/grading
npm run build      # vue-tsc typecheck + Vite build
npm run typecheck  # typecheck only
npm run tauri dev  # full desktop mode; requires Rust and Office
```

Grading agent:

```powershell
cd grading-agent
dotnet build -c Debug
dotnet run -c Debug -- --payload <base64_json>
dotnet publish -c Release -r win-x64 -p:PublishSingleFile=true -p:PublishTrimmed=false
```

## Coding Style & Naming Conventions

Use Vue Composition API only. Keep API calls in `desktop-app/src/services/`; components should not call `axios` directly. Pinia stores use setup-style stores. Add new Tauri invoke wrappers through `desktop-app/src/tauri/core.ts` so browser mode remains safe.

C# checkers should be named by app and behavior, for example `WordHyperlinkChecker` or `ExcelFilterChecker`. Register new `check_type` handlers in `CheckerRouter`.

## Testing Guidelines

For grading changes, test pass, fail, COM exception, and Office-not-open behavior. Use `sample_exam/` and `grading-agent/TestData/` documents. COM behavior must be manually verified on Windows with Office 2019 and Office 365 when possible.

## Grading Architecture Rules

COM Automation is primary. Use Open XML SDK only for saved/static content that COM cannot expose well, such as bookmarks, file properties, SmartArt nodes, footnotes, or media. Never use XML diff for grading. Wrap COM access with `SafeCheck` or equivalent exception handling so one failed question does not abort the whole grading run.

## Commit & Pull Request Guidelines

No root Git history is present, so use clear imperative commit messages such as `Add Word hyperlink checker` or `Fix browser-mode grading mock`. PRs should describe the changed component, list verification commands, mention Office version tested, and include screenshots for desktop UI changes.
