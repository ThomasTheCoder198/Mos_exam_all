# MOS Practice — Desktop App (Tauri 2 + Vue 3)

Candidate-facing Windows app. Vue 3 (Composition API) UI inside a Tauri 2 (Rust)
shell that handles OS security, Office launch, and spawning the C# grading agent.

## Scripts

```powershell
npm install
npm run dev        # Vite only (browser) — full flow works with mocked grading
npm run build      # vue-tsc typecheck + vite build -> dist/
npm run tauri dev  # full desktop app (requires Rust toolchain + Office)
```

The app runs in two environments:

- **Browser (`npm run dev`)**: Tauri commands degrade to no-ops / mocks (see
  `src/tauri/core.ts`). Login → Home → SubjectSelect → Exam → Submit → Result
  works end to end with mock data and a deterministic mock grader.
- **Desktop (`npm run tauri dev`)**: real Registry detection, Office launch,
  screenshot block, and the C# `GradingAgent` sidecar.

## Flow

LoginPage (mock auth) → HomePage (6 tiles) → SubjectSelectPage (subject → set →
mode) → ExamPage (questions, timer in testing mode, hints in training mode,
screenshot block on mount) → SubmitPage (review + trigger grading) →
ResultPage (1–1000 score, per-question breakdown in training mode).

## Architecture

- `src/pages` — route pages. `src/components/exam` — QuestionPanel, ExamTimer,
  QuestionNav.
- `src/stores` — Pinia: `auth`, `exam`, `app`. Composition (setup) stores only.
- `src/services` — auth/exam/result. Components never call axios directly;
  `services/http.ts` holds the axios instance + JWT interceptor.
- `src/tauri` — typed wrappers over `invoke`: `security`, `office`, `grading`.
  `core.ts` makes them safe in a browser.
- `src/data/mock.ts` — hardcoded subjects/sets/questions (no backend in scope).

### Grading trigger (`src/tauri/grading.ts` → Rust `run_grading` → C# agent)

1. SubmitPage calls `exam.submit()` → `resultService.submit()`.
2. `office.saveTempFile()` copies the Office file to
   `%TEMP%\mos_grading\{sessionId}\exam.{ext}` (Rust `save_temp_file`).
3. `grading.run()` builds the payload, base64-encodes it, and invokes Rust
   `run_grading`, which spawns the `GradingAgent` sidecar and returns its JSON.
4. Score = `passed / total * 1000`.

## Rust commands (`src-tauri/src/commands`)

- `security.rs` — `block_screenshot` (`SetWindowDisplayAffinity(WDA_EXCLUDEFROMCAPTURE)`,
  applied from the frontend AFTER webview render per WebView2 #841),
  `unblock_screenshot`, `lock_focus`/`unlock_focus` (always-on-top),
  `block_clipboard`/`unblock_clipboard`. **Keyboard hook is intentionally NOT
  implemented** (Tauri #13919) — see module docs.
- `office.rs` — `detect_office_version` (ClickToRun `VersionToReport`, build
  ≥13000 → "365", else "2019"; fallback InstallRoot → "2019"), `launch_office`,
  `close_office`, `save_temp_file`.
- `grading.rs` — `run_grading` spawns the sidecar and returns stdout JSON.
- `events/focus.rs` — emits `focus-lost` on window blur.

## Sidecar

`tauri.conf.json` → `bundle.externalBin: ["binaries/GradingAgent"]`. Publish the
C# agent and copy it with the target-triple suffix; see
`src-tauri/binaries/README.md`.

## Verification status

- `npm install` + `npm run build` (vue-tsc typecheck + vite build) pass clean.
- Rust (`src-tauri`) is written but **not compiled here** — no Rust toolchain on
  the build box. `npm run tauri dev` cannot be verified in this environment.
