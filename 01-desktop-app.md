# Desktop App — Tauri + Vue + C# COM Agent
> Windows only (.exe). Candidate cài trên máy, tích hợp Office thật.

---

## 1. Tech Stack

| Layer | Technology | Nhiệm vụ |
|---|---|---|
| Shell | Tauri 2 (Rust) | OS security, launch Office, build .exe |
| UI | Vue 3 + TypeScript + Pinia | Toàn bộ giao diện candidate |
| Styling | Tailwind CSS | Utility-first, không dùng component lib nặng |
| HTTP | Axios + interceptor | Gọi Go API, tự gắn JWT |
| Grading | C# .NET 8 + COM Interop | Đọc Office Object Model trực tiếp |
| IPC | Tauri commands (`invoke`) | Vue ↔ Rust ↔ C# |

---

## 2. Cấu Trúc Thư Mục

```
desktop-app/
├── src/                          # Vue app
│   ├── pages/
│   │   ├── LoginPage.vue
│   │   ├── HomePage.vue
│   │   ├── SubjectSelectPage.vue
│   │   ├── ExamPage.vue
│   │   ├── SubmitPage.vue
│   │   ├── ResultPage.vue
│   │   └── CompletedTestsPage.vue
│   ├── components/
│   │   ├── exam/
│   │   │   ├── QuestionPanel.vue  # Hiển thị câu hỏi + hints
│   │   │   ├── ExamTimer.vue      # Countdown (Testing mode)
│   │   │   └── QuestionNav.vue    # Navigate giữa các câu
│   │   └── common/
│   │       ├── AppButton.vue
│   │       └── AppModal.vue
│   ├── stores/
│   │   ├── auth.store.ts          # User, JWT, registered subjects
│   │   ├── exam.store.ts          # Session, questions, current Q, answers
│   │   └── app.store.ts           # Office version, app state
│   ├── services/
│   │   ├── auth.service.ts
│   │   ├── exam.service.ts
│   │   └── result.service.ts
│   └── tauri/
│       ├── security.ts            # Wrappers cho Tauri security commands
│       ├── office.ts              # Wrappers cho Tauri Office commands
│       └── grading.ts             # Trigger C# grading agent
│
├── src-tauri/                     # Rust / Tauri
│   ├── src/
│   │   ├── main.rs
│   │   ├── commands/
│   │   │   ├── security.rs        # Screenshot block, hotkey, focus
│   │   │   ├── office.rs          # Launch Office, detect version
│   │   │   └── grading.rs         # Spawn C# grading process
│   │   └── events/
│   │       └── focus.rs           # Focus lost events
│   └── Cargo.toml
│
└── grading-agent/                 # C# project
    ├── GradingAgent.csproj
    ├── Program.cs                 # Entry point: nhận args, run grading
    ├── Graders/
    │   ├── WordGrader.cs
    │   ├── ExcelGrader.cs
    │   └── PptGrader.cs
    ├── Checkers/                  # Per check_type handlers
    │   ├── Word/
    │   │   ├── WordRangeFormatChecker.cs
    │   │   ├── WordParagraphStyleChecker.cs
    │   │   ├── WordPageLayoutChecker.cs
    │   │   ├── WordTableChecker.cs
    │   │   ├── WordFindTextChecker.cs
    │   │   ├── WordHeaderFooterChecker.cs
    │   │   ├── WordFilePropertyChecker.cs
    │   │   ├── WordSectionBreakChecker.cs
    │   │   └── WordListChecker.cs
    │   ├── Excel/
    │   │   ├── ExcelCellValueChecker.cs
    │   │   ├── ExcelCellFormatChecker.cs
    │   │   ├── ExcelTableChecker.cs
    │   │   ├── ExcelChartChecker.cs
    │   │   ├── ExcelNamedRangeChecker.cs
    │   │   ├── ExcelFilterChecker.cs
    │   │   ├── ExcelSortChecker.cs
    │   │   ├── ExcelFreezeChecker.cs
    │   │   ├── ExcelPrintChecker.cs
    │   │   └── ExcelConditionalFmtChecker.cs
    │   └── Ppt/
    │       ├── PptSlideChecker.cs
    │       ├── PptShapeEffectChecker.cs
    │       ├── PptShapePositionChecker.cs
    │       ├── PptAnimationChecker.cs
    │       ├── PptTransitionChecker.cs
    │       ├── PptChartChecker.cs
    │       ├── PptSmartArtChecker.cs
    │       ├── PptFilePropertyChecker.cs
    │       ├── PptSectionChecker.cs
    │       └── PptMasterChecker.cs
    └── Models/
        ├── GradeRequest.cs
        ├── GradeResponse.cs
        └── CheckResult.cs
```

---

## 3. Màn Hình & Usecase

### 3.1 LoginPage
- Form username + password
- Gọi `POST /api/v1/auth/login`
- Nhận JWT → lưu Pinia + localStorage
- Redirect HomePage

### 3.2 HomePage — 6 Tiles
```
┌─────────────┐ ┌─────────────┐ ┌─────────────┐
│  New Test   │ │ Resume Test │ │  Completed  │
│             │ │             │ │    Tests    │
└─────────────┘ └─────────────┘ └─────────────┘
┌─────────────┐ ┌─────────────┐ ┌─────────────┐
│ Redeem Code │ │   Profile   │ │  Settings   │
└─────────────┘ └─────────────┘ └─────────────┘
```
- Chỉ hiện môn đã đăng ký
- Sắp xếp: Specialist trước, Expert sau

### 3.3 SubjectSelectPage
- Step 1: Chọn môn (từ registered subjects)
- Step 2: Chọn đề (active exam set của tháng)
- Step 3: Chọn mode: Training | Testing
- KHÔNG có bước chọn ngôn ngữ

### 3.4 ExamPage — Core UI
```
┌─────────────────────────────────────────────────┐
│  Word 2019    Question 3 / 26    [45:23] ⏱     │
├─────────────────────────────────────────────────┤
│                                                 │
│  Nội dung câu hỏi hiển thị ở đây               │
│  (fetch từ API, render markdown)                │
│                                                 │
├─────────────────────────────────────────────────┤
│  [Hints ▼]    [Go to Q ▼]    [Save & Exit]     │
│  ← Previous                       Next →       │
└─────────────────────────────────────────────────┘
```

**Rules ExamPage:**
- Khi mount: gọi `security.blockScreenshot()` + `security.lockFocus()`
- Training mode: hiện nút Hints (collapsible)
- Testing mode: ẩn Hints, timer đếm ngược
- Navigate câu: KHÔNG reload Office file — chỉ update question panel
- Mỗi câu có state: `unanswered | in_progress | completed`

### 3.5 SubmitPage
- **Không popup** — navigate sang trang mới
- Hiện danh sách tất cả câu + trạng thái
- Nút "Submit" ở cuối trang
- Khi submit: trigger C# grading agent → chờ kết quả qua WebSocket

### 3.6 ResultPage
- Điểm tổng (thang 1–1000)
- Pass/Fail per câu
- Training mode: hiện câu đúng/sai + hints
- Testing mode: chỉ hiện điểm tổng và breakdown topic

---

## 4. Tauri Commands (Rust)

### security.rs
```
block_screenshot()        → SetWindowDisplayAffinity cho Tauri + Office window
unblock_screenshot()      → Remove affinity
lock_focus()              → set_always_on_top(true) + spawn keyboard hook thread
unlock_focus()            → set_always_on_top(false) + kill hook thread
on_focus_lost(callback)   → Emit event khi window mất focus
block_clipboard()         → Clear + disable clipboard
unblock_clipboard()       → Re-enable clipboard
```

### office.rs
```
detect_office_version()   → Đọc Registry → "2019" | "365" | error
launch_office(app, path)  → Open Word/Excel/PPT với question file
protect_office_window()   → SetWindowDisplayAffinity cho Office window
close_office()            → Kill Office process sau khi nộp bài
save_temp_file(path)      → Save copy student file vào temp dir (nếu cần)
```

### grading.rs
```
run_grading(payload)      → Spawn GradingAgent.exe với JSON payload
                          → Đợi output JSON kết quả
                          → Trả về GradeResponse[]
```

---

## 5. C# COM Grading Agent

### Cách hoạt động
```
Tauri gọi: GradingAgent.exe --payload "base64_encoded_json"

Payload format:
{
  "session_id": "uuid",
  "office_app": "word" | "excel" | "ppt",
  "questions": [
    {
      "id": "uuid",
      "check_type": "excel_filter",
      "check_params": { ... }
    }
  ]
}

Output (stdout):
{
  "session_id": "uuid",
  "results": [
    {
      "question_id": "uuid",
      "passed": true | false,
      "detail": "optional debug info"
    }
  ]
}
```

### COM Connection
```csharp
// Kết nối vào Office đang chạy
// KHÔNG mở file mới — Office đã được Tauri mở sẵn
public static Application GetActiveExcel() =>
    (Excel.Application)Marshal.GetActiveObject("Excel.Application");

public static Application GetActiveWord() =>
    (Word.Application)Marshal.GetActiveObject("Word.Application");

public static Application GetActivePpt() =>
    (PowerPoint.Application)Marshal.GetActiveObject("PowerPoint.Application");
```

### CheckResult Model
```csharp
public class CheckResult {
    public string QuestionId { get; set; }
    public bool Passed { get; set; }
    public string Detail { get; set; }  // Debug only, không show candidate
}
```

---

## 6. IPC Flow: Vue → Tauri → C# → Go API

```
1. Candidate click "Submit"
2. Vue gọi: invoke('run_grading', { payload })
3. Tauri Rust: spawn GradingAgent.exe với payload
4. C# Agent: Marshal.GetActiveObject → đọc Office
5. C# Agent: per câu chạy đúng checker
6. C# Agent: return JSON kết quả qua stdout
7. Tauri Rust: parse stdout → trả về Vue
8. Vue: POST /api/v1/sessions/:id/submit với results
9. Go API: lưu DB → emit WebSocket
10. Vue: nhận WebSocket → navigate ResultPage
```

---

## 7. State Management (Pinia)

### auth.store.ts
```typescript
interface AuthState {
  user: { id: string; username: string; fullName: string } | null
  token: string | null
  officeVersion: '2019' | '365' | null  // detect khi startup
  registeredSubjects: Subject[]
}
```

### exam.store.ts
```typescript
interface ExamState {
  sessionId: string | null
  subjectId: string | null
  examSetId: string | null
  mode: 'training' | 'testing'
  questions: Question[]
  currentIndex: number
  questionStates: Record<string, 'unanswered' | 'in_progress' | 'completed'>
  timeRemaining: number        // Testing mode, -1 = no limit
  startedAt: Date | null
}
```

---

## 8. Rules Bắt Buộc Khi Code

### Vue/TypeScript
- [ ] Composition API only — không dùng Options API
- [ ] Không gọi `axios` trực tiếp trong component — qua service layer
- [ ] Không hardcode strings — dùng constants
- [ ] Không log câu hỏi hay expected values ra console
- [ ] Gọi `blockScreenshot()` và `lockFocus()` TRƯỚC khi render câu hỏi

### Rust/Tauri
- [ ] Mỗi OS command tách file riêng
- [ ] Tất cả commands trả `Result<T, String>`
- [ ] Không panic trong production
- [ ] Test screenshot block trên cả Windows 10 và 11

### C# COM Agent
- [ ] Wrap toàn bộ COM calls trong try/catch — COM có thể throw bất cứ lúc nào
- [ ] Không giữ COM reference quá lâu — release sau khi dùng
- [ ] Log detail về COM errors để debug
- [ ] Test với cả Office 2019 và Office 365

### Security
- [ ] Screenshot block PHẢI áp dụng cho cả Tauri window VÀ Office window
- [ ] Focus lost PHẢI được log lên server với timestamp
- [ ] Clipboard PHẢI bị disable trong ExamPage
- [ ] File save PHẢI bị chặn trừ khi câu hỏi yêu cầu lưu
