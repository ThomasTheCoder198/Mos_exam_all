# Admin Site — React Web App
> Web app quản lý toàn bộ nội dung: đề thi, câu hỏi, users, reports.
> Chỉ dành cho admin — không phải candidate.

---

## 1. Tech Stack

| Layer | Technology | Lý do |
|---|---|---|
| Framework | React 18 + TypeScript | Ecosystem lớn, admin tooling tốt |
| Build | Vite | Nhanh |
| State/Query | TanStack Query (React Query) | Server state, caching |
| State (local) | Zustand | UI state nhẹ hơn Redux |
| Router | React Router v6 | |
| UI Components | shadcn/ui + Radix | Accessible, customizable |
| Styling | Tailwind CSS | |
| Forms | React Hook Form + Zod | Validation |
| Table | TanStack Table | Complex data tables |
| Charts | Recharts | Reports |
| File Upload | react-dropzone | Upload question/answer files |
| HTTP | Axios + interceptor | |
| Code Editor | Monaco Editor | Edit check_params JSON |

---

## 2. Cấu Trúc Thư Mục

```
admin-site/
├── src/
│   ├── pages/
│   │   ├── auth/
│   │   │   └── LoginPage.tsx
│   │   ├── dashboard/
│   │   │   └── DashboardPage.tsx
│   │   ├── subjects/
│   │   │   ├── SubjectListPage.tsx
│   │   │   └── SubjectFormPage.tsx
│   │   ├── exam-sets/
│   │   │   ├── ExamSetListPage.tsx
│   │   │   └── ExamSetDetailPage.tsx
│   │   ├── questions/
│   │   │   ├── QuestionListPage.tsx
│   │   │   └── QuestionFormPage.tsx   ← Form phức tạp nhất
│   │   ├── users/
│   │   │   ├── UserListPage.tsx
│   │   │   └── UserDetailPage.tsx
│   │   ├── access-codes/
│   │   │   └── AccessCodePage.tsx
│   │   └── reports/
│   │       └── ReportsPage.tsx
│   ├── components/
│   │   ├── layout/
│   │   │   ├── AdminLayout.tsx        # Sidebar + header
│   │   │   └── Sidebar.tsx
│   │   ├── questions/
│   │   │   ├── QuestionFileUpload.tsx # Upload docx/xlsx/pptx
│   │   │   ├── CheckParamsEditor.tsx  # Monaco JSON editor
│   │   │   ├── CheckTypeSelector.tsx  # Dropdown + schema helper
│   │   │   └── GradingTestPanel.tsx   # Test grading ngay trong form
│   │   └── common/
│   │       ├── DataTable.tsx
│   │       ├── FilePreview.tsx        # Preview file đã upload
│   │       └── ConfirmDialog.tsx
│   ├── hooks/
│   │   ├── useQuestions.ts
│   │   ├── useExamSets.ts
│   │   └── useUsers.ts
│   └── services/
│       └── api.ts                     # Axios instance + all API calls
```

---

## 3. Màn Hình Chi Tiết

### 3.1 Dashboard
- Tổng số candidate đang active
- Số bài thi trong tháng
- Pass rate per môn
- Chart: bài thi theo ngày (7 ngày gần nhất)

### 3.2 Subject Management
```
List:
- Subject name | Code | App | Version | Level | Active | Actions

Form:
- Name, Code (auto-generate), Office App, Version, Level
- Toggle is_active
```

### 3.3 Exam Set Management
```
List (per subject):
- Exam name | Code | Active month | Status | Questions count | Actions

Detail:
- Thông tin exam set
- List questions (draggable để reorder)
- Nút "Set Active" để activate cho tháng
```

### 3.4 Question Form — QUAN TRỌNG NHẤT

Đây là form phức tạp nhất, admin dùng để tạo/edit câu hỏi:

```
┌────────────────────────────────────────────────────┐
│  Question #3 — Edit                                │
├────────────────────────────────────────────────────┤
│  Order: [3]    Topic: [HOME ▼]    Points: [1]      │
│                                                    │
│  Content (Markdown):                               │
│  ┌──────────────────────────────────────────────┐  │
│  │ Trên trang tính "Exchange Rates", trong các  │  │
│  │ ô B4:D9, định dạng các số để hiển thị 2     │  │
│  │ chữ số thập phân                             │  │
│  └──────────────────────────────────────────────┘  │
│                                                    │
│  Hints (click + để thêm):                          │
│  [1] Home tab → Number group → ...                 │
│  [2] Right-click → Format Cells → ...              │
│                                                    │
│  Grading Type: [Result Only ▼]                     │
│                                                    │
│  Check Type: [excel_range_format ▼]                │
│  ┌── Schema Helper ──────────────────────────────┐ │
│  │  sheet*: string                               │ │
│  │  range*: string (e.g. "B4:D9")               │ │
│  │  expected.number_format: string               │ │
│  └───────────────────────────────────────────────┘ │
│                                                    │
│  Check Params (JSON):                              │
│  ┌──────────────────────────────────────────────┐  │
│  │ {                                            │  │
│  │   "sheet": "Exchange Rates",                 │  │
│  │   "range": "B4:D9",                          │  │
│  │   "expected": {                              │  │
│  │     "number_format": "0.00"                  │  │
│  │   }                                          │  │
│  │ }                                            │  │
│  └──────────────────────────────────────────────┘  │
│                                                    │
│  Question File:   [📎 Exchange_Q3_question.xlsx]   │
│  Answer File:     [📎 Exchange_Q3_answer.xlsx]     │
│                                                    │
│  [🧪 Test Grading]  → Chạy grading với file mẫu   │
│                                                    │
│  [Cancel]                    [Save Question]       │
└────────────────────────────────────────────────────┘
```

**CheckTypeSelector** — khi chọn check_type, tự động hiện schema:
```typescript
const CHECK_TYPE_SCHEMAS: Record<string, SchemaField[]> = {
  excel_filter: [
    { name: "sheet", type: "string", required: true },
    { name: "table", type: "string", required: true },
    { name: "column", type: "string", required: true },
    { name: "criteria", type: "string", required: true },
  ],
  ppt_transition: [
    { name: "apply_to", type: "enum", options: ["all", "slide_index"], required: true },
    { name: "type", type: "string", required: true },
    { name: "duration", type: "number", required: false },
  ],
  // ... tất cả check types
}
```

**GradingTestPanel** — test grading ngay trong admin:
```
Admin upload student file (file đã làm đúng để test)
→ Gọi POST /api/v1/admin/questions/:id/test-grading
→ Hiển thị: PASS ✅ hoặc FAIL ❌ + detail
```

### 3.5 User Management
```
List:
- Username | Full name | Email | Subjects | Last exam | Active | Actions

Detail:
- Thông tin user
- Danh sách môn đã đăng ký + ngày hết hạn
- Lịch sử thi (10 gần nhất)
- Nút: Assign Subject | Reset Password | Deactivate
```

### 3.6 Access Code Management
```
List:
- Code | Subject | Created | Used by | Used at | Expires | Status

Actions:
- Bulk generate: số lượng + subject + expiry → generate codes
- Export CSV
- Copy single code
```

### 3.7 Reports
```
Filters: Subject | Date range | Mode | Pass/Fail

Table: Username | Subject | Score | Pass/Fail | Date | Duration

Charts:
- Pass rate theo môn (bar chart)
- Score distribution (histogram)
- Thi theo ngày (line chart)

Export: CSV
```

---

## 4. Check Type Schema Reference

Admin cần nhập đúng `check_params`. Admin site hiện schema helper per check_type:

```typescript
// Xem 00-master-overview.md → Section 5.2 để có full list
// Admin site render form fields dựa trên schema này

const WORD_RANGE_FORMAT_SCHEMA = {
  find_text: { type: "string", required: true, description: "Text cần tìm trong document" },
  expected: {
    bold: { type: "boolean", required: false },
    italic: { type: "boolean", required: false },
    underline: { type: "boolean", required: false },
    size: { type: "number", required: false, description: "Font size in pt" },
    color: { type: "string", required: false, description: "Hex color e.g. #FF0000" },
    alignment: { type: "enum", options: ["left","center","right","justify"], required: false }
  }
}
```

---

## 5. File Upload Flow

```
Admin chọn question file (.docx/.xlsx/.pptx)
    → react-dropzone validate type
    → POST /api/v1/admin/questions/:id/upload-files
       multipart: { question_file, answer_file }
    → Backend lưu vào storage/
       path: /{version}/{office_app}/{exam_set_code}/{order}/
       files: question.docx, answer.docx
    → DB update question_file, answer_file paths
    → Frontend hiện file preview (tên file + size)
```

---

## 6. Rules Khi Code Admin Site

- [ ] Tất cả forms dùng React Hook Form + Zod validation
- [ ] TanStack Query cho tất cả server state — không dùng useState cho data fetching
- [ ] Optimistic updates cho actions thường xuyên (toggle active, reorder)
- [ ] Confirm dialog cho tất cả delete actions
- [ ] Monaco editor cho check_params JSON — có syntax highlighting + validation
- [ ] Phân quyền: chỉ role = 'admin' mới vào được — redirect nếu không có quyền
- [ ] File upload: validate type (chỉ .docx/.xlsx/.pptx) và size (max 10MB)
- [ ] Test grading feature phải show loading state rõ ràng
