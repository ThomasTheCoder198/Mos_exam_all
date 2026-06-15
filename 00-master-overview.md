# MOS Practice Software — Master Overview
> Tài liệu này là nguồn sự thật duy nhất cho toàn bộ dự án.
> Agent phải đọc file này TRƯỚC KHI đọc bất kỳ tài liệu nào khác.

---

## 1. Tổng Quan Dự Án

Phần mềm luyện thi MOS (Microsoft Office Specialist) dành cho Windows, mô phỏng ~80% GMetrix. Gồm 3 thành phần chính:

| Thành phần | Mô tả |
|---|---|
| **Desktop App** | App cài trên máy candidate, tích hợp Office thật |
| **Admin Site** | Web app quản lý đề thi, câu hỏi, đáp án, users |
| **Grading System** | COM Agent chạy local + Go API nhận kết quả |

---

## 2. Tech Stack Toàn Bộ Dự Án

```
┌─────────────────────────────────────────────────────────┐
│              DESKTOP APP — Windows (.exe)                │
│                                                         │
│  Tauri 2 (Rust)     — Shell, OS security, launch Office │
│  Vue 3 + TypeScript — UI (câu hỏi, timer, navigation)  │
│  C# COM Agent       — Grading trực tiếp trong Office    │
│  C# Open XML SDK    — Fallback cho check_types tĩnh     │
└──────────────────────────┬──────────────────────────────┘
                           │ HTTPS / WebSocket
┌──────────────────────────▼──────────────────────────────┐
│              GO API SERVER (Gin)                         │
│  Auth │ Exam Session │ Nhận kết quả chấm │ Admin API    │
└──────────────────────────┬──────────────────────────────┘
                           │
                    ┌──────┴──────┐
                    ▼             ▼
               PostgreSQL       Redis
               (data chính)   (session cache │ device lock │
                               Streams: async jobs │
                               Pub/Sub: WebSocket notify)
┌─────────────────────────────────────────────────────────┐
│              ADMIN SITE (Web)                            │
│  React + TypeScript + TanStack Query                     │
│  Quản lý: Users │ Subjects │ Exams │ Questions │ Reports │
└─────────────────────────────────────────────────────────┘
```

---

## 3. Môn Thi Hỗ Trợ

| Môn | Version | File type |
|---|---|---|
| Word | 2019 | .docx |
| Word | 365 | .docx |
| Excel | 2019 | .xlsx |
| Excel | 365 | .xlsx |
| PowerPoint | 2019 | .pptx |
| PowerPoint | 365 | .pptx |

---

## 4. Luồng Hoạt Động Chính

### 4.1 Candidate Flow
```
1. Cài Desktop App → Login
2. Chọn môn thi (chỉ thấy môn đã đăng ký)
3. Chọn đề → Chọn mode (Training / Testing)
4. App detect Office version từ Registry
5. App launch Office + load question file
6. C# COM Agent inject vào Office process
7. Candidate làm bài trong Office
8. Khi nộp bài → COM Agent đọc Office Object Model
9. So sánh với expected values → Pass/Fail per câu
10. Kết quả gửi lên Go API → lưu DB
11. App hiển thị kết quả
```

### 4.2 Admin Flow
```
1. Admin login vào Admin Site
2. Tạo Subject (môn thi + version)
3. Tạo Exam Set (bộ đề tháng + gán cho subject)
4. Upload câu hỏi: question file + answer file + expected values
5. Config grading per câu: check_type + check_params
6. Assign access codes cho users
7. Xem báo cáo kết quả
```

### 4.3 Grading Flow (Core)
```
Candidate nộp bài
    → Tauri trigger C# COM Agent
    → COM Agent kết nối Office process đang chạy
    → Per câu hỏi: đọc Office Object Model theo check_type
    → So sánh với expected values từ DB (đã load lúc bắt đầu thi)
    → Trả Pass/Fail per câu
    → Tổng hợp điểm → gửi Go API qua HTTPS
    → Go API lưu DB → WebSocket notify app
    → App hiển thị kết quả
```

---

## 5. Grading System — Cách Hoạt Động

### 5.1 Grading Approach (QUAN TRỌNG)

GMetrix và Certiport dùng **COM Automation** là primary — không phải XML diff.
Project này dùng **hybrid**: COM cho live state, Open XML SDK cho static content.

| Approach | Check types | Lý do |
|---|---|---|
| **COM Automation** | Filter, Sort, Freeze, Format, Animation... | Đọc live state, không cần save |
| **Open XML SDK** | SmartArt, Metadata, Bookmark, Footnote, Media | COM không expose hoặc expose kém |

**COM Automation = kết nối trực tiếp vào Office process đang chạy** và đọc Office Object Model. Điều này cho phép:
- Đọc filter state, sort state, view state realtime
- Đọc print settings, freeze panes
- Đọc mọi property mà XML diff không thể
- Không cần save file trước khi chấm

> **Lưu ý .NET 8**: `Marshal.GetActiveObject` bị deprecated — dùng `ComHelper.GetActiveExcel/Word/Ppt()` (P/Invoke wrapper). Xem `02-grading-system.md` Section 8.

```csharp
// Kết nối Office đang chạy
Excel.Application app =
    (Excel.Application)Marshal.GetActiveObject("Excel.Application");

// Đọc trực tiếp — không cần save file
var sheet = app.ActiveWorkbook.Sheets["Products"];
bool isBold = sheet.Range["A1"].Font.Bold; // ✅ realtime
```

### 5.2 Check Types

Mỗi câu hỏi có `check_type` và `check_params` định nghĩa cách chấm:

| check_type | Dùng cho | Ví dụ |
|---|---|---|
| `word_range_format` | Formatting text Word | Bold, size, color, alignment |
| `word_paragraph_style` | Style paragraph | Heading1, Normal, Title |
| `word_page_layout` | Page settings | Margin, orientation, columns |
| `word_table` | Bảng trong Word | Structure, merge, spacing |
| `word_find_text` | Tìm text | Exists, count, deleted |
| `word_header_footer` | Header/Footer | Content, type |
| `word_file_property` | Metadata | Category, company, title |
| `word_section_break` | Section break | Type, position |
| `word_list` | Danh sách | Level, bullet character, start number |
| `excel_cell_value` | Giá trị ô | Value, formula |
| `excel_cell_format` | Format ô | Number format, font, alignment |
| `excel_range_format` | Format range | Multiple cells |
| `excel_table` | Excel Table | Name, style, options |
| `excel_chart` | Biểu đồ | Type, title, legend, labels |
| `excel_named_range` | Named range | Name, refers to |
| `excel_filter` | AutoFilter | Active, criteria |
| `excel_sort` | Sort | Fields, order |
| `excel_freeze` | Freeze panes | Rows, columns |
| `excel_print` | Print settings | Area, titles |
| `excel_conditional_fmt` | Conditional formatting | Rules, ranges |
| `ppt_slide_count` | Số slide | Count |
| `ppt_slide_text` | Text trên slide | Content, formatting |
| `ppt_slide_layout` | Layout slide | Type |
| `ppt_shape_effect` | Shape effects | Shadow, bevel, etc |
| `ppt_shape_position` | Vị trí shape | Coordinates, alignment |
| `ppt_animation` | Animation | Type, duration, order |
| `ppt_transition` | Transition | Type, duration, effect |
| `ppt_chart` | Chart trong PPT | Type, data table |
| `ppt_smartart` | SmartArt | Content, style |
| `ppt_file_property` | Metadata | Title, author |
| `ppt_section` | Section | Name, slides included |
| `ppt_master` | Slide Master | Layout, placeholder |
| `file_exists` | File output | Path, extension |

### 5.3 Expected Values Format (JSONB trong DB)

```json
// Ví dụ: Excel filter
{
  "check_type": "excel_filter",
  "check_params": {
    "sheet": "March",
    "table": "PolicyTable",
    "column": "Policy Type",
    "criteria": "MP"
  }
}

// Ví dụ: Word formatting
{
  "check_type": "word_range_format",
  "check_params": {
    "find_text": "hehe",
    "expected": {
      "bold": true,
      "size": 14
    }
  }
}

// Ví dụ: PPT transition
{
  "check_type": "ppt_transition",
  "check_params": {
    "apply_to": "all",
    "type": "Rotate",
    "effect_option": "FromLeft",
    "duration": 3.0
  }
}

// Ví dụ: File exists (Save as PDF)
{
  "check_type": "file_exists",
  "check_params": {
    "folder": "Documents",
    "filename": "Risk",
    "extension": ".pdf"
  }
}
```

---

## 6. Điểm Số

- Mỗi câu hỏi: **Pass = full điểm, Fail = 0 điểm**
- Không có partial scoring
- Tổng điểm tính theo thang Certiport (1–1000)
- Formula: `score = (passed_questions / total_questions) * 1000`

---

## 7. Office Version Handling

```
Startup:
Tauri đọc Windows Registry
→ HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office\ClickToRun\Configuration
→ Build >= 13000 → "365"
→ Build < 13000  → "2019"

→ Store version trong app state
→ Gửi kèm version khi fetch đề thi từ API
→ API trả về exam set đúng version
```

2 bộ đề hoàn toàn tách biệt:
- `exam_sets` có field `office_version = "2019" | "365"`
- Question files, answer files, check_params riêng cho từng version

---

## 8. Security Requirements

| Yêu cầu | Implementation |
|---|---|
| Block screenshot | `SetWindowDisplayAffinity(WDA_EXCLUDEFROMCAPTURE)` cho cả Tauri window và Office window |
| Detect focus lost | Tauri `focus_changed` event → log server + cảnh báo |
| Block hotkeys | Separate Rust thread với `WH_KEYBOARD_LL` hook |
| Chặn lưu file | Tauri override file save, chỉ save vào temp dir |
| Chặn copy đề | Disable clipboard trong exam session |
| 1 device / account | Redis device lock per user |
| Rotate đề hàng tháng | Go scheduler job ngày 1 mỗi tháng |

---

## 9. Danh Sách Files Tài Liệu

| File | Nội dung |
|---|---|
| `00-master-overview.md` | File này — đọc đầu tiên |
| `01-desktop-app.md` | Tauri + Vue + C# COM Agent |
| `02-grading-system.md` | COM Agent chi tiết per check_type |
| `03-backend.md` | Go API + DB schema + Redis + Queue |
| `04-admin-site.md` | React admin panel |
| `05-database-schema.md` | Full SQL schema |
| `06-api-contracts.md` | Tất cả API endpoints + request/response |
