# Development Rules & Sprint Plan
> Rules bắt buộc cho agent khi implement. Đọc trước khi code bất cứ thứ gì.

---

## 1. Thứ Tự Đọc Tài Liệu

```
1. 00-master-overview.md    ← ĐỌC ĐẦU TIÊN, luôn luôn
2. File liên quan đến task:
   - Task về desktop app    → 01-desktop-app.md
   - Task về grading        → 02-grading-system.md
   - Task về backend API    → 03-backend.md
   - Task về admin site     → 04-admin-site.md
   - Task về API format     → 05-api-contracts.md
```

---

## 2. Rules Toàn Cục

### Không bao giờ được làm:
- [ ] Trả `check_params` hoặc `expected_values` về client (candidate app)
- [ ] Dùng XML diff để chấm điểm — luôn dùng COM Automation
- [ ] Dùng Office JS Add-in — đã loại bỏ khỏi architecture
- [ ] Hardcode Office version — luôn detect từ Registry
- [ ] Lưu grading logic trên server — grading chạy LOCAL trên máy candidate
- [ ] Bỏ qua COM exception — luôn catch và return Fail với detail

### Luôn phải làm:
- [ ] Đọc master overview trước khi bắt đầu task mới
- [ ] Validate input ở cả client và server
- [ ] Wrap COM calls trong try/catch
- [ ] Log security events lên server
- [ ] Test với cả Office 2019 và Office 365

---

## 3. Sprint Plan

### Sprint 1 — Foundation (2 tuần)
**Backend:**
- [ ] DB schema + migrations
- [ ] Auth API (login, logout, refresh, me)
- [ ] Subject + ExamSet CRUD APIs
- [ ] Redis setup (device lock, session cache)

**Desktop App:**
- [ ] Tauri project setup + build pipeline
- [ ] Vue router + Pinia setup
- [ ] LoginPage + HomePage (static data trước)
- [ ] Office version detection từ Registry

**Admin Site:**
- [ ] React project setup
- [ ] Login page + layout
- [ ] Subject management CRUD

**Deliverable:** Login được, xem được danh sách môn thi

---

### Sprint 2 — Core Exam Flow (3 tuần)
**Backend:**
- [ ] Question CRUD + file upload APIs
- [ ] Session management APIs
- [ ] Question file download (signed URL)

**Desktop App:**
- [ ] SubjectSelectPage
- [ ] ExamPage — hiển thị câu hỏi
- [ ] Tauri: launch Office + load question file
- [ ] Tauri: screenshot block + focus lock
- [ ] Auto-save session progress

**Admin Site:**
- [ ] ExamSet management
- [ ] Question form (basic — không có grading test yet)
- [ ] File upload cho question + answer

**Deliverable:** Candidate chọn đề → Office mở → thấy câu hỏi

---

### Sprint 3 — Grading Engine (4 tuần) ← KHÓ NHẤT
**C# COM Agent:**
- [ ] Project setup + entry point + checker router
- [ ] Excel checkers (ưu tiên vì nhiều check_types nhất):
  - [ ] ExcelCellValueChecker
  - [ ] ExcelCellFormatChecker
  - [ ] ExcelRangeFormatChecker
  - [ ] ExcelFilterChecker
  - [ ] ExcelFreezeChecker
  - [ ] ExcelPrintChecker
  - [ ] ExcelTableChecker
  - [ ] ExcelChartChecker (basic)
  - [ ] ExcelNamedRangeChecker
  - [ ] ExcelConditionalFmtChecker
- [ ] Word checkers:
  - [ ] WordRangeFormatChecker
  - [ ] WordParagraphStyleChecker
  - [ ] WordPageLayoutChecker
  - [ ] WordTableChecker
  - [ ] WordFindTextChecker
  - [ ] WordFilePropertyChecker
  - [ ] WordListChecker
- [ ] PPT checkers:
  - [ ] PptTransitionChecker
  - [ ] PptAnimationChecker
  - [ ] PptSlideChecker
  - [ ] PptFilePropertyChecker
- [ ] FileExistsChecker

**Desktop App:**
- [ ] Tauri: spawn C# grading agent
- [ ] SubmitPage
- [ ] ResultPage
- [ ] WebSocket client

**Backend:**
- [ ] Submit session API
- [ ] Result storage
- [ ] WebSocket server

**Deliverable:** End-to-end thi + chấm điểm cho Excel cơ bản

---

### Sprint 4 — Remaining Checkers (3 tuần)
- [ ] Excel checkers còn lại (sort, sparkline, chart advanced)
- [ ] Word checkers còn lại (track changes, footnote, TOC, smartart, bookmark)
- [ ] PPT checkers còn lại (shape effects, position, chart, smartart, section, master)
- [ ] Admin: Test grading feature
- [ ] Admin: Reports page

**Deliverable:** Grading engine cover ~95% câu hỏi

---

### Sprint 5 — Security + Polish (2 tuần)
- [ ] Hotkey blocking (separate Rust thread)
- [ ] Clipboard blocking
- [ ] File save blocking
- [ ] Focus lost logging
- [ ] Access code management (admin + candidate redeem)
- [ ] Exam rotation scheduler
- [ ] Load testing (simulate 1000+ users)
- [ ] Bug fixes từ testing

**Deliverable:** Production-ready

---

## 4. Testing Requirements

### C# COM Grading Agent
Mỗi checker PHẢI có test:
```
Test 1: Candidate làm ĐÚNG → expected: PASS
Test 2: Candidate làm SAI   → expected: FAIL
Test 3: COM exception       → expected: FAIL với detail
Test 4: Office không mở     → expected: FAIL với detail
```

### Backend API
- Unit tests cho scoring calculation
- Integration tests cho auth flow
- Integration tests cho session submit flow

### Desktop App
- Manual test với Office 2019
- Manual test với Office 365
- Manual test screenshot blocking

---

## 5. Environment Variables

### Backend (.env)
```
DATABASE_URL=postgres://user:pass@localhost:5432/mos_db
REDIS_URL=redis://localhost:6379
JWT_SECRET=<32+ bytes random string>
JWT_EXPIRY=2h
REFRESH_TOKEN_EXPIRY=168h
STORAGE_PATH=/app/storage
MAX_FILE_SIZE_MB=10
```

### Desktop App (tauri.conf.json)
```json
{
  "env": {
    "API_BASE_URL": "https://api.mospractice.com",
    "WS_URL": "wss://api.mospractice.com/ws"
  }
}
```

### Admin Site (.env)
```
VITE_API_BASE_URL=https://api.mospractice.com/api/v1/admin
```

---

## 6. Vấn Đề Đã Biết & Giới Hạn

| Vấn đề | Status | Giải pháp |
|---|---|---|
| PPT Draw tab highlighter (câu 41) | ❌ Không làm được | Auto-pass, thông báo khách hàng |
| MacOS support | ❌ Đã loại bỏ | Windows only |
| Screenshot block trên Win 7/8 | ⚠️ Partial | Yêu cầu Win 10 2004+ |
| COM exception khi Office crash | ⚠️ | Catch + FAIL + ask retry |
| Sort state verification | ✅ COM đọc được | ExcelSortChecker verify row order |
| Filter state volatile | ✅ COM đọc được | Không cần save file |
