# API Contracts
> Tất cả request/response formats. Agent phải follow đúng format này.

---

## Standard Response Format

```json
// Success
{
  "success": true,
  "data": { ... }
}

// Error
{
  "success": false,
  "error": {
    "code": "EXAM_NOT_FOUND",
    "message": "Exam set not found"
  }
}
```

---

## Auth

### POST /api/v1/auth/login
```json
// Request
{ "username": "student01", "password": "password123" }

// Response
{
  "success": true,
  "data": {
    "token": "eyJhbG...",
    "refresh_token": "eyJhbG...",
    "user": {
      "id": "uuid",
      "username": "student01",
      "full_name": "Nguyen Van A",
      "role": "candidate"
    }
  }
}
```

---

## Candidate APIs

### GET /api/v1/subjects
```json
// Response — chỉ môn đã đăng ký
{
  "success": true,
  "data": [
    {
      "id": "uuid",
      "name": "MOS Word 2019",
      "code": "MOS-WORD-2019",
      "office_app": "word",
      "office_version": "2019",
      "level": "specialist",
      "expires_at": "2025-06-30T00:00:00Z"
    }
  ]
}
```

### GET /api/v1/subjects/:id/active-exam
```json
{
  "success": true,
  "data": {
    "exam_set_id": "uuid",
    "name": "Đề tháng 01/2025",
    "question_count": 26,
    "duration_minutes": 50    // null = no limit (Training)
  }
}
```

### GET /api/v1/exam-sets/:id/questions
```json
// QUAN TRỌNG: KHÔNG trả check_params, check_type, answer_file
{
  "success": true,
  "data": [
    {
      "id": "uuid",
      "order_number": 1,
      "content": "Trên trang tính...",
      "topic": "HOME",
      "hints": ["Vào tab Home...", "Chọn Format Cells..."],
      "has_hints": true
    }
  ]
}
```

### GET /api/v1/questions/:id/file
```
// Trả về signed download URL có expiry 5 phút
// Desktop app dùng URL này để download question file
{
  "success": true,
  "data": {
    "download_url": "https://storage.../signed_url",
    "filename": "question.docx",
    "expires_at": "2025-01-15T10:05:00Z"
  }
}
```

### POST /api/v1/sessions
```json
// Request
{
  "exam_set_id": "uuid",
  "mode": "training",
  "office_version": "2019"
}

// Response
{
  "success": true,
  "data": {
    "session_id": "uuid",
    "started_at": "2025-01-15T10:00:00Z",
    "time_limit": 3000    // seconds, null = no limit
  }
}
```

### PUT /api/v1/sessions/:id/progress
```json
// Request — auto-save mỗi 30 giây
{
  "current_question": 3,
  "time_remaining": 2700,
  "question_states": {
    "q_uuid_1": "completed",
    "q_uuid_2": "completed",
    "q_uuid_3": "in_progress"
  }
}
```

### POST /api/v1/sessions/:id/submit
```json
// Request — từ C# grading agent qua Tauri
{
  "grading_results": [
    { "question_id": "uuid", "passed": true, "detail": null },
    { "question_id": "uuid", "passed": false, "detail": "Filter not applied" },
    { "question_id": "uuid", "passed": true, "detail": null }
  ]
}

// Response
{
  "success": true,
  "data": {
    "result_id": "uuid",
    "total_score": 750,
    "passed_count": 20,
    "total_count": 26,
    "topic_breakdown": {
      "HOME": { "passed": 8, "total": 10 },
      "INSERT": { "passed": 7, "total": 9 }
    }
  }
}
```

### POST /api/v1/sessions/:id/security-event
```json
// Request
{
  "event_type": "focus_lost",
  "detail": { "timestamp": "2025-01-15T10:15:00Z", "count": 2 }
}
```

### POST /api/v1/access-codes/redeem
```json
// Request
{ "code": "ABCD-EFGH-1234" }

// Response
{
  "success": true,
  "data": {
    "subject": { "name": "MOS Excel 365", "code": "MOS-EXCEL-365" },
    "expires_at": "2025-07-15T00:00:00Z"
  }
}
```

---

## Admin APIs

### POST /api/v1/admin/questions
```json
// Request
{
  "exam_set_id": "uuid",
  "order_number": 3,
  "content": "Trên trang tính \"Exchange Rates\"...",
  "topic": "HOME",
  "hints": ["Vào tab Home...", "Chọn định dạng số..."],
  "check_type": "excel_range_format",
  "check_params": {
    "sheet": "Exchange Rates",
    "range": "B4:D9",
    "expected": { "number_format": "0.00" }
  },
  "grading_type": "result_only",
  "points": 1
}
```

### POST /api/v1/admin/questions/:id/upload-files
```
// multipart/form-data
question_file: <file.xlsx>
answer_file: <file.xlsx>

// Response
{
  "success": true,
  "data": {
    "question_file": "/storage/2019/excel/MOS-EXCEL-2019-2025-01/3/question.xlsx",
    "answer_file": "/storage/2019/excel/MOS-EXCEL-2019-2025-01/3/answer.xlsx"
  }
}
```

### POST /api/v1/admin/questions/:id/test-grading
```json
// Request — admin upload file mẫu để test check_params
// multipart: test_file: <student_file.xlsx>

// Response
{
  "success": true,
  "data": {
    "passed": true,
    "detail": null,
    "check_type": "excel_range_format",
    "check_params_used": { ... }
  }
}
```

### POST /api/v1/admin/access-codes/bulk-generate
```json
// Request
{
  "subject_id": "uuid",
  "count": 50,
  "duration_days": 180,
  "expires_at": "2025-12-31T00:00:00Z"
}

// Response
{
  "success": true,
  "data": {
    "generated": 50,
    "codes": ["ABCD-EFGH-1234", "WXYZ-1234-ABCD", ...]
  }
}
```

### POST /api/v1/admin/exam-sets/:id/activate
```json
// Request
{ "active_month": "2025-02" }

// Response
{
  "success": true,
  "data": {
    "exam_set_id": "uuid",
    "active_month": "2025-02",
    "previous_deactivated": ["uuid1", "uuid2"]
  }
}
```

---

## WebSocket

### Connection
```
ws://api/ws?token=JWT_TOKEN
```

### Events (Server → Client)
```json
// Khi grading xong
{
  "type": "grading_complete",
  "data": {
    "session_id": "uuid",
    "result_id": "uuid",
    "total_score": 750
  }
}

// Security warning (nếu cần push từ server)
{
  "type": "security_warning",
  "data": { "message": "Multiple focus loss detected" }
}
```
