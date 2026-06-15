# Backend — Go API Server
> Stack: Go + Gin + PostgreSQL + Redis + RabbitMQ

---

## 1. Tech Stack

| Layer | Technology | Nhiệm vụ |
|---|---|---|
| Framework | Go + Gin | HTTP API server |
| ORM | sqlc | Type-safe SQL queries |
| Database | PostgreSQL 15 | Primary data store |
| Cache/Queue | Redis 7 | Sessions, device lock, cache, Streams (async jobs), Pub/Sub (WebSocket notify) |
| Auth | JWT (golang-jwt) | Stateless auth |
| Config | Viper | Env + yaml config |
| Validation | go-playground/validator | Request validation |
| Migration | golang-migrate | Schema versioning |
| Logging | Zap | Structured logging |
| Scheduler | gocron | Rotate đề hàng tháng |

---

## 2. Cấu Trúc Thư Mục

```
backend/
├── cmd/server/main.go
├── internal/
│   ├── config/
│   ├── database/
│   ├── middleware/
│   │   ├── auth.go          # JWT validation
│   │   ├── admin.go         # Admin role check
│   │   ├── cors.go
│   │   ├── ratelimit.go
│   │   └── logging.go
│   ├── modules/
│   │   ├── auth/            # handler, service, repository, dto
│   │   ├── subject/
│   │   ├── exam/
│   │   ├── question/
│   │   ├── session/
│   │   ├── result/
│   │   ├── access_code/
│   │   └── admin/
│   ├── scheduler/
│   │   └── exam_rotation.go
│   └── pkg/
│       ├── response/        # Standard API response format
│       └── errors/
├── migrations/
└── storage/                 # Question files, answer files
    ├── 2019/
    │   ├── word/
    │   ├── excel/
    │   └── ppt/
    └── 365/
        ├── word/
        ├── excel/
        └── ppt/
```

---

## 3. Database Schema (Full)

```sql
-- ============================================
-- USERS & AUTH
-- ============================================

CREATE TABLE users (
    id          UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    username    VARCHAR(50) UNIQUE NOT NULL,
    password    VARCHAR(255) NOT NULL,       -- bcrypt cost >= 12
    email       VARCHAR(100),
    full_name   VARCHAR(100),
    role        VARCHAR(20) DEFAULT 'candidate', -- 'candidate' | 'admin'
    is_active   BOOLEAN DEFAULT true,
    created_at  TIMESTAMPTZ DEFAULT NOW(),
    updated_at  TIMESTAMPTZ DEFAULT NOW()
);

-- ============================================
-- SUBJECTS (Môn thi)
-- ============================================

CREATE TABLE subjects (
    id              UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    name            VARCHAR(100) NOT NULL,       -- "MOS Word 2019"
    code            VARCHAR(30) UNIQUE NOT NULL, -- "MOS-WORD-2019"
    office_app      VARCHAR(20) NOT NULL,        -- 'word' | 'excel' | 'ppt'
    office_version  VARCHAR(10) NOT NULL,        -- '2019' | '365'
    level           VARCHAR(20) NOT NULL,        -- 'specialist' | 'expert'
    description     TEXT,
    is_active       BOOLEAN DEFAULT true,
    created_at      TIMESTAMPTZ DEFAULT NOW()
);

-- Môn thi học viên đã đăng ký
CREATE TABLE user_subjects (
    id          UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    user_id     UUID REFERENCES users(id) ON DELETE CASCADE,
    subject_id  UUID REFERENCES subjects(id),
    expires_at  TIMESTAMPTZ,
    created_at  TIMESTAMPTZ DEFAULT NOW(),
    UNIQUE(user_id, subject_id)
);

-- ============================================
-- EXAM SETS (Bộ đề)
-- ============================================

CREATE TABLE exam_sets (
    id              UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    subject_id      UUID REFERENCES subjects(id),
    name            VARCHAR(100) NOT NULL,       -- "Đề tháng 01/2025"
    code            VARCHAR(50) UNIQUE NOT NULL, -- "WORD-2019-2025-01"
    active_month    VARCHAR(7),                  -- "2025-01"
    is_active       BOOLEAN DEFAULT true,
    created_at      TIMESTAMPTZ DEFAULT NOW(),
    updated_at      TIMESTAMPTZ DEFAULT NOW()
);

-- ============================================
-- QUESTIONS
-- ============================================

CREATE TABLE questions (
    id              UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    exam_set_id     UUID REFERENCES exam_sets(id) ON DELETE CASCADE,
    order_number    INT NOT NULL,
    content         TEXT NOT NULL,              -- Markdown content
    topic           VARCHAR(100),               -- Tab: HOME, INSERT, DATA...
    hints           JSONB,                      -- Array of hint strings
    check_type      VARCHAR(50) NOT NULL,       -- Xem check_types trong grading doc
    check_params    JSONB NOT NULL,             -- Params cho checker
    grading_type    VARCHAR(20) DEFAULT 'result_only', -- 'result_only' | 'result_and_action'
    action_sequences JSONB,                     -- Accepted sequences nếu có action grading
    question_file   VARCHAR(255),               -- Storage path: /2019/word/q1/question.docx
    answer_file     VARCHAR(255),               -- Storage path: /2019/word/q1/answer.docx
    points          INT DEFAULT 1,
    is_active       BOOLEAN DEFAULT true,
    created_at      TIMESTAMPTZ DEFAULT NOW(),
    updated_at      TIMESTAMPTZ DEFAULT NOW()
);

-- ============================================
-- ACCESS CODES
-- ============================================

CREATE TABLE access_codes (
    id          UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    code        VARCHAR(50) UNIQUE NOT NULL,
    subject_id  UUID REFERENCES subjects(id),
    duration_days INT DEFAULT 180,              -- Số ngày truy cập sau khi redeem
    used_by     UUID REFERENCES users(id),
    used_at     TIMESTAMPTZ,
    expires_at  TIMESTAMPTZ,                    -- Expiry của code (trước khi dùng)
    created_at  TIMESTAMPTZ DEFAULT NOW()
);

-- ============================================
-- EXAM SESSIONS (Bài đang thi)
-- ============================================

CREATE TABLE exam_sessions (
    id              UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    user_id         UUID REFERENCES users(id),
    exam_set_id     UUID REFERENCES exam_sets(id),
    mode            VARCHAR(20) NOT NULL,        -- 'training' | 'testing'
    status          VARCHAR(20) DEFAULT 'in_progress', -- 'in_progress' | 'submitted'
    office_version  VARCHAR(10) NOT NULL,        -- '2019' | '365'
    current_question INT DEFAULT 1,
    time_remaining  INT,                         -- seconds, NULL = no limit
    question_states JSONB DEFAULT '{}',          -- { "q_id": "unanswered|completed" }
    started_at      TIMESTAMPTZ DEFAULT NOW(),
    updated_at      TIMESTAMPTZ DEFAULT NOW(),
    submitted_at    TIMESTAMPTZ
);

-- ============================================
-- RESULTS
-- ============================================

CREATE TABLE results (
    id              UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    session_id      UUID REFERENCES exam_sessions(id),
    user_id         UUID REFERENCES users(id),
    exam_set_id     UUID REFERENCES exam_sets(id),
    total_score     INT,                        -- 1-1000 (Certiport scale)
    passed_count    INT,
    total_count     INT,
    topic_breakdown JSONB,                      -- { "HOME": {passed:3,total:5}, ... }
    question_results JSONB,                     -- { "q_id": { passed, detail } }
    submitted_at    TIMESTAMPTZ DEFAULT NOW()
);

-- ============================================
-- SECURITY LOGS
-- ============================================

CREATE TABLE security_events (
    id          UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    session_id  UUID REFERENCES exam_sessions(id),
    user_id     UUID REFERENCES users(id),
    event_type  VARCHAR(50) NOT NULL,           -- 'focus_lost' | 'copy_attempt' | etc
    detail      JSONB,
    occurred_at TIMESTAMPTZ DEFAULT NOW()
);

-- ============================================
-- INDEXES
-- ============================================

CREATE INDEX idx_questions_exam_set ON questions(exam_set_id);
CREATE INDEX idx_sessions_user ON exam_sessions(user_id);
CREATE INDEX idx_sessions_status ON exam_sessions(status);
CREATE INDEX idx_results_user ON results(user_id);
CREATE INDEX idx_results_exam_set ON results(exam_set_id);
CREATE INDEX idx_security_session ON security_events(session_id);
```

---

## 4. API Endpoints

### Auth
```
POST   /api/v1/auth/login
POST   /api/v1/auth/logout
POST   /api/v1/auth/refresh
GET    /api/v1/auth/me
```

### Subjects & Exams (Candidate)
```
GET    /api/v1/subjects                       # Môn đã đăng ký của user
GET    /api/v1/subjects/:id/active-exam       # Exam set active tháng này
GET    /api/v1/exam-sets/:id/questions        # Câu hỏi (chỉ content, KHÔNG có check_params)
GET    /api/v1/questions/:id/file             # Download question file (.docx/.xlsx/.pptx)
```

### Sessions
```
POST   /api/v1/sessions                       # Tạo session mới
GET    /api/v1/sessions/active                # Session đang làm dở
GET    /api/v1/sessions/:id                   # Chi tiết session
PUT    /api/v1/sessions/:id/progress          # Update current question + states
POST   /api/v1/sessions/:id/submit            # Nộp bài kèm grading results
POST   /api/v1/sessions/:id/security-event    # Log security event (focus lost...)
```

### Submit Payload (từ desktop app)
```json
POST /api/v1/sessions/:id/submit
{
  "grading_results": [
    { "question_id": "uuid", "passed": true, "detail": null },
    { "question_id": "uuid", "passed": false, "detail": "Text not found" }
  ]
}
```

### Results
```
GET    /api/v1/results                        # Lịch sử thi của user
GET    /api/v1/results/:id                    # Chi tiết 1 lần thi
```

### Access Codes
```
POST   /api/v1/access-codes/redeem            # Nhập code → mở khóa môn
```

---

## 5. Admin API Endpoints

```
# Auth
POST   /api/v1/admin/auth/login

# Users
GET    /api/v1/admin/users
POST   /api/v1/admin/users
PUT    /api/v1/admin/users/:id
DELETE /api/v1/admin/users/:id
POST   /api/v1/admin/users/:id/assign-subject

# Subjects
GET    /api/v1/admin/subjects
POST   /api/v1/admin/subjects
PUT    /api/v1/admin/subjects/:id

# Exam Sets
GET    /api/v1/admin/exam-sets
POST   /api/v1/admin/exam-sets
PUT    /api/v1/admin/exam-sets/:id
POST   /api/v1/admin/exam-sets/:id/activate    # Set active_month

# Questions
GET    /api/v1/admin/exam-sets/:id/questions
POST   /api/v1/admin/questions                 # Create + upload files
PUT    /api/v1/admin/questions/:id
DELETE /api/v1/admin/questions/:id
POST   /api/v1/admin/questions/:id/upload-files # Upload question + answer file
POST   /api/v1/admin/questions/:id/test-grading # Test check_params với file mẫu

# Access Codes
GET    /api/v1/admin/access-codes
POST   /api/v1/admin/access-codes/bulk-generate # Tạo nhiều codes

# Reports
GET    /api/v1/admin/reports/results
GET    /api/v1/admin/reports/results/export     # CSV export
GET    /api/v1/admin/reports/subjects/:id/stats # Thống kê theo môn
```

---

## 6. Redis Key Structure

```
# Device lock — 1 device per user
device_lock:{userId}           → deviceId (string)
TTL: 24h, refresh mỗi khi active

# Exam session cache (nhanh hơn DB query)
exam_session:{sessionId}       → session JSON
TTL: 4h

# Question cache (không đổi thường xuyên)
questions:{examSetId}          → questions JSON
TTL: 1h

# Rate limiting
rate:{userId}:login            → attempt count
TTL: 1 phút

# Active exam set per subject
active_exam:{subjectId}        → examSetId
TTL: 1 ngày (refresh daily)

# ── Redis Streams (thay RabbitMQ) ──────────────────────
# Async jobs nhẹ (grading chạy local nên ít dùng)
stream:grading_results         → XADD entries khi cần queue
Consumer group: grading-workers

# ── Redis Pub/Sub ───────────────────────────────────────
# Notify WebSocket real-time khi kết quả chấm xong
channel: session:{sessionId}:result  → Go API PUBLISH → WS server SUBSCRIBE
```

---

## 7. Scheduler — Rotate Đề Hàng Tháng

```go
// Chạy ngày 1 mỗi tháng lúc 00:01
func rotateExamSets() {
    currentMonth := time.Now().Format("2006-01")

    // Per subject: deactivate đề cũ, activate đề mới
    for _, subject := range getActiveSubjects() {
        newSet := getExamSetForMonth(subject.ID, currentMonth)
        if newSet != nil {
            deactivatePreviousSets(subject.ID)
            activateExamSet(newSet.ID, currentMonth)
            updateRedisCache(subject.ID, newSet.ID)
        }
    }
}
```

---

## 8. Scoring Calculation

```go
func CalculateScore(results []QuestionResult) int {
    if len(results) == 0 { return 0 }

    passed := 0
    for _, r := range results {
        if r.Passed { passed++ }
    }

    // Certiport scale: 1–1000
    percentage := float64(passed) / float64(len(results))
    score := int(math.Round(percentage * 1000))

    // Minimum score là 1 (không bao giờ = 0)
    if score == 0 { score = 1 }
    return score
}
```

---

## 9. Security Rules

- [ ] Password: bcrypt cost >= 12
- [ ] JWT secret: >= 32 bytes từ env
- [ ] JWT expiry: 2h, refresh token: 7 ngày
- [ ] Device lock: mỗi user chỉ 1 active session
- [ ] Rate limit login: max 5 lần/phút
- [ ] `check_params` và `expected_values` KHÔNG bao giờ trả về client
- [ ] Question files: serve qua signed URL có expiry
- [ ] Admin endpoints: tách middleware riêng kiểm tra role = 'admin'
