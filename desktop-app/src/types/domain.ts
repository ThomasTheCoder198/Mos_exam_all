// Shared domain types for the candidate app.

export type OfficeVersion = '2019' | '365'
export type OfficeApp = 'word' | 'excel' | 'ppt'
export type ExamMode = 'training' | 'testing'
export type QuestionState = 'unanswered' | 'in_progress' | 'completed'
export type SubjectLevel = 'specialist' | 'expert'

export interface User {
  id: string
  username: string
  fullName: string
}

export interface Subject {
  id: string
  name: string
  officeApp: OfficeApp
  officeVersion: OfficeVersion
  level: SubjectLevel
}

export interface ExamSet {
  id: string
  subjectId: string
  name: string
  officeVersion: OfficeVersion
  month: string
  questionFileName: string
}

export interface Question {
  id: string
  index: number
  /** Markdown body shown to the candidate. Never contains expected values. */
  content: string
  /** Optional hints, shown only in training mode. */
  hints: string[]
  /**
   * Opaque grading descriptor used to build the grading payload at submit time.
   * check_params are NOT expected values to compare in the UI — they describe
   * how the local agent grades. They are never logged.
   */
  checkType: string
  checkParams: Record<string, unknown>
}

export interface QuestionResult {
  questionId: string
  passed: boolean
  detail?: string | null
}

export interface ExamResult {
  sessionId: string
  /** Certiport-style 1-1000 scale. */
  score: number
  passedCount: number
  totalCount: number
  results: QuestionResult[]
}

export interface CompletedTest {
  sessionId: string
  subjectName: string
  examSetName: string
  mode: ExamMode
  score: number
  completedAt: string
}
