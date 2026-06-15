// Wrapper that triggers the C# GradingAgent sidecar via Tauri.
import { invoke, isTauri } from './core'
import type { OfficeApp, Question, QuestionResult } from '@/types/domain'

interface GradePayload {
  session_id: string
  office_app: OfficeApp
  temp_file_path: string
  questions: Array<{
    id: string
    check_type: string
    check_params: Record<string, unknown>
  }>
}

interface GradeResponse {
  session_id: string
  results: Array<{ question_id: string; passed: boolean; detail?: string | null }>
  error?: string
}

function buildPayload(
  sessionId: string,
  officeApp: OfficeApp,
  tempFilePath: string,
  questions: Question[],
): GradePayload {
  return {
    session_id: sessionId,
    office_app: officeApp,
    temp_file_path: tempFilePath,
    questions: questions.map((q) => ({
      id: q.id,
      check_type: q.checkType,
      check_params: q.checkParams,
    })),
  }
}

function toBase64(json: string): string {
  // btoa needs Latin1; encode UTF-8 first.
  const bytes = new TextEncoder().encode(json)
  let bin = ''
  for (const b of bytes) bin += String.fromCharCode(b)
  return btoa(bin)
}

export const grading = {
  /**
   * Build the payload, spawn GradingAgent.exe via the Rust `run_grading`
   * command, and map the response to QuestionResult[]. In a browser (no Tauri),
   * returns a deterministic mock so the flow is testable end to end.
   */
  async run(
    sessionId: string,
    officeApp: OfficeApp,
    tempFilePath: string,
    questions: Question[],
  ): Promise<QuestionResult[]> {
    const payload = buildPayload(sessionId, officeApp, tempFilePath, questions)
    const base64 = toBase64(JSON.stringify(payload))

    if (!isTauri()) {
      // Browser mock: pass roughly two-thirds of questions deterministically.
      return questions.map((q, i) => ({
        questionId: q.id,
        passed: i % 3 !== 0,
        detail: null,
      }))
    }

    const raw = await invoke<string>('run_grading', { payload: base64 }, '{}')
    const parsed = JSON.parse(raw) as GradeResponse
    if (parsed.error) {
      throw new Error(parsed.error)
    }
    return (parsed.results ?? []).map((r) => ({
      questionId: r.question_id,
      passed: r.passed,
      detail: r.detail ?? null,
    }))
  },
}
