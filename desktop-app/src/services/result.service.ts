// Result service: triggers grading and computes the score.
import type { ExamResult, OfficeApp, Question, QuestionResult } from '@/types/domain'
import { SCORE_SCALE_MAX } from '@/constants'
import { grading } from '@/tauri/grading'
import { office } from '@/tauri/office'

export const resultService = {
  /**
   * Submit: save a temp copy, run the grading agent, compute the score.
   * @param officePath the path Office opened (question/answer file).
   */
  async submit(
    sessionId: string,
    officeApp: OfficeApp,
    questions: Question[],
    officePath: string,
  ): Promise<ExamResult> {
    const tempFilePath = await office.saveTempFile(officePath, sessionId)
    const results: QuestionResult[] = await grading.run(
      sessionId,
      officeApp,
      tempFilePath,
      questions,
    )

    const passedCount = results.filter((r) => r.passed).length
    const totalCount = questions.length || 1
    const score = Math.round((passedCount / totalCount) * SCORE_SCALE_MAX)

    return { sessionId, score, passedCount, totalCount, results }
  },
}
