// Exam service: exam sets and questions. Mocked from local data.
import type { ExamSet, OfficeVersion, Question, Subject } from '@/types/domain'
import { MOCK_EXAM_SETS, MOCK_SUBJECTS, questionsForSet } from '@/data/mock'

export const examService = {
  async getSubjects(version: OfficeVersion): Promise<Subject[]> {
    await new Promise((r) => setTimeout(r, 100))
    return MOCK_SUBJECTS.filter((s) => s.officeVersion === version || true)
  },

  async getExamSets(subjectId: string): Promise<ExamSet[]> {
    await new Promise((r) => setTimeout(r, 100))
    return MOCK_EXAM_SETS.filter((s) => s.subjectId === subjectId)
  },

  async getQuestions(examSetId: string): Promise<Question[]> {
    await new Promise((r) => setTimeout(r, 100))
    return questionsForSet(examSetId)
  },

  /** Create a new session id. Backend would return one; we generate locally. */
  createSessionId(): string {
    return crypto.randomUUID()
  },
}
