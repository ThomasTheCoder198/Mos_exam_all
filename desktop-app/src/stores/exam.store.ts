import { defineStore } from 'pinia'
import { computed, ref } from 'vue'
import type {
  ExamMode,
  ExamResult,
  OfficeApp,
  Question,
  QuestionState,
} from '@/types/domain'
import { EXAM_DEFAULT_DURATION_SEC } from '@/constants'
import { examService } from '@/services/exam.service'
import { resultService } from '@/services/result.service'

export const useExamStore = defineStore('exam', () => {
  const sessionId = ref<string | null>(null)
  const subjectId = ref<string | null>(null)
  const examSetId = ref<string | null>(null)
  const officeApp = ref<OfficeApp>('excel')
  const officePath = ref<string>('')
  const mode = ref<ExamMode>('training')
  const questions = ref<Question[]>([])
  const currentIndex = ref(0)
  const questionStates = ref<Record<string, QuestionState>>({})
  const timeRemaining = ref(-1) // testing mode; -1 = no limit
  const startedAt = ref<Date | null>(null)
  const result = ref<ExamResult | null>(null)

  const currentQuestion = computed<Question | null>(
    () => questions.value[currentIndex.value] ?? null,
  )
  const totalQuestions = computed(() => questions.value.length)
  const isTesting = computed(() => mode.value === 'testing')

  async function startSession(
    subj: string,
    set: string,
    app: OfficeApp,
    examMode: ExamMode,
    path: string,
  ): Promise<void> {
    subjectId.value = subj
    examSetId.value = set
    officeApp.value = app
    officePath.value = path
    mode.value = examMode
    sessionId.value = examService.createSessionId()
    questions.value = await examService.getQuestions(set)
    currentIndex.value = 0
    startedAt.value = new Date()
    timeRemaining.value = examMode === 'testing' ? EXAM_DEFAULT_DURATION_SEC : -1

    const states: Record<string, QuestionState> = {}
    for (const q of questions.value) states[q.id] = 'unanswered'
    questionStates.value = states
    result.value = null
  }

  function goTo(index: number): void {
    if (index < 0 || index >= questions.value.length) return
    // Leaving a question marks it in_progress if it was untouched.
    const cur = currentQuestion.value
    if (cur && questionStates.value[cur.id] === 'unanswered') {
      questionStates.value[cur.id] = 'in_progress'
    }
    currentIndex.value = index
  }

  function next(): void {
    goTo(currentIndex.value + 1)
  }

  function previous(): void {
    goTo(currentIndex.value - 1)
  }

  function markCompleted(questionId: string): void {
    questionStates.value[questionId] = 'completed'
  }

  function tick(): void {
    if (timeRemaining.value > 0) timeRemaining.value -= 1
  }

  async function submit(): Promise<ExamResult> {
    if (!sessionId.value) throw new Error('No active session')
    const res = await resultService.submit(
      sessionId.value,
      officeApp.value,
      questions.value,
      officePath.value,
    )
    result.value = res
    return res
  }

  function reset(): void {
    sessionId.value = null
    subjectId.value = null
    examSetId.value = null
    questions.value = []
    currentIndex.value = 0
    questionStates.value = {}
    timeRemaining.value = -1
    startedAt.value = null
    result.value = null
  }

  return {
    sessionId,
    subjectId,
    examSetId,
    officeApp,
    officePath,
    mode,
    questions,
    currentIndex,
    questionStates,
    timeRemaining,
    startedAt,
    result,
    currentQuestion,
    totalQuestions,
    isTesting,
    startSession,
    goTo,
    next,
    previous,
    markCompleted,
    tick,
    submit,
    reset,
  }
})
