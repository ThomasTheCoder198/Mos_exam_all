<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted } from 'vue'
import { useRouter } from 'vue-router'
import QuestionPanel from '@/components/exam/QuestionPanel.vue'
import QuestionNav from '@/components/exam/QuestionNav.vue'
import ExamTimer from '@/components/exam/ExamTimer.vue'
import AppButton from '@/components/common/AppButton.vue'
import { ROUTES, UI_TEXT } from '@/constants'
import { useExamStore } from '@/stores/exam.store'
import { useAppStore } from '@/stores/app.store'
import { security } from '@/tauri/security'

const router = useRouter()
const exam = useExamStore()
const app = useAppStore()

const headerLabel = computed(() => {
  const appName = exam.officeApp === 'ppt' ? 'PowerPoint' : exam.officeApp === 'word' ? 'Word' : 'Excel'
  return `${appName} ${app.officeVersion ?? ''}`.trim()
})

onMounted(async () => {
  if (!exam.sessionId) {
    router.replace(ROUTES.HOME)
    return
  }
  // Apply screenshot block + focus lock AFTER the webview has rendered, not at
  // init (WebView2 bug #841). nextTick ensures the DOM is mounted first.
  await nextTick()
  await security.blockScreenshot()
  await security.lockFocus()
  await security.blockClipboard()
})

onBeforeUnmount(async () => {
  await security.unblockClipboard()
  await security.unlockFocus()
  await security.unblockScreenshot()
})

function onTick(): void {
  exam.tick()
}

function onExpired(): void {
  router.push(ROUTES.SUBMIT)
}

// Mark the current question completed when the candidate explicitly says so.
function markDone(): void {
  if (exam.currentQuestion) exam.markCompleted(exam.currentQuestion.id)
}

function goSubmit(): void {
  router.push(ROUTES.SUBMIT)
}
</script>

<template>
  <div v-if="exam.currentQuestion" class="flex h-full flex-col">
    <!-- Header -->
    <header class="flex items-center justify-between border-b bg-white px-6 py-3">
      <span class="font-semibold">{{ headerLabel }}</span>
      <span class="text-sm text-gray-600">
        Question {{ exam.currentIndex + 1 }} / {{ exam.totalQuestions }}
      </span>
      <ExamTimer
        v-if="exam.isTesting && exam.timeRemaining >= 0"
        :seconds="exam.timeRemaining"
        @tick="onTick"
        @expired="onExpired"
      />
      <span v-else class="text-sm text-gray-400">Training</span>
    </header>

    <!-- Body -->
    <main class="flex-1 overflow-auto p-6">
      <QuestionPanel :question="exam.currentQuestion" :show-hints="!exam.isTesting" />
    </main>

    <!-- Footer -->
    <footer class="border-t bg-white px-6 py-3">
      <div class="mb-3">
        <QuestionNav
          :questions="exam.questions"
          :states="exam.questionStates"
          :current-index="exam.currentIndex"
          @select="exam.goTo"
        />
      </div>
      <div class="flex items-center justify-between">
        <AppButton variant="ghost" :disabled="exam.currentIndex === 0" @click="exam.previous">
          {{ UI_TEXT.PREVIOUS }}
        </AppButton>

        <div class="flex gap-2">
          <AppButton variant="secondary" @click="markDone">Mark done</AppButton>
          <AppButton variant="ghost" @click="goSubmit">{{ UI_TEXT.SAVE_EXIT }}</AppButton>
        </div>

        <AppButton
          v-if="exam.currentIndex < exam.totalQuestions - 1"
          @click="exam.next"
        >
          {{ UI_TEXT.NEXT }}
        </AppButton>
        <AppButton v-else @click="goSubmit">{{ UI_TEXT.SUBMIT }}</AppButton>
      </div>
    </footer>
  </div>
</template>
