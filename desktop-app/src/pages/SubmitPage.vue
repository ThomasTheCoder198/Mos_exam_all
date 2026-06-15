<script setup lang="ts">
import { ref } from 'vue'
import { useRouter } from 'vue-router'
import AppButton from '@/components/common/AppButton.vue'
import { ROUTES, UI_TEXT } from '@/constants'
import { useExamStore } from '@/stores/exam.store'
import { office } from '@/tauri/office'

const router = useRouter()
const exam = useExamStore()

const submitting = ref(false)
const error = ref('')

async function onSubmit(): Promise<void> {
  submitting.value = true
  error.value = ''
  try {
    // Triggers temp-file save + grading agent + score computation.
    await exam.submit()
    await office.close()
    router.push(ROUTES.RESULT)
  } catch (e) {
    error.value = e instanceof Error ? e.message : 'Grading failed'
  } finally {
    submitting.value = false
  }
}

function stateLabel(state: string | undefined): string {
  switch (state) {
    case 'completed':
      return 'Completed'
    case 'in_progress':
      return 'In progress'
    default:
      return 'Unanswered'
  }
}
</script>

<template>
  <div class="mx-auto max-w-2xl p-8">
    <h1 class="mb-6 text-2xl font-bold">Review &amp; Submit</h1>

    <ul class="mb-6 space-y-2">
      <li
        v-for="q in exam.questions"
        :key="q.id"
        class="flex items-center justify-between rounded bg-white px-4 py-3 shadow-sm"
      >
        <span>Question {{ q.index }}</span>
        <span
          class="text-sm"
          :class="{
            'text-green-600': exam.questionStates[q.id] === 'completed',
            'text-yellow-600': exam.questionStates[q.id] === 'in_progress',
            'text-gray-400': exam.questionStates[q.id] === 'unanswered',
          }"
        >
          {{ stateLabel(exam.questionStates[q.id]) }}
        </span>
      </li>
    </ul>

    <p v-if="error" class="mb-4 text-sm text-red-600">{{ error }}</p>

    <div class="flex justify-between">
      <AppButton variant="ghost" @click="router.push(ROUTES.EXAM)">← Back to exam</AppButton>
      <AppButton :disabled="submitting" @click="onSubmit">
        {{ submitting ? 'Grading…' : UI_TEXT.SUBMIT }}
      </AppButton>
    </div>
  </div>
</template>
