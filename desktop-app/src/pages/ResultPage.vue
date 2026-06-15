<script setup lang="ts">
import { computed } from 'vue'
import { useRouter } from 'vue-router'
import AppButton from '@/components/common/AppButton.vue'
import { ROUTES, SCORE_SCALE_MAX } from '@/constants'
import { useExamStore } from '@/stores/exam.store'

const router = useRouter()
const exam = useExamStore()

const result = computed(() => exam.result)
const isTesting = computed(() => exam.isTesting)

// Map a question id to its 1-based index for display.
const indexById = computed(() => {
  const map: Record<string, number> = {}
  for (const q of exam.questions) map[q.id] = q.index
  return map
})

function backHome(): void {
  exam.reset()
  router.push(ROUTES.HOME)
}
</script>

<template>
  <div v-if="result" class="mx-auto max-w-2xl p-8">
    <h1 class="mb-2 text-2xl font-bold">Result</h1>

    <div class="mb-6 rounded-lg bg-white p-6 text-center shadow">
      <div class="text-5xl font-bold text-brand">{{ result.score }}</div>
      <div class="text-sm text-gray-500">out of {{ SCORE_SCALE_MAX }}</div>
      <div class="mt-2 text-sm">
        {{ result.passedCount }} / {{ result.totalCount }} questions passed
      </div>
    </div>

    <!-- Training mode shows per-question pass/fail; testing shows total only. -->
    <section v-if="!isTesting">
      <h2 class="mb-3 text-lg font-semibold">Breakdown</h2>
      <ul class="space-y-2">
        <li
          v-for="r in result.results"
          :key="r.questionId"
          class="flex items-center justify-between rounded bg-white px-4 py-3 shadow-sm"
        >
          <span>Question {{ indexById[r.questionId] ?? '?' }}</span>
          <span :class="r.passed ? 'text-green-600' : 'text-red-600'">
            {{ r.passed ? 'Pass' : 'Fail' }}
          </span>
        </li>
      </ul>
    </section>

    <div class="mt-8">
      <AppButton @click="backHome">Back to Home</AppButton>
    </div>
  </div>

  <div v-else class="p-8 text-center text-gray-500">No result available.</div>
</template>
