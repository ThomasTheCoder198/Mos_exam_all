<script setup lang="ts">
import { useRouter } from 'vue-router'
import AppButton from '@/components/common/AppButton.vue'
import { ROUTES } from '@/constants'
import type { CompletedTest } from '@/types/domain'

const router = useRouter()

// No backend yet; show an empty state with a sample structure.
const completed: CompletedTest[] = []
</script>

<template>
  <div class="mx-auto max-w-2xl p-8">
    <h1 class="mb-6 text-2xl font-bold">Completed Tests</h1>

    <div v-if="completed.length === 0" class="rounded bg-white p-8 text-center text-gray-500 shadow">
      No completed tests yet.
    </div>

    <ul v-else class="space-y-2">
      <li
        v-for="t in completed"
        :key="t.sessionId"
        class="flex items-center justify-between rounded bg-white px-4 py-3 shadow-sm"
      >
        <span>{{ t.subjectName }} — {{ t.examSetName }}</span>
        <span class="text-brand">{{ t.score }}</span>
      </li>
    </ul>

    <div class="mt-6">
      <AppButton variant="ghost" @click="router.push(ROUTES.HOME)">← Back to Home</AppButton>
    </div>
  </div>
</template>
