<script setup lang="ts">
import type { Question, QuestionState } from '@/types/domain'

defineProps<{
  questions: Question[]
  states: Record<string, QuestionState>
  currentIndex: number
}>()
const emit = defineEmits<{ select: [index: number] }>()

function dotClass(state: QuestionState | undefined): string {
  switch (state) {
    case 'completed':
      return 'bg-green-500 text-white'
    case 'in_progress':
      return 'bg-yellow-400 text-gray-900'
    default:
      return 'bg-gray-200 text-gray-700'
  }
}
</script>

<template>
  <div class="flex flex-wrap gap-2">
    <button
      v-for="(q, i) in questions"
      :key="q.id"
      class="h-9 w-9 rounded-full text-sm font-medium transition"
      :class="[dotClass(states[q.id]), { 'ring-2 ring-brand': i === currentIndex }]"
      :title="`Question ${q.index}`"
      @click="emit('select', i)"
    >
      {{ q.index }}
    </button>
  </div>
</template>
