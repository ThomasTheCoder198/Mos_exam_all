<script setup lang="ts">
import { computed, ref } from 'vue'
import type { Question } from '@/types/domain'
import { UI_TEXT } from '@/constants'

const props = defineProps<{ question: Question; showHints: boolean }>()

const hintsOpen = ref(false)

// Minimal markdown: bold (**x**) and line breaks. We deliberately avoid a heavy
// markdown lib and never log question content.
const rendered = computed(() =>
  props.question.content
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
    .replace(/\n/g, '<br />'),
)
</script>

<template>
  <div class="rounded-lg bg-white p-6 shadow">
    <!-- eslint-disable-next-line vue/no-v-html -->
    <div class="prose max-w-none text-base leading-relaxed" v-html="rendered" />

    <div v-if="showHints && question.hints.length" class="mt-4">
      <button
        class="text-sm font-medium text-brand hover:underline"
        @click="hintsOpen = !hintsOpen"
      >
        {{ UI_TEXT.HINTS }} {{ hintsOpen ? '▲' : '▼' }}
      </button>
      <ul v-if="hintsOpen" class="mt-2 list-disc space-y-1 pl-6 text-sm text-gray-600">
        <li v-for="(hint, i) in question.hints" :key="i">{{ hint }}</li>
      </ul>
    </div>
  </div>
</template>
