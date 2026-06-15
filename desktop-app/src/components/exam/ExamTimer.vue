<script setup lang="ts">
import { computed, onMounted, onUnmounted, ref } from 'vue'

const props = defineProps<{ seconds: number }>()
const emit = defineEmits<{ tick: []; expired: [] }>()

const intervalId = ref<number | null>(null)

const display = computed(() => {
  const s = Math.max(0, props.seconds)
  const m = Math.floor(s / 60)
  const sec = s % 60
  return `${String(m).padStart(2, '0')}:${String(sec).padStart(2, '0')}`
})

onMounted(() => {
  intervalId.value = window.setInterval(() => {
    if (props.seconds <= 0) {
      emit('expired')
      return
    }
    emit('tick')
  }, 1000)
})

onUnmounted(() => {
  if (intervalId.value !== null) window.clearInterval(intervalId.value)
})
</script>

<template>
  <span class="font-mono text-base" :class="{ 'text-red-600': seconds <= 60 }">
    {{ display }} ⏱
  </span>
</template>
