<script setup lang="ts">
import { onMounted, ref } from 'vue'
import { useRouter } from 'vue-router'
import AppButton from '@/components/common/AppButton.vue'
import { ROUTES } from '@/constants'
import type { ExamMode, ExamSet, Subject } from '@/types/domain'
import { useAuthStore } from '@/stores/auth.store'
import { useExamStore } from '@/stores/exam.store'
import { examService } from '@/services/exam.service'
import { office } from '@/tauri/office'

const router = useRouter()
const auth = useAuthStore()
const exam = useExamStore()

const step = ref<1 | 2 | 3>(1)
const subjects = ref<Subject[]>([])
const examSets = ref<ExamSet[]>([])
const selectedSubject = ref<Subject | null>(null)
const selectedSet = ref<ExamSet | null>(null)
const starting = ref(false)

onMounted(() => {
  subjects.value = auth.registeredSubjects
})

async function pickSubject(s: Subject): Promise<void> {
  selectedSubject.value = s
  examSets.value = await examService.getExamSets(s.id)
  step.value = 2
}

function pickSet(set: ExamSet): void {
  selectedSet.value = set
  step.value = 3
}

async function startMode(mode: ExamMode): Promise<void> {
  if (!selectedSubject.value || !selectedSet.value) return
  starting.value = true
  try {
    const subj = selectedSubject.value
    const set = selectedSet.value

    // Launch Office with the question file (no-op in browser).
    const path = set.questionFileName
    await office.launch(subj.officeApp, path)

    await exam.startSession(subj.id, set.id, subj.officeApp, mode, path)
    router.push(ROUTES.EXAM)
  } finally {
    starting.value = false
  }
}
</script>

<template>
  <div class="mx-auto max-w-2xl p-8">
    <div class="mb-6 flex items-center gap-2 text-sm">
      <span :class="step >= 1 ? 'font-semibold text-brand' : 'text-gray-400'">1. Subject</span>
      <span>→</span>
      <span :class="step >= 2 ? 'font-semibold text-brand' : 'text-gray-400'">2. Exam Set</span>
      <span>→</span>
      <span :class="step >= 3 ? 'font-semibold text-brand' : 'text-gray-400'">3. Mode</span>
    </div>

    <section v-if="step === 1">
      <h2 class="mb-4 text-lg font-semibold">Choose a subject</h2>
      <ul class="space-y-2">
        <li v-for="s in subjects" :key="s.id">
          <button
            class="w-full rounded bg-white px-4 py-3 text-left shadow-sm hover:shadow"
            @click="pickSubject(s)"
          >
            {{ s.name }} <span class="text-xs text-gray-400">({{ s.officeVersion }})</span>
          </button>
        </li>
      </ul>
    </section>

    <section v-else-if="step === 2">
      <h2 class="mb-4 text-lg font-semibold">Choose an exam set</h2>
      <ul class="space-y-2">
        <li v-for="set in examSets" :key="set.id">
          <button
            class="w-full rounded bg-white px-4 py-3 text-left shadow-sm hover:shadow"
            @click="pickSet(set)"
          >
            {{ set.name }}
          </button>
        </li>
      </ul>
      <button class="mt-4 text-sm text-brand hover:underline" @click="step = 1">← Back</button>
    </section>

    <section v-else>
      <h2 class="mb-4 text-lg font-semibold">Choose a mode</h2>
      <div class="grid grid-cols-2 gap-4">
        <AppButton :disabled="starting" @click="startMode('training')">Training</AppButton>
        <AppButton variant="secondary" :disabled="starting" @click="startMode('testing')">
          Testing
        </AppButton>
      </div>
      <button class="mt-4 text-sm text-brand hover:underline" @click="step = 2">← Back</button>
    </section>
  </div>
</template>
