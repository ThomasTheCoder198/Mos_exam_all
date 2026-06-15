<script setup lang="ts">
import { computed } from 'vue'
import { useRouter } from 'vue-router'
import { ROUTES, UI_TEXT } from '@/constants'
import { useAuthStore } from '@/stores/auth.store'
import { useAppStore } from '@/stores/app.store'

const router = useRouter()
const auth = useAuthStore()
const app = useAppStore()

interface Tile {
  key: string
  label: string
  action: () => void
  enabled: boolean
}

const tiles = computed<Tile[]>(() => [
  { key: 'new', label: UI_TEXT.TILE_NEW_TEST, action: () => router.push(ROUTES.SUBJECT_SELECT), enabled: true },
  { key: 'resume', label: UI_TEXT.TILE_RESUME_TEST, action: () => {}, enabled: false },
  { key: 'completed', label: UI_TEXT.TILE_COMPLETED, action: () => router.push(ROUTES.COMPLETED), enabled: true },
  { key: 'redeem', label: UI_TEXT.TILE_REDEEM, action: () => {}, enabled: false },
  { key: 'profile', label: UI_TEXT.TILE_PROFILE, action: () => {}, enabled: false },
  { key: 'settings', label: UI_TEXT.TILE_SETTINGS, action: () => {}, enabled: false },
])

// Registered subjects, specialist before expert.
const subjects = computed(() =>
  [...auth.registeredSubjects].sort((a, b) =>
    a.level === b.level ? 0 : a.level === 'specialist' ? -1 : 1,
  ),
)

function logout(): void {
  auth.logout().then(() => router.push(ROUTES.LOGIN))
}
</script>

<template>
  <div class="mx-auto max-w-4xl p-8">
    <header class="mb-8 flex items-center justify-between">
      <div>
        <h1 class="text-2xl font-bold">{{ UI_TEXT.HOME_TITLE }}</h1>
        <p class="text-sm text-gray-500">
          {{ auth.user?.fullName }} · Office {{ app.officeVersion ?? '—' }}
        </p>
      </div>
      <button class="text-sm text-brand hover:underline" @click="logout">Sign out</button>
    </header>

    <section class="mb-10 grid grid-cols-3 gap-4">
      <button
        v-for="tile in tiles"
        :key="tile.key"
        :disabled="!tile.enabled"
        class="flex h-28 items-center justify-center rounded-lg bg-white text-lg font-semibold shadow transition hover:shadow-md disabled:opacity-40"
        @click="tile.action"
      >
        {{ tile.label }}
      </button>
    </section>

    <section>
      <h2 class="mb-3 text-lg font-semibold">Registered Subjects</h2>
      <ul class="space-y-2">
        <li
          v-for="s in subjects"
          :key="s.id"
          class="flex items-center justify-between rounded bg-white px-4 py-2 shadow-sm"
        >
          <span>{{ s.name }}</span>
          <span class="text-xs uppercase text-gray-400">{{ s.level }} · {{ s.officeVersion }}</span>
        </li>
      </ul>
    </section>
  </div>
</template>
