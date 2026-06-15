<script setup lang="ts">
import { ref } from 'vue'
import { useRouter } from 'vue-router'
import AppButton from '@/components/common/AppButton.vue'
import { ROUTES, UI_TEXT } from '@/constants'
import { useAuthStore } from '@/stores/auth.store'

const router = useRouter()
const auth = useAuthStore()

const username = ref('candidate')
const password = ref('password')
const error = ref('')
const loading = ref(false)

async function onSubmit(): Promise<void> {
  error.value = ''
  loading.value = true
  try {
    await auth.login(username.value, password.value)
    router.push(ROUTES.HOME)
  } catch (e) {
    error.value = e instanceof Error ? e.message : 'Login failed'
  } finally {
    loading.value = false
  }
}
</script>

<template>
  <div class="flex h-full items-center justify-center">
    <form class="w-full max-w-sm rounded-lg bg-white p-8 shadow" @submit.prevent="onSubmit">
      <h1 class="mb-6 text-2xl font-bold">{{ UI_TEXT.APP_NAME }}</h1>
      <h2 class="mb-4 text-lg text-gray-600">{{ UI_TEXT.LOGIN_TITLE }}</h2>

      <label class="mb-3 block">
        <span class="mb-1 block text-sm font-medium">Username</span>
        <input
          v-model="username"
          type="text"
          class="w-full rounded border border-gray-300 px-3 py-2 focus:border-brand focus:outline-none"
        />
      </label>

      <label class="mb-4 block">
        <span class="mb-1 block text-sm font-medium">Password</span>
        <input
          v-model="password"
          type="password"
          class="w-full rounded border border-gray-300 px-3 py-2 focus:border-brand focus:outline-none"
        />
      </label>

      <p v-if="error" class="mb-3 text-sm text-red-600">{{ error }}</p>

      <AppButton type="submit" :disabled="loading" class="w-full">
        {{ loading ? 'Signing in…' : UI_TEXT.LOGIN_TITLE }}
      </AppButton>
    </form>
  </div>
</template>
