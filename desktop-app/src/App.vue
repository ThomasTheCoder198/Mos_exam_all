<script setup lang="ts">
import { onMounted } from 'vue'
import { useAppStore } from '@/stores/app.store'
import { useAuthStore } from '@/stores/auth.store'

const appStore = useAppStore()
const authStore = useAuthStore()

// Detect Office version on startup (Registry via Tauri; '365' fallback in browser).
onMounted(async () => {
  const version = await appStore.detectOffice()
  authStore.setOfficeVersion(version)
})
</script>

<template>
  <router-view />
</template>
