import { defineStore } from 'pinia'
import { ref } from 'vue'
import type { OfficeVersion } from '@/types/domain'
import { office } from '@/tauri/office'

export const useAppStore = defineStore('app', () => {
  const officeVersion = ref<OfficeVersion | null>(null)
  const officeDetected = ref(false)

  async function detectOffice(): Promise<OfficeVersion> {
    const version = await office.detectVersion()
    officeVersion.value = version
    officeDetected.value = true
    return version
  }

  return { officeVersion, officeDetected, detectOffice }
})
