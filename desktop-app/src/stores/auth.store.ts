import { defineStore } from 'pinia'
import { ref } from 'vue'
import type { OfficeVersion, Subject, User } from '@/types/domain'
import { STORAGE_KEYS } from '@/constants'
import { authService } from '@/services/auth.service'

export const useAuthStore = defineStore('auth', () => {
  const user = ref<User | null>(null)
  const token = ref<string | null>(localStorage.getItem(STORAGE_KEYS.TOKEN))
  const officeVersion = ref<OfficeVersion | null>(null)
  const registeredSubjects = ref<Subject[]>([])

  const isAuthenticated = () => !!token.value

  async function login(username: string, password: string): Promise<void> {
    const result = await authService.login(username, password)
    user.value = result.user
    token.value = result.token
    registeredSubjects.value = result.registeredSubjects
    localStorage.setItem(STORAGE_KEYS.TOKEN, result.token)
    localStorage.setItem(STORAGE_KEYS.USER, JSON.stringify(result.user))
  }

  async function logout(): Promise<void> {
    await authService.logout()
    user.value = null
    token.value = null
    registeredSubjects.value = []
    localStorage.removeItem(STORAGE_KEYS.TOKEN)
    localStorage.removeItem(STORAGE_KEYS.USER)
  }

  function setOfficeVersion(version: OfficeVersion): void {
    officeVersion.value = version
  }

  return {
    user,
    token,
    officeVersion,
    registeredSubjects,
    isAuthenticated,
    login,
    logout,
    setOfficeVersion,
  }
})
