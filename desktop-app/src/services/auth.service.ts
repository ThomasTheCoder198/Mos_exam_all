// Auth service. Backend is not implemented in this scope, so login is mocked.
import type { Subject, User } from '@/types/domain'
import { MOCK_SUBJECTS, MOCK_TOKEN, MOCK_USER } from '@/data/mock'

export interface LoginResult {
  user: User
  token: string
  registeredSubjects: Subject[]
}

export const authService = {
  /**
   * Mock login. Accepts any non-empty credentials and returns the mock user.
   * Replace with `http.post('/auth/login', ...)` when the backend exists.
   */
  async login(username: string, password: string): Promise<LoginResult> {
    if (!username.trim() || !password.trim()) {
      throw new Error('Username and password are required')
    }
    // Simulate latency.
    await new Promise((r) => setTimeout(r, 200))
    return {
      user: MOCK_USER,
      token: MOCK_TOKEN,
      registeredSubjects: MOCK_SUBJECTS,
    }
  },

  async logout(): Promise<void> {
    // No-op for mock.
  },
}
