// Centralized constants. No hardcoded strings in components.

export const ROUTES = {
  LOGIN: '/login',
  HOME: '/home',
  SUBJECT_SELECT: '/subject-select',
  EXAM: '/exam',
  SUBMIT: '/submit',
  RESULT: '/result',
  COMPLETED: '/completed',
} as const

export const STORAGE_KEYS = {
  TOKEN: 'mos.token',
  USER: 'mos.user',
} as const

export const API = {
  // Placeholder base URL; backend is not implemented in this scope.
  BASE_URL: 'https://api.mospractice.com/api/v1',
  WS_URL: 'wss://api.mospractice.com/ws',
} as const

export const SCORE_SCALE_MAX = 1000

export const EXAM_DEFAULT_DURATION_SEC = 50 * 60 // 50 minutes, testing mode

export const UI_TEXT = {
  APP_NAME: 'MOS Practice',
  LOGIN_TITLE: 'Sign in',
  HOME_TITLE: 'Home',
  TILE_NEW_TEST: 'New Test',
  TILE_RESUME_TEST: 'Resume Test',
  TILE_COMPLETED: 'Completed Tests',
  TILE_REDEEM: 'Redeem Code',
  TILE_PROFILE: 'Profile',
  TILE_SETTINGS: 'Settings',
  SUBMIT: 'Submit',
  PREVIOUS: '← Previous',
  NEXT: 'Next →',
  HINTS: 'Hints',
  SAVE_EXIT: 'Save & Exit',
} as const
