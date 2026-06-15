import { createRouter, createWebHistory } from 'vue-router'
import { ROUTES } from '@/constants'
import { useAuthStore } from '@/stores/auth.store'

const router = createRouter({
  history: createWebHistory(),
  routes: [
    { path: '/', redirect: ROUTES.LOGIN },
    { path: ROUTES.LOGIN, component: () => import('@/pages/LoginPage.vue') },
    { path: ROUTES.HOME, component: () => import('@/pages/HomePage.vue'), meta: { auth: true } },
    { path: ROUTES.SUBJECT_SELECT, component: () => import('@/pages/SubjectSelectPage.vue'), meta: { auth: true } },
    { path: ROUTES.EXAM, component: () => import('@/pages/ExamPage.vue'), meta: { auth: true } },
    { path: ROUTES.SUBMIT, component: () => import('@/pages/SubmitPage.vue'), meta: { auth: true } },
    { path: ROUTES.RESULT, component: () => import('@/pages/ResultPage.vue'), meta: { auth: true } },
    { path: ROUTES.COMPLETED, component: () => import('@/pages/CompletedTestsPage.vue'), meta: { auth: true } },
  ],
})

router.beforeEach((to) => {
  if (to.meta.auth) {
    const auth = useAuthStore()
    if (!auth.isAuthenticated()) {
      return ROUTES.LOGIN
    }
  }
  return true
})

export default router
