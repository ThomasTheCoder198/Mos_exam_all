// Axios instance with a JWT interceptor. Components must use services, never
// axios directly.
import axios from 'axios'
import { API, STORAGE_KEYS } from '@/constants'

export const http = axios.create({
  baseURL: API.BASE_URL,
  timeout: 15000,
})

http.interceptors.request.use((config) => {
  const token = localStorage.getItem(STORAGE_KEYS.TOKEN)
  if (token) {
    config.headers.Authorization = `Bearer ${token}`
  }
  return config
})
