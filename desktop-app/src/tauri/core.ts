// Thin wrapper around Tauri's invoke that degrades gracefully when the app is
// run in a plain browser (vite dev without the Tauri shell). This lets the full
// Vue flow be exercised in a browser for development/testing.

import { invoke as tauriInvoke } from '@tauri-apps/api/core'

export function isTauri(): boolean {
  return typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window
}

/**
 * Invoke a Tauri command. In a non-Tauri environment, returns the provided
 * fallback instead of throwing, so security/office calls become no-ops in the
 * browser.
 */
export async function invoke<T>(
  cmd: string,
  args?: Record<string, unknown>,
  fallback?: T,
): Promise<T> {
  if (!isTauri()) {
    return fallback as T
  }
  return tauriInvoke<T>(cmd, args)
}
