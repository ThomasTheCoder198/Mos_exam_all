// Wrappers for Tauri Office commands.
import { invoke, isTauri } from './core'
import type { OfficeApp, OfficeVersion } from '@/types/domain'

export const office = {
  /** Read Office version from the registry. Defaults to '365' in a browser. */
  async detectVersion(): Promise<OfficeVersion> {
    return invoke<OfficeVersion>('detect_office_version', undefined, '365')
  },

  /** Open the question file in the right Office app. */
  launch(app: OfficeApp, path: string): Promise<void> {
    return invoke<void>('launch_office', { app, path }, undefined)
  },

  /** Kill the Office process after submit. */
  close(): Promise<void> {
    return invoke<void>('close_office', undefined, undefined)
  },

  /**
   * Save a temp copy of the candidate file for Open XML SDK checkers and return
   * its absolute path. In a browser this returns a stub path.
   */
  async saveTempFile(officePath: string, sessionId: string): Promise<string> {
    const fallback = `C:\\Temp\\mos_grading\\${sessionId}\\exam`
    return invoke<string>('save_temp_file', { officePath, sessionId }, fallback)
  },

  available(): boolean {
    return isTauri()
  },
}
