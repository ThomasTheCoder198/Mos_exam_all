// Wrappers for Tauri security commands. All are no-ops in a browser.
import { invoke } from './core'

export const security = {
  /** Apply SetWindowDisplayAffinity(WDA_EXCLUDEFROMCAPTURE) to the window. */
  blockScreenshot(): Promise<void> {
    return invoke<void>('block_screenshot', undefined, undefined)
  },

  unblockScreenshot(): Promise<void> {
    return invoke<void>('unblock_screenshot', undefined, undefined)
  },

  blockClipboard(): Promise<void> {
    return invoke<void>('block_clipboard', undefined, undefined)
  },

  unblockClipboard(): Promise<void> {
    return invoke<void>('unblock_clipboard', undefined, undefined)
  },

  /** Keep the exam window on top (focus assist). */
  lockFocus(): Promise<void> {
    return invoke<void>('lock_focus', undefined, undefined)
  },

  unlockFocus(): Promise<void> {
    return invoke<void>('unlock_focus', undefined, undefined)
  },
}
