import { useEffect } from 'react'

/** Electron has its own save-on-close flow. Browser tabs can only ask before leaving. */
export function useBrowserCloseGuard(dirty: boolean): void {
  useEffect(() => {
    if (!dirty || !('__genofficeWebClient' in window)) return
    const confirmLeave = (event: BeforeUnloadEvent) => {
      event.preventDefault()
      event.returnValue = true
    }
    window.addEventListener('beforeunload', confirmLeave)
    return () => window.removeEventListener('beforeunload', confirmLeave)
  }, [dirty])
}
