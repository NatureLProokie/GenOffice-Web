import type { ApiContext } from '@genoffice/api-contract'

/** Navigation is a host action. Routing, grants and target validation live in core. */
export function browserEditorHost(openUrl: (url: string) => void): NonNullable<ApiContext['editor']> {
  return {
    openDocsResult(ticket) {
      openUrl('/docs/?result=' + encodeURIComponent(ticket))
    },
    open(target) {
      const url = '/' + target.kind + '/?'
      if ('newFile' in target) {
        const { dir } = target.newFile
        openUrl(url + 'new=1' + (dir ? '&dir=' + encodeURIComponent(dir) : ''))
      } else {
        openUrl(url + 'path=' + encodeURIComponent(target.path) + (target.page ? '&page=' + target.page : ''))
      }
      return true
    },
  }
}
