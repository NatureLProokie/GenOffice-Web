/** Serve the live print snapshot under the editor origin, so CSP 'self', relative
 * stylesheets, lazy media and web fonts work even when printing on another host.
 * The browser never receives the credentials used for fetching local assets. */
export function editorPrintSource(html: string, baseUrl: string, headers: Record<string, string>) {
  const base = new URL(baseUrl)
  if (base.protocol !== 'http:' && base.protocol !== 'https:')
    throw new Error('Invalid print resource origin.')
  const url = new URL('./__print-snapshot', base).href
  const htmlAsset = base.pathname.startsWith('/__htmlasset://local/')
  const root = htmlAsset ? '/__htmlasset://local/' : base.pathname
  const snapshot = html.replace(/<base\b[^>]*>/gi, '')
  const policy =
    "default-src 'none'; style-src 'self' 'unsafe-inline'; font-src 'self' data:; img-src 'self' data:; base-uri 'none'; form-action 'none'"
  async function respond(input: string, method: string, signal?: AbortSignal): Promise<Response> {
    const requested = new URL(input)
    if (method !== 'GET' || requested.origin !== base.origin)
      return new Response(null, { status: 403 })
    if (requested.href === url) {
      return new Response(snapshot, {
        headers: {
          'content-type': 'text/html; charset=utf-8',
          'content-security-policy': policy,
          'cache-control': 'no-store',
        },
      })
    }
    if (
      !requested.pathname.startsWith(root) &&
      (htmlAsset || !requested.pathname.startsWith('/__media://'))
    ) {
      return new Response(null, { status: 403 })
    }
    const resource = await fetch(requested, { headers, redirect: 'error', signal })
    return new Response(resource.body, {
      status: resource.status,
      headers: {
        'content-type': resource.headers.get('content-type') ?? 'application/octet-stream',
        'cache-control': 'no-store',
      },
    })
  }
  return { url, respond }
}

/** A print snapshot is already browser HTML. Rewriting it back to desktop
 * protocol URLs would also corrupt text the user typed into the document. */
export function isDocsPrintRequest(channel: string): boolean {
  return channel === 'docs:print-pdf-buffer' || channel === 'docs:export-pdf'
}
