/** Adapt the renderer's desktop CSP and preload scripts for its HTTP origin. */
export function injectIntoHtml(html: string, injection: string, reqHost: string): string {
  const localSchemes = /^(?:\/__(?:media|mdasset|mdremote|preview|htmlasset)|genoffice-docx-media|md-asset|md-remote|html-preview|html-asset):$/
  html = html.replace(/<meta\b[^>]*>/gi, (tag) => {
    if (!/\bhttp-equiv\s*=\s*(["'])Content-Security-Policy\1/i.test(tag)) return tag
    return tag.replace(/\bcontent\s*=\s*(["'])([\s\S]*?)\1/i, (_attribute, quote: string, policy: string) => {
      const directives = policy.split(';').map((directive) => {
        const [name, ...sources] = directive.trim().split(/\s+/)
        if (!name) return ''
        const webSources = sources.map((source) => localSchemes.test(source) ? "'self'" : source)
        if (name.toLowerCase() === 'connect-src') webSources.push('ws://' + reqHost)
        return [name, ...new Set(webSources)].join(' ')
      })
      return 'content=' + quote + directives.join('; ') + quote
    })
  })
  const moduleScript = /<script[^>]*type=["']module["'][^>]*>/
  const match = moduleScript.exec(html)
  if (match) return html.slice(0, match.index) + injection + html.slice(match.index)
  return html.replace('</body>', injection + '</body>')
}
