import { describe, expect, it } from 'vitest'
import { injectIntoHtml } from '../src/static-html'

describe('HTTP renderer CSP', () => {
  it('keeps the final frame directive separate from WebSocket connections', () => {
    const html = '<meta http-equiv="Content-Security-Policy" content="default-src \'self\'; connect-src \'self\' ws://localhost:*; frame-src /__preview:"><script type="module" src="main.js"></script>'
    const result = injectIntoHtml(html, '<script src="/__web/client.js"></script>', '127.0.0.1:8931')
    expect(result).toContain('connect-src \'self\' ws://localhost:* ws://127.0.0.1:8931; frame-src \'self\'"')
    expect(result.indexOf('/__web/client.js')).toBeLessThan(result.indexOf('type="module"'))
  })

  it('maps both Markdown image schemes to the document origin', () => {
    const html = '<meta http-equiv="Content-Security-Policy" content="img-src \'self\' data: /__mdasset: /__mdremote:; connect-src \'self\'"><body></body>'
    const result = injectIntoHtml(html, '<script src="preload.js"></script>', 'localhost:9000')
    expect(result).toContain('img-src \'self\' data:; connect-src \'self\' ws://localhost:9000')
    expect(result).not.toContain('/__mdremote:')
    expect(result).toContain('<script src="preload.js"></script></body>')
  })
})
