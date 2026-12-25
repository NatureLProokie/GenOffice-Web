import type { BackendCore } from './core'
import {fetchRemoteImage,readBodyCapped,MAX_REMOTE_IMAGE_BYTES} from '@genoffice/electron-utils/remote-image'
export function registerRemoteImageService(core:BackendCore){
  core.register('ai:fetch-image', async (params) => {
    try {
      const response = await fetchRemoteImage(String(params))
      if (!response?.ok) return null
      const bytes = await readBodyCapped(response, MAX_REMOTE_IMAGE_BYTES)
      const contentType = response.headers.get('content-type') ?? ''
      const mime = contentType.includes('png')
        ? 'image/png'
        : contentType.includes('gif')
          ? 'image/gif'
          : 'image/jpeg'
      return { base64: Buffer.from(bytes).toString('base64'), mime }
    } catch {
      return null
    }
  })
}
