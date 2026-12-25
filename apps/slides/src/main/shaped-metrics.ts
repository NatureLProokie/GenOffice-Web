import hbWasmPath from '../../../../node_modules/harfbuzzjs/dist/harfbuzz.wasm?asset'
import { setSlidesHarfBuzzPath } from '@genoffice/backend-core/slides-shaped-metrics'

setSlidesHarfBuzzPath(hbWasmPath)

export * from '@genoffice/backend-core/slides-shaped-metrics'
