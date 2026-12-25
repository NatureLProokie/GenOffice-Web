/** Emscripten factory used with a host-provided wasm binary. */
declare module '*/harfbuzzjs/dist/harfbuzz.js' {
  export default function createHarfBuzz(options?: Record<string, unknown>): Promise<unknown>
}
