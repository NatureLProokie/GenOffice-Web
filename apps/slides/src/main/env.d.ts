/** electron-vite main-process asset import: ?asset copies the file into the bundle and returns its runtime path */
declare module '*?asset' {
  const path: string
  export default path
}

/** harfbuzzjs low-level Emscripten factory (deep-path import; the wrapper has a top-level await and cannot go into a CJS bundle) */
declare module '*/harfbuzzjs/dist/harfbuzz.js' {
  function createHarfBuzz(moduleArg?: Record<string, unknown>): Promise<unknown>
  export default createHarfBuzz
}
