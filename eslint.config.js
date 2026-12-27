const names =
  'window document self crypto TextEncoder TextDecoder File Blob URL Worker localStorage matchMedia MutationObserver innerWidth innerHeight navigator setTimeout clearTimeout console Event Intl process Buffer structuredClone DOMParser CSS requestAnimationFrame postMessage addEventListener fetch CompressionStream DecompressionStream Response AbortController HTMLElement Element Node getComputedStyle performance queueMicrotask'
export default [
  {
    files: ['engines/**/*.js', 'apps/**/*.js', 'scripts/**/*.mjs', 'tests.js'],
    languageOptions: {
      ecmaVersion: 'latest',
      sourceType: 'module',
      globals: Object.fromEntries(names.split(' ').map(name => [name, 'readonly']))
    },
    rules: {
      'no-undef': 'error',
      'no-dupe-keys': 'error',
      'no-unused-vars': ['error', {args: 'none', caughtErrors: 'none'}]
    }
  }
]
