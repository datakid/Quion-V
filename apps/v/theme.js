;(() => {
  const system = matchMedia('(prefers-color-scheme: dark)'),
    key = 'quoin.v.theme',
    root = document.documentElement
  let mode = 'system'
  try {
    mode = localStorage.getItem(key) || localStorage.getItem('quion.v.theme') || mode
  } catch {}
  if (!['paper', 'ink'].includes(mode)) mode = 'system'
  function apply() {
    root.dataset.theme = mode
    root.classList.toggle('ink', mode === 'ink' || (mode === 'system' && system.matches))
  }
  apply()
  system.addEventListener('change', apply)
  document.addEventListener('DOMContentLoaded', () => {
    const select = document.getElementById('theme')
    select.value = mode
    select.addEventListener('change', () => {
      mode = select.value
      apply()
      try {
        localStorage.setItem(key, mode)
      } catch {}
    })
  })
})()
