const tip = document.createElement('div')
tip.className = 'tip'
tip.popover = 'manual'
tip.setAttribute('role', 'tooltip')
let owner = null,
  timer
function hide() {
  clearTimeout(timer)
  owner = null
  if (tip.matches(':popover-open')) tip.hidePopover()
}
function show(e) {
  const el = e.target.closest?.('[title],[data-tip]')
  if (!el) return
  if (el.title) {
    el.dataset.tip = el.title
    if (!el.getAttribute('aria-label') && !el.textContent.trim()) el.setAttribute('aria-label', el.title)
    el.removeAttribute('title')
  }
  if (el === owner) return
  hide()
  owner = el
  timer = setTimeout(() => {
    if (!el.isConnected || el.getAttribute('aria-expanded') === 'true') return
    tip.textContent = el.dataset.tip
    ;(el.closest('dialog[open]') || document.body).append(tip)
    tip.showPopover()
    const r = el.getBoundingClientRect(),
      w = tip.offsetWidth,
      h = tip.offsetHeight
    tip.style.left = Math.max(8, Math.min(innerWidth - w - 8, r.left + r.width / 2 - w / 2)) + 'px'
    tip.style.top = (r.bottom + h + 14 > innerHeight ? r.top - h - 6 : r.bottom + 6) + 'px'
  }, 350)
}
document.addEventListener('pointerover', show)
document.addEventListener('focusin', show)
document.addEventListener('pointerout', e => {
  if (owner && !owner.contains(e.relatedTarget)) hide()
})
for (const type of ['focusout', 'pointerdown', 'keydown', 'scroll']) document.addEventListener(type, hide, true)
function picker(input) {
  const zone = document.createElement('button'),
    idle = 'Choose files or drop them here'
  zone.type = 'button'
  zone.className = 'filepick'
  zone.textContent = idle
  input.hidden = true
  input.before(zone)
  zone.onclick = () => input.click()
  input.addEventListener('change', () => {
    zone.textContent = [...input.files].map(f => f.name).join(', ') || idle
  })
  zone.ondragover = e => {
    e.preventDefault()
    zone.classList.add('over')
  }
  zone.ondragleave = () => zone.classList.remove('over')
  zone.ondrop = e => {
    e.preventDefault()
    e.stopPropagation()
    zone.classList.remove('over')
    if (!e.dataTransfer.files.length) return
    input.files = e.dataTransfer.files
    input.dispatchEvent(new Event('change', {bubbles: true}))
  }
}
function scan() {
  document.querySelectorAll('input[type=file]:not([hidden])').forEach(picker)
  document.querySelectorAll('input:not([autocomplete])').forEach(x => {
    x.autocomplete = 'off'
    x.spellcheck = false
  })
}
new MutationObserver(scan).observe(document.body, {childList: true, subtree: true})
scan()
