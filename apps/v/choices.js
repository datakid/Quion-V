const glyph = {system: 'monitor', paper: 'sun', ink: 'moon'}
const icon = name => `<i data-lucide="${name}"></i>`
export function enhance(root) {
  for (const field of root.querySelectorAll('select:not([hidden])')) {
    if (!HTMLElement.prototype.showPopover) continue
    const theme = field.id === 'theme',
      name = field.getAttribute('aria-label'),
      options = [...field.options]
    const button = document.createElement('button'),
      list = document.createElement('div')
    button.className = 'choice'
    button.type = 'button'
    button.setAttribute('aria-haspopup', 'listbox')
    button.setAttribute('aria-expanded', 'false')
    list.className = 'choices'
    list.id = field.id + '-choices'
    list.popover = 'auto'
    list.tabIndex = -1
    list.setAttribute('role', 'listbox')
    list.setAttribute('aria-label', name)
    button.setAttribute('aria-controls', list.id)
    field.hidden = true
    field.after(button, list)
    let cursor = 0,
      buffer = '',
      timer
    const items = options.map((o, i) => {
      const item = document.createElement('div')
      item.id = list.id + '-' + i
      item.setAttribute('role', 'option')
      item.innerHTML = (theme ? icon(glyph[o.value]) : '') + '<span></span>' + icon('check')
      item.querySelector('span').textContent = o.text
      item.onclick = () => choose(i)
      list.append(item)
      return item
    })
    function sync() {
      const text = options[field.selectedIndex]?.text || 'No procedures'
      button.disabled = !options.length || field.disabled
      button.setAttribute('aria-label', name + ': ' + text)
      button.title = name + ': ' + text
      button.innerHTML = (theme ? icon(glyph[field.value]) : '') + '<span></span>' + icon('chevron-down')
      button.querySelector('span').textContent = text
      items.forEach((item, i) => item.setAttribute('aria-selected', i === field.selectedIndex))
      window.lucide?.createIcons()
    }
    function focus(i) {
      items[cursor].classList.remove('focused')
      cursor = Math.max(0, Math.min(items.length - 1, i))
      items[cursor].classList.add('focused')
      list.setAttribute('aria-activedescendant', items[cursor].id)
      items[cursor].scrollIntoView({block: 'nearest'})
    }
    function choose(i) {
      list.hidePopover()
      button.focus()
      if (i === field.selectedIndex) return
      field.selectedIndex = i
      field.dispatchEvent(new Event('change', {bubbles: true}))
    }
    function open() {
      if (list.matches(':popover-open')) return list.hidePopover()
      const r = button.getBoundingClientRect(),
        below = innerHeight - r.bottom - 12,
        above = r.top - 12,
        up = below < 200 && above > below
      const width = Math.min(innerWidth - 16, Math.max(r.width, theme ? 160 : 260))
      Object.assign(list.style, {
        width: width + 'px',
        left: Math.max(8, Math.min(innerWidth - width - 8, theme ? r.right - width : r.left)) + 'px',
        maxHeight: Math.min(290, up ? above : below) + 'px',
        top: up ? 'auto' : r.bottom + 4 + 'px',
        bottom: up ? innerHeight - r.top + 4 + 'px' : 'auto'
      })
      button.setAttribute('aria-expanded', 'true')
      list.showPopover()
      list.focus({preventScroll: true})
      focus(field.selectedIndex)
    }
    list.onbeforetoggle = e => {
      if (e.newState === 'closed') button.setAttribute('aria-expanded', 'false')
    }
    let closing = false
    button.onpointerdown = () => {
      closing = list.matches(':popover-open')
    }
    button.onclick = e => {
      if (closing && e.detail) {
        closing = false
        list.hidePopover()
      } else open()
    }
    button.onkeydown = e => {
      if (['ArrowUp', 'ArrowDown'].includes(e.key)) {
        e.preventDefault()
        open()
      }
    }
    list.onkeydown = e => {
      const moves = {ArrowDown: cursor + 1, ArrowUp: cursor - 1, Home: 0, End: items.length - 1}
      if (Object.hasOwn(moves, e.key)) focus(moves[e.key])
      else if (['Enter', ' '].includes(e.key)) choose(cursor)
      else if (['Escape', 'Tab'].includes(e.key)) {
        list.hidePopover()
        button.focus()
        if (e.key === 'Tab') return
      } else if (e.key.length === 1 && !e.ctrlKey && !e.metaKey) {
        clearTimeout(timer)
        buffer += e.key.toLowerCase()
        timer = setTimeout(() => (buffer = ''), 650)
        const index = options.findIndex(o => o.text.toLowerCase().startsWith(buffer))
        if (index >= 0) focus(index)
      } else return
      e.preventDefault()
      e.stopPropagation()
    }
    field.addEventListener('change', sync)
    sync()
  }
}
window.addEventListener('resize', () =>
  document.querySelectorAll('.choices:popover-open').forEach(el => el.hidePopover())
)
