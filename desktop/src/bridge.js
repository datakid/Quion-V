;(() => {
  const click = HTMLAnchorElement.prototype.click
  HTMLAnchorElement.prototype.click = function () {
    if (!this.download || !this.href.startsWith('blob:')) return click.call(this)
    const headers = {'x-name': encodeURIComponent(this.download)}
    fetch(this.href)
      .then(response => response.arrayBuffer())
      .then(bytes => window.__TAURI_INTERNALS__.invoke('save_file', new Uint8Array(bytes), {headers}))
      .catch(error => console.error(error))
  }
})()
