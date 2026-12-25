export const canTransfer = document.currentScript?.hasAttribute('data-workspace') === true

const cn = () => (document.documentElement.lang || navigator.language).startsWith('zh')
export function label(chinese: string, english: string): string {
  return cn() ? chinese : english
}

export function downloadLink(path: string, name: string): HTMLAnchorElement {
  const link = document.createElement('a')
  link.href = '/__files?path=' + encodeURIComponent(path)
  link.download = name
  link.textContent = label('下载', 'Download')
  link.title = label('下载到本机', 'Download to this device')
  link.style.cssText =
    'margin-left:auto;padding:0 6px;color:var(--accent,#0969da);text-decoration:none'
  link.onclick = (event) => event.stopPropagation()
  link.ondblclick = (event) => event.stopPropagation()
  return link
}

export function attachUpload(options: {
  key: string
  multiple: boolean
  extensions: string[]
  panel: HTMLElement
  button: HTMLButtonElement
  signal: AbortSignal
  onPicked(paths: string[]): void
  onError(message: string): void
}) {
  const { panel, button, extensions, multiple, signal } = options
  const input = document.createElement('input')
  input.type = 'file'
  input.hidden = true
  input.multiple = multiple
  input.accept = extensions.map((ext) => '.' + ext).join(',')
  const text = label('从本机上传并打开', 'Upload from this device')
  button.textContent = text
  button.hidden = false
  panel.appendChild(input)
  button.onclick = () => input.click()
  input.onchange = () => void upload(Array.from(input.files ?? []))
  panel.ondragover = (event) => event.preventDefault()
  panel.ondrop = (event) => {
    event.preventDefault()
    event.stopPropagation()
    void upload(Array.from(event.dataTransfer?.files ?? []))
  }
  async function upload(files: File[]) {
    if (button.disabled || !files.length) return
    if (!multiple && files.length > 1)
      return options.onError(label('请选择一个文件', 'Choose one file'))
    const paths: string[] = []
    button.disabled = true
    try {
      for (const file of files) {
        button.textContent =
          label('上传中', 'Uploading') + ' ' + (paths.length + 1) + '/' + files.length
        const reply = await fetch('/__files?name=' + encodeURIComponent(file.name), {
          method: 'POST',
          headers: { 'X-GenOffice-Picker': options.key },
          body: file,
          signal,
        })
        if (!reply.ok) {
          const message =
            reply.status === 413
              ? label('文件超过 200 MB', 'File exceeds 200 MB')
              : reply.status === 415
                ? label('不支持此文件类型', 'Unsupported file type')
                : label('上传失败', 'Upload failed')
          throw new Error(file.name + ': ' + message)
        }
        paths.push((await reply.json()).path)
      }
    } catch (error) {
      if (!signal.aborted) options.onError(error instanceof Error ? error.message : String(error))
    } finally {
      input.value = ''
      button.disabled = false
      button.textContent = text
      if (paths.length && !signal.aborted) options.onPicked(paths)
    }
  }
  return upload
}
