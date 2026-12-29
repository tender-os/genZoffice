// Browser stand-in for the Electron preload bridge (window.desktop) of the Docs app.
// Open: a browser file picker (File > Open) or a sample from /samples (?doc=name, or the host panel).
// Save: every save is POSTed to the dev server (GENOFFICE_SAVE_DIR) and offered as a browser download.
// Font metrics: the dev server answers from this machine's installed fonts. The production build has no
// provider, so the renderer lays out from its bundled macOS snapshot (font-resolve.ts treats a missing
// window.desktop.fontMetrics as no installed-font index).
// Markers: the app hands over its editor (vite.config.ts, hostEditorHandle); the shim registers the
// markers plugin on it and routes vound:markers, vound:scrollTo and vound:focus to it.
// Review mode: vound:open with mode 'review' puts the handed-over editor in review mode (reviewMode.ts),
// which reports edits and caret moves in marked blocks and shows the field chip; an open without it leaves
// review mode. A save in review mode does not seal the markers (markersPlugin.ts, markersOnSave).
// View mode: vound:open with mode 'view' makes the handed-over editor read-only (viewMode.ts); it saves nothing.
// Reveal: vound:opened tells the host the opened document is in; vound:reveal marks a cited passage (reveal.ts), once
// its pages are laid out (revealQueue.ts).
// Field writes: vound:setFieldValue and vound:placeCaret act on the handed-over editor (fieldWrite.ts); every
// setFieldValue is answered with vound:fieldValueResult.
// Field styles: vound:setFieldStyle restyles a field's text (fieldStyle.ts), answered with vound:fieldStyleResult.
// Language: an embedding host picks the UI language with ?lang= (embedLocale.ts); stand-alone stays English.
// Zoom: the app's width fit asks reviewFitWidth and reviewFitZoom (the reviewFitZoom transform in
// vite.config.ts); in review mode they keep the field chip's gutter free and cap the fit at 100 %.
import type { Editor } from '@tiptap/core'
import type { EditorView } from '@tiptap/pm/view'
import { htmlLang } from '@genoffice/i18n'
import { EDITOR_FEATURES, isEmbedded, type EditorToHost, type OpenMode, type SlotMarker } from './embed-protocol'
import { acceptsHostMessage, readHostMessage } from './embedMessages'
import { embeddedSave } from './embeddedSave'
import { embedLang } from './embedLocale'
import { isLockedToFields, setEditScope } from './editScope'
import { fillWithAiLabel, fillWithAiMessage } from './fillWithAi'
import { caretIds } from './fieldReporting'
import { applyFieldStyle } from './fieldStyle'
import { applyFieldValue, placeCaret } from './fieldWrite'
import { reopenField, settleField } from './fieldSettle'
import { clearSpots, releaseSpot } from './heldSpots'
import { markersKey, markersOnSave, markersPlugin, scrollToMarker, setCurrent, setMarkers, resetMarkers } from './markersPlugin'
import { enterReviewMode, leaveReviewMode } from './reviewMode'
import { insertSignaturePicture } from './signatureInsert'
import { signatureEntries } from './signatureMenu'
import { setSignatureNames } from './signatureNames'
import { pasteSignature } from './signaturePaste'
import { removeSignaturePictures } from './signatureRemoval'
import { reviewFitWidth, reviewFitZoom } from './reviewGutter'
import { menuShows } from './reviewMenu'
import { enterViewMode, leaveViewMode } from './viewMode'
import { clearReveal, revealKey, revealPlugin } from './reveal'
import { createRevealQueue } from './revealQueue'
import { createViewHold } from './viewHold'
import { historyReportKey, historyReportPlugin, MENU_COMMANDS, refocusOnReturn, SET_ZOOM_COMMAND } from './hostCommands'
type Handler = (...args: unknown[]) => void
const calls: string[] = []
let openHandler: Handler | null = null
let menuHandler: Handler | null = null
let hostEditor: Editor | null = null
/** markers that arrived before the app handed over its editor */
let pendingMarkers: SlotMarker[] | null = null
/** the mode of the last vound:open; applied when the app hands over its editor if the open came first */
let openMode: OpenMode | 'plain' = 'plain'
const embedded = isEmbedded()
// same-origin only: the host and the editor are served from one origin (embed-protocol.ts)
const toHost = (msg: EditorToHost, transfer: Transferable[] = []) => { if (embedded) window.parent.postMessage(msg, window.location.origin, transfer) }
const enterMode: Record<OpenMode | 'plain', (editor: Editor) => void> = {
  plain: (editor) => { leaveViewMode(editor); leaveReviewMode(editor) },
  review: (editor) => { leaveViewMode(editor); enterReviewMode(editor, toHost) },
  view: (editor) => { leaveReviewMode(editor); enterViewMode(editor) },
}
const applyMode = (editor: Editor) => enterMode[openMode](editor)
const reveals = createRevealQueue(toHost)
const viewHold = createViewHold(document)
const documentChanged = (view: EditorView) => {
  reveals.documentChanged(view)
  viewHold.arrived(view)
}
/** the answer to a field write that arrives before the app handed over its editor */
const noEditor = { ok: false, reason: 'noBlock' } as const
// the app reports its unsaved-changes state on every render (vite.config.ts, hostReportsDirty); the host hears changes only
let lastDirty = false
const hostDirty = (dirty: boolean) => { if (dirty === lastDirty) return; lastDirty = dirty; toHost({ type: 'vound:dirty', dirty }) }
const params = new URLSearchParams(location.search)
const docName = params.get('doc')
const uiLang = embedLang(location.search, embedded)
const lastSave: { name: string; bytes: Uint8Array | null; url: string | null } = { name: '', bytes: null, url: null }
async function devFontMetrics(family: string) {
  const res = await fetch(`/__font-metrics?family=${encodeURIComponent(family)}`)
  return res.ok ? res.json() : null
}
const sampleResult = (name: string) => ({ path: `/samples/${name}.docx`, name: `${name}.docx`, dataUrl: `/samples/${name}.docx`, hash: '' })
const fileResult = (file: File) => ({ path: `/local/${file.name}`, name: file.name, dataUrl: URL.createObjectURL(file), hash: '' })
function pickFile(): Promise<File | null> {
  return new Promise((resolve) => {
    const input = document.createElement('input'); input.type = 'file'; input.accept = '.docx'
    input.onchange = () => resolve(input.files?.[0] ?? null)
    // no change event fires on cancel in every browser; a focus return without a file counts as cancel
    window.addEventListener('focus', () => setTimeout(() => resolve(input.files?.[0] ?? null), 400), { once: true })
    input.click()
  })
}
function download(name: string, bytes: Uint8Array) {
  if (lastSave.url) URL.revokeObjectURL(lastSave.url)
  const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }))
  lastSave.url = url
  const a = document.createElement('a'); a.href = url; a.download = name.endsWith('.docx') ? name : `${name}.docx`; a.click()
}
async function persist(path: string, data: ArrayBuffer, triggerDownload: boolean, auto?: boolean) {
  // the host owns persistence when embedded; only explicit saves reach it (embeddedSave.ts)
  // review mode keeps the markers through a save (the re-parse keeps only those posted since), the plain embed seals them
  // view mode has nothing to save: answered like a deferred autosave, nothing reaches the host
  if (openMode === 'view') return { ok: false, reason: 'external-modified' as const }
  if (embedded) return embeddedSave(path, data, auto, toHost, () => { if (hostEditor) markersOnSave(hostEditor.view, openMode === 'review' ? 'review' : 'plain') })
  const name = path.split('/').pop()!.replace(/\.docx$/, '')
  lastSave.name = name; lastSave.bytes = new Uint8Array(data)
  const res = await fetch(`/__save?name=${encodeURIComponent(name)}`, { method: 'POST', body: data }).catch(() => null)
  if (triggerDownload) download(name, lastSave.bytes)
  return { ok: !!res && res.ok, path }
}
function handOverEditor(editor: Editor) {
  hostEditor = editor
  // registering a keyed plugin twice throws; a re-run effect hands over the same editor again
  if (!markersKey.getState(editor.state)) editor.registerPlugin(markersPlugin)
  if (!revealKey.getState(editor.state)) editor.registerPlugin(revealPlugin(documentChanged))
  if (!historyReportKey.get(editor.state)) editor.registerPlugin(historyReportPlugin(toHost))
  if (pendingMarkers) setMarkers(editor.view, pendingMarkers)
  pendingMarkers = null
  applyMode(editor)
}
const known: Record<string, unknown> = {
  getLanguage: async () => uiLang,
  getTheme: async () => 'light',
  getDocumentTheme: async () => 'follow',
  getSystemLocale: async () => htmlLang(uiLang),
  getAuthorName: async () => 'Reviewer',
  getAiPanelPrefs: async () => ({}),
  getAiSettings: async () => ({}),
  getRecentFiles: async () => [],
  getAutoSaveDefault: async () => false,
  args: async () => [],
  cwd: async () => '/',
  allowedRoots: async () => [],
  listPrinters: async () => [],
  kbList: async () => [],
  listDocsTabs: async () => [],
  consumePendingOpenDocx: async () => (docName ? sampleResult(docName) : null),
  consumeNewBlankDoc: async () => !docName,
  consumeAiDocContent: async () => null,
  consumeHeadlessExport: async () => null,
  // undefined, not a stub: the Proxy below would otherwise answer with a function that resolves to nothing
  fontMetrics: import.meta.env.DEV ? devFontMetrics : undefined,
  // File > Open
  openDocx: async () => { const f = await pickFile(); return f ? fileResult(f) : null },
  openDocxPath: async (path: string) => sampleResult(path.split('/').pop()!.replace(/\.docx$/, '')),
  // Save (Cmd+S) writes to the server folder and downloads; Save As / first save of a new doc do the same
  // auto is true for autosave ticks (apps/docs/src/shared/ipc.ts saveDocx)
  saveDocx: (path: string, data: ArrayBuffer, auto?: boolean) => persist(path, data, true, auto),
  saveDocxAs: (defaultName: string, data: ArrayBuffer) => persist(`/local/${defaultName}`, data, true),
  saveDocxNew: (defaultName: string, data: ArrayBuffer) => persist(`/local/${defaultName}`, data, true),
  saveDocxTo: (path: string, data: ArrayBuffer) => persist(path, data, false),
  writeRecoveryCopy: async () => ({ ok: true }),
  onOpenDocx: (h: Handler) => { openHandler = h; if (embedded) toHost({ type: 'vound:ready', features: [...EDITOR_FEATURES] }); return () => { openHandler = null } },
  hostDirty,
  // the app reports its zoom on every change (vite.config.ts, hostReportsZoom)
  reportZoom: (zoom: number) => toHost({ type: 'vound:zoom', zoom }),
  onMenuCommand: (h: Handler) => { menuHandler = h; return () => { menuHandler = null } },
  hostEditor: handOverEditor,
  // the app reports every pagination pass (vite.config.ts, hostReportsLayout)
  pagesLaidOut: () => { if (hostEditor) reveals.pagesLaidOut(hostEditor.view) },
  reviewFitWidth: (canvasWidth: number) => reviewFitWidth(canvasWidth, openMode === 'review'),
  reviewFitZoom: (zoom: number) => reviewFitZoom(zoom, openMode === 'review'),
  menuShows: (key: string) => menuShows(key, embedded, openMode === 'review'),
  signatureEntries: (menu: { x: number; y: number }) =>
    embedded && openMode === 'review' && hostEditor ? signatureEntries(hostEditor.view, menu, toHost) : [],
  fillWithAiLabel: () => {
    if (!embedded || openMode !== 'review' || !hostEditor) return null
    if (isLockedToFields() && caretIds(hostEditor.view).length === 0) return null
    return fillWithAiLabel(embedLang(location.search, true))
  },
  fillWithAi: () => {
    if (hostEditor) toHost(fillWithAiMessage(hostEditor.view))
  },
}
export function installDesktopShim() {
  const w = window as unknown as Record<string, unknown>
  w.desktop = new Proxy(known, {
    get(target, key) {
      if (typeof key !== 'string') return undefined
      if (key in target) return target[key]
      if (key.startsWith('on')) return () => () => {}
      return async (...args: unknown[]) => { calls.push(`${key}(${args.length})`); return undefined }
    },
  })
  const api = {
    calls,
    lastSave,
    openSample: (name: string) => { if (!openHandler) throw new Error('App has not subscribed to onOpenDocx yet'); openHandler(sampleResult(name)) },
    openFile: async () => { const f = await pickFile(); if (f && openHandler) openHandler(fileResult(f)) },
    downloadLastSave: () => { if (lastSave.bytes) download(lastSave.name, lastSave.bytes) },
  }
  w.__full = api
  if (embedded) {
    refocusOnReturn(() => hostEditor?.view ?? null)
    window.addEventListener('message', (event: MessageEvent<unknown>) => {
      if (!acceptsHostMessage(event, { origin: window.location.origin, parent: window.parent })) return
      const msg = readHostMessage(event.data)
      if (!msg) return
      switch (msg.type) {
        case 'vound:open': {
          // first, before the markers go: the still copy shows the view as the reviewer left it
          if (msg.keepView) viewHold.hold(hostEditor?.view ?? null)
          // a newer revision of the open document keeps the places a signature was asked for
          else if (hostEditor) clearSpots(hostEditor.view)
          openMode = msg.mode ?? 'plain'
          if (hostEditor) { resetMarkers(hostEditor.view); clearReveal(hostEditor.view); applyMode(hostEditor) }
          reveals.opening()
          const file = new File([msg.bytes], msg.name.endsWith('.docx') ? msg.name : `${msg.name}.docx`)
          if (openHandler) openHandler(fileResult(file))
          else toHost({ type: 'vound:error', message: 'editor not ready for open yet' })
          break
        }
        case 'vound:command':
          if (msg.command === 'fillWithAi') {
            if (hostEditor) toHost(fillWithAiMessage(hostEditor.view))
          } else if (menuHandler) menuHandler(MENU_COMMANDS[msg.command])
          else toHost({ type: 'vound:error', message: 'editor has no command handler yet' })
          break
        case 'vound:setZoom':
          if (menuHandler) menuHandler(SET_ZOOM_COMMAND, String(msg.zoom))
          break
        case 'vound:markers':
          if (hostEditor) setMarkers(hostEditor.view, msg.markers)
          else pendingMarkers = msg.markers
          break
        case 'vound:scrollTo':
          if (hostEditor) scrollToMarker(hostEditor.view, msg.id)
          break
        case 'vound:focus':
          if (hostEditor) setCurrent(hostEditor.view, msg.id)
          break
        case 'vound:setFieldValue': {
          const result = hostEditor ? applyFieldValue(hostEditor.view, msg) : noEditor
          toHost({ type: 'vound:fieldValueResult', requestId: msg.requestId, ...result })
          break
        }
        case 'vound:setFieldStyle': {
          const result = hostEditor ? applyFieldStyle(hostEditor.view, msg) : noEditor
          toHost({ type: 'vound:fieldStyleResult', requestId: msg.requestId, ...result })
          break
        }
        case 'vound:placeCaret':
          if (hostEditor) placeCaret(hostEditor.view, msg.block)
          break
        case 'vound:settleField':
          if (hostEditor) settleField(hostEditor.view, msg.block)
          break
        case 'vound:reopenField':
          if (hostEditor) reopenField(hostEditor.view, msg.block)
          break
        case 'vound:editScope':
          setEditScope(msg.scope)
          break
        case 'vound:reveal':
          reveals.reveal(hostEditor?.view ?? null, msg)
          break
        case 'vound:removeSignature': {
          const removed = hostEditor ? removeSignaturePictures(hostEditor.view, msg.id) : false
          toHost({ type: 'vound:signatureRemoved', id: msg.id, removed })
          break
        }
        case 'vound:insertSignature': {
          const { type: _type, id, ...insert } = msg
          const inserted = hostEditor ? insertSignaturePicture(hostEditor.view, insert) : false
          toHost({ type: 'vound:signatureInserted', id, inserted })
          break
        }
        case 'vound:signatureMenu':
          setSignatureNames({ insert: msg.insert, remove: msg.remove })
          break
        case 'vound:pasteSignature': {
          const inserted = hostEditor ? pasteSignature(hostEditor.view, msg.id, msg) : false
          toHost({ type: 'vound:signatureInserted', id: msg.id, inserted })
          break
        }
        case 'vound:cancelSignature':
          if (hostEditor) releaseSpot(hostEditor.view, msg.id)
          break
      }
    })
  }
  return api
}
