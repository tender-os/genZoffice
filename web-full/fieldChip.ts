// The field chip in review mode: hovering a marked block (a paragraph or table cell carrying a slot marker)
// shows a small pill in the empty gutter right of the page, vertically centred on the block, with the
// buttons the host sent for each of the block's fields (SlotMarker.actions). A dashed tether runs at the
// block's height across the page's right margin to the chip, starting at the field's ring; in a cell with
// another cell after it in its row the tether leaves the ring's bottom right corner, runs along its bottom
// edge past the table and bends up into the margin, so it covers no text and no neighbour owns it; in a
// multi-column section the tether is left out, the next column may lie in its way. A block holding several
// fields gets one labelled row per field, in the order of its data-vound-slot ids. A signature field's sign or
// remove button takes a row of its own under its other buttons, so its chip is no wider than another field's.
// A press posts vound:fieldAction; the host decides what it does. Format (T) also sends where it is, for the host's menu.
//
// The chip and tether live in a zero-height layer inside the page's scroll container, so they scroll with
// the document; a scroll or a resize hides them anyway, and 220ms after it the caret's field shows its chip
// again. They stay while the pointer moves from the block to
// the chip and hide 220ms after it left both; a field the pointer crosses on its way right to the chip (the
// next cell of the row) takes the chip over only after resting there 220ms. Moving the caret into a field
// shows its chip at once, and out of the fields hides it; the pointer leaving brings the chip back to the
// caret's field instead of hiding it. The chip never grows past the gutter
// (reviewGutter.ts, which also keeps that gutter free): labels shrink or wrap above their buttons, and only
// a gutter narrower than the buttons hides the chip (the host's bar offers the current field's buttons
// then); the hover outline stays. The hovered block is a decoration (markersPlugin.ts, setHot), which fieldRing.ts rings: a class
// written onto the block's DOM would read as a DOM change to ProseMirror.
import { embedLang } from './embedLocale'
import { fillWithAiLabel } from './fillWithAi'
import type { EditorView } from '@tiptap/pm/view'
import type { EditorToHost, FieldAction, MarkerTone, SlotMarker } from './embed-protocol'
import { MARKER_CLASS } from './markers'
import { markersKey, setHot } from './markersPlugin'
import { ringBox, runAround } from './fieldRing'
import { CHIP_SIZE_ORDER, chipRoom, chipRowWidth, MAX_CHIP_BUTTONS, PAGE_GAP_PX } from './reviewGutter'

const HIDE_DELAY_MS = 220

const SPARKLES_SVG =
  '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
  '<path d="M9.937 15.5A2 2 0 0 0 8.5 14.063l-6.135-1.582a.5.5 0 0 1 0-.962L8.5 9.936A2 2 0 0 0 9.937 8.5l1.582-6.135a.5.5 0 0 1 .963 0L14.063 8.5A2 2 0 0 0 15.5 9.937l6.135 1.581a.5.5 0 0 1 0 .964L15.5 14.063a2 2 0 0 0-1.437 1.437l-1.582 6.135a.5.5 0 0 1-.963 0z"/>' +
  '<path d="M20 3v4M22 5h-4M4 17v2M5 18H3"/></svg>'
/** lucide circle-slash, the host's icon for marking a field intentionally blank */
const CIRCLE_SLASH_SVG =
  '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
  '<circle cx="12" cy="12" r="10"/><line x1="9" x2="15" y1="15" y2="9"/></svg>'

/** lucide type, the host's icon for the Format menu */
const TYPE_SVG =
  '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
  '<path d="M12 4v16"/><path d="M4 7V5a1 1 0 0 1 1-1h14a1 1 0 0 1 1 1v2"/><path d="M9 20h6"/></svg>'

/** lucide pen-line, the host's icon for signing a field */
const PEN_LINE_SVG =
  '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
  '<path d="M12 20h9"/><path d="M16.376 3.622a1 1 0 0 1 3.002 3.002L7.368 18.635a2 2 0 0 1-.855.506l-2.872.838a.5.5 0 0 1-.62-.62l.838-2.872a2 2 0 0 1 .506-.854z"/></svg>'

/** lucide trash-2, the host's icon for taking a signature picture off */
const TRASH_SVG =
  '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
  '<path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/>' +
  '<line x1="10" x2="10" y1="11" y2="17"/><line x1="14" x2="14" y1="11" y2="17"/></svg>'

type ButtonIcon = { text: string } | { svg: string }
/** each button's icon and its German title, which a title from the host replaces */
const BUTTONS: Record<FieldAction, { icon: ButtonIcon; title: string }> = {
  accept: { icon: { text: '✓' }, title: 'Übernehmen' },
  reject: { icon: { text: '✕' }, title: 'Ablehnen' },
  fill: { icon: { text: '✎' }, title: 'Wert eintragen' },
  ask: { icon: { svg: SPARKLES_SVG }, title: 'Agent fragen' },
  restore: { icon: { text: '↺' }, title: 'KI-Wert wiederherstellen' },
  blank: { icon: { svg: CIRCLE_SLASH_SVG }, title: 'Als bewusst leer markieren' },
  format: { icon: { svg: TYPE_SVG }, title: 'Format' },
  sign: { icon: { svg: PEN_LINE_SVG }, title: 'Unterschreiben' },
  unsign: { icon: { svg: TRASH_SVG }, title: 'Unterschrift entfernen' },
}

/** the buttons that grow into a pill naming themselves on hover; the others show their title as a tooltip */
const PILL_ACTIONS: FieldAction[] = ['ask', 'sign']

/** signing and taking the signature off: a row of their own under the field's other buttons, so a signature
 *  field's chip is no wider than any other field's */
const SIGNATURE_ACTIONS: FieldAction[] = ['sign', 'unsign']

/** a field's buttons in rows: the decisions and the rest, then its signature button; one row when it has only one kind */
function buttonRowsOf(marker: SlotMarker) {
  const main = marker.actions.filter((action) => !SIGNATURE_ACTIONS.includes(action))
  const signature = marker.actions.filter((action) => SIGNATURE_ACTIONS.includes(action))
  return main.length > 0 && signature.length > 0 ? [main, signature] : [marker.actions]
}

/** tones of a field with no value yet: their tether is amber */
const MISSING_TONES: MarkerTone[] = ['gap', 'conditional', 'refused', 'otherParty']

/** the page's scroll container (App.tsx's main.editor-scroll); the editor root's parent without one */
const scrollContainer = (view: EditorView) => view.dom.closest('.editor-scroll') ?? view.dom.parentElement

/** the innermost marked block of this document around an element */
function markedBlock(view: EditorView, target: Element) {
  const block = target.closest(`.${MARKER_CLASS}`)
  return block && view.dom.contains(block) ? block : null
}

const slotIdsOf = (block: Element) => (block.getAttribute('data-vound-slot') ?? '').split(' ').filter((id) => id !== '')

const markersOf = (view: EditorView) => markersKey.getState(view.state)?.markers ?? []

/** the markers of a block's fields that offer at least one button, in the block's id order; the reviewer's own text has none */
function fieldsWithButtons(view: EditorView, ids: string[]) {
  const markers = markersOf(view)
  return ids
    .map((id) => markers.find((marker) => marker.id === id))
    .filter(
      (marker): marker is SlotMarker =>
        marker !== undefined && marker.actions.length > 0 && marker.entry !== 'ownText',
    )
}

/** the editor root's child holding the block: the paragraph itself, or the table around a cell */
function pageLevelBlock(view: EditorView, block: Element) {
  let element = block
  while (element.parentElement && element.parentElement !== view.dom) element = element.parentElement
  return element
}

/** whether the block sits in a column of a multi-column section: another column may lie right of it */
function inColumns(view: EditorView, block: Element) {
  if (block.closest('.doc-col-block')) return true
  const columns = Number.parseInt(view.dom.ownerDocument.defaultView?.getComputedStyle(view.dom).columnCount ?? '', 10)
  return columns > 1
}

/** the largest chip size whose row with the most buttons fits the room on one line (labels shrink or wrap); null
 *  when none does. The gutter always holds a regular row of MAX_CHIP_BUTTONS, so only a longer row goes compact. */
function chipSizeFor(fields: SlotMarker[], room: number) {
  const most = Math.max(...fields.flatMap((marker) => buttonRowsOf(marker).map((row) => row.length)))
  const sizes = most > MAX_CHIP_BUTTONS ? CHIP_SIZE_ORDER : CHIP_SIZE_ORDER.slice(0, 1)
  return sizes.find((size) => chipRowWidth(most, size) <= room) ?? null
}

/** whether the block's cell, or a cell around it, has another cell after it in its row */
function cellBeside(view: EditorView, block: Element) {
  for (let cell = block.closest('td, th'); cell && view.dom.contains(cell); cell = cell.parentElement?.closest('td, th') ?? null) {
    if (cell.nextElementSibling) return true
  }
  return false
}

/** where the tether bends up from the field's ring bottom: halfway across the margin; null with no cell beside */
function elbowBend(view: EditorView, block: Element, contentRight: number, chipLeft: number) {
  if (!cellBeside(view, block)) return null
  return (contentRight + chipLeft) / 2
}

/** the document position the block's marker decoration starts at */

function blockStart(view: EditorView, block: Element) {
  const decorations = markersKey.getState(view.state)?.set.find() ?? []
  return decorations.find((decoration) => view.nodeDOM(decoration.from) === block)?.from ?? null
}

/** the editor's own title of a button; Fill with AI names itself in the editor's language */
const ownTitle = (action: FieldAction) =>
  action === 'ask' ? fillWithAiLabel(embedLang(location.search, true)) : BUTTONS[action].title

function chipButton(marker: SlotMarker, action: FieldAction) {
  const button = document.createElement('button')
  button.type = 'button'
  button.className = `vound-chip-btn vound-chip-${action}`
  const { icon } = BUTTONS[action]
  if ('svg' in icon) button.innerHTML = icon.svg
  else button.textContent = icon.text
  const title = marker.actionTitles?.[action] ?? ownTitle(action)
  button.setAttribute('aria-label', title)
  // Fill with AI and Sign show their title in the pill they grow into on hover, the others as a tooltip
  if (PILL_ACTIONS.includes(action)) button.dataset.label = title
  else button.title = title
  button.dataset.id = marker.id
  button.dataset.action = action
  return button
}

function chipRow(marker: SlotMarker, actions: FieldAction[], label: string | null) {
  const row = document.createElement('div')
  row.className = 'vound-chip-row'
  row.setAttribute('role', 'group')
  row.setAttribute('aria-label', marker.label)
  if (label !== null) {
    const labelElement = document.createElement('span')
    labelElement.className = 'vound-chip-label'
    labelElement.textContent = label
    // the label may be cut short in a narrow gutter
    labelElement.title = label
    row.append(labelElement)
  }
  row.append(...actions.map((action) => chipButton(marker, action)))
  return row
}

/** a field's rows: its label (when the block holds several fields) on the first */
const chipRows = (marker: SlotMarker, labelled: boolean) =>
  buttonRowsOf(marker).map((actions, index) => chipRow(marker, actions, labelled && index === 0 ? marker.label : null))

/** Shows the chip for hovered marked blocks of `view` and posts a pressed button through `post`; returns
 *  the unmount. Mounted for review mode only (reviewMode.ts). */
export function mountFieldChip(view: EditorView, post: (msg: EditorToHost) => void): () => void {
  const ownerDocument = view.dom.ownerDocument
  const layer = ownerDocument.createElement('div')
  layer.className = 'vound-chip-layer'
  const tether = ownerDocument.createElement('div')
  tether.className = 'vound-chip-tether'
  tether.hidden = true
  const elbow = ownerDocument.createElement('div')
  elbow.className = 'vound-chip-tether vound-chip-tether-elbow'
  elbow.hidden = true
  const chip = ownerDocument.createElement('div')
  chip.className = 'vound-chip'
  chip.hidden = true
  layer.append(tether, elbow, chip)

  let hoveredBlock: Element | null = null
  let pending: ReturnType<typeof setTimeout> | undefined
  let switchingTo: Element | null = null
  /** the band right of the shown block (client px) the pointer crosses on its way to the chip */
  let lane: { left: number; top: number; bottom: number } | null = null
  let caretBlock: Element | null = null

  const cancelPending = () => {
    clearTimeout(pending)
    switchingTo = null
  }
  const hideChip = () => {
    chip.hidden = true
    tether.hidden = true
    elbow.hidden = true
    lane = null
  }
  const hide = () => {
    cancelPending()
    hideChip()
    hoveredBlock = null
    setHot(view, null)
  }
  const scheduleHide = () => {
    cancelPending()
    pending = setTimeout(settle, HIDE_DELAY_MS)
  }

  /** the scroll container, with the layer in it (the app may have re-rendered the container) */
  const placeLayer = () => {
    const container = scrollContainer(view)
    if (container && layer.parentElement !== container) container.append(layer)
    return container
  }

  /** fill the chip, then show it beside the block if the gutter holds it; labels shrink or wrap above
   *  their buttons to stay inside the gutter */
  const showChip = (block: Element, fields: SlotMarker[], labelled: boolean) => {
    const container = placeLayer()
    if (!container) return hideChip()
    const page = view.dom.getBoundingClientRect()
    const box = block.getBoundingClientRect()
    const contentRight = Math.max(box.right, pageLevelBlock(view, block).getBoundingClientRect().right)
    const bounds = container.getBoundingClientRect()
    // a block wider than the page (a table running into the margin) moves the chip further out
    const anchor = Math.max(page.right, contentRight)
    const scrollbar = container instanceof HTMLElement ? container.offsetWidth - container.clientWidth : 0
    const room = chipRoom(bounds.right - scrollbar - anchor)
    const size = chipSizeFor(fields, room)
    if (!size) return hideChip()
    chip.dataset.size = size
    const rows = fields.flatMap((marker) => chipRows(marker, labelled))
    chip.replaceChildren(...rows)
    chip.classList.toggle('vound-chip-rows', rows.length > 1)
    chip.style.maxWidth = `${room}px`
    chip.hidden = false
    const origin = layer.getBoundingClientRect()
    const chipLeft = anchor + PAGE_GAP_PX
    const middle = box.top + box.height / 2 - origin.top
    const end = chipLeft - origin.left
    const ring = ringBox(runAround(block), origin)
    const fieldRight = ring.left + ring.width
    const start = contentRight - origin.left
    const bend = elbowBend(view, block, start, end)
    const tetherLeft = bend ?? Math.max(fieldRight, start)
    chip.style.left = `${end}px`
    chip.style.top = `${middle}px`
    tether.style.left = `${tetherLeft}px`
    tether.style.width = `${end - tetherLeft}px`
    tether.style.top = `${middle}px`
    elbow.style.left = `${fieldRight}px`
    elbow.style.width = `${tetherLeft - fieldRight}px`
    elbow.style.top = `${middle}px`
    elbow.style.height = `${ring.top + ring.height - middle}px`
    const missing = MISSING_TONES.some((tone) => block.classList.contains(`${MARKER_CLASS}-${tone}`))
    tether.classList.toggle('vound-chip-tether-missing', missing)
    elbow.classList.toggle('vound-chip-tether-missing', missing)
    // in a column the next column may lie between the block and the margin: the chip shows, the tether not
    tether.hidden = inColumns(view, block)
    elbow.hidden = tether.hidden || bend === null
    lane = { left: box.right, top: box.top, bottom: box.bottom }
  }

  const show = (block: Element) => {
    cancelPending()
    if (block === hoveredBlock) return
    hoveredBlock = block
    setHot(view, blockStart(view, block))
    const ids = slotIdsOf(block)
    const fields = fieldsWithButtons(view, ids)
    if (fields.length === 0) return hideChip()
    showChip(block, fields, ids.length > 1)
  }

  const scheduleSwitch = (block: Element) => {
    if (block === switchingTo) return
    cancelPending()
    switchingTo = block
    pending = setTimeout(() => show(block), HIDE_DELAY_MS)
  }

  const inLane = (event: MouseEvent) =>
    lane !== null && event.clientX >= lane.left && event.clientY >= lane.top && event.clientY <= lane.bottom

  const onOver = (event: MouseEvent) => {
    if (!(event.target instanceof Element)) return
    if (chip.contains(event.target)) return cancelPending()
    const block = markedBlock(view, event.target)
    if (block && block !== hoveredBlock && inLane(event)) scheduleSwitch(block)
    else if (block) show(block)
    else if (hoveredBlock) scheduleHide()
  }
  /** the marked block holding the caret, null in unmarked text; undefined with the caret outside the document */
  const blockAtCaret = () => {
    const focus = ownerDocument.getSelection()?.focusNode
    const element = focus instanceof Element ? focus : focus?.parentElement
    if (!element || !view.dom.contains(element)) return undefined
    return markedBlock(view, element)
  }
  // a caret moved into another block (a click, the keyboard): typing inside one block changes nothing
  const onSelection = () => {
    const block = blockAtCaret()
    if (block === undefined || block === caretBlock) return
    caretBlock = block
    if (block) show(block)
    else if (hoveredBlock) hide()
  }
  let restTimer: ReturnType<typeof setTimeout> | undefined
  /** the pointer left the chip's field, or the page came to rest: the caret's field keeps or gets the chip */
  const settle = () => {
    const block = blockAtCaret()
    if (block) show(block)
    else hide()
  }
  // the page moves under a placed chip; once it rests, the caret's field gets its chip back
  const hideUntilRest = () => {
    hide()
    clearTimeout(restTimer)
    restTimer = setTimeout(settle, HIDE_DELAY_MS)
  }
  // the pointer left the document (relatedTarget null): mouseover fires nowhere else
  const onOut = (event: MouseEvent) => {
    if (event.relatedTarget === null && hoveredBlock) scheduleHide()
  }
  // a press keeps the focus, and with it the caret, in the document
  const keepFocus = (event: MouseEvent) => event.preventDefault()
  const onClick = (event: MouseEvent) => {
    const button = event.target instanceof Element ? event.target.closest('button') : null
    if (!button) return
    // the markers may have changed since the chip was filled: post only what the field still offers
    const marker = markersOf(view).find((candidate) => candidate.id === button.dataset.id)
    const action = marker?.actions.find((candidate) => candidate === button.dataset.action)
    if (!marker || !action) {
      hide()
      return
    }
    // the host's Format menu opens beside the button, so the button's place goes along before the chip hides
    const { left, top, width, height } = button.getBoundingClientRect()
    hide()
    post({ type: 'vound:fieldAction', id: marker.id, action, ...(action === 'format' ? { anchor: { left, top, width, height } } : {}) })
  }

  ownerDocument.addEventListener('mouseover', onOver)
  ownerDocument.addEventListener('mouseout', onOut)
  ownerDocument.addEventListener('selectionchange', onSelection)
  // scroll does not bubble; a capture listener on the document hears the scroll container's
  ownerDocument.addEventListener('scroll', hideUntilRest, true)
  // a resize (or the app's zoom refit that follows it) moves the page under a placed chip
  ownerDocument.defaultView?.addEventListener('resize', hideUntilRest)
  chip.addEventListener('mousedown', keepFocus)
  chip.addEventListener('click', onClick)

  return () => {
    hide()
    clearTimeout(restTimer)
    ownerDocument.removeEventListener('mouseover', onOver)
    ownerDocument.removeEventListener('mouseout', onOut)
    ownerDocument.removeEventListener('selectionchange', onSelection)
    ownerDocument.removeEventListener('scroll', hideUntilRest, true)
    ownerDocument.defaultView?.removeEventListener('resize', hideUntilRest)
    layer.remove()
  }
}
