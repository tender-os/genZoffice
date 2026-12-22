// The signature controls in review mode that need no hover: every field waiting for its signature (its marker
// offers 'sign') shows a labelled "Unterschreiben" tab just above the field, and the selected VOUND signature
// picture shows a labelled "Entfernen" right on it, which takes the signature off its field (the marker's
// 'unsign'), or takes a signature the reviewer pasted anywhere (signaturePaste.ts) right off the page. Reviewers did
// not find the chip's small pen and bin, which show only beside a hovered field, out in
// the margin. A press posts the same vound:fieldAction the chip posts; the host decides what it does.
//
// The controls live in a zero-height layer inside the page's scroll container, like the chip's, so they scroll
// with the document. They are placed again on the next frame after the document's DOM changes (new markers, a
// moved or selected picture, a layout pass) and after a resize; the layer sits outside the editor's DOM, so
// placing them changes nothing the observer watches.
import type { EditorView } from '@tiptap/pm/view'
import { pastedSignaturePosAt } from '../apps/docs/src/renderer/editor/signature-picture'
import type { EditorToHost, SlotMarker } from './embed-protocol'
import { MARKER_CLASS } from './markers'
import { markersKey } from './markersPlugin'
import { signatureNames } from './signatureNames'
import { removePastedSignature } from './signaturePaste'

const PEN_LINE_SVG =
  '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
  '<path d="M12 20h9"/><path d="M16.376 3.622a1 1 0 0 1 3.002 3.002L7.368 18.635a2 2 0 0 1-.855.506l-2.872.838a.5.5 0 0 1-.62-.62l.838-2.872a2 2 0 0 1 .506-.854z"/></svg>'
const TRASH_SVG =
  '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
  '<path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/></svg>'

/** the class the picture's node view (apps/docs signature-picture.ts) gives VOUND's signature picture */
const PICTURE_CLASS = 'vound-signature'
/** the gap between a control and the field or picture it belongs to, in px */
const GAP_PX = 4

const scrollContainer = (view: EditorView) => view.dom.closest('.editor-scroll') ?? view.dom.parentElement

const markersOf = (view: EditorView) => markersKey.getState(view.state)?.markers ?? []

const slotIdsOf = (block: Element) => (block.getAttribute('data-vound-slot') ?? '').split(' ').filter((id) => id !== '')

/** the first block of the document carrying the field, or null */
function blockOf(view: EditorView, id: string) {
  return [...view.dom.querySelectorAll(`.${MARKER_CLASS}`)].find((block) => slotIdsOf(block).includes(id)) ?? null
}

const isPasted = (view: EditorView, picture: Element) => pastedSignaturePosAt(view, picture) !== null

/** the field whose signature the selected picture is: the marker offering 'unsign' on the picture's block */
export function signedFieldOf(view: EditorView, picture: Element): SlotMarker | undefined {
  const block = picture.closest(`.${MARKER_CLASS}`)
  if (!block || isPasted(view, picture)) return undefined
  const ids = slotIdsOf(block)
  return markersOf(view).find((marker) => ids.includes(marker.id) && marker.actions.includes('unsign'))
}

function labelledButton(kind: 'sign' | 'unsign', label: string) {
  const button = document.createElement('button')
  button.type = 'button'
  button.className = `vound-signature-control vound-signature-control-${kind}`
  button.innerHTML = kind === 'sign' ? PEN_LINE_SVG : TRASH_SVG
  const text = document.createElement('span')
  text.textContent = label
  button.append(text)
  return button
}

/** the remove of a signature the reviewer pasted: it names no field */
function pastedRemoveButton() {
  const button = labelledButton('unsign', signatureNames()?.remove ?? 'Entfernen')
  button.dataset.key = PASTED_KEY
  return button
}

function controlButton(kind: 'sign' | 'unsign', marker: SlotMarker) {
  const label = marker.actionTitles?.[kind] ?? (kind === 'sign' ? 'Unterschreiben' : 'Entfernen')
  const button = labelledButton(kind, label)
  button.setAttribute('aria-label', `${label}: ${marker.label}`)
  button.dataset.id = marker.id
  button.dataset.action = kind
  button.dataset.key = controlKey(kind, marker)
  return button
}

const PASTED_KEY = 'pasted'

/** what a control shows: a control placed again for the same key keeps its element */
const controlKey = (kind: 'sign' | 'unsign', marker: SlotMarker) =>
  `${kind} ${marker.id} ${marker.actionTitles?.[kind] ?? ''}`

/** Shows the sign tab of every open signature field and the remove of the selected signature picture, posting a
 *  press through `post`; returns the unmount. Mounted for review mode only (reviewMode.ts). */
export function mountSignatureControls(view: EditorView, post: (msg: EditorToHost) => void): () => void {
  const ownerDocument = view.dom.ownerDocument
  const layer = ownerDocument.createElement('div')
  layer.className = 'vound-signature-controls'

  // A press across a redraw must land on the element it went down on: the first press after the page opened
  // focuses the editor, which changes the document's DOM and places the controls again before the release.
  const shown = (key: string) =>
    [...layer.children].find(
      (child): child is HTMLButtonElement => child instanceof HTMLButtonElement && child.dataset.key === key,
    )
  const kept = (kind: 'sign' | 'unsign', marker: SlotMarker) =>
    shown(controlKey(kind, marker)) ?? controlButton(kind, marker)
  const selectedPicture = () => view.dom.querySelector(`.${PICTURE_CLASS}.ProseMirror-selectednode img`)

  const place = () => {
    const container = scrollContainer(view)
    if (!container) return
    if (layer.parentElement !== container) container.append(layer)
    const origin = layer.getBoundingClientRect()
    const controls: HTMLElement[] = []
    for (const marker of markersOf(view)) {
      if (!marker.actions.includes('sign')) continue
      const block = blockOf(view, marker.id)
      if (!block) continue
      const box = block.getBoundingClientRect()
      const tab = kept('sign', marker)
      tab.style.left = `${box.left - origin.left}px`
      tab.style.top = `${box.top - origin.top - GAP_PX}px`
      controls.push(tab)
    }
    const picture = selectedPicture()
    const signed = picture ? signedFieldOf(view, picture) : undefined
    if (picture && (signed || isPasted(view, picture))) {
      const box = picture.getBoundingClientRect()
      const remove = signed ? kept('unsign', signed) : (shown(PASTED_KEY) ?? pastedRemoveButton())
      remove.style.left = `${box.left - origin.left}px`
      remove.style.top = `${box.top - origin.top - GAP_PX}px`
      controls.push(remove)
    }
    // only a different set of controls replaces the layer's children; the same set is just moved
    const same = controls.length === layer.children.length && controls.every((control, i) => layer.children[i] === control)
    if (!same) layer.replaceChildren(...controls)
  }

  let frame = 0
  const placeSoon = () => {
    cancelAnimationFrame(frame)
    frame = requestAnimationFrame(place)
  }
  const observer = new MutationObserver(placeSoon)
  observer.observe(view.dom, { subtree: true, childList: true, attributes: true, characterData: true })
  ownerDocument.defaultView?.addEventListener('resize', placeSoon)

  // a press keeps the focus, and with it the selection, in the document
  const keepFocus = (event: MouseEvent) => event.preventDefault()
  const onClick = (event: MouseEvent) => {
    const button = event.target instanceof Element ? event.target.closest('button') : null
    if (!button) return
    if (button.dataset.key === PASTED_KEY) {
      const picture = selectedPicture()
      if (picture) removePastedSignature(view, picture)
      return
    }
    // the markers may have changed since the controls were placed: post only what the field still offers
    const marker = markersOf(view).find((candidate) => candidate.id === button.dataset.id)
    const action = marker?.actions.find((candidate) => candidate === button.dataset.action)
    if (marker && action) post({ type: 'vound:fieldAction', id: marker.id, action })
  }
  layer.addEventListener('mousedown', keepFocus)
  layer.addEventListener('click', onClick)
  place()

  return () => {
    cancelAnimationFrame(frame)
    observer.disconnect()
    ownerDocument.defaultView?.removeEventListener('resize', placeSoon)
    layer.remove()
  }
}
