// VOUND's signature picture: the floating picture its Word fill writes next to the signer's typed name, named
// VoundSignature. It is a run picture (docInlineImage) whose floating offsets other pictures only display; this
// one the reviewer may drag to another spot and resize from a corner, keeping its aspect ratio. A move changes
// only its offsets from the anchor, never the anchor: no text is inserted or deleted, and the picture stays
// with the name if the name's line moves later. The save writes the new offsets and size into its drawing
// (convert.ts).
//
// The picture keeps the floating rendering every run picture has (the stylesheet and the layout passes address
// `.doc-inline-img-anchor > img`), with one difference: the fill anchors it to the character in front of the
// name, and Word measures its offsets from there. Other floating run pictures are drawn from the paragraph's
// start; this one is drawn from its own run, so the editor shows it where the saved file puts it. A frame laid
// over it carries the selection outline and the four corner handles; it is placed from the picture's measured
// box whenever the picture is selected or changes.
//
// The picture's element stays inside its table cell wherever it is drawn. The table's column grip takes any pointer
// on the cell's element past the cell's side for the cell's edge, and its row grip any press near a row's bottom
// border, so this plugin runs ahead of both (SignaturePictureGrip): a pointer on the picture is the picture's.
import { isPastedSignatureDrawing, isVoundSignatureDrawing } from '@genoffice/docx-engine'
import { Extension } from '@tiptap/core'
import { Mark, type Fragment, type Node as PmNode } from '@tiptap/pm/model'
import { NodeSelection, Plugin, type Transaction } from '@tiptap/pm/state'
import { columnResizingPluginKey } from '@tiptap/pm/tables'
import { AttrStep, ReplaceStep, type Step } from '@tiptap/pm/transform'
import type { EditorView, NodeView } from '@tiptap/pm/view'

const EMU_PER_PX = 9525
/** the smallest side a resize leaves the picture, in px */
const MIN_SIDE_PX = 12
/** a press that moves less than this, in px, selects the picture and moves nothing */
const DRAG_THRESHOLD_PX = 2

const FRAME_CLASS = 'vound-signature-frame'
const HANDLE_CLASS = 'vound-signature-handle'
const CORNERS = ['nw', 'ne', 'se', 'sw'] as const
type Corner = (typeof CORNERS)[number]

/** the attributes a move or a resize of the signature picture changes */
export const SIGNATURE_PLACE_ATTRS = ['offsetXEmu', 'offsetYEmu', 'widthPx', 'heightPx'] as const

export type SignaturePlace = Record<(typeof SIGNATURE_PLACE_ATTRS)[number], number>

/** whether the node is VOUND's floating signature picture */
export const isVoundSignature = (node: PmNode | null | undefined) =>
  node?.type.name === 'docInlineImage' && isVoundSignatureDrawing(String(node.attrs.xml ?? ''))

/** whether the node is a signature the reviewer pasted anywhere, which belongs to no field */
export const isPastedSignature = (node: PmNode | null | undefined) =>
  isVoundSignature(node) && isPastedSignatureDrawing(String(node?.attrs.xml ?? ''))

/** whether the node is the signature picture with its horizontal offset counted from its character, which the
 *  editor then draws from the picture's own run instead of the paragraph's start */
export const isDrawnFromItsRun = (node: PmNode) =>
  isVoundSignature(node) &&
  /<wp:positionH\b[^>]*\brelativeFrom="character"/.test(String(node.attrs.xml ?? ''))

/** the signature picture at `pos` moved and sized to `place`, as one undoable step */
export function placeSignature(tr: Transaction, pos: number, place: SignaturePlace) {
  const node = tr.doc.nodeAt(pos)
  if (!node || !isVoundSignature(node)) return tr
  return tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...place })
}

const PLACE_ATTRS: readonly string[] = SIGNATURE_PLACE_ATTRS

/** whether `after` is the signature picture `before` with only its place or size changed */
const isSignatureMoved = (before: PmNode | null, after: PmNode | null | undefined) =>
  !!before &&
  !!after &&
  isVoundSignature(before) &&
  after.type === before.type &&
  Mark.sameSet(after.marks, before.marks) &&
  Object.keys({ ...before.attrs, ...after.attrs }).every(
    (key) => PLACE_ATTRS.includes(key) || after.attrs[key] === before.attrs[key],
  )

/** whether the step only moves or resizes VOUND's signature picture: an attribute step on it, or the node swap
 *  setNodeMarkup makes of a leaf */
function movesSignature(step: Step, doc: PmNode) {
  if (step instanceof AttrStep) {
    return PLACE_ATTRS.includes(step.attr) && isVoundSignature(doc.nodeAt(step.pos))
  }
  if (!(step instanceof ReplaceStep)) return false
  const { content, openStart, openEnd } = step.slice
  const before = doc.nodeAt(step.from)
  return (
    openStart === 0 &&
    openEnd === 0 &&
    content.childCount === 1 &&
    before !== null &&
    step.to === step.from + before.nodeSize &&
    isSignatureMoved(before, content.firstChild)
  )
}

const holdsOnlySignatures = (content: Fragment) => {
  let only = true
  content.forEach((node) => {
    only &&= isVoundSignature(node)
  })
  return only
}

/** whether the step only takes signature pictures out or puts them in: deleting one, and the undo and redo of
 *  a signature put in or deleted */
function addsOrRemovesSignature(step: Step, doc: PmNode) {
  if (!(step instanceof ReplaceStep)) return false
  const removed = doc.slice(step.from, step.to)
  return [removed, step.slice].every(
    (slice) => slice.openStart === 0 && slice.openEnd === 0 && holdsOnlySignatures(slice.content),
  )
}

/** whether every step of the edit only moves, resizes, adds or removes signature pictures: no text changes */
export const onlyChangesSignatures = (tr: Transaction) =>
  tr.steps.every(
    (step, index) =>
      movesSignature(step, tr.docs[index]) || addsOrRemovesSignature(step, tr.docs[index]),
  )

const isCorner = (value: string | undefined): value is Corner =>
  CORNERS.some((corner) => corner === value)

const zoomOf = (element: Element) => {
  const zoomEl = element.closest<HTMLElement>('.doc-zoom')
  return zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
}

/** lays the frame over the picture's measured box: the picture's own position also follows the layout passes
 *  (paragraph spacing, line shift, cell clamp), which only its box reflects */
function fitFrame(frame: HTMLElement, img: HTMLElement) {
  // the frame shares the picture's positioning box; while hidden it has no offsetParent of its own
  const origin = img.offsetParent
  if (!origin) return
  const zoom = zoomOf(img)
  const box = img.getBoundingClientRect()
  const originBox = origin.getBoundingClientRect()
  frame.style.left = `${(box.left - originBox.left) / zoom}px`
  frame.style.top = `${(box.top - originBox.top) / zoom}px`
  frame.style.width = `${box.width / zoom}px`
  frame.style.height = `${box.height / zoom}px`
}

/** the node view of the signature picture: its floating rendering, with the frame and corner handles */
export function signaturePictureView(
  node: PmNode,
  render: (node: PmNode) => HTMLElement,
): NodeView {
  const dom = render(node)
  dom.classList.add('vound-signature')
  const img = dom.querySelector('img')
  const frame = document.createElement('span')
  frame.className = FRAME_CLASS
  frame.contentEditable = 'false'
  for (const corner of CORNERS) {
    const handle = document.createElement('span')
    handle.className = `img-resize-handle img-resize-handle-${corner} ${HANDLE_CLASS}`
    handle.dataset.resizeHandle = corner
    handle.setAttribute('aria-hidden', 'true')
    frame.appendChild(handle)
  }
  dom.appendChild(frame)
  const fit = () => {
    if (img && dom.classList.contains('ProseMirror-selectednode')) fitFrame(frame, img)
  }
  return {
    dom,
    update: (next: PmNode) => {
      if (!isVoundSignature(next)) return false
      const fresh = render(next).querySelector('img')
      if (!img || !fresh) return false
      for (const name of ['class', 'style', 'src']) {
        const value = fresh.getAttribute(name)
        if (value === null) img.removeAttribute(name)
        else if (img.getAttribute(name) !== value) img.setAttribute(name, value)
      }
      fit()
      return true
    },
    selectNode: () => {
      dom.classList.add('ProseMirror-selectednode')
      fit()
    },
    deselectNode: () => dom.classList.remove('ProseMirror-selectednode'),
    ignoreMutation: () => true,
  }
}

/** the position of the signature picture whose node view holds `element`, or -1 */
function signaturePosAt(view: EditorView, element: Element) {
  const anchor = element.closest('.doc-inline-img-anchor')
  let found = -1
  view.state.doc.descendants((node, pos) => {
    if (found !== -1) return false
    if (
      node.type.name === 'docInlineImage' &&
      view.nodeDOM(pos) === anchor &&
      isVoundSignature(node)
    ) {
      found = pos
    }
    return found === -1
  })
  return found
}

/** the position of the signature the reviewer pasted anywhere that `element` draws, or null for another picture */
export function pastedSignaturePosAt(view: EditorView, element: Element) {
  const pos = signaturePosAt(view, element)
  return pos !== -1 && isPastedSignature(view.state.doc.nodeAt(pos)) ? pos : null
}

const round2 = (value: number) => Math.round(value * 100) / 100

/** the picture's place after the pointer moved by (dx, dy) px from the press: a move shifts the offsets; a
 *  corner scales the picture along the diagonal, keeping its aspect, while the opposite corner stays put */
function placeAfter(
  start: SignaturePlace,
  corner: Corner | null,
  { dx, dy }: { dx: number; dy: number },
): SignaturePlace {
  if (!corner) {
    return {
      ...start,
      offsetXEmu: Math.round(start.offsetXEmu + dx * EMU_PER_PX),
      offsetYEmu: Math.round(start.offsetYEmu + dy * EMU_PER_PX),
    }
  }
  const west = corner.endsWith('w')
  const north = corner.startsWith('n')
  const { widthPx, heightPx } = start
  const along =
    (dx * (west ? -1 : 1) * widthPx + dy * (north ? -1 : 1) * heightPx) /
    (widthPx ** 2 + heightPx ** 2)
  const scale = Math.max(MIN_SIDE_PX / widthPx, MIN_SIDE_PX / heightPx, 1 + along)
  const width = round2(widthPx * scale)
  const height = round2(heightPx * scale)
  return {
    widthPx: width,
    heightPx: height,
    offsetXEmu: Math.round(start.offsetXEmu + (west ? widthPx - width : 0) * EMU_PER_PX),
    offsetYEmu: Math.round(start.offsetYEmu + (north ? heightPx - height : 0) * EMU_PER_PX),
  }
}

/** shows a place while the pointer is down, without touching the document */
function preview(elements: HTMLElement[], start: SignaturePlace, place: SignaturePlace) {
  for (const element of elements) {
    element.style.marginLeft = `${(place.offsetXEmu - start.offsetXEmu) / EMU_PER_PX}px`
    element.style.marginTop = `${(place.offsetYEmu - start.offsetYEmu) / EMU_PER_PX}px`
    element.style.width = `${place.widthPx}px`
    element.style.height = `${place.heightPx}px`
  }
}

/** the blocks that can paint over the picture and take its press: the last page's footnotes, the footnotes in a
 *  page gap, the header and the footer, which the page draws after the body, and a body block the page moves into
 *  place with a transform (.doc-col-block), over a picture dropped on it from an earlier block */
const DRAWN_OVER_PICTURE = '.page-notes, .page-gap-notes, .page-hf, .page-gap-hf, .doc-col-block'

const covers = (element: Element, x: number, y: number) => {
  const box = element.getBoundingClientRect()
  return (
    box.width > 0 &&
    box.height > 0 &&
    x >= box.left &&
    x <= box.right &&
    y >= box.top &&
    y <= box.bottom
  )
}

/** the part of a signature picture under the point: a corner handle, the frame or the picture. All stack at one
 *  level, so the last one in the page is drawn on top. */
export function signaturePartAt(view: EditorView, x: number, y: number) {
  const parts = view.dom.querySelectorAll(
    `.vound-signature :is(.${HANDLE_CLASS}, .${FRAME_CLASS}, img)`,
  )
  return [...parts].reverse().find((part) => covers(part, x, y)) ?? null
}

/** Passes a press on a block drawn over the signature picture, with the mouse, a finger or a pen, to the picture; a
 *  press beside the picture stays with the block */
function reachUnderDrawnBlocks(view: EditorView) {
  const coveredPart = (target: EventTarget | null, point: { clientX: number; clientY: number }) => {
    if (!(target instanceof Element)) return null
    // the picture's own press, passed on or not, is already where it belongs
    if (target.closest('.vound-signature') || !target.closest(DRAWN_OVER_PICTURE)) return null
    return signaturePartAt(view, point.clientX, point.clientY)
  }
  const passOn = (event: MouseEvent, copy: () => MouseEvent) => {
    const part = event.button === 0 && coveredPart(event.target, event)
    if (!part) return
    event.preventDefault()
    event.stopPropagation()
    part.dispatchEvent(copy())
  }
  const onMouse = (event: MouseEvent) => passOn(event, () => new MouseEvent(event.type, event))
  const onPointer = (event: PointerEvent) => {
    // the mouse is followed by its own events
    if (event.pointerType !== 'mouse') passOn(event, () => new PointerEvent(event.type, event))
  }
  // the picture keeps a finger from scrolling the page (styles.css touch-action), the block over it does not
  const onTouch = (event: TouchEvent) => {
    if (event.touches.length === 1 && coveredPart(event.target, event.touches[0]))
      event.preventDefault()
  }
  const doc = view.dom.ownerDocument
  doc.addEventListener('mousedown', onMouse, true)
  doc.addEventListener('pointerdown', onPointer, true)
  doc.addEventListener('touchstart', onTouch, { capture: true, passive: false })
  return {
    destroy: () => {
      doc.removeEventListener('mousedown', onMouse, true)
      doc.removeEventListener('pointerdown', onPointer, true)
      doc.removeEventListener('touchstart', onTouch, true)
    },
  }
}

/** lets go of the table's column grip, which the pointer armed at a cell's side */
function dropColumnGrip(view: EditorView) {
  const grip = columnResizingPluginKey.getState(view.state)
  if (grip && grip.activeHandle > -1 && !grip.dragging) {
    view.dispatch(view.state.tr.setMeta(columnResizingPluginKey, { setHandle: -1 }))
  }
}

/** the events a drag follows: a finger and a pen send no mouse moves while they are down */
const DRAG_EVENTS = {
  mouse: { move: 'mousemove', end: 'mouseup' },
  touch: { move: 'pointermove', end: 'pointerup' },
} as const

/** drag the signature picture to move it, or a corner handle to resize it, with the mouse, a finger or a pen; the
 *  release dispatches one step */
export function signaturePicturePlugin(): Plugin {
  // a press on the picture is moving or resizing it
  let pressed = false

  const startDrag = (view: EditorView, event: MouseEvent, events: keyof typeof DRAG_EVENTS) => {
    const target = event.target
    if (event.button !== 0 || !(target instanceof Element)) return false
    const anchor = target.closest('.doc-inline-img-anchor')
    const img = anchor?.querySelector('img')
    const frame = anchor?.querySelector<HTMLElement>(`.${FRAME_CLASS}`)
    if (!anchor || !img || !frame || (target !== img && !frame.contains(target))) return false
    const pos = signaturePosAt(view, anchor)
    const node = view.state.doc.nodeAt(pos)
    if (!node) return false
    event.preventDefault()
    event.stopPropagation()
    view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))
    view.focus()

    const handle = target.closest<HTMLElement>(`.${HANDLE_CLASS}`)?.dataset.resizeHandle
    const corner = isCorner(handle) ? handle : null
    const start: SignaturePlace = {
      offsetXEmu: Number(node.attrs.offsetXEmu ?? 0),
      offsetYEmu: Number(node.attrs.offsetYEmu ?? 0),
      widthPx: Number(node.attrs.widthPx) || img.offsetWidth,
      heightPx: Number(node.attrs.heightPx) || img.offsetHeight,
    }
    if (!(start.widthPx > 0) || !(start.heightPx > 0)) return true
    const zoom = zoomOf(anchor)
    const startX = event.clientX
    const startY = event.clientY
    const priorStyles = [img, frame].map((element) => element.getAttribute('style'))
    const placeAt = (e: MouseEvent) =>
      placeAfter(start, corner, {
        dx: (e.clientX - startX) / zoom,
        dy: (e.clientY - startY) / zoom,
      })
    const { move, end } = DRAG_EVENTS[events]
    // a second finger on the page moves nothing and ends nothing
    const isOtherFinger = (e: MouseEvent) =>
      event instanceof PointerEvent && e instanceof PointerEvent && e.pointerId !== event.pointerId
    const onMove = (e: MouseEvent) => {
      if (!isOtherFinger(e)) preview([img, frame], start, placeAt(e))
    }
    const stop = () => {
      pressed = false
      window.removeEventListener(move, onMove)
      window.removeEventListener(end, onUp)
      window.removeEventListener('pointercancel', onTakenOver)
      window.removeEventListener('contextmenu', stop, true)
      ;[img, frame].forEach((element, i) => {
        const prior = priorStyles[i]
        if (prior === null) element.removeAttribute('style')
        else element.setAttribute('style', prior)
      })
    }
    // the browser took the touch over: nothing moves
    const onTakenOver = (e: PointerEvent) => {
      if (!isOtherFinger(e)) stop()
    }
    const onUp = (e: MouseEvent) => {
      if (isOtherFinger(e)) return
      stop()
      const moved =
        Math.abs(e.clientX - startX) / zoom >= DRAG_THRESHOLD_PX ||
        Math.abs(e.clientY - startY) / zoom >= DRAG_THRESHOLD_PX
      if (!moved) return
      const tr = placeSignature(view.state.tr, pos, placeAt(e))
      // the picture stays selected (frame and handles) after the move
      view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
    }
    pressed = true
    window.addEventListener(move, onMove)
    window.addEventListener(end, onUp)
    window.addEventListener('pointercancel', onTakenOver)
    // the menu a held finger or a right-click opens: the press was for it
    window.addEventListener('contextmenu', stop, true)
    return true
  }

  return new Plugin({
    view: reachUnderDrawnBlocks,
    props: {
      handleDOMEvents: {
        // the pointer on the picture, or dragging it, arms no table grip
        mousemove: (view, event) => {
          const target = event.target
          const onPicture = target instanceof Element && !!target.closest('.vound-signature')
          if (!pressed && !onPicture) return false
          dropColumnGrip(view)
          return true
        },
        mousedown: (view, event) => startDrag(view, event, 'mouse'),
        pointerdown: (view, event) =>
          event.pointerType !== 'mouse' && event.isPrimary && startDrag(view, event, 'touch'),
      },
    },
  })
}

/** the signature picture's pointer handling, ahead of the table's grips (priority above the tables' default 100) */
export const SignaturePictureGrip = Extension.create({
  name: 'voundSignaturePictureGrip',
  priority: 200,
  addProseMirrorPlugins: () => [signaturePicturePlugin()],
})
