// A signature pasted anywhere in the document (vound:pasteSignature): a picture the reviewer puts where they
// right-clicked, belonging to no field. The menu entry only takes the place (heldSpots.ts) and asks the host
// (vound:signatureWanted), which finds out who signs and sends the picture under the same id.
//
// The picture is the sign press's own kind (signatureInsert.ts): anchored to a character, floating over the text, the
// reviewer moves it from there. Word draws it on the page of that character, so it is anchored on the page of the
// click. That is the start of the paragraph under the pointer, so it splits no text a field write or a save looks
// for, and moves with that paragraph. Three places differ: a paragraph that opens with a form box keeps its box
// first (boxGap.ts), in a paragraph that runs over a page break the picture is anchored where the reviewer clicked,
// and over a block without text of its own (a dropdown line, a text box) to a neighbour on the same page.
import type { ResolvedPos } from '@tiptap/pm/model'
import { NodeSelection, Selection } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { pastedSignaturePosAt } from '../apps/docs/src/renderer/editor/signature-picture'
import { opensWithBox } from './boxGap'
import { HOST_WRITE_META } from './fieldWrite'
import { heldSpot, releasedWith, type Spot } from './heldSpots'
import { EMU_PER_PX, outsideField, signaturePicture, type SignatureImage } from './signatureInsert'

const zoomOf = (view: EditorView) => {
  const zoomed = view.dom.closest('.doc-zoom')
  return zoomed ? parseFloat(getComputedStyle(zoomed).zoom) || 1 : 1
}

/** whether a page ends inside `root` between the two heights of the window. The gap drawn between two pages starts
 *  with the upper page's bottom margin and footnotes (--gap-mb, pagination-gaps.ts). */
function pageEndsBetween(view: EditorView, root: Element, y1: number, y2: number) {
  const zoom = zoomOf(view)
  return [...root.querySelectorAll<HTMLElement>('.page-gap, .page-gap-cut')].some((gap) => {
    const upperMargin = parseFloat(gap.style.getPropertyValue('--gap-mb')) || 0
    const pageEnd = gap.getBoundingClientRect().top + upperMargin * zoom
    return Math.min(y1, y2) < pageEnd && pageEnd < Math.max(y1, y2)
  })
}

/** the position in the paragraph at `$at` that the picture is anchored to for a click at height `y` */
function anchorIn(view: EditorView, $at: ResolvedPos, y: number) {
  const start = opensWithBox($at.parent) ? $at.start() + 1 : $at.start()
  const paragraph = view.nodeDOM($at.before())
  const pastItsPage =
    paragraph instanceof Element && pageEndsBetween(view, paragraph, view.coordsAtPos(start).top, y)
  return pastItsPage ? outsideField(view.state.doc, $at.pos) : start
}

/** the paragraph at the position, then the next one and the one before */
function paragraphsFrom(view: EditorView, pos: number) {
  const { doc } = view.state
  const $pos = doc.resolve(pos)
  const inText = $pos.parent.isTextblock
  const next = Selection.findFrom(inText ? doc.resolve($pos.after()) : $pos, 1, true)
  const before = Selection.findFrom(inText ? doc.resolve($pos.before()) : $pos, -1, true)
  return [inText ? $pos : null, next?.$from, before?.$from].filter((at) => !!at)
}

/** the place under a point of the window, or null where the page has no text to anchor a picture to */
export function spotAt(view: EditorView, x: number, y: number): Spot | null {
  const hit = view.posAtCoords({ left: x, top: y })
  if (!hit) return null
  const pos = paragraphsFrom(view, hit.pos)
    .map(($at) => anchorIn(view, $at, y))
    .find((at) => !pageEndsBetween(view, view.dom, view.coordsAtPos(at).top, y))
  if (pos === undefined) return null
  const anchor = view.coordsAtPos(pos)
  const page = (view.dom.closest('.doc-page') ?? view.dom).getBoundingClientRect()
  const zoom = zoomOf(view)
  return {
    pos,
    x: (x - anchor.left) / zoom,
    y: (y - anchor.top) / zoom,
    pageLeft: (page.left - anchor.left) / zoom,
    pageRight: (page.right - anchor.left) / zoom,
  }
}

/** Puts the signature on the place held under `id`, as one undoable step; false when that place is gone. */
export function pasteSignature(view: EditorView, id: string, image: SignatureImage): boolean {
  const spot = heldSpot(view.state, id)
  if (!spot) return false
  const width = image.widthEmu / EMU_PER_PX
  const height = image.heightEmu / EMU_PER_PX
  const left = Math.max(spot.pageLeft, Math.min(spot.x - width / 2, spot.pageRight - width))
  const picture = signaturePicture(view.state.schema, image, {
    offsetXEmu: Math.round(left * EMU_PER_PX),
    offsetYEmu: Math.round((spot.y - height / 2) * EMU_PER_PX),
    pasted: true,
  })
  const tr = releasedWith(view.state.tr.insert(spot.pos, picture), id).setMeta(
    HOST_WRITE_META,
    true,
  )
  // selected, it shows its handles and its remove; not while the reviewer went on working elsewhere
  if (spot.untouched) tr.setSelection(NodeSelection.create(tr.doc, spot.pos))
  view.dispatch(tr)
  if (spot.untouched) view.focus()
  return true
}

/** Takes a signature the reviewer pasted off the page, as one undoable step. */
export function removePastedSignature(view: EditorView, picture: Element) {
  const pos = pastedSignaturePosAt(view, picture)
  if (pos === null) return
  view.dispatch(view.state.tr.delete(pos, pos + 1).setMeta(HOST_WRITE_META, true))
}
