// A signature pasted anywhere in the document (vound:pasteSignature): a picture the reviewer puts where they
// right-clicked, belonging to no field. The menu entry only takes the place (heldSpots.ts) and asks the host
// (vound:signatureWanted), which finds out who signs and sends the picture under the same id.
//
// The picture is the sign press's own kind (signatureInsert.ts): anchored to a character, floating over the text, the
// reviewer moves it from there. Word draws it on the page of that character, so it is anchored on the page of the
// click. That is the start of the paragraph under the pointer, so it splits no text a field write or a save looks
// for, and moves with that paragraph. Three places differ: a paragraph that opens with a form box keeps its box
// first (boxGap.ts), in a paragraph that runs over a page break the picture is anchored where the reviewer clicked,
// and over a block without text of its own (a dropdown line, a text box, the space beside a short table row) to a
// neighbour on the same page.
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

/** false in the empty space beside a table row that is shorter than its table (w:gridBefore, w:gridAfter): a cell
 *  only in the editor, so a save drops what it holds */
const isInFile = ($pos: ResolvedPos) =>
  !Array.from({ length: $pos.depth }, (_, depth) => $pos.node(depth + 1)).some(
    (node) => node.attrs.gridGap,
  )

/** the nearest paragraph of the file after (1) or before (-1) the position */
function paragraphBeside($pos: ResolvedPos, direction: 1 | -1): ResolvedPos | null {
  const outside = () => $pos.doc.resolve(direction === 1 ? $pos.after() : $pos.before())
  const $from = $pos.parent.isTextblock ? outside() : $pos
  const $beside = Selection.findFrom($from, direction, true)?.$from
  if (!$beside || isInFile($beside)) return $beside ?? null
  return paragraphBeside($beside, direction)
}

/** whether the paragraph is in a table cell that is centred or at the bottom: Word counts a picture that reaches below
 *  the text of such a cell as part of the text, and moves both up */
const isMovedByPicture = ($pos: ResolvedPos) =>
  Array.from({ length: $pos.depth }, (_, depth) => $pos.node(depth + 1)).some(
    (node) => node.attrs.vAlign === 'center' || node.attrs.vAlign === 'bottom',
  )

/** The paragraph at the position, then the next one and the one before, of these first the one in the same table cell
 *  or row. A click below a cell's text is at the end of the cell: the next paragraph is in another one, which Word can
 *  draw elsewhere, as its rows are not exactly as high as the editor's. */
function paragraphsFrom(view: EditorView, pos: number) {
  const $pos = view.state.doc.resolve(pos)
  const $here = $pos.parent.isTextblock && isInFile($pos) ? $pos : null
  const closeness = ($at: ResolvedPos) => (isMovedByPicture($at) ? 0 : $pos.sharedDepth($at.pos))
  const beside = [paragraphBeside($pos, 1), paragraphBeside($pos, -1)]
    .filter(($at) => !!$at)
    .sort(($a, $b) => closeness($b) - closeness($a))
  return $here ? [$here, ...beside] : beside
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
