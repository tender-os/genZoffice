// A signature pasted anywhere in the document (vound:pasteSignature): a picture the reviewer puts where they
// right-clicked, belonging to no field. The menu entry only takes the place (holdSpot) and asks the host
// (vound:signatureWanted), which finds out who signs and sends the picture under the same id. That can take a
// while, a dialog or a signature still being cleaned, so the place is held as a document position that follows
// every edit, also through the re-parse after a save.
//
// The picture is the sign press's own kind (signatureInsert.ts): anchored to a character, floating over the text, the
// reviewer moves it from there. It is anchored to the start of the paragraph under the pointer, so it splits no
// text a field write or a save looks for, and moves with that paragraph. Two places differ: a paragraph that
// opens with a form box keeps its box first (boxGap.ts), and in a paragraph that runs over a page break the
// picture is anchored where the reviewer clicked, or Word would draw it on the page the paragraph starts on.
import type { Node as PmNode, ResolvedPos } from '@tiptap/pm/model'
import { NodeSelection, Plugin, PluginKey, Selection, type Transaction } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { pastedSignaturePosAt } from '../apps/docs/src/renderer/editor/signature-picture'
import { opensWithBox } from './boxGap'
import { HOST_WRITE_META } from './fieldWrite'
import { replacedWholeDocument } from './markersPlugin'
import { EMU_PER_PX, outsideField, signaturePicture, type SignatureImage } from './signatureInsert'

/** A place on the page in px at 100 % zoom, counted from the character the picture is anchored to: the picture's
 *  middle, and the page's sides, which the picture stays between */
export type Spot = { pos: number; x: number; y: number; pageLeft: number; pageRight: number }
/** untouched: the reviewer did nothing since, so the picture may take the selection */
type HeldSpot = Spot & { untouched: boolean }
type HeldSpots = ReadonlyMap<string, HeldSpot>
type SpotChange = { hold: [string, Spot] } | { drop: string } | { clear: true }

export const signaturePasteKey = new PluginKey<HeldSpots>('voundSignaturePaste')

const textblocksOf = (doc: PmNode) => {
  const blocks: { node: PmNode; pos: number }[] = []
  doc.descendants((node, pos) => {
    if (node.isTextblock) blocks.push({ node, pos })
    return !node.isTextblock
  })
  return blocks
}

/** the same place in the document a save's re-parse put in: the paragraph with the same number, or null */
function positionInReplaced(before: PmNode, after: PmNode, pos: number) {
  const $pos = before.resolve(pos)
  const number = textblocksOf(before).findIndex((block) => block.pos === $pos.before())
  const block = textblocksOf(after)[number]
  return block ? block.pos + 1 + Math.min($pos.parentOffset, block.node.content.size) : null
}

function followed(spots: HeldSpots, tr: Transaction): HeldSpots {
  if (spots.size === 0 || (!tr.docChanged && !tr.selectionSet)) return spots
  const next = new Map<string, HeldSpot>()
  for (const [id, spot] of spots) {
    const pos = replacedWholeDocument(tr)
      ? positionInReplaced(tr.before, tr.doc, spot.pos)
      : tr.mapping.map(spot.pos)
    if (pos !== null) next.set(id, { ...spot, pos, untouched: false })
  }
  return next
}

function changed(spots: HeldSpots, change: SpotChange): HeldSpots {
  if ('clear' in change) return new Map()
  const next = new Map(spots)
  if ('hold' in change) next.set(change.hold[0], { ...change.hold[1], untouched: true })
  else next.delete(change.drop)
  return next
}

/** holds the places the reviewer asked a signature for until the host sends it */
export const signaturePastePlugin = () =>
  new Plugin<HeldSpots>({
    key: signaturePasteKey,
    state: {
      init: () => new Map(),
      apply: (tr, spots) => {
        const change: SpotChange | undefined = tr.getMeta(signaturePasteKey)
        const kept = followed(spots, tr)
        return change ? changed(kept, change) : kept
      },
    },
  })

const change = (view: EditorView, next: SpotChange) =>
  view.dispatch(view.state.tr.setMeta(signaturePasteKey, next))

export const holdSpot = (view: EditorView, id: string, spot: Spot) =>
  change(view, { hold: [id, spot] })

/** forgets every held place: another document opens */
export const clearSpots = (view: EditorView) => change(view, { clear: true })

/** the paragraph at the position, or the nearest one when it lies in a block that holds no text of its own */
function paragraphAt(doc: PmNode, pos: number): ResolvedPos | null {
  const $pos = doc.resolve(pos)
  if ($pos.parent.isTextblock) return $pos
  const nearest = Selection.findFrom($pos, 1, true) ?? Selection.findFrom($pos, -1, true)
  return nearest?.$from ?? null
}

/** whether a page break inside the paragraph lies above the point */
function isPastPageBreak(view: EditorView, paragraph: number, y: number) {
  const dom = view.nodeDOM(paragraph)
  if (!(dom instanceof Element)) return false
  return [...dom.querySelectorAll('.page-gap-inline')].some(
    (gap) => gap.getBoundingClientRect().top < y,
  )
}

/** the position the picture is anchored to for a click at `$at` */
function anchorOf(view: EditorView, $at: ResolvedPos, y: number) {
  if (isPastPageBreak(view, $at.before(), y)) return outsideField(view.state.doc, $at.pos)
  return opensWithBox($at.parent) ? $at.start() + 1 : $at.start()
}

const zoomOf = (view: EditorView) => {
  const zoomed = view.dom.closest('.doc-zoom')
  return zoomed ? parseFloat(getComputedStyle(zoomed).zoom) || 1 : 1
}

/** the place under a point of the window, or null off the document's text */
export function spotAt(view: EditorView, x: number, y: number): Spot | null {
  const hit = view.posAtCoords({ left: x, top: y })
  const $at = hit && paragraphAt(view.state.doc, hit.pos)
  if (!$at) return null
  const pos = anchorOf(view, $at, y)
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
  const spot = signaturePasteKey.getState(view.state)?.get(id)
  if (!spot) return false
  const width = image.widthEmu / EMU_PER_PX
  const height = image.heightEmu / EMU_PER_PX
  const left = Math.max(spot.pageLeft, Math.min(spot.x - width / 2, spot.pageRight - width))
  const picture = signaturePicture(view.state.schema, image, {
    offsetXEmu: Math.round(left * EMU_PER_PX),
    offsetYEmu: Math.round((spot.y - height / 2) * EMU_PER_PX),
    pasted: true,
  })
  const tr = view.state.tr
    .insert(spot.pos, picture)
    .setMeta(HOST_WRITE_META, true)
    .setMeta(signaturePasteKey, { drop: id })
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
