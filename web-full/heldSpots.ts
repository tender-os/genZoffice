// The places in the document a signature was asked for (vound:signatureWanted), held until the host sends it or calls
// it off (vound:cancelSignature). That can take a while, a dialog or a signature still being cleaned, so a place
// follows every edit, also through the re-parse after a save and the opening of a newer revision. It goes when its
// line does.
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { PHASED_APPEND } from '../apps/docs/src/renderer/editor/streaming-tail-guard'
import { replacedWholeDocument } from './markersPlugin'

/** A place on the page in px at 100 % zoom, counted from the character the picture is anchored to: the picture's
 *  middle, and the page's sides, which the picture stays between */
export type Spot = { pos: number; x: number; y: number; pageLeft: number; pageRight: number }
/** in a long document that opens in parts, a line whose part is not in yet: how many lines come before it from here on,
 *  and the place's offset in it */
type LineToCome = { linesBefore: number; offset: number }
/** untouched: the reviewer did nothing since, so the picture may take the selection */
type HeldSpot = Omit<Spot, 'pos'> & { at: number | LineToCome; untouched: boolean }
type HeldSpots = ReadonlyMap<string, HeldSpot>
type SpotChange = { hold: [string, Spot] } | { release: string } | { clear: true }

export const heldSpotsKey = new PluginKey<HeldSpots>('voundHeldSpots')

/** the lines of the document from `from` on */
const linesOf = (doc: PmNode, from = 0) => {
  const lines: { node: PmNode; pos: number }[] = []
  doc.nodesBetween(from, doc.content.size, (node, pos) => {
    if (node.isTextblock && pos >= from) lines.push({ node, pos })
    return !node.isTextblock
  })
  return lines
}

/** the place in the lines that came in, or how far it still is behind them */
function placeAmong(lines: ReturnType<typeof linesOf>, { linesBefore, offset }: LineToCome) {
  const line = lines[linesBefore]
  if (!line) return { linesBefore: linesBefore - lines.length, offset }
  return line.pos + 1 + Math.min(offset, line.node.content.size)
}

/** the place counted in lines from the start of the document */
function lineOf(doc: PmNode, at: HeldSpot['at']): LineToCome {
  const lines = linesOf(doc)
  if (typeof at !== 'number') return { ...at, linesBefore: lines.length + at.linesBefore }
  const $at = doc.resolve(at)
  return {
    linesBefore: lines.findIndex((line) => line.pos === $at.before()),
    offset: $at.parentOffset,
  }
}

/** the place after the edit's steps, or null once one of them took its line away: deleted it, or joined it to
 *  another. A line that only changes its format is written anew around its text and stays. */
function mapped(tr: Transaction, at: number) {
  let pos = at
  for (const [index, map] of tr.mapping.maps.entries()) {
    const line = map.mapResult(tr.docs[index].resolve(pos).before())
    // text typed at the place comes after it
    const place = map.mapResult(pos, -1)
    if (line.deletedAcross || (line.deletedAfter && place.deletedAcross)) return null
    pos = place.pos
  }
  return pos
}

function followedPlace(tr: Transaction, at: HeldSpot['at']) {
  // the same line of the document that a save's re-parse, or a newer revision, put in
  if (replacedWholeDocument(tr)) return placeAmong(linesOf(tr.doc), lineOf(tr.before, at))
  if (typeof at === 'number') return mapped(tr, at)
  return tr.getMeta(PHASED_APPEND) ? placeAmong(linesOf(tr.doc, tr.before.content.size), at) : at
}

function followed(spots: HeldSpots, tr: Transaction): HeldSpots {
  if (spots.size === 0 || (!tr.docChanged && !tr.selectionSet)) return spots
  const next = new Map<string, HeldSpot>()
  for (const [id, spot] of spots) {
    const at = tr.docChanged ? followedPlace(tr, spot.at) : spot.at
    if (at !== null) next.set(id, { ...spot, at, untouched: false })
  }
  return next
}

function changed(spots: HeldSpots, change: SpotChange): HeldSpots {
  if ('clear' in change) return new Map()
  const next = new Map(spots)
  if ('hold' in change) {
    const [id, { pos, ...spot }] = change.hold
    next.set(id, { ...spot, at: pos, untouched: true })
  } else next.delete(change.release)
  return next
}

export const heldSpotsPlugin = () =>
  new Plugin<HeldSpots>({
    key: heldSpotsKey,
    state: {
      init: () => new Map(),
      apply: (tr, spots) => {
        const change: SpotChange | undefined = tr.getMeta(heldSpotsKey)
        const kept = followed(spots, tr)
        return change ? changed(kept, change) : kept
      },
    },
  })

const withChange = (tr: Transaction, change: SpotChange) => tr.setMeta(heldSpotsKey, change)

export const holdSpot = (view: EditorView, id: string, spot: Spot) =>
  view.dispatch(withChange(view.state.tr, { hold: [id, spot] }))

/** lets the place go with the transaction that fills it */
export const releasedWith = (tr: Transaction, id: string) => withChange(tr, { release: id })

/** the host called the signature off */
export const releaseSpot = (view: EditorView, id: string) =>
  view.dispatch(releasedWith(view.state.tr, id))

/** forgets every held place: another document opens */
export const clearSpots = (view: EditorView) =>
  view.dispatch(withChange(view.state.tr, { clear: true }))

/** the place held under `id`, or null when it is gone or its part of the document is not in yet */
export function heldSpot(state: EditorState, id: string) {
  const spot = heldSpotsKey.getState(state)?.get(id)
  return spot && typeof spot.at === 'number' ? { ...spot, pos: spot.at } : null
}
