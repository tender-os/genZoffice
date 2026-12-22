// The host's vound:removeSignature: VOUND's signature picture comes off the field's blocks at once, in one undoable
// step, and the host saves the document right after. A server step that rebuilt the document without the picture
// took seconds and then had to take over the open editor; a picture moved or resized and not yet saved could not
// be carried over and stayed on the page. The signer's typed name stays.
import type { EditorView } from '@tiptap/pm/view'
import { isPastedSignature, isVoundSignature } from '../apps/docs/src/renderer/editor/signature-picture'
import { HOST_WRITE_META } from './fieldWrite'
import { markersKey } from './markersPlugin'

type Range = { from: number; to: number }

/** the blocks marked for the field `id` */
function fieldBlocks(view: EditorView, id: string): Range[] {
  const set = markersKey.getState(view.state)?.set
  if (!set) return []
  return set
    .find(undefined, undefined, (spec: { slotIds?: string[] }) => spec.slotIds?.includes(id) ?? false)
    .map(({ from, to }) => ({ from, to }))
}

/** Takes VOUND's signature pictures off the field's blocks; false when the field shows none. One the reviewer
 *  pasted there (signaturePaste.ts) stays: it is not the field's. */
export function removeSignaturePictures(view: EditorView, id: string): boolean {
  const { doc } = view.state
  const pictures = new Map<number, Range>()
  for (const block of fieldBlocks(view, id)) {
    doc.nodesBetween(block.from, block.to, (node, pos) => {
      if (isVoundSignature(node) && !isPastedSignature(node)) {
        pictures.set(pos, { from: pos, to: pos + node.nodeSize })
      }
    })
  }
  if (pictures.size === 0) return false
  const tr = view.state.tr.setMeta(HOST_WRITE_META, true)
  // from the end, so the earlier positions stay valid
  for (const picture of [...pictures.values()].sort((a, b) => b.from - a.from)) tr.delete(picture.from, picture.to)
  view.dispatch(tr)
  return true
}
