// The signature entries of the app's context menu in review mode: on a signature its remove, anywhere else
// "insert signature here". The host names the entries and says whether this reviewer may sign
// (vound:signatureMenu); without it the menu shows none.
import type { EditorView } from '@tiptap/pm/view'
import {
  pastedSignaturePosAt,
  signaturePartAt,
} from '../apps/docs/src/renderer/editor/signature-picture'
import type { EditorToHost } from './embed-protocol'
import { holdSpot, type Spot } from './heldSpots'
import { signedFieldOf } from './signatureControls'
import { signatureNames } from './signatureNames'
import { removePastedSignature, spotAt } from './signaturePaste'

type Entry = { label: string; run: () => void }
type OpenMenu = { x: number; y: number }

/** What removes the signature picture: a pasted one goes at once, a field's own through the host, which also
 *  opens the field again; null while the host offers no remove for that field. */
function signatureRemoval(view: EditorView, picture: Element, post: (msg: EditorToHost) => void) {
  if (pastedSignaturePosAt(view, picture) !== null) {
    return () => removePastedSignature(view, picture)
  }
  const field = signedFieldOf(view, picture)
  return field ? () => post({ type: 'vound:fieldAction', id: field.id, action: 'unsign' }) : null
}

// the menu renders more than once while it is open, and the document may scroll under it: the place is the one
// under the pointer when it opened
const spots = new WeakMap<OpenMenu, Spot | null>()
function spotOf(view: EditorView, menu: OpenMenu) {
  const known = spots.get(menu)
  if (known !== undefined) return known
  const spot = spotAt(view, menu.x, menu.y)
  spots.set(menu, spot)
  return spot
}

/** the signature entries for a menu opened at `menu`, none when there is nothing to offer there */
export function signatureEntries(
  view: EditorView,
  menu: OpenMenu,
  post: (msg: EditorToHost) => void,
): Entry[] {
  const names = signatureNames()
  if (!names) return []
  const picture = signaturePartAt(view, menu.x, menu.y)?.closest('.vound-signature')
  if (picture) {
    const run = signatureRemoval(view, picture, post)
    return run ? [{ label: names.remove, run }] : []
  }
  const spot = names.insert === null ? null : spotOf(view, menu)
  if (names.insert === null || !spot) return []
  const run = () => {
    const id = crypto.randomUUID()
    holdSpot(view, id, spot)
    post({ type: 'vound:signatureWanted', id })
  }
  return [{ label: names.insert, run }]
}
