// Text beside VOUND's signature picture goes where it would go without the picture. The picture floats, anchored to
// a character of the line, and an empty form field behind it takes no width: a click into that field leaves the
// caret in front of the picture, outside the field. So a place right in front of a signature counts as the place
// behind it, for text typed or pasted there and for select-all (editScope.ts): the text goes into the field, and
// the picture stays at the start of its line.
import { Fragment, type Node as PmNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, TextSelection, type EditorState } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { isVoundSignature } from '../apps/docs/src/renderer/editor/signature-picture'

/** `pos`, or the place behind the signatures that stand right there */
export function behindSignatures(doc: PmNode, pos: number): number {
  const node = doc.nodeAt(pos)
  return node && isVoundSignature(node) ? behindSignatures(doc, pos + node.nodeSize) : pos
}

/** the marks text typed at `pos` gets, as if the paragraph held no signature */
function marksAt(doc: PmNode, pos: number) {
  const { parent, parentOffset } = doc.resolve(pos)
  const text: PmNode[] = []
  let signaturesBefore = 0
  parent.forEach((child, offset) => {
    if (!isVoundSignature(child)) text.push(child)
    else if (offset < parentOffset) signaturesBefore += child.nodeSize
  })
  const line = parent.copy(Fragment.from(text))
  return line.resolve(parentOffset - signaturesBefore).marks()
}

type Range = { from: number; to: number }

/** the range that text for `from`..`to` replaces, or null when no signature stands at its start */
function rangeBesideSignature(doc: PmNode, from: number, to: number): Range | null {
  const behind = behindSignatures(doc, from)
  const atPicture =
    behind !== from || (from === to && isVoundSignature(doc.resolve(from).nodeBefore))
  return atPicture ? { from: behind, to: Math.max(behind, to) } : null
}

function insertBeside(
  { doc, tr, schema, storedMarks }: EditorState,
  { from, to }: Range,
  text: string,
) {
  const typed = schema.text(text, storedMarks ?? marksAt(doc, from))
  tr.replaceWith(from, to, typed)
  return tr.setSelection(TextSelection.create(tr.doc, from + text.length)).scrollIntoView()
}

/** the transaction putting pasted text at a selection beside a signature, or null for one that is not */
export function pasteBesideSignature(state: EditorState, text: string) {
  const range = rangeBesideSignature(state.doc, state.selection.from, state.selection.to)
  return range && insertBeside(state, range, text)
}

/** Hands text typed beside a signature to the other plugins as typed behind it: a form field takes it, or it is
 *  inserted there. */
function typeBesideSignature(view: EditorView, from: number, to: number, text: string) {
  const range = rangeBesideSignature(view.state.doc, from, to)
  if (!range) return false
  const insertion = () => insertBeside(view.state, range, text)
  const taken = view.someProp(
    'handleTextInput',
    (handler) =>
      // the plugin binds its own handler, which must not take the text again
      handler !== signatureCaretPlugin.props.handleTextInput &&
      handler(view, range.from, range.to, text, insertion),
  )
  if (!taken) view.dispatch(insertion())
  return true
}

export const signatureCaretKey = new PluginKey('voundSignatureCaret')

/** ahead of the plugins that take typed text (formTextField.ts, reviewMode.ts) */
export const signatureCaretPlugin: Plugin = new Plugin({
  key: signatureCaretKey,
  props: { handleTextInput: typeBesideSignature },
})
