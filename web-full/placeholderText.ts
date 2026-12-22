// Where placeholder text lies: text carrying the editor's ctrlPlaceholder mark (a content control showing its
// placeholder, a form field's default text in a table cell).
import { EMPTY_CONTROL_TEXT } from '@genoffice/docx-engine'
import type { Node as PmNode } from '@tiptap/pm/model'
import { isVoundSignature } from '../apps/docs/src/renderer/editor/signature-picture'

const PLACEHOLDER_MARK = 'ctrlPlaceholder'

type Range = { from: number; to: number }

const EN_SPACE = '\u2002'
/** the en spaces Word writes for an empty legacy text field */
const WORD_BLANK_LENGTH = 5

/** the offset in a plain-text paragraph where the en spaces of an empty form field result start: all of them
 *  in a paragraph of nothing else, or Word's run of them after a box or a label; null without any. A signature
 *  picture in front of them (signatureInsert.ts, signaturePaste.ts) leaves the field as it is. */
export function formFieldBlankStart(node: PmNode) {
  let plainText = node.childCount > 0
  let before = ''
  let text = ''
  let textStart = 0
  node.forEach((child, offset) => {
    if (isVoundSignature(child)) {
      before += text
      text = ''
      textStart = offset + child.nodeSize
      return
    }
    plainText &&= child.isText
    text += child.text ?? ''
  })
  if (!plainText) return null
  let start = text.length
  while (start > 0 && text[start - 1] === EN_SPACE) start -= 1
  const length = text.length - start
  const labelled = before.length + start > 0
  if (length === 0 || (labelled && length < WORD_BLANK_LENGTH)) return null
  return textStart + start
}

/** the zero-width filler an emptied inline control shows: a save and the host never see it */
export const isEmptyControlFiller = (node: PmNode) =>
  node.isText &&
  node.text === EMPTY_CONTROL_TEXT &&
  node.marks.some((mark) => mark.type.name === PLACEHOLDER_MARK)

/** the stretch of placeholder text in the paragraph at `pos` that reaches `pos`, edges included */
export function placeholderAt(doc: PmNode, pos: number): Range | null {
  const $pos = doc.resolve(pos)
  if (!$pos.parent.isTextblock) return null
  const ranges: Range[] = []
  $pos.parent.forEach((child, offset) => {
    if (!child.marks.some((mark) => mark.type.name === PLACEHOLDER_MARK)) return
    const from = $pos.start() + offset
    const last = ranges.at(-1)
    if (last?.to === from) last.to = from + child.nodeSize
    else ranges.push({ from, to: from + child.nodeSize })
  })
  return ranges.find((range) => range.from <= pos && pos <= range.to) ?? null
}
