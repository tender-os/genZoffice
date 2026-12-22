// @vitest-environment jsdom
// Typing beside VOUND's signature: a click into an empty field leaves the caret in front of the picture, which
// takes no width there, so text typed on either side of it goes where it would go without the picture.
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { parseDocx } from '@genoffice/docx-engine'
import { buildDocx, TINY_PNG_BASE64 } from '../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc } from '../../apps/docs/src/renderer/editor/convert'
import { editorExtensions } from '../../apps/docs/src/renderer/editor/extensions'
import { isVoundSignature } from '../../apps/docs/src/renderer/editor/signature-picture'
import type { EditorToHost } from '../embed-protocol'
import { setEditScope } from '../editScope'
import { holdSpot } from '../heldSpots'
import { markersPlugin, setMarkers } from '../markersPlugin'
import { enterReviewMode, leaveReviewMode } from '../reviewMode'
import { insertSignaturePicture } from '../signatureInsert'
import { pasteSignature } from '../signaturePaste'
import { stubLayoutObservers } from './layoutObservers.testkit'

const PNG = Uint8Array.from(atob(TINY_PNG_BASE64), (char) => char.charCodeAt(0)).buffer
const IMAGE = { png: PNG, widthEmu: 1905000, heightEmu: 476250 }
const BLANK = '\u2002'.repeat(5)
const run = (text: string, rPr = '') => `<w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (inner: string) => `<w:p>${inner}</w:p>`
const field = (result: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Text1"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput/></w:ffData></w:fldChar></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  `${run(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
const box =
  '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="K1"/><w:enabled/><w:calcOnExit w:val="0"/><w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox></w:ffData></w:fldChar></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
const inTable = (paragraph: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
  [p(run('Name')), paragraph]
    .map((inner) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`)
    .join('') +
  '</w:tr></w:tbl>'

stubLayoutObservers()
Range.prototype.getBoundingClientRect = () => new DOMRect()

const editors: Editor[] = []
afterEach(() => {
  for (const editor of editors.splice(0)) {
    leaveReviewMode(editor)
    editor.destroy()
  }
  setEditScope('everything')
})

/** the document in review mode, its second paragraph a marked field */
async function open(body: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml: body }))
  const element = document.createElement('div')
  document.body.append(element)
  const editor = new Editor({ element, extensions: editorExtensions })
  editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
  editors.push(editor)
  const post = vi.fn<(msg: EditorToHost) => void>()
  editor.registerPlugin(markersPlugin)
  enterReviewMode(editor, post)
  setMarkers(editor.view, [
    { id: 's1', paragraph: 1, scope: 'paragraph', tone: 'gap', label: 'F', actions: ['ask'] },
  ])
  return { editor, view: editor.view, post }
}
type View = Editor['view']

const fieldStart = (view: View) => {
  const starts: number[] = []
  view.state.doc.descendants((node, pos) => {
    if (node.isTextblock) starts.push(pos + 1)
  })
  return starts[1]
}
const signatureAt = (view: View) => {
  let at = -1
  view.state.doc.descendants((node, pos) => {
    if (isVoundSignature(node)) at = pos
  })
  return at
}
const lineOf = (view: View) => view.state.doc.resolve(fieldStart(view)).parent.textContent

const PLACED: Array<[string, (view: View) => void]> = [
  [
    'pasted',
    (view) => {
      const pos = fieldStart(view) + (lineOf(view).startsWith('☐') ? 1 : 0)
      holdSpot(view, 'a', { pos, x: 300, y: 40, pageLeft: -90, pageRight: 700 })
      pasteSignature(view, 'a', IMAGE)
    },
  ],
  [
    'signed',
    (view) =>
      insertSignaturePicture(view, {
        block: { paragraph: 1, scope: 'paragraph' },
        name: lineOf(view),
        ...IMAGE,
      }),
  ],
]
const PLACES: Array<[string, (paragraph: string) => string]> = [
  ['a body line', (paragraph) => p(run('Kopf')) + paragraph],
  ['a table cell', inTable],
]

/** the text input's own path: the plugins first, then the editor's default insertion */
function type(view: View, at: number, text: string, to = at) {
  view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at, to)))
  for (const char of text) {
    const { from, to: end } = view.state.selection
    const deflt = () => view.state.tr.insertText(char)
    if (!view.someProp('handleTextInput', (handler) => handler(view, from, end, char, deflt)))
      view.dispatch(deflt())
  }
}
const paste = (view: View, at: number, text: string) => {
  view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)))
  const event = new Event('paste', { bubbles: true, cancelable: true })
  Object.assign(event, {
    clipboardData: { getData: () => text, types: ['text/plain'], files: [], items: [] },
  })
  view.dom.dispatchEvent(event)
}
const selectAll = (view: View) =>
  view.someProp('handleKeyDown', (handler) =>
    handler(view, new KeyboardEvent('keydown', { key: 'a', metaKey: true })),
  )

describe.each(PLACED)('a field with a signature %s in front', (_how, place) => {
  describe.each(PLACES)('in %s', (_where, body) => {
    it.each(['fields', 'everything'] as const)(
      'takes text typed on either side of the picture for its blank, editing %s',
      async (scope) => {
        for (const side of [0, 1]) {
          const { view, post } = await open(body(p(field(BLANK))))
          place(view)
          setEditScope(scope)
          type(view, signatureAt(view) + side, 'Max')
          expect(lineOf(view)).toBe('Max')
          expect(signatureAt(view)).toBe(fieldStart(view))
          expect(post).not.toHaveBeenCalledWith(
            expect.objectContaining({ type: 'vound:editRefused' }),
          )
        }
      },
    )
  })

  it('selects its text with select-all, not the picture', async () => {
    const { view } = await open(p(run('Kopf')) + p(run('Max Mustermann')))
    place(view)
    setEditScope('fields')
    for (const side of [0, 1]) {
      view.dispatch(
        view.state.tr.setSelection(TextSelection.create(view.state.doc, signatureAt(view) + side)),
      )
      expect(selectAll(view)).toBe(true)
      const { from, to } = view.state.selection
      expect(view.state.doc.textBetween(from, to)).toBe('Max Mustermann')
      expect(from).toBe(signatureAt(view) + 1)
    }
  })

  it('keeps the picture when text is typed over a selection that began in front of it', async () => {
    const { view } = await open(p(run('Kopf')) + p(run('Max Mustermann')))
    place(view)
    const start = signatureAt(view)
    type(view, start, 'Eva', start + 4)
    expect(lineOf(view)).toBe('Eva Mustermann')
    expect(signatureAt(view)).toBe(start)
  })

  it('gives text typed beside the picture the look of the line', async () => {
    const { view } = await open(p(run('Kopf')) + p(run('Max', '<w:rPr><w:b/></w:rPr>')))
    place(view)
    for (const side of [0, 1]) type(view, signatureAt(view) + side, 'x')
    expect(lineOf(view)).toBe('xxMax')
    const [first] = [view.state.doc.nodeAt(signatureAt(view) + 1)]
    expect(first?.text).toBe('xxMax')
  })
})

describe('an empty field after a box', () => {
  it('is replaced by typing with a signature pasted between the two', async () => {
    const { view } = await open(inTable(p(box + field(BLANK))))
    PLACED[0][1](view)
    expect(signatureAt(view)).toBe(fieldStart(view) + 1)
    type(view, signatureAt(view), 'Max')
    expect(lineOf(view)).toBe('☐Max')
  })
})

describe('a paste beside a signature', () => {
  it('goes into the empty field the picture stands in front of', async () => {
    const { view, post } = await open(p(run('Kopf')) + p(run('Name: ') + field(BLANK)))
    const pos = fieldStart(view) + 'Name: '.length
    holdSpot(view, 'a', { pos, x: 300, y: 40, pageLeft: -90, pageRight: 700 })
    pasteSignature(view, 'a', IMAGE)
    setEditScope('fields')
    paste(view, signatureAt(view), 'Max')
    expect(lineOf(view)).toContain('Max')
    expect(lineOf(view).startsWith('Name: ')).toBe(true)
    expect(post).not.toHaveBeenCalledWith(expect.objectContaining({ type: 'vound:editRefused' }))
  })
})
