// @vitest-environment jsdom
import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import JSZip from 'jszip'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { buildDocx, TINY_PNG_BASE64 } from '../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan } from '../../apps/docs/src/renderer/editor/convert'
import { editorExtensions } from '../../apps/docs/src/renderer/editor/extensions'
import {
  isPastedSignature,
  isVoundSignature,
} from '../../apps/docs/src/renderer/editor/signature-picture'
import type { EditorToHost, SlotMarker } from '../embed-protocol'
import { editScopePlugin, setEditScope } from '../editScope'
import { markersPlugin, setMarkers } from '../markersPlugin'
import { formFieldBlankStart } from '../placeholderText'
import { insertSignaturePicture } from '../signatureInsert'
import { signatureEntries } from '../signatureMenu'
import { setSignatureNames } from '../signatureNames'
import { holdSpot, pasteSignature, signaturePastePlugin, spotAt } from '../signaturePaste'
import { removeSignaturePictures } from '../signatureRemoval'

const PX = 9525
const PNG = Uint8Array.from(atob(TINY_PNG_BASE64), (char) => char.charCodeAt(0)).buffer
/** 200 × 50 px */
const IMAGE = { png: PNG, widthEmu: 200 * PX, heightEmu: 50 * PX }
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (inner: string) => `<w:p>${inner}</w:p>`
const formText = (result: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Text1"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput/></w:ffData></w:fldChar></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  `${run(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
const table = (...cells: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid>${cells.map(() => '<w:gridCol w:w="4000"/>').join('')}</w:tblGrid><w:tr>` +
  cells
    .map((inner) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`)
    .join('') +
  '</w:tr></w:tbl>'

const editors: Editor[] = []
afterEach(() => {
  editors.splice(0).forEach((editor) => editor.destroy())
  setEditScope('everything')
  vi.restoreAllMocks()
})

async function open(body: string | Uint8Array, markers: SlotMarker[] = []) {
  const bytes = typeof body === 'string' ? await buildDocx({ bodyXml: body }) : body
  const parsed = await parseDocx(bytes)
  const element = document.createElement('div')
  document.body.append(element)
  const editor = new Editor({ element, extensions: editorExtensions })
  editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
  editors.push(editor)
  const post = vi.fn<(msg: EditorToHost) => void>()
  editor.registerPlugin(markersPlugin)
  editor.registerPlugin(signaturePastePlugin())
  editor.registerPlugin(editScopePlugin(post))
  setMarkers(editor.view, markers)
  const save = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as never, parsed.blocks)
    const saved = await saveDocx(parsed, plan.saveBlocks, { newPictures: plan.newPictures })
    const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
    return { bytes: saved, xml }
  }
  return { editor, view: editor.view, post, save }
}

type View = Editor['view']
const startOf = (view: View, text: string) => {
  let start = -1
  view.state.doc.descendants((node, pos) => {
    if (start === -1 && node.isTextblock && node.textContent.includes(text)) start = pos + 1
    return start === -1
  })
  return start
}
const picturesIn = (view: View) => {
  const found: { pos: number; x: number; y: number; pasted: boolean; paragraph: string }[] = []
  view.state.doc.descendants((node, pos) => {
    if (!isVoundSignature(node)) return
    const { offsetXEmu, offsetYEmu } = node.attrs
    const paragraph = view.state.doc.resolve(pos).parent.textContent
    found.push({
      pos,
      x: offsetXEmu / PX,
      y: offsetYEmu / PX,
      pasted: isPastedSignature(node),
      paragraph,
    })
  })
  return found
}
/** jsdom lays nothing out: the click hits `pos`, every character stands at (100, 300) */
const noRects: DOMRect[] = []
// jsdom has no layout for the scroll into view that deleting and undoing ask for
Range.prototype.getClientRects = () => noRects as unknown as DOMRectList
Range.prototype.getBoundingClientRect = () => new DOMRect()
const layOut = (view: View, pos: number) => {
  vi.spyOn(view, 'posAtCoords').mockReturnValue({ pos, inside: -1 })
  vi.spyOn(view, 'coordsAtPos').mockReturnValue({ left: 100, right: 100, top: 300, bottom: 316 })
}
const pasteAt = (view: View, text: string, id = 'a') => {
  holdSpot(view, id, { pos: startOf(view, text), x: 300, y: 40, pageLeft: -90, pageRight: 700 })
  return pasteSignature(view, id, IMAGE)
}
const field = (id: string, paragraph: number, actions: SlotMarker['actions']): SlotMarker => ({
  id,
  paragraph,
  scope: 'paragraph',
  tone: 'proposed',
  label: id,
  actions,
})

describe('a signature pasted anywhere', () => {
  it('has its middle where the reviewer clicked and belongs to no field', async () => {
    const { view } = await open(p(run('Der Bieter erklärt')))
    layOut(view, startOf(view, 'Bieter') + 5)

    holdSpot(view, 'a', spotAt(view, 400, 340)!)
    // jsdom's page is 0 px wide, so its sides are given here
    holdSpot(view, 'a', { ...spotAt(view, 400, 340)!, pageLeft: -90, pageRight: 700 })
    expect(pasteSignature(view, 'a', IMAGE)).toBe(true)

    expect(picturesIn(view)).toMatchObject([
      { x: 200, y: 15, pasted: true, paragraph: 'Der Bieter erklärt' },
    ])
  })

  it('stays on the page when the click is at its side', async () => {
    const { view } = await open(p(run('Der Bieter erklärt')))
    const at = { pos: startOf(view, 'Bieter'), y: 0, pageLeft: -90, pageRight: 700 }
    holdSpot(view, 'left', { ...at, x: -80 })
    holdSpot(view, 'right', { ...at, x: 690 })
    pasteSignature(view, 'left', IMAGE)
    pasteSignature(view, 'right', IMAGE)
    expect(
      picturesIn(view)
        .map(({ x }) => x)
        .sort((a, b) => a - b),
    ).toEqual([-90, 500])
  })

  it.each([
    ['plain text', p(run('Der Bieter erklärt')), 'Bieter'],
    ['a table cell', table(p(run('Ort')), p(run('Der Bieter erklärt'))), 'Bieter'],
    [
      'a cell with a form field',
      table(p(run('Ort')), p(run('Bieter: ') + formText('Max'))),
      'Bieter',
    ],
    ['an empty table cell', table(p(run('Bieter')), p('')), ''],
    ['an empty paragraph', p('') + p(run('Bieter')), ''],
    ['a paragraph that holds only a tab', p('<w:r><w:tab/></w:r>') + p(run('Bieter')), ''],
  ])(
    'is in the saved file once, and again after the next save, in %s',
    async (_place, body, text) => {
      const first = await open(body)
      expect(pasteAt(first.view, text)).toBe(true)
      const saved = await first.save()
      const again = await open(saved.bytes)

      expect(picturesIn(again.view)).toMatchObject([{ x: 200, y: 15, pasted: true }])
      expect(again.view.state.doc.textContent).toBe(first.view.state.doc.textContent)
      const { xml } = await again.save()
      expect(xml.split('<wp:docPr ').length - 1).toBe(1)
      expect(xml.split('FORMTEXT').length).toBe(saved.xml.split('FORMTEXT').length)
    },
  )

  // The break: a paragraph or table kept for its form field kept the deleted picture too, so it was back after the save.
  it.each([
    ['plain text', p(run('Bieter'))],
    ['a paragraph with a form field', p(run('Bieter: ') + formText('Max'))],
    ['a cell with a form field', table(p(run('Ort')), p(run('Bieter: ') + formText('Max')))],
  ])(
    'leaves the file once it was removed again, in %s, and another signature stays',
    async (_place, body) => {
      const first = await open(body)
      pasteAt(first.view, 'Bieter', 'a')
      pasteAt(first.view, 'Bieter', 'b')
      const saved = await first.save()
      const again = await open(saved.bytes)
      const [{ pos }] = picturesIn(again.view)
      again.view.dispatch(again.view.state.tr.delete(pos, pos + 1))
      const { xml } = await again.save()
      expect(xml.split('<wp:docPr ').length - 1).toBe(1)
      expect(xml.split('FORMTEXT').length).toBe(saved.xml.split('FORMTEXT').length)
      expect(xml).toContain('Bieter')
    },
  )

  it('follows the text while the reviewer picks who signs, also through a save', async () => {
    const { editor, view, save } = await open(p(run('Oben')) + p(run('Der Bieter erklärt')))
    holdSpot(view, 'a', { pos: startOf(view, 'Bieter'), x: 0, y: 0, pageLeft: -90, pageRight: 700 })
    view.dispatch(view.state.tr.insertText('Ganz weit ', 1))
    const parsed = await parseDocx((await save()).bytes)
    editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)

    expect(pasteSignature(view, 'a', IMAGE)).toBe(true)
    expect(picturesIn(view)).toMatchObject([{ paragraph: 'Der Bieter erklärt' }])
  })

  it('is selected when it comes at once, and leaves the caret alone once the reviewer went on typing', async () => {
    const { view } = await open(p(run('Oben')) + p(run('Der Bieter erklärt')))
    pasteAt(view, 'Bieter')
    expect(view.state.selection).toBeInstanceOf(NodeSelection)

    holdSpot(view, 'b', { pos: startOf(view, 'Bieter'), x: 0, y: 0, pageLeft: -90, pageRight: 700 })
    view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 3)))
    pasteSignature(view, 'b', IMAGE)
    expect(view.state.selection).toMatchObject({ from: 3, to: 3 })
  })

  it('answers that nothing was put in for a place it does not hold', async () => {
    const { view } = await open(p(run('Oben')))
    expect(pasteSignature(view, 'unknown', IMAGE)).toBe(false)
    expect(picturesIn(view)).toEqual([])
  })
})

describe('a pasted signature while the form text is locked', () => {
  const locked = async () => {
    const opened = await open(p(run('Formtext')) + p(run('Max')), [field('s1', 1, ['accept'])])
    setEditScope('fields')
    pasteAt(opened.view, 'Formtext')
    return opened
  }

  it('goes with Delete, comes back with undo and goes again with redo, outside every field', async () => {
    const { editor, view, post } = await locked()
    // edits closer together than half a second are one undo step
    vi.spyOn(Date, 'now').mockReturnValue(Date.now() + 1000)
    editor.commands.deleteSelection()
    expect(picturesIn(view)).toHaveLength(0)
    editor.commands.undo()
    expect(picturesIn(view)).toHaveLength(1)
    editor.commands.redo()
    expect(picturesIn(view)).toHaveLength(0)
    expect(post).not.toHaveBeenCalled()
  })

  it('takes no form text along: a selection of both is refused', async () => {
    const { view, post } = await locked()
    const { doc } = view.state
    view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, 1, 6)).deleteSelection())
    expect(view.state.doc.textContent).toBe('FormtextMax')
    expect(picturesIn(view)).toHaveLength(1)
    expect(post).toHaveBeenCalledWith({ type: 'vound:editRefused', where: 'outsideFields' })
  })
})

describe("a pasted signature in a field's paragraph", () => {
  const block = { paragraph: 0, scope: 'paragraph' } as const

  it("does not stand for the field's own signature", async () => {
    const { view } = await open(p(run('Max Mustermann')), [field('s1', 0, ['sign', 'unsign'])])
    pasteAt(view, 'Max')
    expect(removeSignaturePictures(view, 's1')).toBe(false)
    expect(insertSignaturePicture(view, { block, name: 'Max Mustermann', ...IMAGE })).toBe(true)
    expect(
      picturesIn(view)
        .map(({ pasted }) => pasted)
        .sort(),
    ).toEqual([false, true])

    expect(removeSignaturePictures(view, 's1')).toBe(true)
    expect(picturesIn(view).map(({ pasted }) => pasted)).toEqual([true])
  })

  it('leaves the blank of an empty form field where typing replaces it', async () => {
    const blank = '\u2002'.repeat(5)
    const { view } = await open(table(p(run('Name')), p(formText(blank))))
    pasteAt(view, blank)
    const [{ pos }] = picturesIn(view)
    expect(formFieldBlankStart(view.state.doc.resolve(pos).parent)).toBe(1)
  })
})

describe('the signature entries of the context menu', () => {
  const menuAt = (view: View, post: (msg: EditorToHost) => void) =>
    signatureEntries(view, { x: 400, y: 340 }, post)

  it('asks the host for a signature and puts it where the menu was opened', async () => {
    const { view, post } = await open(p(run('Der Bieter erklärt')))
    layOut(view, startOf(view, 'Bieter'))
    setSignatureNames({ insert: 'Hier', remove: 'Weg' })
    const [entry, ...rest] = menuAt(view, post)
    expect([entry.label, rest]).toEqual(['Hier', []])
    entry.run()
    const asked = post.mock.calls[0][0]
    expect(asked).toMatchObject({ type: 'vound:signatureWanted', id: expect.any(String) })
    if (asked.type === 'vound:signatureWanted')
      expect(pasteSignature(view, asked.id, IMAGE)).toBe(true)
    expect(picturesIn(view)).toHaveLength(1)
  })

  it('offers none to a reviewer who may not sign', async () => {
    const { view, post } = await open(p(run('Der Bieter erklärt')))
    layOut(view, startOf(view, 'Bieter'))
    setSignatureNames({ insert: null, remove: 'Weg' })
    expect(menuAt(view, post)).toEqual([])
  })

  it("removes the pasted signature under the pointer itself, and a field's own through the host", async () => {
    const { view, post } = await open(p(run('Oben')) + p(run('Max Mustermann')), [
      field('s1', 1, ['unsign']),
    ])
    layOut(view, 1)
    setSignatureNames({ insert: 'Hier', remove: 'Weg' })
    insertSignaturePicture(view, {
      block: { paragraph: 1, scope: 'paragraph' },
      name: 'Max Mustermann',
      ...IMAGE,
    })
    // the picture under the pointer is the one drawn at (400, 340)
    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue(
      new DOMRect(300, 300, 200, 80),
    )
    const [own] = menuAt(view, post)
    expect(own.label).toBe('Weg')
    own.run()
    expect(post).toHaveBeenLastCalledWith({ type: 'vound:fieldAction', id: 's1', action: 'unsign' })
    expect(picturesIn(view)).toHaveLength(1)

    removeSignaturePictures(view, 's1')
    pasteAt(view, 'Oben')
    menuAt(view, post)[0].run()
    expect(picturesIn(view)).toHaveLength(0)
    expect(post).toHaveBeenCalledTimes(1)
  })
})
