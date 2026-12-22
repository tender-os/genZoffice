// @vitest-environment jsdom
import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import JSZip from 'jszip'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { buildDocx, TINY_PNG_BASE64 } from '../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan } from '../../apps/docs/src/renderer/editor/convert'
import { editorExtensions } from '../../apps/docs/src/renderer/editor/extensions'
import { appendStreamedNodes } from '../../apps/docs/src/renderer/file-actions'
import { setContentPhased } from '../../apps/docs/src/renderer/phased-content'
import {
  isPastedSignature,
  isVoundSignature,
} from '../../apps/docs/src/renderer/editor/signature-picture'
import type { EditorToHost, SlotMarker } from '../embed-protocol'
import { editScopePlugin, setEditScope } from '../editScope'
import { heldSpotsPlugin, holdSpot, releaseSpot } from '../heldSpots'
import { markersPlugin, setMarkers } from '../markersPlugin'
import { formFieldBlankStart } from '../placeholderText'
import { insertSignaturePicture } from '../signatureInsert'
import { signatureEntries } from '../signatureMenu'
import { setSignatureNames } from '../signatureNames'
import { pasteSignature, spotAt } from '../signaturePaste'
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
  editor.registerPlugin(heldSpotsPlugin())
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

describe('two signatures over each other', () => {
  it('loses the upper one to the menu, the one the reviewer sees', async () => {
    const { view, post } = await open(p(run('Oben')) + p(run('Unten')))
    setSignatureNames({ insert: 'Hier', remove: 'Weg' })
    pasteAt(view, 'Oben')
    pasteAt(view, 'Unten')
    vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue(
      new DOMRect(300, 300, 200, 80),
    )
    signatureEntries(view, { x: 400, y: 340 }, post)[0].run()
    expect(picturesIn(view)).toMatchObject([{ paragraph: 'Oben' }])
  })
})

describe('the place held for a signature', () => {
  const LINES = p(run('Oben')) + p(run('Der Bieter erklärt')) + p(run('Unten'))
  const hold = (view: View, text: string) =>
    holdSpot(view, 'a', { pos: startOf(view, text), x: 0, y: 0, pageLeft: -90, pageRight: 700 })
  const lines = (view: View) => view.state.doc.childCount

  it.each<[string, (view: View) => void]>([
    [
      'deleted',
      (view) => {
        const start = startOf(view, 'Bieter')
        view.dispatch(view.state.tr.delete(start - 1, start + 'Der Bieter erklärt'.length + 1))
      },
    ],
    [
      'joined to the one above',
      (view) => {
        const start = startOf(view, 'Bieter')
        view.dispatch(view.state.tr.join(start - 1))
      },
    ],
    [
      'typed over with its neighbours',
      (view) => view.dispatch(view.state.tr.insertText('x', 1, startOf(view, 'Unten') + 2)),
    ],
  ])(
    'is gone once its line is %s: nothing is put in, and the host hears so',
    async (_how, edit) => {
      const { view } = await open(LINES)
      hold(view, 'Bieter')
      edit(view)
      const before = lines(view)
      expect(pasteSignature(view, 'a', IMAGE)).toBe(false)
      expect(lines(view)).toBe(before)
      expect(picturesIn(view)).toEqual([])
    },
  )

  it('does not stop the next revision from opening once its line is gone', async () => {
    const { editor, view } = await open(LINES)
    hold(view, 'Bieter')
    const start = startOf(view, 'Bieter')
    view.dispatch(view.state.tr.delete(start - 1, start + 'Der Bieter erklärt'.length + 1))
    const next = await parseDocx(await buildDocx({ bodyXml: p(run('Neue Fassung')) }))
    editor.commands.setContent(blocksToPmDoc(next.blocks) as never)
    expect(view.state.doc.textContent).toBe('Neue Fassung')
  })

  it("stays when the line's text is replaced or its format changes", async () => {
    const { view } = await open(LINES)
    hold(view, 'Bieter')
    const start = startOf(view, 'Bieter')
    view.dispatch(view.state.tr.insertText('Der Kunde', start, start + 'Der Bieter'.length))
    const { attrs } = view.state.doc.resolve(start).parent
    view.dispatch(view.state.tr.setNodeMarkup(start - 1, undefined, { ...attrs, align: 'center' }))
    expect(pasteSignature(view, 'a', IMAGE)).toBe(true)
    expect(picturesIn(view)).toMatchObject([{ pos: start, paragraph: 'Der Kunde erklärt' }])
  })

  it('stays at the start of its line when text is typed there', async () => {
    const { view } = await open(LINES)
    hold(view, 'Bieter')
    const start = startOf(view, 'Bieter')
    view.dispatch(view.state.tr.insertText('Hiermit: ', start))
    pasteSignature(view, 'a', IMAGE)
    expect(picturesIn(view)).toMatchObject([{ pos: start }])
  })

  // The break: the first part of a long document replaces the open one before the rest follows, so a place further
  // down found no paragraph and was dropped.
  it('waits for the rest of a long document that opens in parts, whatever is typed meanwhile', async () => {
    const long = Array.from({ length: 300 }, (_, index) => p(run(`Zeile ${index}.`))).join('')
    const { editor, view } = await open(long)
    hold(view, 'Zeile 280.')
    const { blocks } = await parseDocx(await buildDocx({ bodyXml: long }))
    const parts: Array<() => void> = []
    setContentPhased(
      {
        setContent: (doc) => editor.commands.setContent(doc as never),
        appendNodes: (nodes) => appendStreamedNodes(editor, nodes),
        isDestroyed: () => false,
        resetHistory: () => {},
        setLoading: () => {},
        getDirty: () => false,
        setDirty: () => {},
      },
      blocksToPmDoc(blocks),
      (part) => parts.push(part),
    )
    expect(pasteSignature(view, 'unknown', IMAGE)).toBe(false)
    view.dispatch(view.state.tr.split(3))
    while (parts.length > 0) parts.shift()?.()
    expect(pasteSignature(view, 'a', IMAGE)).toBe(true)
    expect(picturesIn(view)).toMatchObject([{ paragraph: 'Zeile 280.' }])
  })

  it('is let go when the host calls the signature off', async () => {
    const { view } = await open(LINES)
    hold(view, 'Bieter')
    releaseSpot(view, 'a')
    expect(pasteSignature(view, 'a', IMAGE)).toBe(false)
  })
})

describe('the paragraph a signature is anchored to', () => {
  /** lays the lines out on two pages: each at its `top`, the page ending at y = 500, in a gap from 480 to 560 */
  function onTwoPages(view: View, tops: number[], hit: number) {
    const starts: number[] = []
    view.state.doc.forEach((node, pos) => {
      if (node.isTextblock) starts.push(pos + 1)
    })
    vi.spyOn(view, 'posAtCoords').mockReturnValue({ pos: hit, inside: -1 })
    vi.spyOn(view, 'coordsAtPos').mockImplementation((pos) => {
      const line = starts.findLastIndex((start) => start <= pos)
      return { left: 100, right: 100, top: tops[line], bottom: tops[line] + 16 }
    })
    const gap = document.createElement('div')
    gap.className = 'page-gap'
    gap.style.setProperty('--gap-mb', '20px')
    gap.getBoundingClientRect = () => new DOMRect(0, 480, 700, 80)
    vi.spyOn(view.dom, 'querySelectorAll').mockReturnValue([gap] as never)
    return starts
  }

  it('is the one on the page of the click, also when the nearest one below is on the next page', async () => {
    const { view } = await open(p(run('Seite eins')) + p(run('Seite zwei')))
    const [first, second] = onTwoPages(view, [300, 600], startOf(view, 'zwei'))
    expect(spotAt(view, 400, 490)).toMatchObject({ pos: first, y: 190 })
    expect(spotAt(view, 400, 540)).toMatchObject({ pos: second, y: -60 })
  })

  // The break: the empty space beside a row that starts or ends further in than the table is a cell only in the
  // editor. A signature anchored in it was gone after the save.
  it('is in a cell of the file for a click beside a row that is shorter than its table', async () => {
    const cell = (text: string) =>
      `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(run(text))}</w:tc>`
    const { view } = await open(
      '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
        `<w:tr>${cell('Name')}${cell('Ort')}${cell('Datum')}</w:tr>` +
        `<w:tr><w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/></w:trPr>${cell('Lena')}</w:tr></w:tbl>` +
        p(run('Ende')),
    )
    const fillers: number[] = []
    view.state.doc.descendants((node, pos) => {
      if (node.attrs.gridGap) fillers.push(pos + 2)
    })
    expect(fillers).toHaveLength(2)
    const anchors = fillers.map((pos) => {
      layOut(view, pos)
      return spotAt(view, 400, 310)?.pos
    })
    expect(anchors).toEqual([startOf(view, 'Lena'), startOf(view, 'Lena')])
  })

  // The break: a signature in the blank part of a high cell was anchored to the next cell or below the table. Word's
  // rows are not as high as the editor's, so there it was drawn away from its cell. In a cell that is centred or at
  // the bottom Word moves the text up to make room for the picture, and the picture with it.
  it.each([
    ['the clicked cell', '', 'Name'],
    ['the next cell when Word would move the text of the clicked one', 'bottom', 'Stempel'],
  ])('is in %s for a click below its text', async (_, vAlign, expected) => {
    const cell = (text: string, tcPr = '') =>
      `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${tcPr}</w:tcPr>${p(run(text))}</w:tc>`
    const { view } = await open(
      '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
        `<w:tr>${cell('Name', vAlign && `<w:vAlign w:val="${vAlign}"/>`)}${cell('Stempel')}</w:tr></w:tbl>`,
    )
    layOut(view, startOf(view, 'Name') + 'Name'.length + 1)
    expect(spotAt(view, 400, 310)?.pos).toBe(startOf(view, expected))
  })
})
