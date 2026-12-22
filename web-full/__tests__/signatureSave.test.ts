// @vitest-environment jsdom
// What a save makes of VOUND's signature pictures: the file holds the ones the editor shows, each in the paragraph
// the reviewer sees it in, and the ones the editor does not show stay as the file had them.
import { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import { afterEach, describe, expect, it } from 'vitest'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { buildDocx, TINY_PNG_BASE64 } from '../../packages/docx-engine/tests/helpers/build-docx'
import { signatureDrawingXml } from '../../packages/docx-engine/tests/helpers/signature-drawing'
import { blocksToPmDoc, pmDocToSavePlan } from '../../apps/docs/src/renderer/editor/convert'
import { editorExtensions } from '../../apps/docs/src/renderer/editor/extensions'
import { rewriteKeepingHistory } from '../../apps/docs/src/renderer/editor/rewrite-keeping-history'
import { isVoundSignature } from '../../apps/docs/src/renderer/editor/signature-picture'
import { heldSpotsPlugin, holdSpot } from '../heldSpots'
import { pasteSignature } from '../signaturePaste'

const PNG = Uint8Array.from(atob(TINY_PNG_BASE64), (char) => char.charCodeAt(0)).buffer
const IMAGE = { png: PNG, widthEmu: 1905000, heightEmu: 476250 }

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (inner: string) => `<w:p>${inner}</w:p>`
const TAB = '<w:r><w:tab/></w:r>'
const BREAK = '<w:r><w:br/></w:r>'
const HYPHEN = '<w:r><w:noBreakHyphen/></w:r>'
const formText = (result: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Text1"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput/></w:ffData></w:fldChar></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  `${run(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
const cell = (inner: string, properties = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${properties}</w:tcPr>${inner}</w:tc>`
const table = (...rows: string[]) =>
  '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  `${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>`
/** a signature the file already holds, with a drawing id of its own; `rId10` is the test document's picture */
const signature = (id: number) =>
  `<w:r>${signatureDrawingXml().replaceAll('id="7"', `id="${id}"`)}</w:r>`

const textBox = (inner: string) =>
  '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>' +
  '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1905000" cy="952500"/><wp:wrapNone/><wp:docPr id="99" name="Textfeld"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
  `<wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>`

const noRects: DOMRect[] = []
// jsdom has no layout for the scroll into view that undoing asks for
Range.prototype.getClientRects = () => noRects as unknown as DOMRectList
Range.prototype.getBoundingClientRect = () => new DOMRect()

const editors: Editor[] = []
afterEach(() => editors.splice(0).forEach((editor) => editor.destroy()))

type Parsed = Awaited<ReturnType<typeof parseDocx>>

async function save(editor: Editor, parsed: Parsed) {
  const plan = pmDocToSavePlan(editor.getJSON() as never, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks, { newPictures: plan.newPictures })
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('word/document.xml')!.async('string')
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
  return { bytes, xml, rels, zip }
}
type Saved = Awaited<ReturnType<typeof save>>

async function open(body: string | Uint8Array) {
  const bytes =
    typeof body === 'string' ? await buildDocx({ bodyXml: body, withImage: true }) : body
  const parsed = await parseDocx(bytes)
  const element = document.createElement('div')
  document.body.append(element)
  const editor = new Editor({ element, extensions: editorExtensions })
  editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
  editor.registerPlugin(heldSpotsPlugin())
  editors.push(editor)
  return { editor, view: editor.view, parsed, save: () => save(editor, parsed) }
}

type View = Editor['view']
/** the start of the nth paragraph of the editor whose text is `text` */
const paragraphStart = (view: View, text: string, nth = 0) => {
  const starts: number[] = []
  view.state.doc.descendants((node, pos) => {
    if (node.isTextblock && node.textContent === text) starts.push(pos + 1)
  })
  return starts[nth]
}
const pasteAt = (view: View, pos: number, id = 'a') => {
  holdSpot(view, id, { pos, x: 300, y: 40, pageLeft: -90, pageRight: 700 })
  return pasteSignature(view, id, IMAGE)
}
const signaturesIn = (view: View) => {
  const found: number[] = []
  view.state.doc.descendants((node, pos) => {
    if (isVoundSignature(node)) found.push(pos)
  })
  return found
}
/** a signature in the editor by its table row and cell, or its paragraph's text outside a table */
const placesIn = (view: View) =>
  signaturesIn(view).map((pos) => {
    const $pos = view.state.doc.resolve(pos)
    for (let depth = 1; depth <= $pos.depth; depth++)
      if ($pos.node(depth).type.name === 'docTable')
        return `row ${$pos.index(depth)} cell ${$pos.index(depth + 1)}`
    return $pos.parent.textContent
  })

/** every signature drawing of the file, each with a picture the file really holds */
async function signaturesInFile({ xml, rels, zip }: Saved) {
  const drawings = [...xml.matchAll(/<wp:docPr\b[^>]*\bid="([^"]+)"[^>]*\bname="VoundSignature"/g)]
  const ids = drawings.map((match) => match[1])
  const embeds = [...xml.matchAll(/<a:blip\b[^>]*\br:embed="([^"]+)"/g)].map((match) => match[1])
  for (const embed of embeds) {
    const target = new RegExp(
      `Id="${embed}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${embed}"`,
    )
      .exec(rels)
      ?.slice(1)
      .find(Boolean)
    expect(target, `relationship ${embed}`).toBeDefined()
    expect(zip.file(`word/${target}`), `picture of ${embed}`).not.toBeNull()
  }
  expect(new Set(ids).size, 'drawing ids are unique').toBe(ids.length)
  return ids.length
}

describe('a save keeps the signatures the editor does not show', () => {
  it.each([
    [
      'in a table nested in a cell',
      table(
        cell(
          p(run('Außen')) + table(cell(p(signature(8) + run('Max'))) + cell(p(run('x')))) + p(''),
        ) + cell(p(run('Ort'))),
      ),
    ],
    [
      'in a cell merged into the one above',
      table(
        cell(p(run('Bieter')), '<w:vMerge w:val="restart"/>') + cell(p(run('Name'))),
        cell(p(signature(8)), '<w:vMerge/>') + cell(p(run('Ort'))),
      ),
    ],
  ])('%s, when a signature is pasted elsewhere in the table', async (_place, body) => {
    const doc = await open(body + p(run('Ende')))
    pasteAt(doc.view, paragraphStart(doc.view, 'Ort'))
    expect(await signaturesInFile(await doc.save())).toBe(2)
  })
})

describe('a pasted signature is saved in the paragraph it was pasted in', () => {
  it.each([
    [
      'beside a merged cell whose hidden paragraph is empty too',
      table(
        cell(p(run('Bieter')), '<w:vMerge w:val="restart"/>') + cell(p(run('Name'))),
        cell(p(''), '<w:vMerge/>') + cell(p('')),
      ),
      { text: '', nth: 0, place: 'row 1 cell 0' },
    ],
    [
      'after a nested table with empty cells',
      table(cell(table(cell(p('')) + cell(p(''))) + p(run('x'))) + cell(p(''))),
      { text: '', nth: 0, place: 'row 0 cell 1' },
    ],
    [
      'below a merged cell, between rows of empty cells',
      table(
        cell(p(''), '<w:vMerge w:val="restart"/>') + cell(p('')),
        cell(p(''), '<w:vMerge/>') + cell(p('')),
        cell(p('')) + cell(p('')),
      ),
      { text: '', nth: 3, place: 'row 2 cell 0' },
    ],
  ])('%s', async (_case, body, { text, nth, place }) => {
    const doc = await open(body + p(run('Ende')))
    pasteAt(doc.view, paragraphStart(doc.view, text, nth))
    expect(placesIn(doc.view)).toEqual([place])
    const saved = await doc.save()
    expect(await signaturesInFile(saved)).toBe(1)
    expect(placesIn((await open(saved.bytes)).view)).toEqual([place])
  })

  // The cell text patch adds the paragraph Enter made, so paragraphs counted in the original file have moved.
  it('also when Enter made a new paragraph in an earlier cell before the save', async () => {
    const doc = await open(
      table(cell(p(run('Straße'))) + cell(p(formText('Weg'))), cell(p('')) + cell(p(''))) +
        p(run('Ende')),
    )
    const start = paragraphStart(doc.view, 'Straße')
    doc.view.dispatch(doc.view.state.tr.split(start + 'Straße'.length))
    pasteAt(doc.view, paragraphStart(doc.view, '', 2))
    const [place] = placesIn(doc.view)
    const saved = await doc.save()
    expect(saved.xml).toContain('FORMTEXT')
    expect(await signaturesInFile(saved)).toBe(1)
    expect(placesIn((await open(saved.bytes)).view)).toEqual([place])
  })

  it.each([
    [
      'a non-breaking hyphen in a cell',
      table(cell(p(run('Ort'))) + cell(p(run('Bieter') + HYPHEN + run('in')))),
      'Bieter\u2011in',
    ],
    [
      'a non-breaking hyphen beside a form field',
      p(run('E') + HYPHEN + run('Mail: ') + formText('a')),
      'E\u2011Mail: a',
    ],
  ])('with %s', async (_case, body, text) => {
    const doc = await open(body + p(run('Ende')))
    pasteAt(doc.view, paragraphStart(doc.view, text))
    const saved = await doc.save()
    expect(await signaturesInFile(saved)).toBe(1)
    expect(saved.xml.split('w:noBreakHyphen').length).toBe(2)
  })

  // Word measures the picture from the character it stands at: after a tab it would be drawn a tab further right.
  it.each([
    [
      'a tab in a cell',
      table(cell(p(run('Ort'))) + cell(p(TAB + run('Bieter')))),
      '\tBieter',
      '<w:tab/>',
    ],
    [
      'a line break in a cell',
      table(cell(p(run('Ort'))) + cell(p(BREAK + run('Bieter')))),
      'Bieter',
      '<w:br/>',
    ],
    [
      'a tab before a form field',
      p(TAB + run('Name: ') + formText('Max')),
      '\tName: Max',
      '<w:tab/>',
    ],
  ])('in front of %s it was pasted before', async (_case, body, text, element) => {
    const doc = await open(body + p(run('Ende')))
    pasteAt(doc.view, paragraphStart(doc.view, text))
    const { xml } = await doc.save()
    expect(xml.indexOf('name="VoundSignature"')).toBeGreaterThan(-1)
    expect(xml.indexOf('name="VoundSignature"')).toBeLessThan(xml.indexOf(element))
  })

  // Moving and deleting find a drawing by its id, so a second save must not hand out an id of the first.
  it('in every save in a row, each with an id of its own', async () => {
    const first = await open(table(cell(p(run('Ort'))) + cell(p(run('Bieter')))) + p(run('Ende')))
    pasteAt(first.view, paragraphStart(first.view, 'Bieter'))
    const second = await open((await first.save()).bytes)
    pasteAt(second.view, paragraphStart(second.view, 'Bieter'))
    pasteAt(second.view, paragraphStart(second.view, 'Ende'), 'b')
    const saved = await second.save()
    expect(await signaturesInFile(saved)).toBe(3)

    const third = await open(saved.bytes)
    const [first1] = signaturesIn(third.view)
    third.view.dispatch(third.view.state.tr.delete(first1, first1 + 1))
    expect(await signaturesInFile(await third.save())).toBe(2)
  })
})

// The break: the save wrote the whole line anew, which turned a line feed in the buyer's text into a space (10x lists
// that as a changed wording) and dropped a content control (10x refuses that save).
describe('a line that differs from the file only by a signature', () => {
  const control = (inner: string) =>
    `<w:sdt><w:sdtPr><w:alias w:val="Bieter"/><w:tag w:val="bieter"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
  it.each([
    ['a line feed in its text', p(run('Umsatz mindestens 1 Mio. betragen\n'))],
    ['a content control in its text', p(run('Bieter: ') + control(run('Lena')) + run(' Ende'))],
    ['a content control around it', control(p(run('Bieter: Lena')))],
    [
      'a bookmark and a tab',
      p(`<w:bookmarkStart w:id="4" w:name="ort"/>${run('Ort:')}${TAB}<w:bookmarkEnd w:id="4"/>`),
    ],
  ])('keeps its own XML, with %s', async (_case, line) => {
    const source = await buildDocx({ bodyXml: line + p(run('Fuss')), withImage: true })
    const xmlOf = async (bytes: Uint8Array) =>
      (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
    const doc = await open(source)
    pasteAt(doc.view, 1)
    const saved = await doc.save()
    expect(await signaturesInFile(saved)).toBe(1)
    const signatureRun =
      /<w:r>(?:<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?<w:drawing>.*?<\/w:drawing><\/w:r>/s
    expect(saved.xml.replace(signatureRun, '')).toBe(await xmlOf(source))

    const again = await open(saved.bytes)
    expect(signaturesIn(again.view)).toHaveLength(1)
    const [pos] = signaturesIn(again.view)
    again.view.dispatch(again.view.state.tr.delete(pos, pos + 1))
    expect((await again.save()).xml).toBe(await xmlOf(source))
  })
})

// The break: the signature decided what kind of block its line opened as. One with an empty form field became a plain
// picture and one with a drawn rule a text box, so their text could not be edited and the signature not be moved.
describe('a line that holds a signature', () => {
  const rule =
    '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>3652520</wp:posOffset></wp:positionV><wp:extent cx="359410" cy="0"/><wp:wrapNone/><wp:docPr id="98" name="Falzmarke"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="359410" cy="0"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="3810"/></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r>'
  it.each([
    ['an empty form field', p(formText('     ')), '     '],
    ['nothing else', p(''), ''],
    ['a drawn rule beside its text', p(rule + run('Aufkleber')), 'Aufkleber'],
  ])('opens again as the line it was, with %s', async (_case, line, text) => {
    const doc = await open(p(run('Name')) + line + p(run('Ende')))
    pasteAt(doc.view, paragraphStart(doc.view, text))
    const saved = await doc.save()

    const again = await open(saved.bytes)
    expect(placesIn(again.view)).toEqual([text])
    expect((await again.save()).xml).toBe(saved.xml)

    const [pos] = signaturesIn(again.view)
    again.view.dispatch(again.view.state.tr.delete(pos, pos + 1))
    const without = await again.save()
    expect(await signaturesInFile(without)).toBe(0)
    expect(without.xml.split('FORMTEXT').length).toBe(saved.xml.split('FORMTEXT').length)
  })
})

describe('a signature inside a text box', () => {
  const box = textBox(p(signature(8) + run('Max Mustermann')))
  it.each([
    ['in the body', p(box)],
    ['in a table cell', table(cell(p(box + run('Zelle'))) + cell(p(run('Ort'))))],
    ['beside a form field', p(run('Name: ') + formText('Max') + box)],
  ])('stays in its box, and the box as it was, %s', async (_place, body) => {
    const doc = await open(body + p(run('Ende')))
    expect(signaturesIn(doc.view)).toEqual([])
    pasteAt(doc.view, paragraphStart(doc.view, 'Ende'))
    expect((await doc.save()).xml).toContain(box)
  })
})

describe('a signature brought back with undo after it was deleted and saved', () => {
  const deletedAndSaved = async (body: string) => {
    const doc = await open(body)
    const [pos] = signaturesIn(doc.view)
    // later than the opening, so that undo takes only the deletion back
    doc.view.dispatch(doc.view.state.tr.setTime(Date.now() + 5000).delete(pos, pos + 1))
    const saved = await doc.save()
    const parsed = await parseDocx(saved.bytes)
    const tr = doc.view.state.tr
    const next = doc.editor.schema.nodeFromJSON(blocksToPmDoc(parsed.blocks))
    expect(rewriteKeepingHistory(tr, next)).toBe(true)
    if (tr.docChanged) doc.view.dispatch(tr.setMeta('addToHistory', false))
    return { ...doc, saved, parsed }
  }

  it.each([
    ['plain text', p(signature(8) + run('Bieter')), 0],
    ['a paragraph with a form field', p(signature(8) + run('Bieter: ') + formText('Max')), 0],
    ['a cell', table(cell(p(run('Ort'))) + cell(p(signature(8) + run('Bieter')))), 0],
    [
      'a cell whose picture another signature uses too',
      table(cell(p(run('Ort'))) + cell(p(signature(8) + run('Bieter')))) +
        p(signature(9) + run('Zweite')),
      1,
    ],
  ])('is in the file again, in %s', async (_place, body, others) => {
    const { editor, saved, parsed } = await deletedAndSaved(body + p(run('Ende')))
    expect(await signaturesInFile(saved)).toBe(others)
    editor.commands.undo()
    expect(await signaturesInFile(await save(editor, parsed))).toBe(others + 1)
  })
})
