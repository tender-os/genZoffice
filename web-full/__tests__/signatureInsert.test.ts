// @vitest-environment jsdom
import { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import { afterEach, describe, expect, it } from 'vitest'
import { parseDocx, saveDocx, type ParsedDocFull } from '@genoffice/docx-engine'
import { buildDocx, TINY_PNG_BASE64 } from '../../packages/docx-engine/tests/helpers/build-docx'
import { signatureDrawingXml } from '../../packages/docx-engine/tests/helpers/signature-drawing'
import { blocksToPmDoc, pmDocToSavePlan } from '../../apps/docs/src/renderer/editor/convert'
import { editorExtensions } from '../../apps/docs/src/renderer/editor/extensions'
import type { BlockRef } from '../embed-protocol'
import { placeSignature } from '../../apps/docs/src/renderer/editor/signature-picture'
import { applyFieldValue } from '../fieldWrite'
import { insertSignaturePicture } from '../signatureInsert'

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const formText = (result: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Text1"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput/></w:ffData></w:fldChar></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  `${result}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
const control = (inner: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
const cell = (inner: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
const table = (left: string, right: string) =>
  `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(left)}${cell(right)}</w:tr></w:tbl>`
// a checkbox content control as Word writes it: its glyph is text of its own
const checkbox =
  '<w:sdt><w:sdtPr><w:id w:val="6"/><w14:checkbox xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:checked w14:val="1"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr>' +
  '<w:sdtContent><w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic"/></w:rPr><w:t>☒</w:t></w:r></w:sdtContent></w:sdt>'
// a floating text box as Word writes it: its paragraph twice, for the drawing and for the VML fallback
const textBoxContent = (text: string) => `<w:txbxContent><w:p>${run(text)}</w:p></w:txbxContent>`
const textBox = (text: string) =>
  '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251660288" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1800000" cy="400000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="3" name="Textfeld 3"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
  `<wps:txbx>${textBoxContent(text)}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>` +
  `<mc:Fallback><w:pict><v:shape style="position:absolute;width:141.75pt;height:31.5pt"><v:textbox>${textBoxContent(text)}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`
const TEXT_BOX_NAMESPACES =
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" mc:Ignorable=""'

const PNG = Uint8Array.from(atob(TINY_PNG_BASE64), (char) => char.charCodeAt(0)).buffer
const SIZE = { widthEmu: 1800000, heightEmu: 450000 }

const editors: Editor[] = []
afterEach(() => editors.splice(0).forEach((editor) => editor.destroy()))

async function open(bytes: Uint8Array) {
  const parsed = await parseDocx(bytes)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
  })
  editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
  editors.push(editor)
  return { parsed, editor }
}

async function save(parsed: ParsedDocFull, editor: Editor) {
  const plan = pmDocToSavePlan(editor.getJSON() as never, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks, { newPictures: plan.newPictures })
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('word/document.xml')!.async('string')
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
  return { bytes, xml, rels, zip }
}

const signatureRuns = (xml: string) =>
  xml.match(/<w:r>(?:(?!<\/w:r>)[\s\S])*?name="VoundSignature"[\s\S]*?<\/w:r>/g) ?? []
const embedOf = (xml: string) =>
  /<a:blip\b[^>]*\br:embed="([^"]+)"/.exec(signatureRuns(xml)[0] ?? '')?.[1]

const docx = (body: string) => buildDocx({ bodyXml: body, docRootExtraAttrs: TEXT_BOX_NAMESPACES })

async function signedOnce(body: string, block: BlockRef, name: string) {
  const { parsed, editor } = await open(await docx(body))
  expect(insertSignaturePicture(editor.view, { block, name, png: PNG, ...SIZE })).toBe(true)
  return save(parsed, editor)
}

describe('a signature picture the editor places itself', () => {
  it.each([
    [
      'a line with its label',
      `<w:p>${run('Unterschrift: ')}${run('Max Mustermann')}</w:p>`,
      'paragraph',
      `${run('Unterschrift: ')}PICTURE${run('Max Mustermann')}`,
    ],
    [
      'a legacy text field',
      `<w:p>${run('Name: ')}${formText(run('Max Mustermann'))}</w:p>`,
      'paragraph',
      `${run('Name: ')}PICTURE${formText(run('Max Mustermann'))}`,
    ],
    [
      'a content control',
      `<w:p>${run('Name: ')}${control(run('Max Mustermann'))}</w:p>`,
      'paragraph',
      `${run('Name: ')}PICTURE${control(run('Max Mustermann'))}`,
    ],
    [
      'a table cell',
      table(`<w:p>${run('Unterschrift Bieter')}</w:p>`, `<w:p>${run('Max Mustermann')}</w:p>`),
      'cell',
      `<w:p>PICTURE${run('Max Mustermann')}</w:p>`,
    ],
    [
      'a legacy text field in a table cell',
      table(
        `<w:p>${run('Unterschrift Bieter')}</w:p>`,
        `<w:p>${formText(run('Max Mustermann'))}</w:p>`,
      ),
      'cell',
      `<w:p>PICTURE${formText(run('Max Mustermann'))}</w:p>`,
    ],
    [
      'a run that holds the label and a tab, beside a legacy text field',
      `<w:p><w:r><w:t>Unterschrift:</w:t><w:tab/><w:t xml:space="preserve">Max Mustermann</w:t></w:r>${run(', Ort: ')}${formText(run('Berlin'))}</w:p>`,
      'paragraph',
      `<w:r><w:t>Unterschrift:</w:t><w:tab/></w:r>PICTURE${run('Max Mustermann')}`,
    ],
    [
      'a table cell whose run holds a tab before the name',
      table(
        `<w:p>${run('Unterschrift Bieter')}</w:p>`,
        `<w:p><w:r><w:tab/><w:t xml:space="preserve">Max Mustermann</w:t></w:r></w:p>`,
      ),
      'cell',
      `<w:p><w:r><w:tab/></w:r>PICTURE${run('Max Mustermann')}</w:p>`,
    ],
    [
      'a paragraph behind a checkbox',
      `<w:p>${checkbox}${run(' Name: ')}${run('Max Mustermann')}</w:p>`,
      'paragraph',
      `${run(' Name: ')}PICTURE${run('Max Mustermann')}`,
    ],
    [
      'a table cell behind a checkbox',
      table(
        `<w:p>${run('Unterschrift Bieter')}</w:p>`,
        `<w:p>${checkbox}${run(' Ich bestätige: Max Mustermann')}</w:p>`,
      ),
      'cell',
      `${checkbox}${run(' Ich bestätige: ')}PICTURE${run('Max Mustermann')}`,
    ],
    [
      'a table cell that holds a text box',
      table(
        `<w:p>${run('Unterschrift Bieter')}</w:p>`,
        `<w:p>${textBox('Stempel')}${run('Max Mustermann')}</w:p>`,
      ),
      'cell',
      // the box floats too, so the picture stands on the name in front of it as well
      `<w:p>PICTURE${textBox('Stempel')}${run('Max Mustermann')}</w:p>`,
    ],
  ] as const)(
    'reaches the file in front of the name in %s, and the rest stays as it was',
    async (_, body, scope, expected) => {
      const paragraph = scope === 'cell' ? 1 : 0
      const { xml, rels, zip } = await signedOnce(body, { paragraph, scope }, 'Max Mustermann')

      const [picture, ...others] = signatureRuns(xml)
      expect(others).toEqual([])
      expect(xml).toContain(expected.replace('PICTURE', picture))
      // under the names 10x's Word fill gives the picture, which a fields-only save may add there
      expect(embedOf(xml)).toBe('rIdVoundSignature')
      expect(rels).toContain(
        'Id="rIdVoundSignature" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/vound-signature.png"',
      )
      expect(zip.file('word/media/vound-signature.png')).not.toBeNull()
    },
  )

  it.each([
    [
      'an empty table cell',
      table(`<w:p>${run('Unterschrift Bieter')}</w:p>`, '<w:p/>'),
      'cell',
      '<w:p>PICTURE',
    ],
    [
      'an empty legacy text field',
      `<w:p>${formText('')}</w:p>`,
      'paragraph',
      '<w:p>PICTURE<w:r><w:fldChar w:fldCharType="begin">',
    ],
    [
      'an empty legacy text field in a table cell',
      table(`<w:p>${formText(run('Bieter'))}</w:p>`, `<w:p>${formText('')}</w:p>`),
      'cell',
      '<w:p>PICTURE<w:r><w:fldChar w:fldCharType="begin">',
    ],
  ] as const)(
    'reaches the file with the signer line written into %s first, in one save',
    async (_, body, scope, expected) => {
      const paragraph = scope === 'cell' ? 1 : 0
      const { parsed, editor } = await open(await docx(body))
      const block: BlockRef = { paragraph, scope }
      const line = 'Max Mustermann, Geschäftsführer'
      // as the host writes a field that fills its block (useEditorFieldWrites, replacesOf)
      const write = body.includes('FORMTEXT')
        ? { previous: '', replaces: 'wholeField' as const }
        : { previous: '' }
      expect(applyFieldValue(editor.view, { block, ...write, value: line }).ok).toBe(true)
      expect(insertSignaturePicture(editor.view, { block, name: line, png: PNG, ...SIZE })).toBe(
        true,
      )

      const { xml } = await save(parsed, editor)
      const [picture, ...others] = signatureRuns(xml)
      expect(others).toEqual([])
      expect(xml).toContain(expected.replace('PICTURE', picture))
      expect(xml).toContain(line)
      expect(xml.split('FORMTEXT').length - 1).toBe(body.split('FORMTEXT').length - 1)
    },
  )

  it('is saved where the reviewer moved it before the save', async () => {
    const { parsed, editor } = await open(
      await buildDocx({ bodyXml: `<w:p>${run('Name: ')}${formText(run('Max Mustermann'))}</w:p>` }),
    )
    insertSignaturePicture(editor.view, {
      block: { paragraph: 0, scope: 'paragraph' },
      name: 'Max Mustermann',
      png: PNG,
      ...SIZE,
    })
    let at = -1
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === 'docInlineImage') at = pos
    })
    editor.view.dispatch(
      placeSignature(editor.state.tr, at, {
        offsetXEmu: 95250,
        offsetYEmu: -190500,
        widthPx: 151.18,
        heightPx: 37.8,
      }),
    )

    const { xml } = await save(parsed, editor)
    const [picture] = signatureRuns(xml)
    expect(picture).toContain(
      '<wp:positionH relativeFrom="character"><wp:posOffset>95250</wp:posOffset></wp:positionH>',
    )
    expect(picture).toContain(
      '<wp:positionV relativeFrom="line"><wp:posOffset>-190500</wp:posOffset></wp:positionV>',
    )
    expect(picture).toMatch(/<wp:extent cx="14399\d\d" cy="3600\d\d"\/>/)
  })

  it('stands in front of a legacy text field whose result holds the name after other text, in the editor as in the file', async () => {
    const result = formText(run('Berlin, 01.01.2026, Max Mustermann'))
    const { parsed, editor } = await open(
      await docx(`<w:p>${run('Ort, Datum, Name: ')}${result}</w:p>`),
    )
    const textBeforePicture = (e: Editor) => {
      let before = ''
      e.state.doc.descendants((node, pos) => {
        if (node.type.name === 'docInlineImage') before = e.state.doc.textBetween(0, pos)
      })
      return before
    }
    insertSignaturePicture(editor.view, {
      block: { paragraph: 0, scope: 'paragraph' },
      name: 'Max Mustermann',
      png: PNG,
      ...SIZE,
    })

    const { bytes, xml } = await save(parsed, editor)
    const [picture, ...others] = signatureRuns(xml)
    expect(others).toEqual([])
    expect(xml).toContain(`${run('Ort, Datum, Name: ')}${picture}${result}`)
    expect(textBeforePicture(editor)).toBe('Ort, Datum, Name: ')
    expect(textBeforePicture((await open(bytes)).editor)).toBe('Ort, Datum, Name: ')
  })

  it('is drawn as the fill draws it: above the name, at the size the host asked for', async () => {
    const { xml } = await signedOnce(
      `<w:p>${run('Max Mustermann')}</w:p>`,
      { paragraph: 0, scope: 'paragraph' },
      'Max Mustermann',
    )

    const drawing = /<w:drawing>[\s\S]*<\/w:drawing>/.exec(signatureRuns(xml)[0])![0]
    const docPrId = /<wp:docPr id="(\d+)"/.exec(drawing)![1]
    const shape = (xmlOf: string) =>
      xmlOf
        .replace(/ xmlns:\w+="[^"]+"/g, '')
        .replace(/ id="\d+"/g, '')
        .replace(/r:embed="[^"]+"/, '')
    expect(shape(drawing)).toBe(
      shape(
        signatureDrawingXml({ offsetYEmu: -SIZE.heightEmu, cx: SIZE.widthEmu, cy: SIZE.heightEmu }),
      ),
    )
    expect(drawing).toContain(`<pic:cNvPr id="${docPrId}"`)
  })

  it('is saved once: the next save of the reopened file keeps the one picture', async () => {
    const first = await signedOnce(
      `<w:p>${run('Name: ')}${formText(run('Max Mustermann'))}</w:p>`,
      { paragraph: 0, scope: 'paragraph' },
      'Max Mustermann',
    )
    const { parsed, editor } = await open(first.bytes)
    editor.view.dispatch(editor.state.tr.insertText('!', editor.state.doc.content.size - 1))

    const second = await save(parsed, editor)
    expect(signatureRuns(second.xml)).toHaveLength(1)
    expect(second.xml.split('FORMTEXT').length - 1).toBe(1)
  })

  it('is drawn and dragged like the picture the fill placed: the same node as the saved file opens with', async () => {
    const { editor, xml } = await (async () => {
      const opened = await open(await buildDocx({ bodyXml: `<w:p>${run('Max Mustermann')}</w:p>` }))
      insertSignaturePicture(opened.editor.view, {
        block: { paragraph: 0, scope: 'paragraph' },
        name: 'Max Mustermann',
        png: PNG,
        ...SIZE,
      })
      return { editor: opened.editor, xml: (await save(opened.parsed, opened.editor)).bytes }
    })()
    const reopened = await open(xml)
    const pictureOf = (e: Editor) => {
      let attrs: Record<string, unknown> = {}
      e.state.doc.descendants((node) => {
        if (node.type.name === 'docInlineImage') attrs = { ...node.attrs }
      })
      const { xml: _xml, dataUrl: _dataUrl, ...drawn } = attrs
      return drawn
    }

    expect(pictureOf(editor)).toEqual(pictureOf(reopened.editor))
  })

  it.each([
    [
      'a line that holds another name',
      `<w:p>${run('Erika Musterfrau')}</w:p>`,
      'paragraph',
      `<w:p>PICTURE${run('Erika Musterfrau')}</w:p>`,
    ],
    [
      'a line whose legacy text field holds another value',
      `<w:p>${run('Ort, Datum: ')}${formText(run('Stuttgart'))}</w:p>`,
      'paragraph',
      `<w:p>PICTURE${run('Ort, Datum: ')}`,
    ],
    [
      'an empty table cell',
      table(`<w:p>${run('Unterschrift Bieter')}</w:p>`, '<w:p/>'),
      'cell',
      '<w:p>PICTURE</w:p>',
    ],
    [
      'a table cell whose line another field filled',
      table(
        `<w:p>${formText(run('Bieter'))}</w:p>`,
        `<w:p>${run('Stuttgart________________')}</w:p>`,
      ),
      'cell',
      `<w:p>PICTURE${run('Stuttgart________________')}</w:p>`,
    ],
  ] as const)(
    'reaches the file at the start of %s when the name is not there, for the reviewer to move',
    async (_, body, scope, expected) => {
      const paragraph = scope === 'cell' ? 1 : 0
      const { xml } = await signedOnce(body, { paragraph, scope }, 'Max Mustermann')

      const [picture, ...others] = signatureRuns(xml)
      expect(others).toEqual([])
      expect(xml).toContain(expected.replace('PICTURE', picture))
      expect(xml.split('FORMTEXT').length).toBe(body.split('FORMTEXT').length)
    },
  )

  it('reaches the file once from an empty legacy text field signed without a line, outside the field', async () => {
    const { xml } = await signedOnce(
      `<w:p>${formText('')}</w:p>`,
      { paragraph: 0, scope: 'paragraph' },
      'Max Mustermann',
    )

    const [picture, ...others] = signatureRuns(xml)
    expect(others).toEqual([])
    const begin = xml.indexOf('w:fldCharType="begin"')
    const end = xml.indexOf('w:fldCharType="end"')
    const at = xml.indexOf(picture)
    expect(at < begin || at > end).toBe(true)
    expect(xml.split('FORMTEXT').length - 1).toBe(1)
  })

  it('places nothing where the block is not found', async () => {
    const { editor } = await open(await docx(`<w:p>${run('Max Mustermann')}</w:p>`))

    expect(
      insertSignaturePicture(editor.view, {
        block: { paragraph: 7, scope: 'paragraph' },
        name: 'Max Mustermann',
        png: PNG,
        ...SIZE,
      }),
    ).toBe(false)
  })

  it('adds no second picture to a field that shows one', async () => {
    const signed = `<w:p><w:r><w:rPr><w:noProof/></w:rPr>${signatureDrawingXml()}</w:r>${run('Max Mustermann')}</w:p>`
    const rel =
      '<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/signature.png"/>'
    const media = [
      {
        path: 'word/media/signature.png',
        base64: TINY_PNG_BASE64,
        extension: 'png',
        contentType: 'image/png',
      },
    ]
    const { parsed, editor } = await open(
      await buildDocx({ bodyXml: signed, extraRels: rel, binaryParts: media }),
    )

    expect(
      insertSignaturePicture(editor.view, {
        block: { paragraph: 0, scope: 'paragraph' },
        name: 'Max Mustermann',
        png: PNG,
        ...SIZE,
      }),
    ).toBe(true)
    expect(signatureRuns((await save(parsed, editor)).xml)).toHaveLength(1)
  })
})
