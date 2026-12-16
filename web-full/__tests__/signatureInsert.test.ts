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

async function signedOnce(body: string, block: BlockRef, name: string) {
  const { parsed, editor } = await open(await buildDocx({ bodyXml: body }))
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
  ] as const)(
    'reaches the file with the signer line written into %s first, in one save',
    async (_, body, scope, expected) => {
      const paragraph = scope === 'cell' ? 1 : 0
      const { parsed, editor } = await open(await buildDocx({ bodyXml: body }))
      const block: BlockRef = { paragraph, scope }
      const line = 'Max Mustermann, Geschäftsführer'
      // as the host writes a field that fills its block (useEditorFieldWrites, replacesOf)
      const write =
        scope === 'cell' ? { previous: '' } : { previous: '', replaces: 'wholeField' as const }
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

  it('places nothing where the name is not in the block', async () => {
    const { editor } = await open(
      await buildDocx({ bodyXml: `<w:p>${run('Erika Musterfrau')}</w:p>` }),
    )

    expect(
      insertSignaturePicture(editor.view, {
        block: { paragraph: 0, scope: 'paragraph' },
        name: 'Max Mustermann',
        png: PNG,
        ...SIZE,
      }),
    ).toBe(false)
    expect(editor.state.doc.textContent).toBe('Erika Musterfrau')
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
