import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { beforeAll, describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { signatureDrawingXml } from '../../../packages/docx-engine/tests/helpers/signature-drawing'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

/**
 * A reviewer moves and resizes VOUND's signature picture on a form with footnotes and endnotes, saves, and the
 * host opens the saved file again for the next change. The host (10x) refuses a save that changes any part
 * besides the document body, the headers and footers and the document properties. Every save in a row must
 * therefore leave every other part as the form had it, also when the save carries the note lists, as the app's
 * save does once a note was touched. The break this guards: notes parts rebuilt from unchanged lists lost
 * Word's \r\n after the XML declaration, and the host refused every save after the first.
 */

const EMU_PER_PX = 9525
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

const FOOTNOTES_XML =
  XML_DECL +
  `<w:footnotes ${W}>` +
  '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
  '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
  '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Angaben laut Handelsregister</w:t></w:r></w:p></w:footnote>' +
  '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Nach der eForms-Spezifikation</w:t></w:r></w:p></w:footnote>' +
  '</w:footnotes>'
const ENDNOTES_XML =
  XML_DECL +
  `<w:endnotes ${W}>` +
  '<w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>' +
  '<w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>' +
  '</w:endnotes>'

const footnoteRef = (id: number) =>
  `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`
const FORM =
  `<w:p><w:r><w:t>Firma</w:t></w:r>${footnoteRef(1)}</w:p>` +
  `<w:p><w:r><w:t>Nationalität des Eigentümers</w:t></w:r>${footnoteRef(2)}</w:p>` +
  '<w:p><w:r><w:t xml:space="preserve">Unterschrift: </w:t></w:r>' +
  `<w:r>${signatureDrawingXml()}</w:r><w:r><w:t>Max Mustermann</w:t></w:r></w:p>`

const buildForm = () =>
  buildDocx({
    bodyXml: FORM,
    withImage: true,
    extraRels:
      '<Relationship Id="rId40" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>' +
      '<Relationship Id="rId41" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>',
    extraParts: [
      {
        path: 'word/footnotes.xml',
        xml: FOOTNOTES_XML,
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
      },
      {
        path: 'word/endnotes.xml',
        xml: ENDNOTES_XML,
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml',
      },
    ],
  })

// The editor's float-image probe calls caretRangeFromPoint, elementsFromPoint and elementFromPoint, which jsdom
// does not implement (signature-picture-drag.test.ts)
beforeAll(() => {
  document.caretRangeFromPoint = () => null
  document.elementsFromPoint = () => []
  document.elementFromPoint = () => null
})

const pictureOf = (editor: Editor) => {
  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (node.type.name === 'docInlineImage') pos = at
  })
  const anchor = editor.view.nodeDOM(pos) as HTMLElement
  return { pos, anchor, img: anchor.querySelector('img')! }
}
const press = (target: Element, x: number, y: number) =>
  target.dispatchEvent(
    new MouseEvent('mousedown', { bubbles: true, button: 0, clientX: x, clientY: y }),
  )
const dragTo = (x: number, y: number) => {
  window.dispatchEvent(new MouseEvent('mousemove', { clientX: x, clientY: y }))
  window.dispatchEvent(new MouseEvent('mouseup', { clientX: x, clientY: y }))
}

const drag = (editor: Editor) => {
  press(pictureOf(editor).img, 200, 100)
  dragTo(230, 140)
}
const shrink = (editor: Editor) => {
  press(
    pictureOf(editor).anchor.querySelector('.vound-signature-handle[data-resize-handle="nw"]')!,
    0,
    0,
  )
  dragTo(40, 10)
}

/** opens the bytes in the editor, makes the change and saves as the app does once a note was touched */
async function changeAndSave(bytes: Uint8Array, change: (editor: Editor) => void) {
  const parsed = await parseDocx(bytes)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  change(editor)
  const picture = editor.state.doc.nodeAt(pictureOf(editor).pos)!.attrs
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const saved = await saveDocx(parsed, plan.saveBlocks, {
    footnotes: parsed.footnotes,
    endnotes: parsed.endnotes,
  })
  editor.destroy()
  return { saved, picture }
}

const partsOf = async (bytes: Uint8Array) => {
  const zip = await JSZip.loadAsync(bytes)
  const names = Object.keys(zip.files).filter((name) => !zip.files[name].dir)
  const entries = await Promise.all(
    names.map(async (name) => [name, await zip.file(name)!.async('string')] as const),
  )
  return new Map(entries)
}
/** the parts the host refuses to see changed: everything but the body, headers, footers and document properties */
const protectedParts = async (bytes: Uint8Array) => {
  const parts = await partsOf(bytes)
  const editable = /^(word\/document\.xml|word\/(header|footer)\d*\.xml|docProps\/(core|app)\.xml)$/
  return new Map([...parts].filter(([name]) => !editable.test(name)))
}

describe('the signature picture saved several times in a row', () => {
  it('changes only the document body in every save: drag, resize, drag again', async () => {
    const original = await buildForm()
    const expected = await protectedParts(original)
    let bytes = original
    const offsets: number[] = []
    for (const change of [drag, shrink, drag]) {
      const { saved, picture } = await changeAndSave(bytes, change)
      expect(await protectedParts(saved)).toEqual(expected)
      offsets.push(picture.offsetYEmu)
      bytes = saved
    }

    // each save carried its change into the next opening
    expect(new Set(offsets).size).toBe(3)
    const reopened = await parseDocx(bytes)
    expect(reopened.footnotes.map((note) => note.id)).toEqual(['1', '2'])
    const body = (await partsOf(bytes)).get('word/document.xml')!
    expect(body).toContain('<w:footnoteReference w:id="2"/>')
    expect(body).toContain(`<wp:posOffset>${offsets[2]}</wp:posOffset>`)
    expect(offsets[2] - offsets[1]).toBe(40 * EMU_PER_PX)
  })
})
