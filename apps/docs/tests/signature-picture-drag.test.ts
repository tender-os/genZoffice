import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { beforeAll, describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  signatureDrawingXml,
  type SignatureDrawingOptions,
} from '../../../packages/docx-engine/tests/helpers/signature-drawing'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

/**
 * VOUND's signature picture floats above the signer's typed name. The reviewer drags it clear of printed text
 * or resizes it from a corner, and the save writes the new offsets and size into its drawing.
 */

const EMU_PER_PX = 9525

// A dispatched mousedown walks the editor's float-image probe (caretRangeFromPoint, elementsFromPoint, elementFromPoint), which
// jsdom does not implement; the stubs read as "no glyph, no floating picture block" (multi-select.test.ts)
beforeAll(() => {
  document.caretRangeFromPoint = () => null
  document.elementsFromPoint = () => []
  document.elementFromPoint = () => null
})

/** the picture in its own run in front of the name, as the fill writes it before a form field */
const bodyParagraph = (options: SignatureDrawingOptions = {}) =>
  '<w:p><w:r><w:t xml:space="preserve">Unterschrift: </w:t></w:r>' +
  `<w:r>${signatureDrawingXml(options)}</w:r><w:r><w:t>Max Mustermann</w:t></w:r></w:p>`
/** the picture inside the name's run in a signature cell, next to a form field the table must keep */
const signatureTable = (options: SignatureDrawingOptions = {}) =>
  '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
  '<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Ort"/><w:enabled/><w:textInput/></w:ffData></w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Berlin</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:tc>' +
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r>${signatureDrawingXml(options)}<w:t>Max Mustermann</w:t></w:r></w:p></w:tc>` +
  '</w:tr></w:tbl><w:p/>'

async function openDoc(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const save = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const zip = await JSZip.loadAsync(await saveDocx(parsed, plan.saveBlocks))
    return zip.file('word/document.xml')!.async('string')
  }
  return { editor, save }
}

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
const offsetsIn = (xml: string) => {
  const drawing = /<w:drawing>[\s\S]*?<\/w:drawing>/.exec(xml)![0]
  return {
    x: Number(/<wp:positionH[^>]*><wp:posOffset>(-?\d+)/.exec(drawing)![1]),
    y: Number(/<wp:positionV[^>]*><wp:posOffset>(-?\d+)/.exec(drawing)![1]),
    extent: /<wp:extent[^>]*>/.exec(drawing)![0],
    pictureExtent: /<pic:spPr>[\s\S]*?(<a:ext [^>]*>)/.exec(drawing)![1],
  }
}

describe('the signature picture in the editor', () => {
  it('saves an untouched picture byte-identical', async () => {
    const { editor, save } = await openDoc(bodyParagraph() + signatureTable())
    const saved = await save()
    expect(saved.split(signatureDrawingXml()).length - 1).toBe(2)
    editor.destroy()
  })

  it('drags the signature picture and saves the new offsets into the drawing', async () => {
    const { editor, save } = await openDoc(bodyParagraph())
    const { pos, img } = pictureOf(editor)
    press(img, 200, 100)
    dragTo(230, 140)
    expect(editor.state.doc.nodeAt(pos)?.attrs).toMatchObject({
      offsetXEmu: 30 * EMU_PER_PX,
      offsetYEmu: -450000 + 40 * EMU_PER_PX,
    })
    const saved = offsetsIn(await save())
    expect(saved).toMatchObject({ x: 30 * EMU_PER_PX, y: -450000 + 40 * EMU_PER_PX })
    expect(saved.extent).toBe('<wp:extent cx="1800000" cy="450000"/>')
    editor.destroy()
  })

  it('moves nothing on a click', async () => {
    const { editor, save } = await openDoc(bodyParagraph())
    const { pos, img } = pictureOf(editor)
    press(img, 200, 100)
    dragTo(201, 100)
    expect(editor.state.doc.nodeAt(pos)?.attrs.offsetXEmu).toBe(0)
    expect(await save()).toContain(signatureDrawingXml())
    editor.destroy()
  })

  describe('under a finger', () => {
    const finger = (target: EventTarget, type: string, x: number, y: number, pointerId = 1) =>
      target.dispatchEvent(
        new PointerEvent(type, {
          bubbles: true,
          cancelable: true,
          button: 0,
          clientX: x,
          clientY: y,
          pointerId,
          pointerType: 'touch',
          isPrimary: pointerId === 1,
        }),
      )

    it('follows the finger that took it, not a second one on the page', async () => {
      const { editor } = await openDoc(bodyParagraph())
      const { pos, img } = pictureOf(editor)
      finger(img, 'pointerdown', 100, 100)
      finger(window, 'pointermove', 120, 100)
      finger(window, 'pointermove', 600, 800, 2)
      expect(img.style.marginLeft).toBe('20px')
      finger(window, 'pointerup', 600, 800, 2)
      finger(window, 'pointercancel', 600, 800, 2)
      finger(window, 'pointermove', 140, 100)
      finger(window, 'pointerup', 140, 100)
      expect(editor.state.doc.nodeAt(pos)?.attrs.offsetXEmu).toBe(40 * EMU_PER_PX)
      editor.destroy()
    })

    it('stays where it is once the menu opened for the held finger', async () => {
      const { editor } = await openDoc(bodyParagraph())
      const { pos, img } = pictureOf(editor)
      document.body.append(editor.view.dom)
      finger(img, 'pointerdown', 100, 100)
      finger(window, 'pointermove', 104, 100)
      img.dispatchEvent(
        new MouseEvent('contextmenu', { bubbles: true, clientX: 104, clientY: 100 }),
      )
      finger(window, 'pointermove', 140, 100)
      expect(img.style.marginLeft).toBe('')
      finger(window, 'pointerup', 140, 100)
      expect(editor.state.doc.nodeAt(pos)?.attrs.offsetXEmu).toBe(0)
      editor.destroy()
    })
  })

  it('resizes it from a corner keeping the aspect, and saves the extent', async () => {
    const { editor, save } = await openDoc(bodyParagraph())
    const { pos, anchor } = pictureOf(editor)
    // 188.98 × 47.24 px; the northwest corner pulled in shrinks it, and the southeast corner stays put
    press(anchor.querySelector('.vound-signature-handle[data-resize-handle="nw"]')!, 0, 0)
    dragTo(40, 10)
    const node = editor.state.doc.nodeAt(pos)!
    const { widthPx, heightPx, offsetXEmu, offsetYEmu } = node.attrs
    expect(widthPx).toBeLessThan(188.98)
    expect(widthPx / heightPx).toBeCloseTo(4, 1)
    expect(offsetXEmu).toBe(Math.round((188.98 - widthPx) * EMU_PER_PX))
    expect(offsetYEmu).toBe(Math.round(-450000 + (47.24 - heightPx) * EMU_PER_PX))

    const saved = offsetsIn(await save())
    const cx = Math.round(widthPx * EMU_PER_PX)
    const cy = Math.round(heightPx * EMU_PER_PX)
    expect(saved.extent).toBe(`<wp:extent cx="${cx}" cy="${cy}"/>`)
    expect(saved.pictureExtent).toBe(`<a:ext cx="${cx}" cy="${cy}"/>`)
    expect(saved).toMatchObject({ x: offsetXEmu, y: offsetYEmu })
    editor.destroy()
  })

  it('offers only the corner handles', async () => {
    const { editor } = await openDoc(bodyParagraph())
    const handles = [
      ...pictureOf(editor).anchor.querySelectorAll<HTMLElement>('.vound-signature-handle'),
    ]
    expect(handles.map((handle) => handle.dataset.resizeHandle)).toEqual(['nw', 'ne', 'se', 'sw'])
    editor.destroy()
  })

  it('moves it in a table cell without regenerating the table', async () => {
    const { editor, save } = await openDoc(signatureTable())
    const { img } = pictureOf(editor)
    press(img, 200, 100)
    dragTo(200, 130)
    const saved = await save()
    expect(offsetsIn(saved).y).toBe(-450000 + 30 * EMU_PER_PX)
    // the cell keeps its form field: a regeneration would drop it
    expect(saved).toContain('<w:instrText xml:space="preserve"> FORMTEXT </w:instrText>')
    expect(saved).toContain(
      signatureTable({ offsetYEmu: -450000 + 30 * EMU_PER_PX }).slice(0, -'<w:p/>'.length),
    )
    editor.destroy()
  })

  // the fill gives the picture its own run in front of a legacy text field or an inline content control
  const formText =
    '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Name"/><w:enabled/><w:textInput/></w:ffData></w:fldChar></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:r><w:t>Max Mustermann</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
  const control =
    '<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:r><w:t>Max Mustermann</w:t></w:r></w:sdtContent></w:sdt>'
  const beforeField = (field: string, options: SignatureDrawingOptions = {}) =>
    `<w:p><w:r><w:t xml:space="preserve">Name: </w:t></w:r><w:r>${signatureDrawingXml(options)}</w:r>${field}</w:p>`
  const inCell = (paragraph: string) =>
    `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraph}</w:tc></w:tr></w:tbl><w:p/>`
  it.each([
    ['a text field', formText, (xml: string) => xml],
    ['a content control', control, (xml: string) => xml],
    ['a text field in a cell', formText, inCell],
    ['a content control in a cell', control, inCell],
  ])('moves it in front of %s and keeps the field', async (_, field, place) => {
    const { editor, save } = await openDoc(place(beforeField(field)))
    press(pictureOf(editor).img, 200, 100)
    dragTo(200, 130)
    const moved = signatureDrawingXml({ offsetYEmu: -450000 + 30 * EMU_PER_PX })
    expect(await save()).toContain(beforeField(field).replace(signatureDrawingXml(), moved))
    editor.destroy()
  })

  it('leaves any other floating picture without handles', async () => {
    const { editor } = await openDoc(bodyParagraph({ name: 'Picture 7' }))
    const { anchor, img } = pictureOf(editor)
    expect(anchor.querySelector('.vound-signature-frame')).toBeNull()
    press(img, 200, 100)
    dragTo(230, 140)
    expect(editor.state.doc.nodeAt(pictureOf(editor).pos)?.attrs.offsetXEmu).toBe(0)
    editor.destroy()
  })

  describe('drawn from its own run', () => {
    // the fill's shape: the label, a tab, the picture in its own run, then the name
    const tabbed = (options: SignatureDrawingOptions = {}) =>
      '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="2835"/></w:tabs></w:pPr>' +
      '<w:r><w:t>Unterschrift:</w:t></w:r><w:r><w:tab/></w:r>' +
      `<w:r>${signatureDrawingXml(options)}</w:r><w:r><w:t>Max Mustermann</w:t></w:r></w:p>`
    const runOrigin = (anchor: HTMLElement) =>
      anchor.classList.contains('doc-inline-img-anchor--run')

    it('takes its own run as the origin when anchored to a character', async () => {
      const { editor } = await openDoc(tabbed())
      expect(runOrigin(pictureOf(editor).anchor)).toBe(true)
      editor.destroy()
    })

    it('leaves any other character-anchored picture drawn from the paragraph', async () => {
      const { editor } = await openDoc(tabbed({ name: 'Picture 7' }))
      expect(runOrigin(pictureOf(editor).anchor)).toBe(false)
      editor.destroy()
    })

    it('leaves a signature picture placed from the column drawn from the paragraph', async () => {
      const column = signatureDrawingXml().replace(
        '<wp:positionH relativeFrom="character">',
        '<wp:positionH relativeFrom="column">',
      )
      const { editor } = await openDoc(
        `<w:p><w:r>${column}</w:r><w:r><w:t>Max Mustermann</w:t></w:r></w:p>`,
      )
      expect(runOrigin(pictureOf(editor).anchor)).toBe(false)
      editor.destroy()
    })

    it('saves an untouched picture byte-identical, and a drag the same offsets as before', async () => {
      const untouched = await openDoc(tabbed())
      expect(await untouched.save()).toContain(tabbed())
      untouched.editor.destroy()

      const { editor, save } = await openDoc(tabbed())
      press(pictureOf(editor).img, 200, 100)
      dragTo(380, 100)
      expect(offsetsIn(await save())).toMatchObject({ x: 180 * EMU_PER_PX, y: -450000 })
      editor.destroy()
    })
  })
})
