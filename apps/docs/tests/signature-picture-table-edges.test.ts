import { Editor } from '@tiptap/core'
import { parseDocx } from '@genoffice/docx-engine'
import { columnResizingPluginKey } from '@tiptap/pm/tables'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { signatureDrawingXml } from '../../../packages/docx-engine/tests/helpers/signature-drawing'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

/**
 * VOUND's signature picture stands in the name's table cell, and its element stays inside the cell even when the
 * reviewer drags it past the cell's side or over a row's bottom border. The table's resize grips read the cell
 * from the element under the pointer: a pointer on the part of the picture past the cell's side counted as the
 * cell's edge, and a press there resized the column; a press on the picture at a row's bottom border resized the
 * row. The picture could be dragged once, until it hung out of its cell.
 */

const EMU_PER_PX = 9525

// The editor's float-image probe calls caretRangeFromPoint, elementsFromPoint and elementFromPoint, which jsdom
// does not implement (signature-picture-drag.test.ts)
beforeAll(() => {
  document.caretRangeFromPoint = () => null
  document.elementsFromPoint = () => []
  document.elementFromPoint = () => null
})

const editors: Editor[] = []
afterEach(() => {
  editors.splice(0).forEach((editor) => editor.destroy())
  document.body.innerHTML = ''
})

const box = (element: Element, left: number, top: number, width: number, height: number) => {
  element.getBoundingClientRect = () => new DOMRect(left, top, width, height)
}

const signatureCell =
  '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
  '<w:tr><w:trPr><w:trHeight w:val="447" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr>' +
  '<w:tr><w:trPr><w:trHeight w:val="447" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' +
  `<w:p><w:r>${signatureDrawingXml()}</w:r><w:r><w:t>Max Mustermann</w:t></w:r></w:p></w:tc></w:tr>` +
  '</w:tbl><w:p/>'

/** the name's cell at 100..300 × 400..430 under an empty row, and the picture at 250..440 × 375..422: it hangs
 *  past the cell's right side and over the empty row's bottom border at y 400 */
async function pictureOverCellEdges() {
  const parsed = await parseDocx(await buildDocx({ bodyXml: signatureCell, withImage: true }))
  const element = document.body.appendChild(document.createElement('div'))
  const editor = new Editor({
    element,
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editors.push(editor)

  let pos = -1
  let namePos = -1
  editor.state.doc.descendants((node, at) => {
    if (node.type.name === 'docInlineImage') pos = at
    if (node.isText && node.text === 'Max Mustermann') namePos = at
  })
  const anchor = editor.view.nodeDOM(pos) as HTMLElement
  const img = anchor.querySelector('img')!
  box(img, 250, 375, 190, 47)
  for (const handle of anchor.querySelectorAll('.vound-signature-handle')) box(handle, 0, 0, 0, 0)
  const [emptyRow, nameRow] = Array.from(editor.view.dom.querySelectorAll('table.doc-table tr'))
  box(emptyRow, 100, 370, 200, 30)
  box(nameRow, 100, 400, 200, 30)
  box(img.closest('td')!, 100, 400, 200, 30)
  // a point on the picture reads as the name's cell, as the browser reads it
  vi.spyOn(editor.view, 'posAtCoords').mockReturnValue({ pos: namePos + 1, inside: -1 })
  return { editor, pos, img }
}

const mouse = (type: string, target: EventTarget, x: number, y: number) =>
  target.dispatchEvent(
    new MouseEvent(type, { bubbles: true, cancelable: true, button: 0, clientX: x, clientY: y }),
  )
const dragTo = (x: number, y: number) => {
  mouse('mousemove', window, x, y)
  mouse('mouseup', window, x, y)
}

const columnHandle = (editor: Editor) =>
  (columnResizingPluginKey.getState(editor.state) as { activeHandle: number }).activeHandle

const tableRows = (editor: Editor) => {
  const heights: unknown[] = []
  editor.state.doc.descendants((node) => {
    if (node.type.name === 'docTableRow') heights.push(JSON.stringify(node.attrs))
  })
  return heights
}

describe('the signature picture hanging past its table cell', () => {
  it('moves with a drag that starts on the part past the cell', async () => {
    const { editor, pos, img } = await pictureOverCellEdges()
    const rowsBefore = tableRows(editor)

    mouse('mousemove', img, 420, 390)
    mouse('mousedown', img, 420, 390)
    dragTo(380, 360)

    expect(editor.state.doc.nodeAt(pos)?.attrs).toMatchObject({
      offsetXEmu: -40 * EMU_PER_PX,
      offsetYEmu: -450000 - 30 * EMU_PER_PX,
    })
    expect(tableRows(editor)).toEqual(rowsBefore)
  })

  it('does not arm the column grip while the pointer is on it', async () => {
    const { editor, img } = await pictureOverCellEdges()

    mouse('mousemove', img, 420, 390)

    expect(columnHandle(editor)).toBe(-1)
  })

  it('drops a column grip armed at the cell border once the pointer is on it', async () => {
    const { editor, img } = await pictureOverCellEdges()
    const cell = img.closest('td')!

    mouse('mousemove', cell, 298, 415)
    expect(columnHandle(editor)).not.toBe(-1)
    mouse('mousemove', img, 420, 390)

    expect(columnHandle(editor)).toBe(-1)
  })
})

describe('the signature picture over a row border', () => {
  it('moves with a drag that starts on the border', async () => {
    const { editor, pos, img } = await pictureOverCellEdges()
    const rowsBefore = tableRows(editor)

    mouse('mousemove', img, 280, 400)
    mouse('mousedown', img, 280, 400)
    dragTo(280, 440)

    expect(editor.state.doc.nodeAt(pos)?.attrs.offsetYEmu).toBe(-450000 + 40 * EMU_PER_PX)
    expect(tableRows(editor)).toEqual(rowsBefore)
  })
})
