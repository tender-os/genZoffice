import { Editor } from '@tiptap/core'
import { parseDocx } from '@genoffice/docx-engine'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { signatureDrawingXml } from '../../../packages/docx-engine/tests/helpers/signature-drawing'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

/**
 * The page draws the last page's footnotes, the footnotes in a page gap, the header and the footer as their own
 * blocks over the body. VOUND's signature picture dropped under one of them could not be grabbed: the block took
 * the press, and the reviewer deleted a footnote to reach the picture. A press on such a block that lands on the
 * picture, its frame or a handle goes to the picture; a press beside it stays with the block.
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

/** the editor with the picture at 100..290 × 500..547 and the footnotes drawn over 0..800 × 480..600 */
async function pictureUnderFootnotes() {
  const bodyXml =
    '<w:p><w:r><w:t xml:space="preserve">Unterschrift: </w:t></w:r>' +
    `<w:r>${signatureDrawingXml()}</w:r><w:r><w:t>Max Mustermann</w:t></w:r></w:p>`
  const parsed = await parseDocx(await buildDocx({ bodyXml, withImage: true }))
  const page = document.createElement('div')
  page.className = 'page-wrap'
  document.body.append(page)
  const element = document.createElement('div')
  page.append(element)
  const editor = new Editor({
    element,
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editors.push(editor)

  const notes = document.createElement('div')
  notes.className = 'page-notes'
  notes.innerHTML = '<div class="page-note"><span class="page-note-text">Fußnote</span></div>'
  page.append(notes)
  box(notes, 0, 480, 800, 120)
  const note = notes.querySelector('.page-note-text')!
  box(note, 0, 490, 800, 20)

  let pos = -1
  editor.state.doc.descendants((node, at) => {
    if (node.type.name === 'docInlineImage') pos = at
  })
  const anchor = editor.view.nodeDOM(pos) as HTMLElement
  const img = anchor.querySelector('img')!
  box(img, 100, 500, 190, 47)
  for (const handle of anchor.querySelectorAll('.vound-signature-handle')) box(handle, 0, 0, 0, 0)
  return { editor, pos, note }
}

const press = (target: Element, x: number, y: number) =>
  target.dispatchEvent(
    new MouseEvent('mousedown', {
      bubbles: true,
      cancelable: true,
      button: 0,
      clientX: x,
      clientY: y,
    }),
  )
/** a finger or a pen on the page: the browser asks with the touch whether it may scroll the page with it */
const touch = (target: Element, type: string, x: number, y: number, pointerId = 1) => {
  if (type === 'pointerdown') {
    const start = new Event('touchstart', { bubbles: true, cancelable: true })
    Object.assign(start, { touches: [{ clientX: x, clientY: y }] })
    target.dispatchEvent(start)
    if (!start.defaultPrevented) return 'the page scrolls'
  }
  target.dispatchEvent(
    new PointerEvent(type, {
      bubbles: true,
      cancelable: true,
      button: 0,
      clientX: x,
      clientY: y,
      pointerId,
      pointerType: 'touch',
      isPrimary: true,
    }),
  )
  return 'the page stays'
}
const dragTo = (x: number, y: number) => {
  window.dispatchEvent(new MouseEvent('mousemove', { clientX: x, clientY: y }))
  window.dispatchEvent(new MouseEvent('mouseup', { clientX: x, clientY: y }))
}

describe('the signature picture under the drawn footnotes', () => {
  it('takes a press on the footnotes over it and moves with the drag', async () => {
    const { editor, pos, note } = await pictureUnderFootnotes()

    press(note, 200, 505)
    dragTo(230, 445)

    expect(editor.state.selection.from).toBe(pos)
    expect(editor.state.doc.nodeAt(pos)?.attrs).toMatchObject({
      offsetXEmu: 30 * EMU_PER_PX,
      offsetYEmu: -450000 - 60 * EMU_PER_PX,
    })
  })

  it('takes a finger on the footnotes over it, and the page does not scroll with it', async () => {
    const { editor, pos, note } = await pictureUnderFootnotes()

    expect(touch(note, 'pointerdown', 200, 505)).toBe('the page stays')
    touch(note, 'pointermove', 230, 445)
    touch(note, 'pointerup', 230, 445)

    expect(editor.state.doc.nodeAt(pos)?.attrs).toMatchObject({
      offsetXEmu: 30 * EMU_PER_PX,
      offsetYEmu: -450000 - 60 * EMU_PER_PX,
    })
    expect(touch(note, 'pointerdown', 600, 505)).toBe('the page scrolls')
  })

  it('resizes from a corner that the footnotes lie over', async () => {
    const { editor, pos, note } = await pictureUnderFootnotes()
    const corner = (editor.view.nodeDOM(pos) as HTMLElement).querySelector(
      '[data-resize-handle="se"]',
    )!
    box(corner, 285, 542, 10, 10)

    press(note, 288, 545)
    dragTo(383, 568)

    expect(editor.state.doc.nodeAt(pos)?.attrs).toMatchObject({
      offsetXEmu: 0,
      offsetYEmu: -450000,
    })
    expect(Number(editor.state.doc.nodeAt(pos)?.attrs.widthPx)).toBeGreaterThan(200)
  })

  it('leaves a press beside the picture to the footnote', async () => {
    const { editor, pos, note } = await pictureUnderFootnotes()
    const onNote = vi.fn()
    note.addEventListener('mousedown', onNote)

    press(note, 600, 505)
    dragTo(630, 445)

    expect(onNote).toHaveBeenCalledOnce()
    expect(editor.state.doc.nodeAt(pos)?.attrs.offsetXEmu).toBe(0)
  })
})

describe('the signature picture over a block the page lays out on its own', () => {
  // In a document whose sections differ in width or margins every block is moved into place with a transform, so a
  // later block paints over a picture dropped on it, and takes the press (styles.css .doc-col-block)
  const withLaidOutBlocks = async () => {
    const { editor, pos } = await pictureUnderFootnotes()
    document.querySelector('.page-notes')!.remove()
    // the class sits on the editor's mount: ProseMirror redraws a paragraph changed from outside
    const own = editor.view.dom.parentElement!
    own.className = 'doc-col-block'
    const later = document.createElement('p')
    later.className = 'doc-col-block'
    own.after(later)
    return { editor, pos, own, later }
  }

  it('takes a press on the later block over it', async () => {
    const { editor, pos, later } = await withLaidOutBlocks()

    press(later, 200, 505)
    dragTo(230, 445)

    expect(editor.state.doc.nodeAt(pos)?.attrs.offsetXEmu).toBe(30 * EMU_PER_PX)
  })

  it('takes a press on itself once', async () => {
    const { editor, pos, own } = await withLaidOutBlocks()

    press(own.querySelector('.vound-signature > img')!, 200, 505)
    dragTo(230, 445)

    expect(editor.state.doc.nodeAt(pos)?.attrs.offsetXEmu).toBe(30 * EMU_PER_PX)
  })
})
