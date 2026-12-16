/**
 * Word cuts the text of an exact-height row at the row's edge, but draws a floating picture anchored in it whole
 * (seen in Word for Mac 16.115). VOUND's signature picture usually stands above the name, outside such a row.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import { parseDocx } from '@genoffice/docx-engine'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { signatureDrawingXml } from '../../../packages/docx-engine/tests/helpers/signature-drawing'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')

const exactRow = (runs: string) =>
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
  '<w:tr><w:trPr><w:trHeight w:val="447" w:hRule="exact"/></w:trPr>' +
  `<w:tc><w:p>${runs}<w:r><w:t>Max Mustermann</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>`

describe('a signature picture in an exact-height row', () => {
  const style = document.createElement('style')
  beforeEach(() => {
    // the rules of the row's clip box, as the stylesheet has them
    style.textContent = (css.match(/^\.cell-clip[^{,]*\{[^}]*\}/gm) ?? []).join('\n')
    document.head.appendChild(style)
  })
  afterEach(() => style.remove())

  const overflowOfRow = async (runs: string) => {
    const parsed = await parseDocx(await buildDocx({ bodyXml: exactRow(runs), withImage: true }))
    const element = document.body.appendChild(document.createElement('div'))
    const editor = new Editor({
      element,
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    const overflow = getComputedStyle(editor.view.dom.querySelector('.cell-clip')!).overflow
    editor.destroy()
    element.remove()
    return overflow
  }

  it('is drawn whole, past the row', async () => {
    expect(await overflowOfRow(`<w:r>${signatureDrawingXml()}</w:r>`)).toBe('visible')
  })

  it('leaves a row without a signature cut at its height', async () => {
    expect(await overflowOfRow('')).toBe('clip')
  })
})
