import { describe, expect, it } from 'vitest'

import { withParagraphSignatures, withSignatureRunAt } from '../src/signaturePictures'
import type { Run } from '../src/types'
import { signatureDrawingXml } from './helpers/signature-drawing'

/**
 * A signature picture the review editor placed itself reaches the file once, on the save after the press. Its run
 * goes in front of the signer's name, where 10x's Word fill puts it (slotSignaturePicture.ts placeSignatureRun):
 * outside a legacy text field and outside a content control, since Word drops a picture inside either.
 */
describe('withSignatureRunAt', () => {
  /** the picture in front of the character after `before`, in a paragraph the editor shows as `before` + `after` */
  const placed = (xml: string, before: string, after: string) =>
    withSignatureRunAt(xml, PICTURE, before, before + after)
  const PICTURE = '<w:r><w:drawing>PICTURE</w:drawing></w:r>'
  const text = (value: string, rPr = '') =>
    `<w:r>${rPr}<w:t xml:space="preserve">${value}</w:t></w:r>`
  const formText = (result: string) =>
    '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:textInput/></w:ffData></w:fldChar></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    `${result}<w:r><w:fldChar w:fldCharType="end"/></w:r>`

  it('puts the run in front of the run whose text starts at the offset', () => {
    const xml = `<w:p><w:pPr><w:jc w:val="left"/></w:pPr>${text('Ort: ')}${text('Max Mustermann')}</w:p>`

    expect(placed(xml, 'Ort: ', 'Max Mustermann')).toBe(
      `<w:p><w:pPr><w:jc w:val="left"/></w:pPr>${text('Ort: ')}${PICTURE}${text('Max Mustermann')}</w:p>`,
    )
  })

  it('splits a run that holds text before the name, and both halves keep its properties', () => {
    const bold = '<w:rPr><w:b/></w:rPr>'
    const xml = `<w:p>${text('Unterschrift: Max', bold)}</w:p>`

    expect(placed(xml, 'Unterschrift: ', 'Max')).toBe(
      `<w:p>${text('Unterschrift: ', bold)}${PICTURE}${text('Max', bold)}</w:p>`,
    )
  })

  it('splits a run whose name starts its own w:t after the label and a tab, so the picture stays on the name', () => {
    const xml =
      '<w:p><w:r><w:t>Unterschrift:</w:t><w:tab/><w:t xml:space="preserve">Max Mustermann</w:t></w:r></w:p>'

    expect(placed(xml, 'Unterschrift:\t', 'Max Mustermann')).toBe(
      `<w:p><w:r><w:t>Unterschrift:</w:t><w:tab/></w:r>${PICTURE}${text('Max Mustermann')}</w:p>`,
    )
  })

  it('splits a run that holds a tab before the name, keeping its properties on both halves', () => {
    const bold = '<w:rPr><w:b/></w:rPr>'

    expect(placed(`<w:p><w:r>${bold}<w:tab/><w:t>Max</w:t></w:r></w:p>`, '\t', 'Max')).toBe(
      `<w:p><w:r>${bold}<w:tab/></w:r>${PICTURE}<w:r>${bold}<w:t>Max</w:t></w:r></w:p>`,
    )
  })

  it('stands between a box and the tab after it, not behind the tab', () => {
    const box = '<w:r><w:sym w:font="Wingdings" w:char="F0A8"/></w:r>'
    const tabStop = '<w:pPr><w:tabs><w:tab w:val="left" w:pos="567"/></w:tabs></w:pPr>'

    expect(placed(`<w:p>${tabStop}${box}<w:r><w:tab/><w:t>Ja</w:t></w:r></w:p>`, '', '\tJa')).toBe(
      `<w:p>${tabStop}${box}${PICTURE}<w:r><w:tab/><w:t>Ja</w:t></w:r></w:p>`,
    )
  })

  // a form field's paragraph keeps a tab the reviewer deleted, so its elements and the editor's differ
  it('stays on the name when the file holds a tab the editor no longer shows', () => {
    const xml = `<w:p>${text('Ort')}<w:r><w:tab/></w:r>${text(', Datum: ')}${text('Max')}</w:p>`

    expect(placed(xml, 'Ort, Datum: ', 'Max')).toBe(
      `<w:p>${text('Ort')}<w:r><w:tab/></w:r>${text(', Datum: ')}${PICTURE}${text('Max')}</w:p>`,
    )
  })

  it("does not count a text box's text", () => {
    const box = `<w:r><w:drawing><w:txbxContent><w:p>${text('Im Kasten')}</w:p></w:txbxContent></w:drawing></w:r>`

    expect(placed(`<w:p>${box}${text('Ort: ')}${text('Max')}</w:p>`, 'Ort: ', 'Max')).toBe(
      `<w:p>${box}${text('Ort: ')}${PICTURE}${text('Max')}</w:p>`,
    )
  })

  it('counts an escaped character as one', () => {
    const xml = `<w:p>${text('A &amp; B: Max')}</w:p>`

    expect(placed(xml, 'A & B: ', 'Max')).toBe(
      `<w:p>${text('A &amp; B: ')}${PICTURE}${text('Max')}</w:p>`,
    )
  })

  it("goes in front of a legacy text field that holds the name, not into the field's result", () => {
    const xml = `<w:p>${text('Name: ')}${formText(text('Max Mustermann'))}</w:p>`

    expect(placed(xml, 'Name: ', 'Max Mustermann')).toBe(
      `<w:p>${text('Name: ')}${PICTURE}${formText(text('Max Mustermann'))}</w:p>`,
    )
  })

  it('goes in front of a content control that holds the name', () => {
    const control = `<w:sdt><w:sdtPr><w:id w:val="3"/></w:sdtPr><w:sdtContent>${text('Max Mustermann')}</w:sdtContent></w:sdt>`
    const xml = `<w:p>${text('Name: ')}${control}</w:p>`

    expect(placed(xml, 'Name: ', 'Max Mustermann')).toBe(
      `<w:p>${text('Name: ')}${PICTURE}${control}</w:p>`,
    )
  })

  it('keeps a field that ended before the name out of it', () => {
    const xml = `<w:p>${formText(text('1'))}${text('Max')}</w:p>`

    expect(placed(xml, '1', 'Max')).toBe(
      `<w:p>${formText(text('1'))}${PICTURE}${text('Max')}</w:p>`,
    )
  })

  it('puts the run after the text when no text follows the offset', () => {
    expect(placed(`<w:p>${text('Max')}</w:p>`, 'Max', '')).toBe(
      `<w:p>${text('Max')}${PICTURE}</w:p>`,
    )
  })

  it('puts the run into an empty paragraph, after its properties', () => {
    const pPr = '<w:pPr><w:jc w:val="left"/></w:pPr>'

    expect(placed(`<w:p>${pPr}</w:p>`, '', '')).toBe(`<w:p>${pPr}${PICTURE}</w:p>`)
    expect(placed('<w:p w14:paraId="1A2B3C4D"/>', '', '')).toBe(
      `<w:p w14:paraId="1A2B3C4D">${PICTURE}</w:p>`,
    )
  })
})

describe('withParagraphSignatures', () => {
  const field = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
  const name = '<w:r><w:t>Max</w:t></w:r>'
  const paragraph = (drawing: string) => `<w:p>${field}<w:r>${drawing}</w:r>${name}</w:p>`
  const shownAs = (xml: string): Run[] => [
    { text: '', image: { xml, dataUrl: '' } },
    { text: 'Max' },
  ]
  const moved = signatureDrawingXml({ offsetYEmu: -190500 })

  it('carries the moved place into the drawing with the same id', () => {
    const xml = paragraph(signatureDrawingXml())
    expect(withParagraphSignatures(xml, shownAs(moved), ['7'])).toBe(paragraph(moved))
  })

  it('leaves an unmoved drawing byte-identical, also when the editor wrote it differently', () => {
    const wordWritten = signatureDrawingXml().replace(
      '<wp:effectExtent l="0" t="0" r="0" b="0"/>',
      '<wp:effectExtent l="0" t="0" r="0" b="0"></wp:effectExtent>',
    )
    const xml = paragraph(wordWritten)
    expect(withParagraphSignatures(xml, shownAs(signatureDrawingXml()), ['7'])).toBe(xml)
  })

  it('takes a deleted signature out with its run, and leaves one the editor never showed', () => {
    const xml = paragraph(signatureDrawingXml())
    expect(withParagraphSignatures(xml, [{ text: 'Max' }], ['7'])).toBe(
      `<w:p>${field}${name}</w:p>`,
    )
    expect(withParagraphSignatures(xml, [{ text: 'Max' }], [])).toBe(xml)
  })

  it('keeps the order of several signatures at the start', () => {
    const drawing = (id: number) => signatureDrawingXml().replaceAll('id="7"', `id="${id}"`)
    const picture = (id: number): Run => ({ text: '', image: { xml: drawing(id), dataUrl: '' } })
    const runs = [picture(1), picture(7), picture(2), { text: 'Max' }]
    const xml = `<w:p><w:r>${drawing(7)}</w:r>${name}</w:p>`
    expect(withParagraphSignatures(xml, runs, ['7'])).toBe(
      `<w:p>${[1, 7, 2].map((id) => `<w:r>${drawing(id)}</w:r>`).join('')}${name}</w:p>`,
    )
  })
})
