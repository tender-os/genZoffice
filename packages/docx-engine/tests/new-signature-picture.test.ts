import { describe, expect, it } from 'vitest'

import { withSignatureRunAt } from '../src/newSignaturePicture'

/**
 * A signature picture the review editor placed itself reaches the file once, on the save after the press. Its run
 * goes in front of the signer's name, where 10x's Word fill puts it (slotSignaturePicture.ts placeSignatureRun):
 * outside a legacy text field and outside a content control, since Word drops a picture inside either.
 */
describe('withSignatureRunAt', () => {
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

    expect(withSignatureRunAt(xml, PICTURE, 5)).toBe(
      `<w:p><w:pPr><w:jc w:val="left"/></w:pPr>${text('Ort: ')}${PICTURE}${text('Max Mustermann')}</w:p>`,
    )
  })

  it('splits a run that holds text before the name, and both halves keep its properties', () => {
    const bold = '<w:rPr><w:b/></w:rPr>'
    const xml = `<w:p>${text('Unterschrift: Max', bold)}</w:p>`

    expect(withSignatureRunAt(xml, PICTURE, 14)).toBe(
      `<w:p>${text('Unterschrift: ', bold)}${PICTURE}${text('Max', bold)}</w:p>`,
    )
  })

  it('splits a run whose name starts its own w:t after the label and a tab, so the picture stays on the name', () => {
    const xml =
      '<w:p><w:r><w:t>Unterschrift:</w:t><w:tab/><w:t xml:space="preserve">Max Mustermann</w:t></w:r></w:p>'

    expect(withSignatureRunAt(xml, PICTURE, 13)).toBe(
      `<w:p><w:r><w:t>Unterschrift:</w:t><w:tab/></w:r>${PICTURE}${text('Max Mustermann')}</w:p>`,
    )
  })

  it('splits a run that holds a tab before the name, keeping its properties on both halves', () => {
    const bold = '<w:rPr><w:b/></w:rPr>'

    expect(
      withSignatureRunAt(`<w:p><w:r>${bold}<w:tab/><w:t>Max</w:t></w:r></w:p>`, PICTURE, 0),
    ).toBe(`<w:p><w:r>${bold}<w:tab/></w:r>${PICTURE}<w:r>${bold}<w:t>Max</w:t></w:r></w:p>`)
  })

  it('counts an escaped character as one', () => {
    const xml = `<w:p>${text('A &amp; B: Max')}</w:p>`

    expect(withSignatureRunAt(xml, PICTURE, 7)).toBe(
      `<w:p>${text('A &amp; B: ')}${PICTURE}${text('Max')}</w:p>`,
    )
  })

  it("goes in front of a legacy text field that holds the name, not into the field's result", () => {
    const xml = `<w:p>${text('Name: ')}${formText(text('Max Mustermann'))}</w:p>`

    expect(withSignatureRunAt(xml, PICTURE, 6)).toBe(
      `<w:p>${text('Name: ')}${PICTURE}${formText(text('Max Mustermann'))}</w:p>`,
    )
  })

  it('goes in front of a content control that holds the name', () => {
    const control = `<w:sdt><w:sdtPr><w:id w:val="3"/></w:sdtPr><w:sdtContent>${text('Max Mustermann')}</w:sdtContent></w:sdt>`
    const xml = `<w:p>${text('Name: ')}${control}</w:p>`

    expect(withSignatureRunAt(xml, PICTURE, 6)).toBe(
      `<w:p>${text('Name: ')}${PICTURE}${control}</w:p>`,
    )
  })

  it('keeps a field that ended before the name out of it', () => {
    const xml = `<w:p>${formText(text('1'))}${text('Max')}</w:p>`

    expect(withSignatureRunAt(xml, PICTURE, 1)).toBe(
      `<w:p>${formText(text('1'))}${PICTURE}${text('Max')}</w:p>`,
    )
  })

  it('puts the run after the text when no text follows the offset', () => {
    expect(withSignatureRunAt(`<w:p>${text('Max')}</w:p>`, PICTURE, 3)).toBe(
      `<w:p>${text('Max')}${PICTURE}</w:p>`,
    )
  })

  it('puts the run into an empty paragraph, after its properties', () => {
    const pPr = '<w:pPr><w:jc w:val="left"/></w:pPr>'

    expect(withSignatureRunAt(`<w:p>${pPr}</w:p>`, PICTURE, 0)).toBe(`<w:p>${pPr}${PICTURE}</w:p>`)
    expect(withSignatureRunAt('<w:p w14:paraId="1A2B3C4D"/>', PICTURE, 0)).toBe(
      `<w:p w14:paraId="1A2B3C4D">${PICTURE}</w:p>`,
    )
  })
})
