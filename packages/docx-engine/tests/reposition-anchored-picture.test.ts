import { describe, expect, it } from 'vitest'

import {
  inlinePictureDrawingXml,
  isVoundSignatureDrawing,
  repositionAnchoredPictureXml,
  withSignaturePlaces,
} from '../src/index'
import { signatureDrawingXml } from './helpers/signature-drawing'

/**
 * A floating picture the reviewer dragged or resized saves its new place and size: the two posOffset
 * values and both extents change, nothing else in the drawing does.
 */
describe('repositionAnchoredPictureXml', () => {
  const xml = signatureDrawingXml({ offsetXEmu: 0, offsetYEmu: -450000, cx: 1800000, cy: 450000 })
  const moved = { offsetXEmu: 95250, offsetYEmu: -190500, widthEmu: 1440000, heightEmu: 360000 }

  it('rewrites the anchor offsets and both extents, nothing else', () => {
    const out = repositionAnchoredPictureXml(xml, moved)
    expect(out).toContain(
      '<wp:positionH relativeFrom="character"><wp:posOffset>95250</wp:posOffset></wp:positionH>',
    )
    expect(out).toContain(
      '<wp:positionV relativeFrom="line"><wp:posOffset>-190500</wp:posOffset></wp:positionV>',
    )
    expect(out).toContain('<wp:extent cx="1440000" cy="360000"/>')
    expect(out).toContain('<a:xfrm><a:off x="0" y="0"/><a:ext cx="1440000" cy="360000"/></a:xfrm>')
    expect(out).toBe(
      signatureDrawingXml({ offsetXEmu: 95250, offsetYEmu: -190500, cx: 1440000, cy: 360000 }),
    )
  })

  it('returns the drawing byte-identical when nothing changed', () => {
    const same = { offsetXEmu: 0, offsetYEmu: -450000, widthEmu: 1800000, heightEmu: 450000 }
    expect(repositionAnchoredPictureXml(xml, same)).toBe(xml)
  })

  it("leaves a blip extension's a:ext alone", () => {
    const withExtList = xml.replace(
      '<a:stretch>',
      '<a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"/></a:extLst><a:stretch>',
    )
    const out = repositionAnchoredPictureXml(withExtList, moved)
    expect(out).toContain('<a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"/>')
    expect(out).toContain('<a:ext cx="1440000" cy="360000"/>')
  })

  it('leaves an aligned or inline drawing unchanged', () => {
    const aligned = xml.replace(
      '<wp:positionH relativeFrom="character"><wp:posOffset>0</wp:posOffset></wp:positionH>',
      '<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>',
    )
    expect(repositionAnchoredPictureXml(aligned, moved)).toBe(aligned)
    const inline = inlinePictureDrawingXml({ rId: 'rId1', docPrId: 1, widthPx: 100, heightPx: 50 })
    expect(repositionAnchoredPictureXml(inline, moved)).toBe(inline)
  })
})

describe('isVoundSignatureDrawing', () => {
  it('knows the floating picture named VoundSignature', () => {
    expect(isVoundSignatureDrawing(signatureDrawingXml())).toBe(true)
    const attributesFirst = signatureDrawingXml().replace(
      '<wp:docPr id="7" name="VoundSignature" descr="Unterschrift"/>',
      '<wp:docPr descr="Unterschrift" name="VoundSignature" id="7"/>',
    )
    expect(isVoundSignatureDrawing(attributesFirst)).toBe(true)
  })

  it('knows no other picture', () => {
    expect(isVoundSignatureDrawing(signatureDrawingXml({ name: 'Picture 7' }))).toBe(false)
    const inline = inlinePictureDrawingXml({ rId: 'rId1', docPrId: 1, widthPx: 100, heightPx: 50 })
    expect(
      isVoundSignatureDrawing(inline.replace('name="Picture 1"', 'name="VoundSignature"')),
    ).toBe(false)
  })
})

describe('withSignaturePlaces', () => {
  const paragraph = (drawing: string) =>
    `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r>${drawing}</w:r><w:r><w:t>Max</w:t></w:r></w:p>`
  const moved = signatureDrawingXml({ offsetYEmu: -190500 })

  it('carries the moved place into the original drawing with the same docPr id', () => {
    const original = paragraph(signatureDrawingXml())
    expect(withSignaturePlaces(original, [moved])).toBe(paragraph(moved))
  })

  it('leaves an unmoved drawing byte-identical, also when the editor wrote it differently', () => {
    const wordWritten = signatureDrawingXml().replace(
      '<wp:effectExtent l="0" t="0" r="0" b="0"/>',
      '<wp:effectExtent l="0" t="0" r="0" b="0"></wp:effectExtent>',
    )
    expect(withSignaturePlaces(paragraph(wordWritten), [signatureDrawingXml()])).toBe(
      paragraph(wordWritten),
    )
  })

  it('finds nothing to move for another docPr id', () => {
    const other = signatureDrawingXml().replaceAll('id="7"', 'id="9"')
    expect(withSignaturePlaces(paragraph(other), [moved])).toBeNull()
  })
})
