// The floating signature picture the 10x Word fill writes next to the signer's typed name (10x
// convex-lib/docxSlotFill/core/slotSignaturePicture.ts): a wp:anchor with wrapNone, positioned from the
// character and the line, named VoundSignature on wp:docPr and pic:cNvPr.

export interface SignatureDrawingOptions {
  rId?: string
  name?: string
  offsetXEmu?: number
  offsetYEmu?: number
  cx?: number
  cy?: number
}

export function signatureDrawingXml(options: SignatureDrawingOptions = {}): string {
  const {
    rId = 'rId10',
    name = 'VoundSignature',
    offsetXEmu = 0,
    offsetYEmu = -450000,
    cx = 1800000,
    cy = 450000,
  } = options
  const picture =
    '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    `<pic:nvPicPr><pic:cNvPr id="7" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>`
  return (
    '<w:drawing>' +
    '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/>' +
    `<wp:positionH relativeFrom="character"><wp:posOffset>${offsetXEmu}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="line"><wp:posOffset>${offsetYEmu}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
    `<wp:docPr id="7" name="${name}" descr="Unterschrift"/>` +
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">${picture}</a:graphicData></a:graphic>` +
    '</wp:anchor></w:drawing>'
  )
}

