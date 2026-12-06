// A floating picture (wp:anchor) the editor moved or resized. VOUND's Word fill writes the signer's signature
// as such a picture, named VoundSignature, and the review lets the reviewer drag it clear of printed text.

/** the name VOUND's Word fill gives the signature picture on wp:docPr and pic:cNvPr */
export const VOUND_SIGNATURE_NAME = 'VoundSignature'

/** whether `xml` is the floating signature picture VOUND's Word fill wrote */
export const isVoundSignatureDrawing = (xml: string) =>
  /<wp:anchor[\s>]/.test(xml) &&
  new RegExp(`<wp:docPr\\b[^>]*\\bname="${VOUND_SIGNATURE_NAME}"`).test(xml)

export interface AnchoredPicturePlace {
  offsetXEmu: number
  offsetYEmu: number
  widthEmu: number
  heightEmu: number
}

const POSITION_H = /(<wp:positionH\b[^>]*>\s*<wp:posOffset>)(-?\d+)(<\/wp:posOffset>)/
const POSITION_V = /(<wp:positionV\b[^>]*>\s*<wp:posOffset>)(-?\d+)(<\/wp:posOffset>)/
const PICTURE_SHAPE = /<pic:spPr[\s>][\s\S]*?<\/pic:spPr>/

const withSize = (tag: string, cx: number, cy: number) =>
  tag.replace(/\bcx="\d+"/, `cx="${cx}"`).replace(/\bcy="\d+"/, `cy="${cy}"`)

/** The floating drawing at a new place and size: both wp:posOffset values, wp:extent and the picture's own
 *  a:ext. A drawing placed by wp:align instead of an offset, or an inline one, comes back unchanged, and so
 *  does one already at this place and size. */
export function repositionAnchoredPictureXml(xml: string, next: AnchoredPicturePlace): string {
  if (!/<wp:anchor[\s>]/.test(xml) || !POSITION_H.test(xml) || !POSITION_V.test(xml)) return xml
  let out = xml
    .replace(POSITION_H, `$1${Math.round(next.offsetXEmu)}$3`)
    .replace(POSITION_V, `$1${Math.round(next.offsetYEmu)}$3`)
  const cx = Math.max(1, Math.round(next.widthEmu))
  const cy = Math.max(1, Math.round(next.heightEmu))
  out = out.replace(/<wp:extent\b[^>]*>/, (tag) => withSize(tag, cx, cy))
  const shape = PICTURE_SHAPE.exec(out)?.[0]
  if (shape) {
    const resized = shape.replace(/<a:ext\b[^>]*\bcx="\d+"[^>]*>/, (tag) => withSize(tag, cx, cy))
    out = out.replace(shape, resized)
  }
  return out
}
