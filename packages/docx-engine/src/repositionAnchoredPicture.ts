// A floating picture (wp:anchor) the editor moved or resized. VOUND's Word fill writes the signer's signature
// as such a picture, named VoundSignature, and the review lets the reviewer drag it clear of printed text.

/** the name VOUND's Word fill gives the signature picture on wp:docPr and pic:cNvPr */
export const VOUND_SIGNATURE_NAME = 'VoundSignature'

/** The drawing's own wp:docPr: a text box's drawing holds the drawings of its text too, after its own. */
const ownDocPr = (xml: string) => /<wp:docPr\b[^>]*>/.exec(xml)?.[0] ?? ''

/** whether `xml` is the floating signature picture VOUND's Word fill wrote */
export const isVoundSignatureDrawing = (xml: string) =>
  /<wp:(?:anchor|inline)[\s>]/.exec(xml)?.[0].startsWith('<wp:anchor') === true &&
  new RegExp(`\\bname="${VOUND_SIGNATURE_NAME}"`).test(ownDocPr(xml))

/** the wp:docPr title of a signature the reviewer pasted anywhere in the document: it belongs to no field */
export const PASTED_SIGNATURE_TITLE = 'VoundPasted'

/** whether `xml` is a signature picture the reviewer pasted anywhere, not a field's own */
export const isPastedSignatureDrawing = (xml: string) =>
  isVoundSignatureDrawing(xml) &&
  new RegExp(`\\btitle="${PASTED_SIGNATURE_TITLE}"`).test(ownDocPr(xml))

/** the drawing's id, or the placeholder a new picture has for it until its save */
export const signatureDrawingId = (xml: string) => /\bid="([^"]+)"/.exec(ownDocPr(xml))?.[1]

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
    out = out.replace(shape, () => resized)
  }
  return out
}

const offsetOf = (xml: string, position: RegExp) => Number(position.exec(xml)?.[2] ?? NaN)

/** where a floating drawing sits and how large it is, or null when it is not placed by offsets */
function anchoredPicturePlaceOf(xml: string): AnchoredPicturePlace | null {
  const extent = /<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(xml)
  const place = {
    offsetXEmu: offsetOf(xml, POSITION_H),
    offsetYEmu: offsetOf(xml, POSITION_V),
    widthEmu: Number(extent?.[1] ?? NaN),
    heightEmu: Number(extent?.[2] ?? NaN),
  }
  return Object.values(place).every(Number.isFinite) ? place : null
}

/** The drawing at the place and size of `placed`, the same picture as the editor holds it; it keeps its bytes but
 *  for the offsets and extents, so an unmoved picture stays byte-identical. */
export function withPlaceOf(xml: string, placed: string): string {
  const place = anchoredPicturePlaceOf(placed)
  return place ? repositionAnchoredPictureXml(xml, place) : xml
}
