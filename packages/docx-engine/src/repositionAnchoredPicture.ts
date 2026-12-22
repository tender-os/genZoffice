// A floating picture (wp:anchor) the editor moved or resized. VOUND's Word fill writes the signer's signature
// as such a picture, named VoundSignature, and the review lets the reviewer drag it clear of printed text.

/** the name VOUND's Word fill gives the signature picture on wp:docPr and pic:cNvPr */
export const VOUND_SIGNATURE_NAME = 'VoundSignature'

/** whether `xml` is the floating signature picture VOUND's Word fill wrote */
export const isVoundSignatureDrawing = (xml: string) =>
  /<wp:anchor[\s>]/.test(xml) &&
  new RegExp(`<wp:docPr\\b[^>]*\\bname="${VOUND_SIGNATURE_NAME}"`).test(xml)

/** the wp:docPr title of a signature the reviewer pasted anywhere in the document: it belongs to no field */
export const PASTED_SIGNATURE_TITLE = 'VoundPasted'

/** whether `xml` is a signature picture the reviewer pasted anywhere, not a field's own */
export const isPastedSignatureDrawing = (xml: string) =>
  isVoundSignatureDrawing(xml) &&
  new RegExp(`<wp:docPr\\b[^>]*\\btitle="${PASTED_SIGNATURE_TITLE}"`).test(xml)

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

const DRAWING = /<w:drawing[\s>][\s\S]*?<\/w:drawing>/g
const docPrIdOf = (xml: string) => /<wp:docPr\b[^>]*\bid="(\d+)"/.exec(xml)?.[1]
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

/** The XML with each signature picture at the place and size `drawings` give it: the drawing with the same
 *  wp:docPr id keeps its bytes but for the offsets and extents, so an unmoved picture stays byte-identical.
 *  Null when one of them is not found exactly once. */
export function withSignaturePlaces(xml: string, drawings: readonly string[]): string | null {
  let out = xml
  for (const drawing of drawings) {
    const place = anchoredPicturePlaceOf(drawing)
    const id = docPrIdOf(drawing)
    const targets = (out.match(DRAWING) ?? []).filter(
      (target) => isVoundSignatureDrawing(target) && docPrIdOf(target) === id,
    )
    if (!place || id === undefined || targets.length !== 1) return null
    const placed = repositionAnchoredPictureXml(targets[0], place)
    out = out.replace(targets[0], () => placed)
  }
  return out
}

/** a run that holds nothing but one drawing, after its properties */
const DRAWING_RUN =
  /<w:r(?:\s[^>]*)?>(?:<w:rPr\/>|<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?(<w:drawing[\s>](?:(?!<\/w:drawing>)[\s\S])*<\/w:drawing>)<\/w:r>/g

/** the signature drawings the parser showed the editor in a block, at any depth: its runs, or its cells' runs */
function shownSignatures(block: unknown): string[] {
  if (Array.isArray(block)) return block.flatMap(shownSignatures)
  if (typeof block !== 'object' || block === null) return []
  return Object.entries(block).flatMap(([key, value]) =>
    key === 'xml' && typeof value === 'string'
      ? [value].filter(isVoundSignatureDrawing)
      : shownSignatures(value),
  )
}

/** The XML without the signature pictures the reviewer deleted: those the parser showed in `original` that are not
 *  among `drawings`, the ones still in the editor. A patch that keeps a paragraph's or a table's form fields keeps
 *  its drawings too, so a deleted signature would stay in the file. */
export function withoutDeletedSignatures(
  xml: string,
  original: unknown,
  drawings: readonly string[],
): string {
  const kept = new Set(drawings.map(docPrIdOf))
  const deleted = new Set(
    shownSignatures(original)
      .map(docPrIdOf)
      .filter((id) => !kept.has(id)),
  )
  if (deleted.size === 0) return xml
  const isDeleted = (drawing: string) =>
    isVoundSignatureDrawing(drawing) && deleted.has(docPrIdOf(drawing))
  return xml
    .replace(DRAWING_RUN, (run: string, drawing: string) => (isDeleted(drawing) ? '' : run))
    .replace(DRAWING, (drawing) => (isDeleted(drawing) ? '' : drawing))
}
