// The host's vound:insertSignature: VOUND's signature picture goes into the field at the press, in front of the
// signer's name, as 10x's Word fill places it (convex-lib/docxSlotFill/core/slotSignaturePicture.ts): a floating
// picture anchored to the name's first character, standing on the name's line at the size the host gives. The
// reviewer sees it at once and can move it; the host's next save writes it into the file
// (packages/docx-engine/src/newSignaturePicture.ts). Before, a server step placed it on the saved revision, and the
// reviewer waited for that save and the server's render before the picture showed. A field whose text does not hold
// the name once (a line another field filled, an empty field signed without a line) gets the picture at its start:
// the reviewer moves it where it belongs. One undoable step, written as the host's, so it reports no field edit.
import { PASTED_SIGNATURE_TITLE, VOUND_SIGNATURE_NAME } from '@genoffice/docx-engine'
import type { Node as PmNode, Schema } from '@tiptap/pm/model'
import type { EditorView } from '@tiptap/pm/view'
import { nextSignaturePictureToken } from '../apps/docs/src/renderer/editor/convert'
import { isPastedSignature, isVoundSignature } from '../apps/docs/src/renderer/editor/signature-picture'
import type { BlockRef } from './embed-protocol'
import { fieldTextPlace, HOST_WRITE_META } from './fieldWrite'
import { locateBlock } from './markers'

/** the signer's picture at the size the host gives it */
export type SignatureImage = { png: ArrayBuffer; widthEmu: number; heightEmu: number }
export type SignatureInsert = SignatureImage & {
  block: BlockRef
  /** the signer's name as the field shows it; the picture goes in front of its first character */
  name: string
}
/** where a picture sits from the character it is anchored to, and whether it belongs to no field */
type PicturePlace = { offsetXEmu: number; offsetYEmu: number; pasted: boolean }

export const EMU_PER_PX = 9525
/** pixels to two places, as the parser gives a picture's size */
const pxOf = (emu: number) => Math.round((emu / EMU_PER_PX) * 100) / 100
const NS = {
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}

/** The fill's drawing, with the picture's relationship and ids left to the save (resolveNewPictures). It declares
 *  each namespace it uses, so it stands in a document whose root declares none of them. */
const signatureDrawingXml = (token: string, cx: number, cy: number, place: PicturePlace) =>
  '<w:drawing>' +
  `<wp:anchor xmlns:wp="${NS.wp}" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
  '<wp:simplePos x="0" y="0"/>' +
  `<wp:positionH relativeFrom="character"><wp:posOffset>${place.offsetXEmu}</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="line"><wp:posOffset>${place.offsetYEmu}</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
  `<wp:docPr id="${token}" name="${VOUND_SIGNATURE_NAME}" descr="Unterschrift"${place.pasted ? ` title="${PASTED_SIGNATURE_TITLE}"` : ''}/>` +
  `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${NS.a}" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
  `<a:graphic xmlns:a="${NS.a}"><a:graphicData uri="${NS.pic}">` +
  `<pic:pic xmlns:pic="${NS.pic}"><pic:nvPicPr><pic:cNvPr id="${token}" name="${VOUND_SIGNATURE_NAME}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip xmlns:r="${NS.r}" r:embed="${token}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
  '</a:graphicData></a:graphic></wp:anchor></w:drawing>'

function pngDataUrl(png: ArrayBuffer) {
  let binary = ''
  for (const byte of new Uint8Array(png)) binary += String.fromCharCode(byte)
  return `data:image/png;base64,${btoa(binary)}`
}

/** the attributes the parser gives the fill's signature picture (convert.ts runsToNodes) */
function signatureAttrs(image: SignatureImage, place: PicturePlace) {
  const cx = Math.round(image.widthEmu)
  const cy = Math.round(image.heightEmu)
  return {
    dataUrl: pngDataUrl(image.png),
    widthPx: pxOf(cx),
    heightPx: pxOf(cy),
    xml: signatureDrawingXml(nextSignaturePictureToken(), cx, cy, place),
    wrap: 'front',
    offsetXEmu: place.offsetXEmu,
    offsetYEmu: place.offsetYEmu,
    relV: 'line',
    relH: null,
    wrapDistTopEmu: 0,
    wrapDistBottomEmu: 0,
    wrapDistLeftEmu: 0,
    wrapDistRightEmu: 0,
    rawRPr: '<w:rPr><w:noProof/></w:rPr>',
  }
}

/** a new signature picture for the document, written into the file by the next save */
export const signaturePicture = (schema: Schema, image: SignatureImage, place: PicturePlace) =>
  schema.nodes.docInlineImage.create(signatureAttrs(image, place))

/** the marks of a legacy field's text, inside which Word drops a picture */
const FIELD_MARKS = new Set(['formTextField', 'instrField'])

/** `at`, or the start of the legacy field whose text runs across it: the save writes the picture in front of such a
 *  field (packages/docx-engine/src/newSignaturePicture.ts), so the editor shows it there from the start */
export function outsideField(doc: PmNode, at: number) {
  const $at = doc.resolve(at)
  const field = $at.nodeAfter?.marks.find((mark) => FIELD_MARKS.has(mark.type.name))
  if (!field || !$at.nodeBefore || !field.isInSet($at.nodeBefore.marks)) return at
  let start = at - $at.textOffset
  for (
    let index = $at.index() - 1;
    index >= 0 && field.isInSet($at.parent.child(index).marks);
    index--
  )
    start -= $at.parent.child(index).nodeSize
  return start
}

/** where the block's first paragraph starts: the block itself, or a cell's first paragraph */
function blockStart(block: { node: PmNode; pos: number }) {
  if (block.node.isTextblock) return block.pos + 1
  let start: number | null = null
  block.node.descendants((node, pos) => {
    if (start === null && node.isTextblock) start = block.pos + 1 + pos + 1
    return start === null
  })
  return start
}

/** where the picture goes: in front of the name, or at the block's start when the name is not there once */
function pictureAt(doc: PmNode, block: { node: PmNode; pos: number }, insert: SignatureInsert) {
  const place = fieldTextPlace(doc, { block: insert.block, previous: insert.name })
  if ('refused' in place) return blockStart(block)
  return place.kind === 'text' ? outsideField(doc, place.from) : place.pos
}

/** Puts the signature picture in front of the name in the block, or at the block's start when the name is not there
 *  once; false only when the block is not found. A block that already shows its signature picture keeps it, and
 *  true says the field is signed; one pasted there (signaturePaste.ts) is not the field's. */
export function insertSignaturePicture(view: EditorView, insert: SignatureInsert): boolean {
  const { doc } = view.state
  const block = locateBlock(doc, insert.block)
  if (!block) return false
  let signed = false
  block.node.descendants((node) => {
    signed ||= isVoundSignature(node) && !isPastedSignature(node)
    return !signed
  })
  if (signed) return true
  const at = pictureAt(doc, block, insert)
  if (at === null) return false
  const above = { offsetXEmu: 0, offsetYEmu: -Math.round(insert.heightEmu), pasted: false }
  const picture = signaturePicture(view.state.schema, insert, above)
  view.dispatch(view.state.tr.insert(at, picture).setMeta(HOST_WRITE_META, true))
  return true
}
