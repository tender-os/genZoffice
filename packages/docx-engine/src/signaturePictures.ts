// Vound fork: VOUND's signature pictures in the saved file. The editor's paragraph says which signatures it holds
// and where; its original XML, kept for its form fields, is brought to that: a signature moved or resized gets its
// new place in its own drawing, a deleted one goes, and one the XML does not hold goes in where the editor shows it.
// That one is new since the last save (a sign press, a paste) or came back with undo.
//
// A new run goes in front of the character that follows the picture in the editor, and in front of a legacy text
// field or a content control that holds this character, as 10x's Word fill places it
// (convex-lib/docxSlotFill/core/slotSignaturePicture.ts): Word drops a picture inside either.

import { NEW_PICTURE_TOKEN_PREFIX, xmlSegments } from './generate'
import { decodeEntities } from './parse-xml-text'
import {
  isVoundSignatureDrawing,
  signatureDrawingId,
  VOUND_SIGNATURE_NAME,
  withPlaceOf,
} from './repositionAnchoredPicture'
import { wtTextOf } from './text-patch'
import { EMPTY_CONTROL_TEXT, type Run } from './types'

type Segment = { start: number; end: number }

const segmentsOf = (xml: string, tag: string) => xmlSegments(xml, tag, 0, xml.length)
const isInside = (at: number, segments: readonly Segment[]) =>
  segments.some(({ start, end }) => start < at && at < end)
const insertAt = (xml: string, at: number, inserted: string) =>
  xml.slice(0, at) + inserted + xml.slice(at)

/** what a paragraph's text is made of: a w:t, or a tab, a break or a hyphen that is an element of its own */
const TEXT_PIECE =
  /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:(?:tab|br|cr|noBreakHyphen|softHyphen)(?:\s[^>]*)?\/?>/g
/** the characters the editor shows for those elements */
// eslint-disable-next-line no-control-regex -- \u001e is a break that clears floats (parse.ts)
const ELEMENT_CHARACTERS = /[\t\n\f\v\u001e\u2011\u00ad]/g

/** `text` is null for an element, which counts as one character */
type TextPiece = { at: number; text: string | null }

/** The text pieces of the paragraph itself: a tab stop in its properties is no tab, and a text box's text belongs
 *  to the box's own paragraphs. */
function textPieces(paraXml: string): TextPiece[] {
  const elsewhere = [...segmentsOf(paraXml, 'w:pPr'), ...segmentsOf(paraXml, 'w:txbxContent')]
  return [...paraXml.matchAll(TEXT_PIECE)]
    .filter((match) => !isInside(match.index, elsewhere))
    .map((match) => ({ at: match.index, text: match[1] ?? null }))
}

const lengthOf = ({ text }: TextPiece) => (text === null ? 1 : decodeEntities(text).length)

/** where in `raw` (XML-escaped) the `count`-th character starts */
const rawIndexOf = (raw: string, count: number) => {
  let index = 0
  for (let seen = 0; seen < count; seen++)
    index = raw[index] === '&' ? raw.indexOf(';', index) + 1 : index + 1
  return index
}

/** The outermost legacy field or run-level content control open at `at`, by the start of its first element. */
function enclosingStart(xml: string, at: number): number | null {
  const runs = segmentsOf(xml, 'w:r')
  const opened: number[] = []
  for (const match of xml
    .slice(0, at)
    .matchAll(/<w:fldChar\b[^>]*w:fldCharType="(begin|end)"|<w:sdt[\s>]|<\/w:sdt>/g)) {
    if (match[0].startsWith('</w:sdt')) opened.pop()
    else if (match[0].startsWith('<w:sdt')) opened.push(match.index)
    else if (match[1] === 'begin')
      opened.push(runs.find((run) => isInside(match.index, [run]))?.start ?? match.index)
    else opened.pop()
  }
  return opened.length > 0 ? opened[0] : null
}

/** the start tag of the run and its properties */
const RUN_HEAD = /^(<w:r(?:\s[^>]*)?>)(<w:rPr>[\s\S]*?<\/w:rPr>|<w:rPr\/>)?/

/** The paragraph XML with `runXml` in front of the piece, `within` characters into its text. The run that holds the
 *  piece is split when it holds something before that point, both halves keeping its properties. */
function withRunBefore(paraXml: string, runXml: string, { at, text }: TextPiece, within: number) {
  const run = segmentsOf(paraXml, 'w:r').find((segment) => isInside(at, [segment]))
  if (!run) return insertAt(paraXml, at, runXml)
  const enclosing = enclosingStart(paraXml, run.start)
  if (enclosing !== null) return insertAt(paraXml, enclosing, runXml)
  const [head, open, properties = ''] = RUN_HEAD.exec(paraXml.slice(run.start))!
  const opened = open + properties
  if (within === 0) {
    if (at === run.start + head.length) return insertAt(paraXml, run.start, runXml)
    return insertAt(paraXml, at, `</w:r>${runXml}${opened}`)
  }
  // both halves keep their spaces: the first now ends where the picture stands
  const raw = text ?? ''
  const split = rawIndexOf(raw, within)
  const preserved = '<w:t xml:space="preserve">'
  return (
    paraXml.slice(0, at) +
    `${preserved}${raw.slice(0, split)}</w:t></w:r>${runXml}${opened}${preserved}${raw.slice(split)}</w:t>` +
    paraXml.slice(paraXml.indexOf('</w:t>', at) + '</w:t>'.length)
  )
}

/** the paragraph XML with `runXml` after its content: an empty paragraph, or one whose text ends before the offset */
const withRunAtEnd = (paraXml: string, runXml: string) =>
  paraXml.endsWith('/>')
    ? `${paraXml.slice(0, -2)}>${runXml}</w:p>`
    : insertAt(paraXml, paraXml.lastIndexOf('</w:p>'), runXml)

/**
 * The paragraph XML with `runXml` in front of the character that follows `textBefore`, the editor's text before the
 * picture; tabs, breaks and hyphens count as the characters the editor shows for them. `wholeText` is all the text
 * the editor shows there: when the file holds a tab or a break more or less, which a form field's paragraph keeps,
 * only the characters inside w:t count. A picture after all of the text goes after the paragraph's content.
 */
export function withSignatureRunAt(
  paraXml: string,
  runXml: string,
  textBefore: string,
  wholeText: string,
): string {
  const pieces = textPieces(paraXml)
  const sameText = pieces.reduce((sum, piece) => sum + lengthOf(piece), 0) === wholeText.length
  const counted = sameText ? pieces : pieces.filter(({ text }) => text !== null)
  let left = sameText ? textBefore.length : textBefore.replace(ELEMENT_CHARACTERS, '').length
  for (const piece of counted) {
    const length = lengthOf(piece)
    if (left < length) return withRunBefore(paraXml, runXml, piece, left)
    left -= length
  }
  return withRunAtEnd(paraXml, runXml)
}

/** the run around the drawing when it holds nothing else, else the drawing */
function drawingWithItsRun(xml: string, drawing: Segment): Segment {
  const run = segmentsOf(xml, 'w:r').find((segment) => isInside(drawing.start, [segment]))
  if (!run) return drawing
  const head = RUN_HEAD.exec(xml.slice(run.start))![0].length
  const alone = drawing.start === run.start + head && xml.slice(drawing.end, run.end) === '</w:r>'
  return alone ? run : drawing
}

const signaturesOf = (xml: string) =>
  segmentsOf(xml, 'w:drawing').filter(({ start, end }) =>
    isVoundSignatureDrawing(xml.slice(start, end)),
  )

/** The paragraph XML with `runXml` as its first content, after the `before` signatures the editor shows first. Text
 *  the picture stands in front of may begin with a tab, a break or a field: the picture stays in front of it. */
function withRunAtStart(paraXml: string, runXml: string, before: number) {
  const open = /<w:p(?:\s[^>]*)?>/.exec(paraXml)
  if (!open || open[0].endsWith('/>')) return withRunAtEnd(paraXml, runXml)
  let at = open.index + open[0].length
  const [properties] = segmentsOf(paraXml, 'w:pPr')
  if (properties?.start === at) at = properties.end
  const leading = signaturesOf(paraXml).map((drawing) => drawingWithItsRun(paraXml, drawing))
  for (const signature of leading.slice(0, before)) if (signature.start === at) at = signature.end
  return insertAt(paraXml, at, runXml)
}

const signatureXmlOf = (run: Run) => {
  const xml = run.image?.xml ?? ''
  return isVoundSignatureDrawing(xml) ? xml : null
}

/** whether `xml` is a signature picture the review editor placed and no save has written yet */
export const isNewSignatureDrawing = (xml: string) =>
  isVoundSignatureDrawing(xml) && xml.includes(NEW_PICTURE_TOKEN_PREFIX)

/** the text a run has in the paragraph's text pieces: an emptied control's filler is none, and a checkbox control's
 *  glyph is a w:t of its own, which wtTextOf leaves out */
const pieceText = (run: Run) =>
  (run.sdtCheckboxXml ? run.text : wtTextOf(run)).replaceAll(EMPTY_CONTROL_TEXT, '')
const textOf = (runs: ReadonlyArray<Run>) => runs.map(pieceText).join('')

/** the drawing ids of the signatures among the runs */
export const signatureIdsOf = (runs: ReadonlyArray<Run>) =>
  runs.flatMap((run) => signatureDrawingId(signatureXmlOf(run) ?? '') ?? [])

/**
 * The paragraph XML with VOUND's signatures as the editor's `runs` show them. `shown` are the drawing ids of the
 * signatures the parser gave the editor from here: only those can have been deleted. Any other signature of the
 * paragraph, one inside a text box or whose picture is missing, stays as it is.
 */
export function withParagraphSignatures(
  paraXml: string,
  runs: ReadonlyArray<Run>,
  shown: ReadonlyArray<string>,
): string {
  const inFile = new Set<Run>()
  const runOf = (id: string | undefined) =>
    runs.find((run) => !inFile.has(run) && signatureDrawingId(signatureXmlOf(run) ?? '') === id)
  const edits = signaturesOf(paraXml).flatMap((drawing) => {
    const xml = paraXml.slice(drawing.start, drawing.end)
    const id = signatureDrawingId(xml)
    const run = id === undefined ? undefined : runOf(id)
    if (run) {
      inFile.add(run)
      return [{ ...drawing, xml: withPlaceOf(xml, run.image?.xml ?? '') }]
    }
    return id !== undefined && shown.includes(id)
      ? [{ ...drawingWithItsRun(paraXml, drawing), xml: '' }]
      : []
  })
  let out = edits
    .reverse()
    .reduce((xml, edit) => xml.slice(0, edit.start) + edit.xml + xml.slice(edit.end), paraXml)
  const wholeText = textOf(runs)
  runs.forEach((run, index) => {
    const xml = signatureXmlOf(run)
    if (xml === null || inFile.has(run)) return
    const before = runs.slice(0, index)
    const runXml = `<w:r>${run.rawRPr ?? ''}${xml}</w:r>`
    out = before.every((earlier) => signatureXmlOf(earlier) !== null)
      ? withRunAtStart(out, runXml, before.length)
      : withSignatureRunAt(out, runXml, textOf(before), wholeText)
  })
  return out
}

/** the paragraph XML without VOUND's signatures */
export const withoutSignatures = (paraXml: string) =>
  paraXml.includes(VOUND_SIGNATURE_NAME)
    ? withParagraphSignatures(
        paraXml,
        [],
        signaturesOf(paraXml).flatMap(
          ({ start, end }) => signatureDrawingId(paraXml.slice(start, end)) ?? [],
        ),
      )
    : paraXml

/** What the editor shows of a table cell: the runs of each of the cell's own paragraphs, null for one it does not
 *  show, and the drawing ids of the signatures the parser gave it there. */
export type CellSignatures = {
  paragraphs: ReadonlyArray<ReadonlyArray<Run> | null>
  shown: ReadonlyArray<string>
}

/** the cell's own paragraphs, not those of a table nested in it */
function cellParagraphs(tableXml: string, cell: Segment) {
  const nested = xmlSegments(tableXml, 'w:tbl', cell.start, cell.end)
  return xmlSegments(tableXml, 'w:p', cell.start + 1, cell.end).filter(
    ({ start }) => !isInside(start, nested),
  )
}

/** The table's XML with VOUND's signatures as the editor shows them. `cells[row][cell]` follows the document order
 *  of w:tr and w:tc, as patchTableCellTexts does; null for a cell the editor does not show. */
export function withTableSignatures(
  tableXml: string,
  cells: ReadonlyArray<ReadonlyArray<CellSignatures | null>>,
): string {
  const edits = segmentsOf(tableXml, 'w:tr').flatMap((row, r) =>
    xmlSegments(tableXml, 'w:tc', row.start, row.end).flatMap((cell, c) => {
      const signatures = cells[r]?.[c]
      if (!signatures) return []
      return cellParagraphs(tableXml, cell).flatMap(({ start, end }, i) => {
        const runs = signatures.paragraphs[i]
        if (!runs) return []
        const xml = withParagraphSignatures(tableXml.slice(start, end), runs, signatures.shown)
        return [{ start, end, xml }]
      })
    }),
  )
  return edits
    .reverse()
    .reduce((xml, edit) => xml.slice(0, edit.start) + edit.xml + xml.slice(edit.end), tableXml)
}

/** The signature's drawing under a placeholder: the save writes its picture and mints its ids again
 *  (SaveOptions.newPictures). */
export const withPicturePlaceholder = (xml: string, placeholder: string) =>
  xml
    .replace(/(<(?:wp:docPr|pic:cNvPr)\b[^>]*\bid=")[^"]*"/g, `$1${placeholder}"`)
    .replace(/(\br:embed=")[^"]*"/g, `$1${placeholder}"`)
