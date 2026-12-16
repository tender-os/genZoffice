// Vound fork: the signature picture the review editor placed itself at a sign press, written into the file by the
// save after it. Once saved, the editor reopens the saved bytes and the picture is an existing one, which a later
// move only repositions (withSignaturePlaces). The text patch that keeps a field paragraph's fields leaves run
// pictures out, so the new picture's run goes into the patched XML here: in front of the signer's name, and in
// front of a legacy text field or a content control that holds the name, as 10x's Word fill places it
// (convex-lib/docxSlotFill/core/slotSignaturePicture.ts): Word drops a picture inside either.

import { NEW_PICTURE_TOKEN_PREFIX, xmlSegments } from './generate'
import { decodeEntities } from './parse-xml-text'
import { isVoundSignatureDrawing } from './repositionAnchoredPicture'
import { wtTextOf } from './text-patch'
import { EMPTY_CONTROL_TEXT, type Run } from './types'

const RUN_OPEN = /<w:r(?=[\s>])/g
const TEXT = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g
const TEXT_BOX = /<w:txbxContent\b[\s\S]*?<\/w:txbxContent>/g

/** The w:t elements of the paragraph itself: a text box's text belongs to the box's own paragraphs. Word writes a
 *  text box twice (the drawing and its VML fallback), and neither copy is text of the paragraph that anchors it. */
const ownTexts = (xml: string) => {
  const boxes = [...xml.matchAll(TEXT_BOX)].map((box) => [box.index, box.index + box[0].length])
  return [...xml.matchAll(TEXT)].filter(
    (text) => !boxes.some(([start, end]) => text.index > start && text.index < end),
  )
}

/** the start of the last `<w:r>` before `at` */
const runStartBefore = (xml: string, at: number) => {
  let start = -1
  for (const match of xml.slice(0, at).matchAll(RUN_OPEN)) start = match.index
  return start
}

/** where in `raw` (XML-escaped) the `count`-th character starts */
const rawIndexOf = (raw: string, count: number) => {
  let index = 0
  for (let seen = 0; seen < count; seen++)
    index = raw[index] === '&' ? raw.indexOf(';', index) + 1 : index + 1
  return index
}

/** The outermost legacy field or run-level content control open at `at`, by the start of its first element. */
function enclosingStart(xml: string, at: number): number | null {
  const opened: number[] = []
  const before = xml.slice(0, at)
  for (const match of before.matchAll(
    /<w:fldChar\b[^>]*w:fldCharType="(begin|end)"|<w:sdt[\s>]|<\/w:sdt>/g,
  )) {
    if (match[0].startsWith('</w:sdt')) opened.pop()
    else if (match[0].startsWith('<w:sdt')) opened.push(match.index)
    else if (match[1] === 'begin') opened.push(runStartBefore(xml, match.index))
    else opened.pop()
  }
  return opened.length > 0 ? opened[0] : null
}

/** the paragraph XML with `runXml` after its content: an empty paragraph, or one whose text ends before the offset */
const withRunAtEnd = (paraXml: string, runXml: string) =>
  paraXml.endsWith('/>')
    ? `${paraXml.slice(0, -2)}>${runXml}</w:p>`
    : paraXml.slice(0, paraXml.lastIndexOf('</w:p>')) + runXml + '</w:p>'

/**
 * The paragraph XML with `runXml` in front of the character at `textOffset` of its w:t text. A run that holds text
 * before that character is split in two, both halves keeping its properties. When the text ends before the offset,
 * or the paragraph has none, the run goes after the paragraph's content.
 */
export function withSignatureRunAt(paraXml: string, runXml: string, textOffset: number): string {
  let passed = 0
  for (const match of ownTexts(paraXml)) {
    const raw = match[1]
    const length = decodeEntities(raw).length
    if (textOffset >= passed + length) {
      passed += length
      continue
    }
    const runStart = runStartBefore(paraXml, match.index)
    const enclosing = enclosingStart(paraXml, runStart)
    if (enclosing !== null) return paraXml.slice(0, enclosing) + runXml + paraXml.slice(enclosing)
    const runOpen = /^<w:r(?:\s[^>]*)?>/.exec(paraXml.slice(runStart))![0]
    const properties =
      /^<w:rPr>[\s\S]*?<\/w:rPr>|^<w:rPr\/>/.exec(paraXml.slice(runStart + runOpen.length))?.[0] ??
      ''
    const within = textOffset - passed
    if (within === 0) {
      // the name starts this w:t: what the run holds before it (a label, a tab) stays in a run of its own
      if (match.index === runStart + runOpen.length + properties.length)
        return paraXml.slice(0, runStart) + runXml + paraXml.slice(runStart)
      return (
        paraXml.slice(0, match.index) +
        '</w:r>' +
        runXml +
        runOpen +
        properties +
        paraXml.slice(match.index)
      )
    }
    // both halves keep their spaces: the first now ends where the name starts
    const split = rawIndexOf(raw, within)
    const preserved = '<w:t xml:space="preserve">'
    return (
      paraXml.slice(0, match.index) +
      `${preserved}${raw.slice(0, split)}</w:t></w:r>` +
      runXml +
      `${runOpen}${properties}${preserved}${raw.slice(split)}</w:t>` +
      paraXml.slice(match.index + match[0].length)
    )
  }
  return withRunAtEnd(paraXml, runXml)
}

/** whether `xml` is a signature picture the review editor placed and no save has written yet */
export const isNewSignatureDrawing = (xml: string) =>
  isVoundSignatureDrawing(xml) && xml.includes(NEW_PICTURE_TOKEN_PREFIX)

/** the text a run puts into w:t: tabs and breaks are elements of their own, an emptied control's filler is none,
 *  and a checkbox control's glyph is a w:t of its own, which wtTextOf leaves out */
const wtText = (run: Run) =>
  (run.sdtCheckboxXml ? run.text : wtTextOf(run))
    .replace(/[\t\n]/g, '')
    .replaceAll(EMPTY_CONTROL_TEXT, '')
const wtLength = (run: Run) => wtText(run).length

/**
 * The patched field paragraph with each new signature picture of its runs in front of the text that follows it.
 * A picture whose text is not found goes after the paragraph's content, for the reviewer to move.
 */
export function withNewSignaturePictures(paraXml: string, runs: ReadonlyArray<Run>): string {
  let out = paraXml
  let offset = 0
  for (const run of runs) {
    const xml = run.image?.xml ?? ''
    const placeholder = isNewSignatureDrawing(xml) ? /r:embed="([^"]+)"/.exec(xml)?.[1] : undefined
    // a cell paragraph rewritten from its runs already holds the picture, under the same placeholder
    if (placeholder && !out.includes(`r:embed="${placeholder}"`))
      out = withSignatureRunAt(out, `<w:r>${run.rawRPr ?? ''}${xml}</w:r>`, offset)
    offset += wtLength(run)
  }
  return out
}

const paragraphText = (xml: string) =>
  ownTexts(xml)
    .map((match) => decodeEntities(match[1]))
    .join('')

/**
 * The table's XML, kept to keep its fields, with each new signature picture of its paragraphs added. `paragraphs`
 * are the runs of the table's paragraphs in document order; each one with a new picture is found in the XML by its
 * text, the nth paragraph with that text for the nth such paragraph of the editor's table.
 */
export function withNewTableSignaturePictures(
  tableXml: string,
  paragraphs: ReadonlyArray<ReadonlyArray<Run>>,
): string {
  // the table's paragraphs, not those of the text boxes they anchor
  const xmlParagraphs = xmlSegments(tableXml, 'w:p', 0, tableXml.length).map(({ start, end }) => ({
    start,
    end,
    xml: tableXml.slice(start, end),
  }))
  const replaced = new Map<number, string>()
  const seen = new Map<string, number>()
  for (const runs of paragraphs) {
    const text = runs.map(wtText).join('')
    const occurrence = seen.get(text) ?? 0
    seen.set(text, occurrence + 1)
    if (!runs.some((run) => isNewSignatureDrawing(run.image?.xml ?? ''))) continue
    const target = xmlParagraphs.filter((paragraph) => paragraphText(paragraph.xml) === text)[
      occurrence
    ]
    if (target) replaced.set(target.start, withNewSignaturePictures(target.xml, runs))
  }
  let out = tableXml
  for (const paragraph of [...xmlParagraphs].reverse()) {
    const next = replaced.get(paragraph.start)
    if (next !== undefined) out = out.slice(0, paragraph.start) + next + out.slice(paragraph.end)
  }
  return out
}
