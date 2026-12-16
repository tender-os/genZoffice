// Vound fork: the signature picture the review editor placed itself at a sign press, written into the file by the
// save after it. Once saved, the editor reopens the saved bytes and the picture is an existing one, which a later
// move only repositions (withSignaturePlaces). The text patch that keeps a field paragraph's fields leaves run
// pictures out, so the new picture's run goes into the patched XML here: in front of the signer's name, and in
// front of a legacy text field or a content control that holds the name, as 10x's Word fill places it
// (convex-lib/docxSlotFill/core/slotSignaturePicture.ts): Word drops a picture inside either.

import { NEW_PICTURE_TOKEN_PREFIX } from './generate'
import { decodeEntities } from './parse-xml-text'
import { isVoundSignatureDrawing } from './repositionAnchoredPicture'
import { wtTextOf } from './text-patch'
import { EMPTY_CONTROL_TEXT, type Run } from './types'

const RUN_OPEN = /<w:r(?=[\s>])/g
const TEXT = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g

/** the start of the last `<w:r>` before `at` */
const runStartBefore = (xml: string, at: number) => {
  let start = -1
  for (const match of xml.slice(0, at).matchAll(RUN_OPEN)) start = match.index
  return start
}

/** where in `raw` (XML-escaped) the `count`-th character starts */
const rawIndexOf = (raw: string, count: number) => {
  let index = 0
  for (let seen = 0; seen < count; seen++) index = raw[index] === '&' ? raw.indexOf(';', index) + 1 : index + 1
  return index
}

/** The outermost legacy field or run-level content control open at `at`, by the start of its first element. */
function enclosingStart(xml: string, at: number): number | null {
  const opened: number[] = []
  const before = xml.slice(0, at)
  for (const match of before.matchAll(/<w:fldChar\b[^>]*w:fldCharType="(begin|end)"|<w:sdt[\s>]|<\/w:sdt>/g)) {
    if (match[0].startsWith('</w:sdt')) opened.pop()
    else if (match[0].startsWith('<w:sdt')) opened.push(match.index)
    else if (match[1] === 'begin') opened.push(runStartBefore(xml, match.index))
    else opened.pop()
  }
  return opened.length > 0 ? opened[0] : null
}

/**
 * The paragraph XML with `runXml` in front of the character at `textOffset` of its w:t text. A run that holds text
 * before that character is split in two, both halves keeping its properties. Null when the text is shorter.
 */
export function withSignatureRunAt(paraXml: string, runXml: string, textOffset: number): string | null {
  let passed = 0
  for (const match of paraXml.matchAll(TEXT)) {
    const raw = match[1]
    const length = decodeEntities(raw).length
    if (textOffset >= passed + length) {
      passed += length
      continue
    }
    const runStart = runStartBefore(paraXml, match.index)
    const enclosing = enclosingStart(paraXml, runStart)
    const within = textOffset - passed
    if (enclosing !== null || within === 0) {
      const at = enclosing ?? runStart
      return paraXml.slice(0, at) + runXml + paraXml.slice(at)
    }
    const runOpen = /^<w:r(?:\s[^>]*)?>/.exec(paraXml.slice(runStart))![0]
    const properties = /^<w:rPr>[\s\S]*?<\/w:rPr>|^<w:rPr\/>/.exec(paraXml.slice(runStart + runOpen.length))?.[0] ?? ''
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
  return null
}

/** whether `xml` is a signature picture the review editor placed and no save has written yet */
export const isNewSignatureDrawing = (xml: string) => isVoundSignatureDrawing(xml) && xml.includes(NEW_PICTURE_TOKEN_PREFIX)

/** the text a run puts into w:t: tabs and breaks are elements of their own, an emptied control's filler is none */
const wtText = (run: Run) => wtTextOf(run).replace(/[\t\n]/g, '').replaceAll(EMPTY_CONTROL_TEXT, '')
const wtLength = (run: Run) => wtText(run).length

/**
 * The patched field paragraph with each new signature picture of its runs in front of the text that follows it.
 * A picture whose place is not found stays out: the server places the requested signature on the saved revision.
 */
export function withNewSignaturePictures(paraXml: string, runs: ReadonlyArray<Run>): string {
  let out = paraXml
  let offset = 0
  for (const run of runs) {
    const xml = run.image?.xml ?? ''
    if (isNewSignatureDrawing(xml)) out = withSignatureRunAt(out, `<w:r>${run.rawRPr ?? ''}${xml}</w:r>`, offset) ?? out
    offset += wtLength(run)
  }
  return out
}

const PARAGRAPH = /<w:p(?=[\s>])[\s\S]*?<\/w:p>/g
const paragraphText = (xml: string) => [...xml.matchAll(TEXT)].map((match) => decodeEntities(match[1])).join('')

/**
 * The table's XML, kept to keep its fields, with each new signature picture of its paragraphs added. `paragraphs`
 * are the runs of the table's paragraphs in document order; each one with a new picture is found in the XML by its
 * text, the nth paragraph with that text for the nth such paragraph of the editor's table.
 */
export function withNewTableSignaturePictures(tableXml: string, paragraphs: ReadonlyArray<ReadonlyArray<Run>>): string {
  const xmlParagraphs = [...tableXml.matchAll(PARAGRAPH)]
  const replaced = new Map<number, string>()
  const seen = new Map<string, number>()
  for (const runs of paragraphs) {
    const text = runs.map(wtText).join('')
    const occurrence = seen.get(text) ?? 0
    seen.set(text, occurrence + 1)
    if (!runs.some((run) => isNewSignatureDrawing(run.image?.xml ?? ''))) continue
    const target = xmlParagraphs.filter((match) => paragraphText(match[0]) === text)[occurrence]
    if (target) replaced.set(target.index, withNewSignaturePictures(target[0], runs))
  }
  let out = tableXml
  for (const match of [...xmlParagraphs].reverse()) {
    const next = replaced.get(match.index)
    if (next !== undefined) out = out.slice(0, match.index) + next + out.slice(match.index + match[0].length)
  }
  return out
}
