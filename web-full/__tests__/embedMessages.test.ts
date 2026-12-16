import { describe, expect, it } from 'vitest'
import { acceptsHostMessage, readHostMessage } from '../embedMessages'

describe('acceptsHostMessage', () => {
  it('accepts only the parent on the same origin', () => {
    const parent = {} as Window
    const self = { origin: 'https://app.test', parent }
    expect(acceptsHostMessage({ origin: 'https://app.test', source: parent }, self)).toBe(true)
    expect(acceptsHostMessage({ origin: 'https://evil.test', source: parent }, self)).toBe(false)
    expect(acceptsHostMessage({ origin: 'https://app.test', source: {} as Window }, self)).toBe(false)
    expect(acceptsHostMessage({ origin: 'https://app.test', source: null }, self)).toBe(false)
  })
})

describe('readHostMessage', () => {
  it('reads open and command', () => {
    const bytes = new ArrayBuffer(4)
    expect(readHostMessage({ type: 'vound:open', name: 'a.docx', bytes })).toEqual({ type: 'vound:open', name: 'a.docx', bytes })
    expect(readHostMessage({ type: 'vound:command', command: 'save' })).toEqual({ type: 'vound:command', command: 'save' })
  })

  it("reads the host's request to take a field's signature picture off, only with the field's id", () => {
    expect(readHostMessage({ type: 'vound:removeSignature', id: 's9' })).toEqual({ type: 'vound:removeSignature', id: 's9' })
    expect(readHostMessage({ type: 'vound:removeSignature' })).toBeNull()
  })

  it('reads a signature to place: the field, its block, the name and the picture at its size', () => {
    const png = new ArrayBuffer(4)
    const insert = { id: 's9', block: { paragraph: 3, scope: 'cell' }, name: 'Max Mustermann', png, widthEmu: 1800000, heightEmu: 450000 }
    expect(readHostMessage({ type: 'vound:insertSignature', ...insert })).toEqual({ type: 'vound:insertSignature', ...insert })
    expect(readHostMessage({ type: 'vound:insertSignature', ...insert, png: 'not bytes' })).toBeNull()
    expect(readHostMessage({ type: 'vound:insertSignature', ...insert, widthEmu: 0 })).toBeNull()
    expect(readHostMessage({ type: 'vound:insertSignature', ...insert, name: '' })).toBeNull()
  })

  it('reads vound:open that keeps the view, for a newer revision of the open document', () => {
    const bytes = new ArrayBuffer(4)
    expect(readHostMessage({ type: 'vound:open', name: 'a.docx', bytes, mode: 'review', keepView: true })).toEqual({ type: 'vound:open', name: 'a.docx', bytes, mode: 'review', keepView: true })
    expect(readHostMessage({ type: 'vound:open', name: 'a.docx', bytes, keepView: 'yes' })).toEqual({ type: 'vound:open', name: 'a.docx', bytes })
  })

  it('reads vound:open with mode review', () => {
    const bytes = new ArrayBuffer(4)
    expect(readHostMessage({ type: 'vound:open', name: 'a.docx', bytes, mode: 'review' })).toEqual({ type: 'vound:open', name: 'a.docx', bytes, mode: 'review' })
    // any other mode opens in normal mode, as without one
    expect(readHostMessage({ type: 'vound:open', name: 'a.docx', bytes, mode: 'edit' })).toEqual({ type: 'vound:open', name: 'a.docx', bytes })
    expect(readHostMessage({ type: 'vound:open', name: 'a.docx', bytes, mode: null })).toEqual({ type: 'vound:open', name: 'a.docx', bytes })
  })

  it('reads vound:open with mode view', () => {
    const bytes = new ArrayBuffer(4)
    expect(readHostMessage({ type: 'vound:open', name: 'a.docx', bytes, mode: 'view' })).toEqual({ type: 'vound:open', name: 'a.docx', bytes, mode: 'view' })
  })

  it('reads a reveal only with its request id and some text, and a page hint only as a page number', () => {
    const reveal = { type: 'vound:reveal', requestId: 'r1', text: 'Ort, Datum' }
    expect(readHostMessage(reveal)).toEqual(reveal)
    expect(readHostMessage({ ...reveal, pageHint: 3, extra: 1 })).toEqual({ ...reveal, pageHint: 3 })
    expect(readHostMessage({ ...reveal, text: '  ' })).toBeNull()
    expect(readHostMessage({ type: 'vound:reveal', text: 'Ort' })).toBeNull()
    expect(readHostMessage({ ...reveal, pageHint: 0 })).toBeNull()
    expect(readHostMessage({ ...reveal, pageHint: 1.5 })).toBeNull()
  })

  it('reads setFieldValue for a paragraph and a cell block', () => {
    const paragraph = { type: 'vound:setFieldValue', requestId: 'r1', block: { paragraph: 4, scope: 'paragraph' }, previous: 'Berlin', value: 'München' }
    expect(readHostMessage(paragraph)).toEqual(paragraph)
    const cellWrite = { type: 'vound:setFieldValue', requestId: 'r2', block: { paragraph: 0, scope: 'cell' }, previous: '', value: '2026' }
    expect(readHostMessage(cellWrite)).toEqual(cellWrite)
    // only the known fields survive
    expect(readHostMessage({ ...cellWrite, extra: 1, block: { paragraph: 0, scope: 'cell', table: 2 } })).toEqual(cellWrite)
  })

  it('reads a gap write, which needs its gap and no previous', () => {
    const gapWrite = { type: 'vound:setFieldValue', requestId: 'r3', block: { paragraph: 2, scope: 'paragraph' }, value: 'Leipzig', replaces: 'gap', gap: { before: 't ', after: '.' } }
    expect(readHostMessage(gapWrite)).toEqual(gapWrite)
    expect(readHostMessage({ ...gapWrite, previous: 'x', gap: { before: '', after: '', extra: 1 } })).toEqual({ ...gapWrite, gap: { before: '', after: '' } })
    expect(readHostMessage({ ...gapWrite, gap: undefined })).toBeNull()
    expect(readHostMessage({ ...gapWrite, gap: { before: 't ' } })).toBeNull()
    expect(readHostMessage({ ...gapWrite, value: null })).toBeNull()
  })

  it('reads setFieldStyle over a field\'s text or its gap, with the style\'s known properties', () => {
    const byText = { type: 'vound:setFieldStyle', requestId: 'r1', block: { paragraph: 4, scope: 'paragraph' }, previous: 'Berlin', style: { fontFamily: 'Arial', fontSize: 10.5 } }
    expect(readHostMessage(byText)).toEqual(byText)
    expect(readHostMessage({ ...byText, replaces: 'wholeField' })).toEqual({ ...byText, replaces: 'wholeField' })
    expect(readHostMessage({ ...byText, formText: 2 })).toEqual({ ...byText, formText: 2 })
    expect(readHostMessage({ ...byText, formText: -1 })).toEqual(byText)
    const byGap = { type: 'vound:setFieldStyle', requestId: 'r2', block: { paragraph: 0, scope: 'cell' }, replaces: 'gap', gap: { before: '', after: '' }, style: {} }
    expect(readHostMessage(byGap)).toEqual(byGap)
    expect(readHostMessage({ ...byText, style: { fontSize: 12, bold: true } })).toEqual({ ...byText, style: { fontSize: 12 } })
  })

  it('reads the alignments and a size of null in setFieldStyle, and rejects an alignment Word does not take here', () => {
    const restyle = { type: 'vound:setFieldStyle', requestId: 'r1', block: { paragraph: 4, scope: 'cell' }, previous: 'a', style: { fontSize: null, alignment: 'center', verticalAlignment: 'bottom' } }
    expect(readHostMessage(restyle)).toEqual(restyle)
    expect(readHostMessage({ ...restyle, style: { alignment: 'justify' } })).toBeNull()
    expect(readHostMessage({ ...restyle, style: { verticalAlignment: 'middle' } })).toBeNull()
  })

  it('rejects setFieldStyle without a style or with a face or size Word cannot hold', () => {
    const valid = { type: 'vound:setFieldStyle', requestId: 'r1', block: { paragraph: 4, scope: 'paragraph' }, previous: 'a', style: { fontSize: 12 } }
    expect(readHostMessage({ ...valid, style: undefined })).toBeNull()
    expect(readHostMessage({ ...valid, style: { fontSize: 0 } })).toBeNull()
    expect(readHostMessage({ ...valid, style: { fontSize: 1639 } })).toBeNull()
    expect(readHostMessage({ ...valid, style: { fontSize: 10.25 } })).toBeNull()
    expect(readHostMessage({ ...valid, style: { fontFamily: '' } })).toBeNull()
    expect(readHostMessage({ ...valid, style: { fontFamily: 'A'.repeat(32) } })).toBeNull()
    expect(readHostMessage({ ...valid, previous: undefined })).toBeNull()
  })

  it('rejects setFieldValue with a negative paragraph or a non-string previous', () => {
    const valid = { type: 'vound:setFieldValue', requestId: 'r1', block: { paragraph: 4, scope: 'paragraph' }, previous: 'a', value: 'b' }
    expect(readHostMessage({ ...valid, block: { paragraph: -1, scope: 'paragraph' } })).toBeNull()
    expect(readHostMessage({ ...valid, block: { paragraph: 1.5, scope: 'paragraph' } })).toBeNull()
    expect(readHostMessage({ ...valid, block: { paragraph: 4, scope: 'row' } })).toBeNull()
    expect(readHostMessage({ ...valid, block: null })).toBeNull()
    expect(readHostMessage({ ...valid, previous: null })).toBeNull()
    expect(readHostMessage({ ...valid, previous: 3 })).toBeNull()
    expect(readHostMessage({ ...valid, value: undefined })).toBeNull()
    expect(readHostMessage({ ...valid, requestId: 7 })).toBeNull()
  })

  it('reads settleField', () => {
    expect(readHostMessage({ type: 'vound:settleField', block: { paragraph: 2, scope: 'paragraph' } })).toEqual({ type: 'vound:settleField', block: { paragraph: 2, scope: 'paragraph' } })
    expect(readHostMessage({ type: 'vound:settleField', block: { paragraph: 2 } })).toBeNull()
    expect(readHostMessage({ type: 'vound:reopenField', block: { paragraph: 2, scope: 'cell' } })).toEqual({ type: 'vound:reopenField', block: { paragraph: 2, scope: 'cell' } })
  })

  it('reads placeCaret', () => {
    expect(readHostMessage({ type: 'vound:placeCaret', block: { paragraph: 2, scope: 'cell' } })).toEqual({ type: 'vound:placeCaret', block: { paragraph: 2, scope: 'cell' } })
    expect(readHostMessage({ type: 'vound:placeCaret', block: { paragraph: '2', scope: 'cell' } })).toBeNull()
    expect(readHostMessage({ type: 'vound:placeCaret' })).toBeNull()
  })

  it('reads markers with label and actions, defaulting both when absent', () => {
    const labelled = { id: 'slot:s1', paragraph: 3, scope: 'cell', tone: 'proposed', label: 'Ort', actions: ['accept', 'reject', 'fill', 'ask', 'restore'] }
    expect(readHostMessage({ type: 'vound:markers', markers: [labelled] })).toEqual({ type: 'vound:markers', markers: [labelled] })
    const bare = { id: 'slot:s2', paragraph: 5, scope: 'paragraph', tone: 'gap' }
    expect(readHostMessage({ type: 'vound:markers', markers: [bare] })).toEqual({ type: 'vound:markers', markers: [{ ...bare, label: 'slot:s2', actions: [] }] })
  })

  it('reads an otherParty marker', () => {
    const marker = { id: 'slot:s1', paragraph: 3, scope: 'paragraph', tone: 'otherParty', label: 'Ort', actions: ['ask'] }
    expect(readHostMessage({ type: 'vound:markers', markers: [marker] })).toEqual({ type: 'vound:markers', markers: [marker] })
  })

  it('drops only the actions it does not know, so a newer host keeps the buttons this editor has', () => {
    const marker = { id: 'slot:s1', paragraph: 3, scope: 'cell', tone: 'proposed', label: 'Ort', actions: ['accept'] }
    expect(readHostMessage({ type: 'vound:markers', markers: [{ ...marker, actions: ['accept', 'delete', 7, 'blank'] }] })).toEqual({
      type: 'vound:markers',
      markers: [{ ...marker, actions: ['accept', 'blank'] }],
    })
  })

  it('reads the sign and unsign actions and their titles', () => {
    const marker = { id: 'slot:s1', paragraph: 3, scope: 'cell', tone: 'gap', label: 'Unterschrift', actions: ['sign', 'unsign'], actionTitles: { sign: 'Sign', unsign: 'Remove signature' } }
    expect(readHostMessage({ type: 'vound:markers', markers: [marker] })).toEqual({ type: 'vound:markers', markers: [marker] })
  })

  it('reads the titles the host gives the buttons, and keeps only text titles of known actions', () => {
    const marker = { id: 'slot:s1', paragraph: 3, scope: 'cell', tone: 'proposed', label: 'Ort', actions: ['accept', 'blank'] }
    const actionTitles = { blank: 'Mark as intentionally blank', accept: 'Accept', delete: 'Delete', reject: 4 }
    expect(readHostMessage({ type: 'vound:markers', markers: [{ ...marker, actionTitles }] })).toEqual({
      type: 'vound:markers',
      markers: [{ ...marker, actionTitles: { blank: 'Mark as intentionally blank', accept: 'Accept' } }],
    })
    expect(readHostMessage({ type: 'vound:markers', markers: [{ ...marker, actionTitles: 'Accept' }] })).toEqual({
      type: 'vound:markers',
      markers: [marker],
    })
  })

  it('rejects a marker whose actions or label are not what they must be', () => {
    const marker = { id: 'slot:s1', paragraph: 3, scope: 'cell', tone: 'proposed', label: 'Ort', actions: ['accept'] }
    expect(readHostMessage({ type: 'vound:markers', markers: [{ ...marker, actions: 'accept' }] })).toBeNull()
    expect(readHostMessage({ type: 'vound:markers', markers: [{ ...marker, label: 4 }] })).toBeNull()
  })

  it('reads markers, scrollTo and focus, and rejects a malformed marker', () => {
    const marker = { id: 'slot:s1', paragraph: 3, scope: 'cell', tone: 'conditional', label: 'Datum', actions: ['accept'] }
    expect(readHostMessage({ type: 'vound:markers', markers: [marker] })).toEqual({ type: 'vound:markers', markers: [marker] })
    expect(readHostMessage({ type: 'vound:markers', markers: [] })).toEqual({ type: 'vound:markers', markers: [] })
    const withOne = (patch: object) => readHostMessage({ type: 'vound:markers', markers: [marker, { ...marker, ...patch }] })
    expect(withOne({ paragraph: 1.5 })).toBeNull()
    expect(withOne({ paragraph: -1 })).toBeNull()
    expect(withOne({ paragraph: '3' })).toBeNull()
    expect(withOne({ tone: 'pink' })).toBeNull()
    expect(withOne({ scope: 'row' })).toBeNull()
    expect(withOne({ id: 7 })).toBeNull()
    expect(readHostMessage({ type: 'vound:markers', markers: [{ paragraph: 3, scope: 'cell', tone: 'gap' }] })).toBeNull()
    expect(readHostMessage({ type: 'vound:markers', markers: 'none' })).toBeNull()
    expect(readHostMessage({ type: 'vound:markers', markers: [null] })).toBeNull()

    expect(readHostMessage({ type: 'vound:scrollTo', id: 'slot:s2' })).toEqual({ type: 'vound:scrollTo', id: 'slot:s2' })
    expect(readHostMessage({ type: 'vound:scrollTo', id: null })).toBeNull()
    expect(readHostMessage({ type: 'vound:focus', id: 'slot:s2' })).toEqual({ type: 'vound:focus', id: 'slot:s2' })
    expect(readHostMessage({ type: 'vound:focus', id: null })).toEqual({ type: 'vound:focus', id: null })
    expect(readHostMessage({ type: 'vound:focus' })).toBeNull()
  })

  it('keeps only the known marker fields', () => {
    const msg = readHostMessage({ type: 'vound:markers', markers: [{ id: 'a', paragraph: 0, scope: 'paragraph', tone: 'gap', label: 'A', actions: [], extra: 1 }] })
    expect(msg).toEqual({ type: 'vound:markers', markers: [{ id: 'a', paragraph: 0, scope: 'paragraph', tone: 'gap', label: 'A', actions: [] }] })
  })

  it("keeps a marker's entry: a box line, or text the reviewer wrote outside a field; drops an unknown one", () => {
    const base = { id: 'o', paragraph: 3, scope: 'paragraph', tone: 'conditional', label: 'o', actions: [] }
    for (const entry of ['toggle', 'ownText'] as const) {
      expect(readHostMessage({ type: 'vound:markers', markers: [{ ...base, entry }] })).toEqual({
        type: 'vound:markers',
        markers: [{ ...base, entry }],
      })
    }
    expect(readHostMessage({ type: 'vound:markers', markers: [{ ...base, entry: 'mine' }] })).toEqual({
      type: 'vound:markers',
      markers: [base],
    })
  })

  it('ignores anything else', () => {
    expect(readHostMessage(null)).toBeNull()
    expect(readHostMessage('vound:open')).toBeNull()
    expect(readHostMessage({ type: 'vound:open', name: 'a.docx', bytes: 'not bytes' })).toBeNull()
    expect(readHostMessage({ type: 'vound:open', bytes: new ArrayBuffer(1) })).toBeNull()
    expect(readHostMessage({ type: 'vound:command', command: 'print' })).toBeNull()
    expect(readHostMessage({ type: 'vound:command', command: 'save-as' })).toBeNull()
    expect(readHostMessage({ type: 'other' })).toBeNull()
  })
})
