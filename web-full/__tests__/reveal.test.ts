// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { EditorState } from '@tiptap/pm/state'
import { EditorView } from '@tiptap/pm/view'
import type { Node as PmNode } from '@tiptap/pm/model'
import { findPassages, matchText, pageOfNode, REVEAL_CLASS, revealKey, revealPassage, revealPlugin } from '../reveal'
import { createRevealQueue } from '../revealQueue'
import { cancelPhasedContent, PHASED_MIN_BLOCKS, setContentPhased } from '../../apps/docs/src/renderer/phased-content'
import { cell, doc, para, table } from './markerSchema'

let view: EditorView | null = null
afterEach(() => {
  view?.destroy()
  view = null
  cancelPhasedContent()
  vi.useRealTimers()
})

const textBetween = (document: PmNode, range: { from: number; to: number }) => document.textBetween(range.from, range.to, '\n')

function viewOf(...blocks: PmNode[]) {
  Element.prototype.scrollIntoView = vi.fn()
  view = new EditorView(document.createElement('div'), {
    state: EditorState.create({ doc: doc(...blocks), plugins: [revealPlugin(() => {})] }),
  })
  return view
}

const marked = (v: EditorView) => [...v.dom.querySelectorAll(`.${REVEAL_CLASS}`)].map((node) => node.textContent).join('')

describe('matchText', () => {
  it('ignores case, whitespace and hyphens, folds ligatures and the quote style', () => {
    expect(matchText('Der „Bieter“ ﬁndet\n das Ange-\nbot')).toBe(matchText('der "bieter" findet das angebot'))
    expect(matchText('  \n- ')).toBe('')
  })
})

describe('findPassages', () => {
  it('finds the exact text', () => {
    const document = doc(para(0, 'Erklärung zur Eignung'), para(1, 'Ort und Datum'))
    const [range] = findPassages(document, 'zur Eignung')
    expect(textBetween(document, range)).toBe('zur Eignung')
  })

  it('finds a passage across a paragraph break and a line hyphenated in the PDF', () => {
    const document = doc(para(0, 'Der Bieter erklärt sein'), para(1, 'Angebot verbindlich.'))
    const [range] = findPassages(document, 'erklärt sein Ange-\nbot verbindlich')
    expect(textBetween(document, range)).toBe('erklärt sein\nAngebot verbindlich')
  })

  it('finds text in a table cell', () => {
    const document = doc(table(cell(para(0, 'Umsatz 2025')), cell(para(1, '1,2 Mio. €'))))
    expect(findPassages(document, 'Umsatz 2025 1,2 Mio. €')).toHaveLength(1)
  })

  it('finds every occurrence, in document order', () => {
    const document = doc(para(0, 'Ort, Datum'), para(1, 'Unterschrift'), para(2, 'Ort, Datum'))
    expect(findPassages(document, 'Ort, Datum').map((range) => range.from)).toEqual([1, 27])
  })

  it('finds nothing for text that is not there, or no text at all', () => {
    const document = doc(para(0, 'Ort, Datum'))
    expect(findPassages(document, 'Unterschrift')).toEqual([])
    expect(findPassages(document, ' - ')).toEqual([])
  })
})

describe('revealPassage', () => {
  it('marks the passage and scrolls it to the middle of the view', () => {
    const v = viewOf(para(0, 'Erklärung zur Eignung'))
    expect(revealPassage(v, { text: 'zur Eignung' }, 'glide', () => 1)).toBe(true)
    expect(marked(v)).toBe('zur Eignung')
    expect(Element.prototype.scrollIntoView).toHaveBeenCalledWith({ block: 'center', behavior: 'smooth' })
  })

  it('takes the occurrence on the page nearest the hint', () => {
    const v = viewOf(para(0, 'Ort, Datum'), para(1, 'Unterschrift'), para(2, 'Ort, Datum'))
    const pageOf = (pos: number) => (pos < 20 ? 1 : 3)
    revealPassage(v, { text: 'Ort, Datum', pageHint: 3 }, 'glide', pageOf)
    expect(revealKey.getState(v.state)!.find().map((mark) => mark.from)).toEqual([27])
    revealPassage(v, { text: 'Ort, Datum', pageHint: 1 }, 'glide', pageOf)
    expect(revealKey.getState(v.state)!.find().map((mark) => mark.from)).toEqual([1])
  })

  it('marks one passage at a time and clears the mark when the text is not there', () => {
    const v = viewOf(para(0, 'Erklärung zur Eignung'), para(1, 'Ort und Datum'))
    revealPassage(v, { text: 'Eignung' }, 'glide', () => 1)
    revealPassage(v, { text: 'Ort und Datum' }, 'glide', () => 1)
    expect(marked(v)).toBe('Ort und Datum')
    expect(revealPassage(v, { text: 'Unterschrift' }, 'glide', () => 1)).toBe(false)
    expect(marked(v)).toBe('')
  })
})

describe('pageOfNode', () => {
  it('counts the page gaps laid out before the node', () => {
    const root = document.createElement('div')
    root.innerHTML = '<p id="a">a</p><div class="page-gap"></div><p id="b">b</p><div class="page-gap"></div><p id="c">c</p>'
    expect(['a', 'b', 'c'].map((id) => pageOfNode(root.querySelector(`#${id}`)!, root))).toEqual([1, 2, 3])
  })
})

describe('createRevealQueue', () => {
  beforeEach(() => { vi.useFakeTimers() })
  const request = (requestId: string, text: string) => ({ type: 'vound:reveal', requestId, text }) as const
  const result = (requestId: string, found: boolean) => ({ type: 'vound:revealResult', requestId, found })

  it('answers a reveal at once while no open is loading', () => {
    const post = vi.fn()
    createRevealQueue(post).reveal(viewOf(para(0, 'Ort und Datum')), request('r1', 'Datum'))
    expect(post.mock.calls).toEqual([[result('r1', true)]])
  })

  const opened = { type: 'vound:opened' }
  function openedQueue() {
    const post = vi.fn()
    const queue = createRevealQueue(post)
    const v = viewOf(para(0, 'Ort und Datum'))
    queue.opening()
    queue.documentChanged(v)
    return { post, queue, v }
  }

  const layOutPages = (queue: ReturnType<typeof createRevealQueue>, v: EditorView) => {
    queue.pagesLaidOut(v)
    vi.advanceTimersByTime(100)
  }

  it('tells the host the opened document is in, once, then answers the reveal that waited when its pages are laid out', () => {
    const post = vi.fn()
    const queue = createRevealQueue(post)
    const v = viewOf(para(0, 'previous document'))
    queue.opening()
    queue.reveal(v, request('r1', 'Datum'))
    queue.reveal(v, request('r2', 'Ort'))
    layOutPages(queue, v)
    expect(post.mock.calls).toEqual([[result('r1', false)]])

    v.dispatch(v.state.tr.replaceWith(0, v.state.doc.content.size, para(0, 'Ort und Datum')))
    queue.documentChanged(v)
    queue.documentChanged(v)
    expect(post.mock.calls).toEqual([[result('r1', false)], [opened]])
    expect(Element.prototype.scrollIntoView).not.toHaveBeenCalled()

    layOutPages(queue, v)
    layOutPages(queue, v)
    expect(post.mock.calls).toEqual([[result('r1', false)], [opened], [result('r2', true)]])
    expect(Element.prototype.scrollIntoView).toHaveBeenCalledTimes(1)
    expect(Element.prototype.scrollIntoView).toHaveBeenCalledWith({ block: 'center', behavior: 'instant' })
  })

  it('holds a reveal sent on vound:opened until the pages are laid out', () => {
    const { post, queue, v } = openedQueue()
    queue.reveal(v, request('r1', 'Datum'))
    expect(post.mock.calls).toEqual([[opened]])
    layOutPages(queue, v)
    expect(post.mock.calls).toEqual([[opened], [result('r1', true)]])
  })

  it('holds a reveal through a layout of a long document whose tail is still loading', () => {
    const { post, queue, v } = openedQueue()
    const content = Array.from({ length: PHASED_MIN_BLOCKS + 1 }, () => ({ type: 'paragraph' }))
    const host = {
      setContent: () => {}, appendNodes: () => {}, isDestroyed: () => false, resetHistory: () => {},
      setLoading: () => {}, getDirty: () => false, setDirty: () => {},
    }
    setContentPhased(host, { type: 'doc', content }, () => {})
    queue.reveal(v, request('r1', 'Datum'))
    layOutPages(queue, v)
    expect(post.mock.calls).toEqual([[opened]])

    cancelPhasedContent()
    layOutPages(queue, v)
    expect(post.mock.calls).toEqual([[opened], [result('r1', true)]])
  })

  it('scrolls once, after the last of several passes that follow each other', () => {
    const { queue, v } = openedQueue()
    queue.reveal(v, request('r1', 'Datum'))
    queue.pagesLaidOut(v)
    vi.advanceTimersByTime(20)
    queue.pagesLaidOut(v)
    vi.advanceTimersByTime(40)
    expect(Element.prototype.scrollIntoView).not.toHaveBeenCalled()
    vi.advanceTimersByTime(20)
    expect(Element.prototype.scrollIntoView).toHaveBeenCalledTimes(1)
  })

  it('jumps while the opened document still settles, glides afterwards', () => {
    const { queue, v } = openedQueue()
    layOutPages(queue, v)
    queue.reveal(v, request('r1', 'Datum'))
    vi.advanceTimersByTime(7000)
    queue.reveal(v, request('r2', 'Ort'))
    expect(vi.mocked(Element.prototype.scrollIntoView).mock.calls).toEqual([
      [{ block: 'center', behavior: 'instant' }],
      [{ block: 'center', behavior: 'smooth' }],
    ])
  })

  it('answers within the 8 seconds the host waits when the pages are never laid out', () => {
    const { post, queue, v } = openedQueue()
    queue.reveal(v, request('r1', 'Unterschrift'))
    vi.advanceTimersByTime(7000)
    expect(post.mock.calls).toEqual([[opened], [result('r1', false)]])
  })

  it('answers a reveal that waited for an open the next open replaced with not found', () => {
    const post = vi.fn()
    const queue = createRevealQueue(post)
    queue.opening()
    queue.reveal(null, request('r1', 'Datum'))
    queue.opening()
    expect(post).toHaveBeenCalledWith(result('r1', false))
  })
})
