// @vitest-environment jsdom
import type { EditorView } from '@tiptap/pm/view'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { createViewHold } from '../viewHold'

let page: HTMLElement
/** the editor as the hold reads it: its document element, with a gap between every two pages */
const view = { get dom() { return page } } as EditorView
const paginated = (pages: number) => {
  page.innerHTML = 'Seite 2' + '<div class="page-gap"></div>'.repeat(pages - 1)
}

// The break: signing opens the newer revision the server wrote. Opening lays the pages out again: for a moment
// the document is one long page, the scroller clamps, and the reviewer saw the pages flash and could land at the
// top of the document instead of at the field they had just signed.

let scroller: HTMLElement
let scrollHeight = 3000
/** jsdom keeps no scroll position: give the scroller one */
function scrollable(element: HTMLElement) {
  let top = 0
  Object.defineProperty(element, 'scrollTop', {
    get: () => top,
    set: (value: number) => {
      top = value
      element.dispatchEvent(new Event('scroll'))
    },
    configurable: true,
  })
  Object.defineProperty(element, 'scrollHeight', { get: () => scrollHeight, configurable: true })
}

beforeEach(() => {
  vi.useFakeTimers()
  document.body.innerHTML = '<main class="editor-scroll"><div class="doc-zoom"><div class="page-wrap"></div></div></main>'
  page = document.querySelector<HTMLElement>('.page-wrap')!
  scroller = document.querySelector<HTMLElement>('.editor-scroll')!
  scrollable(scroller)
  scrollHeight = 3000
  scroller.scrollTop = 1400
  paginated(3)
})
afterEach(() => {
  vi.useRealTimers()
  document.body.innerHTML = ''
})

const stills = () => document.querySelectorAll('.vound-still-view')
const passes = (ms: number) => vi.advanceTimersByTime(ms)

describe('holding the view while a newer revision of the document opens', () => {
  it('covers the view with a still copy of the pages that takes no input', () => {
    createViewHold(document).hold(view)

    expect(stills()).toHaveLength(1)
    const still = stills()[0] as HTMLElement
    expect(still.textContent).toContain('Seite 2')
    expect(still.inert).toBe(true)
    expect(still.getAttribute('aria-hidden')).toBe('true')
  })

  it('keeps the scroller where it was while the pages are laid out again', () => {
    createViewHold(document).hold(view)

    scroller.scrollTop = 0
    expect(scroller.scrollTop).toBe(1400)
  })

  it('lets go once the new document is laid out as before, at the same place', () => {
    const holder = createViewHold(document)
    holder.hold(view)
    // the opened document first lays out as one long page, with the old gap and a new one, then with its gaps
    // back but still taller, each steady for a while
    paginated(4)
    scrollHeight = 3400
    holder.arrived(view)
    passes(1000)
    paginated(3)
    passes(400)
    expect(stills()).toHaveLength(1)

    scrollHeight = 3000
    passes(100)
    expect(stills()).toHaveLength(1)
    passes(150)
    expect(stills()).toHaveLength(0)
    expect(scroller.scrollTop).toBe(1400)
    scroller.scrollTop = 200
    expect(scroller.scrollTop).toBe(200)
  })

  it('lets go of a revision that changed the layout once its height held a while longer', () => {
    const holder = createViewHold(document)
    holder.hold(view)
    scrollHeight = 3300
    holder.arrived(view)
    passes(600)
    expect(stills()).toHaveLength(1)
    passes(200)
    expect(stills()).toHaveLength(0)
  })

  it('needs no pagination for a document of one page', () => {
    paginated(1)
    const holder = createViewHold(document)
    holder.hold(view)
    holder.arrived(view)
    passes(300)
    expect(stills()).toHaveLength(0)
  })

  it('lets go after two and a half seconds when the pages never settle', () => {
    createViewHold(document).hold(view)

    passes(2400)
    expect(stills()).toHaveLength(1)
    passes(100)
    expect(stills()).toHaveLength(0)
  })

  it('shows one copy when a second revision opens during the hold', () => {
    const holder = createViewHold(document)
    holder.hold(view)
    holder.hold(view)

    expect(stills()).toHaveLength(1)
  })
})
