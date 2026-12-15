// vound:open with keepView: the host opens a newer revision of the document the reviewer is in (a signature it
// wrote, another reviewer's save, a reload after a refused save). Opening lays the pages out again: for a moment
// the document is one long page, the scroller clamps, and the reviewer saw the pages flash and could land at the
// top. While the revision opens, a still copy of the pages covers the view and the scroller stays where it was;
// both go once the new document is in, has its pages back and no longer changes height, at the latest after two and
// a half seconds. The first layout of the opened document is one long page, showing the old page gap next to a new
// one, that holds steady for a while before the pagination pass; a steady height alone lets go too early and the
// view jumps when the pages come; after it, the pages still grow and shrink once more. So the hold lets go once the
// document shows as many page gaps and has the same height as before, held for a moment: a signature or a field
// text changes neither. A revision that changed its layout goes once its height held longer, or at the cap.
import type { EditorView } from '@tiptap/pm/view'

/** the gap the pagination draws between two pages */
const PAGE_GAP = '.page-gap'

/** how often the hold looks at the pages, and how long their height must hold before the copy goes; timers, not
 *  animation frames, which a browser slows down to one a second in a frame it counts as hidden */
const LOOK_EVERY_MS = 50
const SETTLED_MS = 200
const SETTLED_CHANGED_MS = 700
const HOLD_AT_MOST_MS = 2500

const pageGapsIn = (editor: EditorView | null) => (editor ? editor.dom.querySelectorAll(PAGE_GAP).length : 0)

/** a copy of the scroller's pages over it, at the same place, that takes no input */
function stillCopyOf(scroller: HTMLElement) {
  const box = scroller.getBoundingClientRect()
  const copy = scroller.cloneNode(true) as HTMLElement
  copy.classList.add('vound-still-view')
  copy.inert = true
  copy.setAttribute('aria-hidden', 'true')
  Object.assign(copy.style, {
    position: 'fixed',
    left: `${box.left}px`,
    top: `${box.top}px`,
    width: `${box.width}px`,
    height: `${box.height}px`,
    margin: '0',
    overflow: 'hidden',
    pointerEvents: 'none',
    zIndex: '30',
  })
  scroller.ownerDocument.body.append(copy)
  copy.scrollTop = scroller.scrollTop
  copy.scrollLeft = scroller.scrollLeft
  return copy
}

function holdView(doc: Document, editor: EditorView | null) {
  const gapsBefore = pageGapsIn(editor)
  const scroller = doc.querySelector<HTMLElement>('.editor-scroll')
  const view = doc.defaultView
  if (!scroller || !view) return { release: () => {}, arrived: (_opened: EditorView) => {} }
  const heightBefore = scroller.scrollHeight
  const top = scroller.scrollTop
  const left = scroller.scrollLeft
  const pin = () => {
    if (scroller.scrollTop !== top) scroller.scrollTop = top
    if (scroller.scrollLeft !== left) scroller.scrollLeft = left
  }
  const still = stillCopyOf(scroller)
  scroller.addEventListener('scroll', pin)
  let done = false
  const release = () => {
    if (done) return
    done = true
    view.clearTimeout(timer)
    pin()
    scroller.removeEventListener('scroll', pin)
    still.remove()
  }
  const timer = view.setTimeout(release, HOLD_AT_MOST_MS)

  /** lets go once the opened document shows as many page gaps as before and the scroller's height then held, for
   *  SETTLED_MS at the height it had before or SETTLED_CHANGED_MS at another; the first document change after the
   *  open is the opened document, later ones change nothing */
  let watching = false
  const arrived = (opened: EditorView) => {
    if (watching) return
    watching = true
    let height = scroller.scrollHeight
    let steadyMs = 0
    const watch = () => {
      if (done) return
      const now = scroller.scrollHeight
      const laidOut = pageGapsIn(opened) === gapsBefore
      steadyMs = laidOut && now === height ? steadyMs + LOOK_EVERY_MS : 0
      height = now
      pin()
      if (steadyMs >= (now === heightBefore ? SETTLED_MS : SETTLED_CHANGED_MS)) release()
      else view.setTimeout(watch, LOOK_EVERY_MS)
    }
    view.setTimeout(watch, LOOK_EVERY_MS)
  }
  return { release, arrived }
}

/** Holds the reviewer's view across the opening of a newer revision: `hold` on vound:open with keepView, with
 *  the editor showing the open document, `arrived` once the opened document is in the editor. */
export function createViewHold(doc: Document) {
  let held: ReturnType<typeof holdView> | null = null
  return {
    hold(editor: EditorView | null) {
      held?.release()
      held = holdView(doc, editor)
    },
    arrived(opened: EditorView) {
      held?.arrived(opened)
    },
  }
}
