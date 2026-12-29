// A reveal names text in the document the host just opened, and the editor loads that document after
// vound:open returns, then lays out its pages. The editor tells the host when the opened document is in
// (vound:opened); a reveal that arrives before the pages are laid out waits for them, as scrolling and the page
// hint need them. A newer reveal or open answers the waiting one with found: false.
import type { EditorView } from '@tiptap/pm/view'
import { isPhasedContentPending } from '../apps/docs/src/renderer/phased-content'
import type { EditorToHost, HostToEditor } from './embed-protocol'
import { revealPassage } from './reveal'

type RevealRequest = Extract<HostToEditor, { type: 'vound:reveal' }>

/** how long after vound:opened a reveal waits for the pages; the host gives up on an answer after 8 s */
const LAYOUT_AT_MOST_MS = 5000

/** Posts vound:opened once per open and answers every reveal exactly once, after the pages of the document it names are laid out. */
export function createRevealQueue(post: (msg: EditorToHost) => void) {
  let phase: 'loading' | 'layingOut' | 'laidOut' = 'laidOut'
  let waiting: RevealRequest | null = null
  let layoutTimer: ReturnType<typeof setTimeout> | undefined
  const answer = (requestId: string, found: boolean) => post({ type: 'vound:revealResult', requestId, found })
  const dropWaiting = () => {
    if (waiting) answer(waiting.requestId, false)
    waiting = null
  }
  const finishLayout = (view: EditorView) => {
    clearTimeout(layoutTimer)
    phase = 'laidOut'
    if (waiting) answer(waiting.requestId, revealPassage(view, waiting))
    waiting = null
  }
  return {
    /** vound:open: the next document change brings the document the host opened */
    opening() {
      dropWaiting()
      clearTimeout(layoutTimer)
      phase = 'loading'
    },
    documentChanged(view: EditorView) {
      if (phase !== 'loading') return
      phase = 'layingOut'
      layoutTimer = setTimeout(() => finishLayout(view), LAYOUT_AT_MOST_MS)
      post({ type: 'vound:opened' })
    },
    /** a pagination pass ended; it does not count while a long document's tail still streams in */
    pagesLaidOut(view: EditorView) {
      if (phase === 'layingOut' && !isPhasedContentPending()) finishLayout(view)
    },
    reveal(view: EditorView | null, request: RevealRequest) {
      dropWaiting()
      if (view && phase === 'laidOut') answer(request.requestId, revealPassage(view, request))
      else waiting = request
    },
  }
}
