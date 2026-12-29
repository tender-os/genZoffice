// Scrolling to a passage and its page hint need the opened document's pages, so a reveal waits for them.
import type { EditorView } from '@tiptap/pm/view'
import { isPhasedContentPending } from '../apps/docs/src/renderer/phased-content'
import type { EditorToHost, HostToEditor } from './embed-protocol'
import { revealPassage } from './reveal'

type RevealRequest = Extract<HostToEditor, { type: 'vound:reveal' }>

/** how long after vound:opened a reveal waits for the pages; the host gives up on an answer after 8 s */
const LAYOUT_AT_MOST_MS = 5000

/** Posts vound:opened once per open and answers every reveal exactly once. */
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
