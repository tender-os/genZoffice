// Scrolling to a passage and its page hint need the opened document's pages, so a reveal waits for them.
import type { EditorView } from '@tiptap/pm/view'
import { isPhasedContentPending } from '../apps/docs/src/renderer/phased-content'
import type { EditorToHost, HostToEditor } from './embed-protocol'
import { revealPassage, type RevealMotion } from './reveal'

type RevealRequest = Extract<HostToEditor, { type: 'vound:reveal' }>

/** how long after vound:opened a reveal waits for the pages at most; the host gives up on an answer after 8 s */
const SETTLED_AFTER_MS = 5000

/** the width fit and its own pass follow the first one at once; the pages are laid out when none follows for this long */
const PASSES_QUIET_MS = 50

/** Posts vound:opened once per open and answers every reveal exactly once. */
export function createRevealQueue(post: (msg: EditorToHost) => void) {
  let phase: 'loading' | 'layingOut' | 'laidOut' | 'settled' = 'settled'
  let waiting: RevealRequest | null = null
  let quietTimer: ReturnType<typeof setTimeout> | undefined
  let settledTimer: ReturnType<typeof setTimeout> | undefined
  const answer = (requestId: string, found: boolean) => post({ type: 'vound:revealResult', requestId, found })
  const dropWaiting = () => {
    if (waiting) answer(waiting.requestId, false)
    waiting = null
  }
  const answerWaiting = (view: EditorView, motion: RevealMotion) => {
    if (waiting) answer(waiting.requestId, revealPassage(view, waiting, motion))
    waiting = null
  }
  return {
    /** vound:open: the next document change brings the document the host opened */
    opening() {
      dropWaiting()
      clearTimeout(quietTimer)
      clearTimeout(settledTimer)
      phase = 'loading'
    },
    documentChanged(view: EditorView) {
      if (phase !== 'loading') return
      phase = 'layingOut'
      settledTimer = setTimeout(() => {
        clearTimeout(quietTimer)
        phase = 'settled'
        answerWaiting(view, 'jump')
      }, SETTLED_AFTER_MS)
      post({ type: 'vound:opened' })
    },
    /** a pagination pass ended; it does not count while a long document's tail still streams in */
    pagesLaidOut(view: EditorView) {
      if (phase !== 'layingOut' || isPhasedContentPending()) return
      clearTimeout(quietTimer)
      quietTimer = setTimeout(() => {
        phase = 'laidOut'
        answerWaiting(view, 'jump')
      }, PASSES_QUIET_MS)
    },
    reveal(view: EditorView | null, request: RevealRequest) {
      dropWaiting()
      waiting = request
      if (!view) return
      if (phase === 'laidOut') answerWaiting(view, 'jump')
      if (phase === 'settled') answerWaiting(view, 'glide')
    },
  }
}
