// A finger held on the page opens the app's context menu, as a right-click does: an iPad sends no contextmenu event.
// A held finger in the field the reviewer is typing in stays the browser's own, which selects and pastes text.
import type { EditorView } from '@tiptap/pm/view'
import { fieldBlocks, isLockedToFields } from './editScope'

/** how long a finger rests on the page before the menu opens, as iPad's own menus wait */
const HOLD_MS = 500
/** a finger that moves further than this is scrolling or dragging */
const HOLD_SLOP_PX = 10

/** whether the caret stands in the text under the point, and that text takes typing */
function isTypingAt(view: EditorView, x: number, y: number) {
  if (!view.hasFocus()) return false
  const hit = view.posAtCoords({ left: x, top: y })
  if (!hit) return false
  const { $from } = view.state.selection
  if (!$from.parent.isTextblock) return false
  const inCaretsText = hit.pos >= $from.start() && hit.pos <= $from.end()
  if (!inCaretsText || !isLockedToFields()) return inCaretsText
  return fieldBlocks(view.state).some((block) => block.from <= $from.pos && $from.pos <= block.to)
}

/** Opens the context menu under a held finger; returns the unmount. */
export function mountTouchHold(view: EditorView): () => void {
  let hold: { x: number; y: number; timer: number } | null = null
  let opened = false
  const cancel = () => {
    if (hold) window.clearTimeout(hold.timer)
    hold = null
  }
  const open = (x: number, y: number, pressed: Element) => {
    hold = null
    opened = true
    const target = view.dom.ownerDocument.elementFromPoint(x, y) ?? pressed
    target.dispatchEvent(
      new MouseEvent('contextmenu', {
        bubbles: true,
        cancelable: true,
        button: 2,
        clientX: x,
        clientY: y,
      }),
    )
  }
  const onPointerDown = (event: PointerEvent) => {
    cancel()
    opened = false
    const { clientX: x, clientY: y, target } = event
    if (event.pointerType !== 'touch' || !event.isPrimary || !(target instanceof Element)) return
    const onPicture = target.closest('.vound-signature') !== null
    if (!onPicture && isTypingAt(view, x, y)) return
    hold = { x, y, timer: window.setTimeout(() => open(x, y, target), HOLD_MS) }
  }
  const onPointerMove = (event: PointerEvent) => {
    if (hold && Math.hypot(event.clientX - hold.x, event.clientY - hold.y) > HOLD_SLOP_PX) cancel()
  }
  // the mouse press a browser makes of the lifted finger would close the menu again
  const onTouchEnd = (event: TouchEvent) => {
    if (opened && event.cancelable) event.preventDefault()
    opened = false
  }
  // capture: the signature picture's own drag stops the press from going further
  view.dom.addEventListener('pointerdown', onPointerDown, true)
  window.addEventListener('pointermove', onPointerMove, true)
  window.addEventListener('pointerup', cancel, true)
  window.addEventListener('pointercancel', cancel, true)
  // a browser that opens the menu for a held finger itself
  view.dom.addEventListener('contextmenu', cancel, true)
  view.dom.addEventListener('touchend', onTouchEnd, { capture: true, passive: false })
  return () => {
    cancel()
    view.dom.removeEventListener('pointerdown', onPointerDown, true)
    window.removeEventListener('pointermove', onPointerMove, true)
    window.removeEventListener('pointerup', cancel, true)
    window.removeEventListener('pointercancel', cancel, true)
    view.dom.removeEventListener('contextmenu', cancel, true)
    view.dom.removeEventListener('touchend', onTouchEnd, true)
  }
}
