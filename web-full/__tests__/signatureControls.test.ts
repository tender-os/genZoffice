// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { EditorState } from '@tiptap/pm/state'
import { EditorView } from '@tiptap/pm/view'
import type { EditorToHost, FieldAction, SlotMarker } from '../embed-protocol'
import { markersPlugin, setMarkers } from '../markersPlugin'
import { mountSignatureControls } from '../signatureControls'
import { doc, paragraphs, schema } from './markerSchema'

const marker = (id: string, paragraph: number, actions: FieldAction[]): SlotMarker =>
  ({ id, paragraph, scope: 'paragraph', tone: 'proposed', label: `Feld ${id}`, actions })

type Box = { left: number; top: number; right: number; bottom: number }
const rectOf = ({ left, top, right, bottom }: Box) =>
  ({ x: left, y: top, left, top, right, bottom, width: right - left, height: bottom - top, toJSON: () => ({}) })

let view: EditorView | null = null
let unmount: (() => void) | null = null
let scroller: HTMLElement

beforeEach(() => {
  scroller = document.createElement('main')
  scroller.className = 'editor-scroll'
  document.body.append(scroller)
  // jsdom lays nothing out: the controls' layer sits at the origin, every marked block at (200, 100), the
  // signature picture at (220, 60)
  vi.spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
    if (this.tagName === 'IMG') return rectOf({ left: 220, top: 60, right: 320, bottom: 100 })
    if (this.classList.contains('vound-slot')) return rectOf({ left: 200, top: 100, right: 800, bottom: 120 })
    return rectOf({ left: 0, top: 0, right: 0, bottom: 0 })
  })
})

afterEach(() => {
  unmount?.(); unmount = null
  view?.destroy(); view = null
  scroller.remove()
  vi.restoreAllMocks()
})

/** paragraphs 0..4 in the scroll container with these markers; `before` may change the page before the mount */
function controlsView(markers: SlotMarker[], before: (v: EditorView) => void = () => {}) {
  const post = vi.fn<(msg: EditorToHost) => void>()
  const mount = document.createElement('div')
  scroller.append(mount)
  view = new EditorView(mount, { state: EditorState.create({ schema, doc: doc(...paragraphs(0, 5)), plugins: [markersPlugin] }) })
  setMarkers(view, markers)
  before(view)
  unmount = mountSignatureControls(view, post)
  return { post }
}
const controls = () => [...scroller.querySelectorAll<HTMLButtonElement>('.vound-signature-control')]

/** the selected signature picture, as the picture's node view draws it, inside the field's block */
function selectedPictureIn(v: EditorView, id: string) {
  const picture = document.createElement('span')
  picture.className = 'vound-signature ProseMirror-selectednode'
  picture.append(document.createElement('img'))
  v.dom.querySelector(`[data-vound-slot~="${id}"]`)!.append(picture)
}

describe('signature controls', () => {
  it('shows a labelled sign tab above every field waiting for its signature, without a hover', () => {
    controlsView([marker('s1', 1, ['accept', 'sign']), marker('s2', 2, ['accept'])])
    const [tab, ...rest] = controls()
    expect(rest).toHaveLength(0)
    expect(tab.textContent).toBe('Unterschreiben')
    expect(tab.getAttribute('aria-label')).toBe('Unterschreiben: Feld s1')
    expect([tab.style.left, tab.style.top]).toEqual(['200px', '96px'])
  })

  it('posts sign for the field whose tab was pressed', () => {
    const { post } = controlsView([marker('s1', 1, ['sign'])])
    controls()[0].click()
    expect(post).toHaveBeenCalledWith({ type: 'vound:fieldAction', id: 's1', action: 'sign' })
  })

  it('shows a labelled remove right on the selected signature picture and posts unsign for its field', () => {
    const { post } = controlsView([marker('s1', 1, ['accept', 'unsign'])], (v) => selectedPictureIn(v, 's1'))
    const [remove, ...rest] = controls()
    expect(rest).toHaveLength(0)
    expect(remove.textContent).toBe('Entfernen')
    expect([remove.style.left, remove.style.top]).toEqual(['220px', '56px'])
    remove.click()
    expect(post).toHaveBeenCalledWith({ type: 'vound:fieldAction', id: 's1', action: 'unsign' })
  })

  it('offers no remove for a picture that is not selected', () => {
    controlsView([marker('s1', 1, ['unsign'])], (v) => {
      selectedPictureIn(v, 's1')
      v.dom.querySelector('.vound-signature')!.classList.remove('ProseMirror-selectednode')
    })
    expect(controls()).toHaveLength(0)
  })

  // The break: the first press after the page opened did nothing. It focused the editor, the document's DOM
  // changed, and the controls were drawn again: the button under the pointer was a new one by the release.
  it('keeps the same button when the page is drawn again, so a press across the redraw lands', async () => {
    controlsView([marker('s1', 1, ['sign'])])
    const [before] = controls()
    view!.dom.classList.add('ProseMirror-focused')
    view!.dom.setAttribute('data-redraw', '1')
    await new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)))
    expect(controls()[0]).toBe(before)
  })

  it('posts nothing for a field that no longer offers the action', () => {
    const { post } = controlsView([marker('s1', 1, ['sign'])])
    const [tab] = controls()
    setMarkers(view!, [marker('s1', 1, ['accept'])])
    tab.click()
    expect(post).not.toHaveBeenCalled()
  })
})
