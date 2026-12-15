// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest'
import { EditorState } from '@tiptap/pm/state'
import { EditorView } from '@tiptap/pm/view'
import type { Node as PmNode } from '@tiptap/pm/model'
import type { FieldAction, SlotMarker } from '../embed-protocol'
import { markersPlugin, setMarkers } from '../markersPlugin'
import { removeSignaturePictures } from '../signatureRemoval'
import { doc, para, pictureParagraph, schema } from './markerSchema'

const drawing = (name: string) =>
  `<w:drawing><wp:anchor><wp:docPr id="7" name="${name}"/></wp:anchor></w:drawing>`
const SIGNATURE = drawing('VoundSignature')
const OTHER_PICTURE = drawing('Logo')

const marker = (id: string, paragraph: number, actions: FieldAction[] = ['unsign']): SlotMarker =>
  ({ id, paragraph, scope: 'paragraph', tone: 'proposed', label: `Feld ${id}`, actions })

let view: EditorView | null = null
afterEach(() => {
  view?.destroy()
  view = null
})

function reviewView(blocks: PmNode[], markers: SlotMarker[]) {
  const mount = document.createElement('div')
  document.body.append(mount)
  view = new EditorView(mount, { state: EditorState.create({ schema, doc: doc(...blocks), plugins: [markersPlugin] }) })
  setMarkers(view, markers)
  return view
}

const picturesIn = (v: EditorView) => {
  const names: string[] = []
  v.state.doc.descendants((node) => {
    if (node.type.name === 'docInlineImage') names.push(String(node.attrs.xml).match(/name="(\w+)"/)?.[1] ?? '')
  })
  return names
}

describe('removeSignaturePictures', () => {
  it("takes the field's signature picture off the page and keeps the signer's name", () => {
    const v = reviewView([para(0, 'Ort'), pictureParagraph(1, 'Max Mustermann', SIGNATURE)], [marker('s9', 1)])

    expect(removeSignaturePictures(v, 's9')).toBe(true)

    expect(picturesIn(v)).toEqual([])
    expect(v.state.doc.textContent).toBe('OrtMax Mustermann')
  })

  it("leaves another field's signature and a picture that is not VOUND's signature", () => {
    const v = reviewView(
      [pictureParagraph(1, 'Max', SIGNATURE), pictureParagraph(2, 'Logo', OTHER_PICTURE), pictureParagraph(3, 'Erika', SIGNATURE)],
      [marker('s9', 1), marker('s2', 2), marker('s4', 3)],
    )

    removeSignaturePictures(v, 's9')

    expect(picturesIn(v)).toEqual(['Logo', 'VoundSignature'])
  })

  it('removes nothing and says so for a field without a signature picture on the page', () => {
    const v = reviewView([pictureParagraph(1, 'Logo', OTHER_PICTURE), para(2, 'Max')], [marker('s2', 1), marker('s9', 2)])

    expect(removeSignaturePictures(v, 's9')).toBe(false)
    expect(removeSignaturePictures(v, 's2')).toBe(false)
    expect(picturesIn(v)).toEqual(['Logo'])
  })
})
