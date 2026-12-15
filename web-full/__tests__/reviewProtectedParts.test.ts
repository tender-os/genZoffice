// @vitest-environment jsdom
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

const hostCss = readFileSync(resolve(__dirname, '../host.css'), 'utf8')

let style: HTMLStyleElement
beforeEach(() => {
  style = document.createElement('style')
  style.textContent = hostCss
  document.head.append(style)
  document.body.innerHTML =
    '<div class="page-gap-note"><sup>1</sup>Fußnote</div>' +
    '<div class="page-note"><sup>2</sup><span class="page-note-text">Fußnote</span>' +
    '<button class="page-note-btn">✎</button><button class="page-note-btn">×</button></div>' +
    '<div class="comment-card-head"><span class="comment-card-edit" role="button">✎</span>' +
    '<span class="comment-card-del" role="button">×</span></div>' +
    '<div class="comment-thread-actions"><button>Antworten</button><button>Lösen</button></div>'
})
afterEach(() => {
  style.remove()
  document.documentElement.classList.remove('vound-review', 'vound-fields-only')
  document.body.innerHTML = ''
})

// The break: a reviewer deleted a footnote with the hover-only × under the signature field. The review lock kept
// its reference in the text, every save after that rewrote the notes parts, and the host refused each one.
// Limited to the fields, the host refuses a save that changes the notes part; editing the whole document, it
// checks only that the file is well formed, so the reviewer keeps the note controls there.
const editingEverything = () => document.documentElement.classList.add('vound-review')

describe('notes in a review limited to the fields', () => {
  it('offers no button to edit or delete a note', () => {
    document.documentElement.classList.add('vound-review', 'vound-fields-only')
    for (const button of document.querySelectorAll('.page-note-btn')) {
      expect(getComputedStyle(button).display).toBe('none')
    }
  })

  it('opens no note editor on a double click on a footnote in the page gap', () => {
    document.documentElement.classList.add('vound-review', 'vound-fields-only')
    expect(getComputedStyle(document.querySelector('.page-gap-note')!).pointerEvents).toBe('none')
  })

  it('leaves the note buttons to the plain editor', () => {
    for (const button of document.querySelectorAll('.page-note-btn')) {
      expect(getComputedStyle(button).display).not.toBe('none')
    }
  })

  it('keeps the note buttons and the double click when the review edits the whole document', () => {
    editingEverything()
    for (const button of document.querySelectorAll('.page-note-btn')) {
      expect(getComputedStyle(button).display).not.toBe('none')
    }
    expect(getComputedStyle(document.querySelector('.page-gap-note')!).pointerEvents).not.toBe('none')
  })
})

// Comments live in word/comments.xml, a part the host refuses to see changed in a review: the panel opened from a
// comment in the text offered edit, delete, reply and resolve, and each of them would refuse every later save.
describe('comments in a review limited to the fields', () => {
  const controls = () => document.querySelectorAll('.comment-card-edit, .comment-card-del, .comment-thread-actions')

  it('offers no control that changes a comment', () => {
    document.documentElement.classList.add('vound-review', 'vound-fields-only')
    for (const control of controls()) expect(getComputedStyle(control).display).toBe('none')
  })

  it('leaves the comment controls to the plain editor', () => {
    for (const control of controls()) expect(getComputedStyle(control).display).not.toBe('none')
  })

  it('keeps the comment controls when the review edits the whole document', () => {
    editingEverything()
    for (const control of controls()) expect(getComputedStyle(control).display).not.toBe('none')
  })
})
