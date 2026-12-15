// @vitest-environment jsdom
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

const hostCss = readFileSync(resolve(__dirname, '../host.css'), 'utf8')

let style: HTMLStyleElement
beforeEach(() => {
  style = document.createElement('style')
  style.textContent = hostCss + '\n.page-notes { background: #fff; }'
  document.head.append(style)
  document.body.innerHTML =
    '<div class="page-notes"><div class="page-note">Fußnote</div></div>' +
    '<div class="page-notes page-endnotes"><div class="page-note">Endnote</div></div>'
})
afterEach(() => {
  style.remove()
  document.documentElement.classList.remove('vound-review')
  document.body.innerHTML = ''
})

const backgroundOf = (selector: string) => getComputedStyle(document.querySelector(selector)!).backgroundColor

// The break: the last page's footnotes are drawn as a white block after the page, so a signature picture dropped
// under them disappeared behind it, and the reviewer deleted the footnote to get at the picture.
describe('the last page footnotes over a signature picture in review mode', () => {
  it('draw no background of their own, so the picture under them shows', () => {
    document.documentElement.classList.add('vound-review')
    expect(['transparent', 'rgba(0, 0, 0, 0)']).toContain(backgroundOf('.page-notes:not(.page-endnotes)'))
  })

  it('keep the endnotes block, which is pulled up over the body, opaque', () => {
    document.documentElement.classList.add('vound-review')
    expect(backgroundOf('.page-endnotes')).toBe('rgb(255, 255, 255)')
  })
})
