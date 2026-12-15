/**
 * VOUND's signature picture can end up over the footnotes and the header and footer strips the page draws in its
 * page gaps. Inside the page they share its stacking context, so the picture stacks above them and takes the
 * press; its selection frame, with the handles, stays above the picture. The blocks drawn outside the page (the
 * last page's footnotes, the header and footer) pass their press on instead (signature-picture-reach.test.ts).
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')

/** the z-index of the rule for exactly `selector`; 0 for a rule without one (auto paints at level 0) */
const zIndexOf = (selector: string) => {
  const esc = selector.replace(/[.[\]'()>]/g, '\\$&')
  const rule = css.match(new RegExp(`(?:^|\\n)${esc} \\{([^}]*)\\}`))
  expect(rule, `rule for ${selector}`).toBeTruthy()
  return Number(/z-index: (\d+)/.exec(rule![1])?.[1] ?? 0)
}

describe('the signature picture over the page gap strips', () => {
  it('stacks above the footnotes and the header and footer strips in a page gap', () => {
    const picture = zIndexOf('.vound-signature > img')
    for (const area of ['.page-gap-notes', '.doc-page .page-gap-hf']) {
      expect(picture, area).toBeGreaterThan(zIndexOf(area))
    }
  })

  it('stays under its own selection frame, which carries the handles', () => {
    expect(zIndexOf('.vound-signature > img')).toBeLessThanOrEqual(
      zIndexOf('.vound-signature-frame'),
    )
  })
})
