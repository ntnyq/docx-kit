import { createDocx, THEME_LIST } from 'docx-kit'
import JSZip from 'jszip'
import { transform } from 'sucrase'
import { describe, expect, it } from 'vitest'
import { createThemeSample, createThemeSampleConfig } from './documentSamples'
import {
  cloneThemeForEditing,
  serializeThemeToSnippet,
  toDocxTheme,
  updateThemeToken,
} from './themeStudio'
import type { BuiltinTheme } from './themeStudio'

const builtinThemes = THEME_LIST as readonly BuiltinTheme[]

describe('themeStudio helpers', () => {
  it.each(['classic', 'academic'])(
    'indents two characters in %s for equivalent sizes',
    async layout => {
      for (const base of [16, '16pt', '21.333333px'] as const) {
        const config = createThemeSampleConfig(layout, {
          ...builtinThemes[0],
          fontSize: { base },
        })
        expect(config.defaults?.paragraph?.textIndent).toBe(32)
        expect(config.styles?.p?.textIndent).toBe(32)
        const zip = await JSZip.loadAsync(
          await createDocx({
            ...config,
            styles: { ...config.styles, custom: { bold: true } },
          })
            .p('Body')
            .p('Custom', { className: 'custom' })
            .toBuffer(),
        )
        const xml = await zip.file('word/document.xml')!.async('string')
        expect(xml.match(/w:firstLine="640"/g)).toHaveLength(2)
        expect(xml.match(/<w:sz w:val="32"/g)).toHaveLength(2)
      }
    },
  )

  it('round-trips edited metadata and token keys as valid TypeScript', async () => {
    const editable = {
      ...cloneThemeForEditing(builtinThemes[0]!),
      description: 'First line\nSecond line \\ end',
      fonts: { 'body-font': "Alice's Font\\Family" },
      fontSize: { base: '22', xs: '.5' },
      id: "alice's-theme",
      name: "Alice's theme",
    }
    const { code } = transform(serializeThemeToSnippet(editable), {
      transforms: ['typescript'],
    })
    const { customTheme } = await import(
      /* @vite-ignore */ `data:text/javascript,${encodeURIComponent(code)}`
    )
    expect(customTheme).toEqual({ ...editable, ...toDocxTheme(editable) })
  })

  it('clones a built-in theme into an editable plain object', () => {
    const sourceTheme = builtinThemes[0]!
    const editable = cloneThemeForEditing(sourceTheme)

    expect(editable.id).toBe(sourceTheme.id)
    expect(editable.colors).toEqual(sourceTheme.colors)
    expect(editable).not.toBe(sourceTheme)
  })

  it('updates a single token without mutating the original theme', () => {
    const sourceTheme = builtinThemes[0]!
    const editable = cloneThemeForEditing(sourceTheme)
    const next = updateThemeToken(editable, 'colors', 'primary', '#123456')

    expect(next.colors.primary).toBe('#123456')
    expect(editable.colors.primary).toBe(sourceTheme.colors!.primary)
  })

  it('serializes edited theme tokens into a createDocx-friendly code snippet', () => {
    const editable = cloneThemeForEditing(builtinThemes[0]!)
    const snippet = serializeThemeToSnippet(editable)

    expect(snippet).toContain('export const customTheme')
    expect(snippet).toContain('colors:')
    expect(snippet).toContain(editable.id)
  })

  it('converts editable numeric token strings back into DocxTheme values', () => {
    const editable = cloneThemeForEditing(builtinThemes[0]!)
    const changed = updateThemeToken(editable, 'spacing', 'md', '22')
    const theme = toDocxTheme(changed)

    expect(theme.spacing?.md).toBe(22)
    expect(theme.colors?.primary).toBe(editable.colors.primary)
  })

  it.each(['#abc', ' #aabbcc '])(
    'generates and exports accepted HEX input %s consistently',
    async color => {
      const editable = cloneThemeForEditing(builtinThemes[0]!)
      const changed = updateThemeToken(editable, 'colors', 'accent', color)
      const theme = toDocxTheme(changed)
      const snippet = serializeThemeToSnippet(changed)
      expect(theme.colors?.accent).toBe('#aabbcc')
      expect(snippet).toContain('"accent": "#aabbcc"')
      expect(changed.colors.accent).toBe(color)
      await expect(
        createThemeSample('modern', theme).toBlob(),
      ).resolves.toBeInstanceOf(Blob)
    },
  )
})
