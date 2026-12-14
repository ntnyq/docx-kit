import { createDocx, PRESET_LIST } from 'docx-kit'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { mergeWithPreset } from './mergeWithPreset'

describe('playground style preset application', () => {
  it.each(PRESET_LIST)(
    'exports a partial color theme with $id defaults',
    async preset => {
      const config = mergeWithPreset(preset.config, {
        theme: { colors: { primary: '#102030' } },
      })
      const bytes = await createDocx(config)
        .p('Custom', { style: { color: '$colors.primary' } })
        .p('Preset')
        .toBuffer()
      const xml = await (
        await JSZip.loadAsync(bytes)
      )
        .file('word/document.xml')!
        .async('string')
      expect(xml).toContain('w:val="102030"')
      expect(xml).toContain(
        `w:val="${preset.config.theme!.colors!.text.slice(1)}"`,
      )
    },
  )

  it('merges each theme category without dropping zero values', () => {
    const { theme } = mergeWithPreset(
      {
        theme: {
          fonts: { body: 'Serif' },
          fontSize: { base: 12 },
          spacing: { md: 10, sm: 5 },
        },
      },
      {
        theme: {
          fonts: { heading: 'Sans' },
          fontSize: { lg: 16 },
          spacing: { sm: 0 },
        },
      },
    )
    expect(theme).toMatchObject({
      fonts: { body: 'Serif', heading: 'Sans' },
      fontSize: { base: 12, lg: 16 },
      spacing: { md: 10, sm: 0 },
    })
  })

  it('keeps user choices while filling missing defaults from the selected preset', () => {
    const preset = {
      styles: { h1: { fontSize: 28 }, h2: { fontSize: 18 } },
      defaults: {
        cell: { fontSize: 10 },
        paragraph: { fontSize: 12, lineHeight: 1.5 },
      },
    }
    const user = {
      defaults: { paragraph: { fontSize: 16 } },
      styles: { h1: { fontSize: 32 } },
    }
    expect(mergeWithPreset(preset, user)).toMatchObject({
      styles: { h1: { fontSize: 32 }, h2: { fontSize: 18 } },
      defaults: {
        cell: { fontSize: 10 },
        paragraph: { fontSize: 16, lineHeight: 1.5 },
      },
    })
    expect(preset.defaults.paragraph.fontSize).toBe(12)
    expect(user.defaults.paragraph).toEqual({ fontSize: 16 })
  })
})
