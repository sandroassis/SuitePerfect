import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { generatePtBrTemplate } from '../src/main/ptbr-templates'

describe('PT-BR quick templates', () => {
  it('generates valid .spdoc OOXML packages with styles and body text', async () => {
    for (const id of ['proposta', 'curriculo'] as const) {
      const out = await generatePtBrTemplate(id)
      expect(out.fileName.endsWith('.spdoc')).toBe(true)
      const zip = await JSZip.loadAsync(out.bytes)
      const docXml = await zip.file('word/document.xml')?.async('string')
      const stylesXml = await zip.file('word/styles.xml')?.async('string')
      expect(docXml).toBeTruthy()
      expect(stylesXml).toBeTruthy()
      expect(docXml).toContain('<w:t')
    }
  })

  it('generates valid .spsheet OOXML package with styles, dimension, and formulas', async () => {
    const out = await generatePtBrTemplate('fluxo-caixa')
    expect(out.fileName).toBe('Fluxo de Caixa Mensal.spsheet')
    const zip = await JSZip.loadAsync(out.bytes)
    const sheetXml = await zip.file('xl/worksheets/sheet1.xml')?.async('string')
    const stylesXml = await zip.file('xl/styles.xml')?.async('string')
    expect(sheetXml).toContain('<dimension ref="A1:E12"/>')
    expect(sheetXml).toContain('SUMIF(D4:D7')
    expect(stylesXml).toContain('R$ ')
  })

  it('generates non-empty .spmd markdown template', async () => {
    const out = await generatePtBrTemplate('ata-reuniao')
    expect(out.fileName).toBe('Ata de Reuniao.spmd')
    const text = out.bytes.toString('utf8')
    expect(text).toContain('# Ata de Reunião')
    expect(text).toContain('SuitePerfect')
  })
})
