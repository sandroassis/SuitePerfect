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

  it('generates valid .spslide OOXML presentation with 3 slides', async () => {
    const out = await generatePtBrTemplate('apresentacao')
    expect(out.fileName).toBe('Apresentacao Executiva.spslide')
    const zip = await JSZip.loadAsync(out.bytes)
    const s1 = await zip.file('ppt/slides/slide1.xml')?.async('string')
    const s2 = await zip.file('ppt/slides/slide2.xml')?.async('string')
    const s3 = await zip.file('ppt/slides/slide3.xml')?.async('string')
    expect(s1).toContain('Apresentação Executiva')
    expect(s2).toContain('Principais Resultados')
    expect(s3).toContain('Próximos Passos')
  })

  it('generates non-empty .sphtml web report template', async () => {
    const out = await generatePtBrTemplate('relatorio-web')
    expect(out.fileName).toBe('Relatorio Web.sphtml')
    const html = out.bytes.toString('utf8')
    expect(html).toContain('Relatório Executivo')
    expect(html).toContain('SuitePerfect')
  })

  it('generates non-empty .spmd markdown template', async () => {
    const out = await generatePtBrTemplate('ata-reuniao')
    expect(out.fileName).toBe('Ata de Reuniao.spmd')
    const text = out.bytes.toString('utf8')
    expect(text).toContain('# Ata de Reunião')
    expect(text).toContain('SuitePerfect')
  })
})
