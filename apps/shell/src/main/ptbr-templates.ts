import JSZip from 'jszip'
import { createBlankPptx } from '@genoffice/pptx-engine'

export type SuiteTemplateId =
  | 'proposta'
  | 'curriculo'
  | 'fluxo-caixa'
  | 'apresentacao'
  | 'relatorio-web'
  | 'ata-reuniao'

export interface SuiteTemplateOutput {
  readonly fileName: string
  readonly bytes: Buffer
}

function xmlEscape(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;')
}

interface DocBlock {
  readonly kind: 'title' | 'subtitle' | 'h1' | 'body' | 'bullet'
  readonly text: string
}

async function buildSpDoc(blocks: readonly DocBlock[]): Promise<Buffer> {
  const paragraphs = blocks
    .map((b) => {
      const escaped = xmlEscape(b.text)
      if (b.kind === 'title') {
        return `<w:p><w:pPr><w:spacing w:after="120"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="1D4ED8"/><w:sz w:val="44"/></w:rPr><w:t>${escaped}</w:t></w:r></w:p>`
      }
      if (b.kind === 'subtitle') {
        return `<w:p><w:pPr><w:spacing w:after="240"/></w:pPr><w:r><w:rPr><w:color w:val="64748B"/><w:sz w:val="22"/></w:rPr><w:t>${escaped}</w:t></w:r></w:p>`
      }
      if (b.kind === 'h1') {
        return `<w:p><w:pPr><w:spacing w:before="240" w:after="80"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="0F172A"/><w:sz w:val="28"/></w:rPr><w:t>${escaped}</w:t></w:r></w:p>`
      }
      if (b.kind === 'bullet') {
        return `<w:p><w:pPr><w:ind w:left="360"/><w:spacing w:after="60"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">•  ${escaped}</w:t></w:r></w:p>`
      }
      return `<w:p><w:pPr><w:spacing w:after="120"/></w:pPr><w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">${escaped}</w:t></w:r></w:p>`
    })
    .join('')

  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
  )
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
  )
  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
        <w:lang w:val="pt-BR"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
</w:styles>`,
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${paragraphs}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

async function buildCashflowSpSheet(): Promise<Buffer> {
  // Valid OOXML SpreadsheetML (.spsheet) with PT-BR-compatible Excel formulas:
  // SUM -> =SOMA(...), SUMIF -> =SOMASE(...), IF -> =SE(...)
  const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:E12"/>
  <cols>
    <col min="1" max="1" width="14" customWidth="1"/>
    <col min="2" max="2" width="22" customWidth="1"/>
    <col min="3" max="3" width="30" customWidth="1"/>
    <col min="4" max="4" width="16" customWidth="1"/>
    <col min="5" max="5" width="18" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1">
      <c r="A1" s="1" t="inlineStr"><is><t>Fluxo de Caixa Mensal — SuitePerfect</t></is></c>
    </row>
    <row r="3">
      <c r="A3" s="2" t="inlineStr"><is><t>Data</t></is></c>
      <c r="B3" s="2" t="inlineStr"><is><t>Categoria</t></is></c>
      <c r="C3" s="2" t="inlineStr"><is><t>Descrição</t></is></c>
      <c r="D3" s="2" t="inlineStr"><is><t>Tipo</t></is></c>
      <c r="E3" s="2" t="inlineStr"><is><t>Valor (R$)</t></is></c>
    </row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>01/01/2026</t></is></c>
      <c r="B4" t="inlineStr"><is><t>Serviços</t></is></c>
      <c r="C4" t="inlineStr"><is><t>Consultoria Cliente A</t></is></c>
      <c r="D4" t="inlineStr"><is><t>Entrada</t></is></c>
      <c r="E4" s="3"><v>4500</v></c>
    </row>
    <row r="5">
      <c r="A5" t="inlineStr"><is><t>05/01/2026</t></is></c>
      <c r="B5" t="inlineStr"><is><t>Assinaturas</t></is></c>
      <c r="C5" t="inlineStr"><is><t>Infraestrutura e Cloud</t></is></c>
      <c r="D5" t="inlineStr"><is><t>Saída</t></is></c>
      <c r="E5" s="3"><v>650</v></c>
    </row>
    <row r="6">
      <c r="A6" t="inlineStr"><is><t>10/01/2026</t></is></c>
      <c r="B6" t="inlineStr"><is><t>Projetos</t></is></c>
      <c r="C6" t="inlineStr"><is><t>Desenvolvimento Web</t></is></c>
      <c r="D6" t="inlineStr"><is><t>Entrada</t></is></c>
      <c r="E6" s="3"><v>3200</v></c>
    </row>
    <row r="7">
      <c r="A7" t="inlineStr"><is><t>15/01/2026</t></is></c>
      <c r="B7" t="inlineStr"><is><t>Operacional</t></is></c>
      <c r="C7" t="inlineStr"><is><t>Internet e Energia</t></is></c>
      <c r="D7" t="inlineStr"><is><t>Saída</t></is></c>
      <c r="E7" s="3"><v>420</v></c>
    </row>
    <row r="9">
      <c r="D9" s="4" t="inlineStr"><is><t>Total Entradas</t></is></c>
      <c r="E9" s="5"><f>SUMIF(D4:D7,"Entrada",E4:E7)</f><v>7700</v></c>
    </row>
    <row r="10">
      <c r="D10" s="4" t="inlineStr"><is><t>Total Saídas</t></is></c>
      <c r="E10" s="5"><f>SUMIF(D4:D7,"Saída",E4:E7)</f><v>1070</v></c>
    </row>
    <row r="11">
      <c r="D11" s="4" t="inlineStr"><is><t>Saldo Final</t></is></c>
      <c r="E11" s="5"><f>E9-E10</f><v>6630</v></c>
    </row>
    <row r="12">
      <c r="D12" s="4" t="inlineStr"><is><t>Situação</t></is></c>
      <c r="E12" s="4" t="str"><f>IF(E11&gt;=0,"Positivo","Atenção")</f><v>Positivo</v></c>
    </row>
  </sheetData>
</worksheet>`

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="&quot;R$ &quot;#,##0.00"/>
  </numFmts>
  <fonts count="3">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="14"/><color rgb="FF166534"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>
  </fills>
  <borders count="1">
    <border><left/><right/><top/><bottom/><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="164" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>
  </cellXfs>
</styleSheet>`

  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Fluxo de Caixa" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
  )
  zip.file('xl/styles.xml', stylesXml)
  zip.file('xl/worksheets/sheet1.xml', sheetXml)
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

function buildSlideXml(title: string, subtitleOrBullets: readonly string[], isCover = false): string {
  const titleSize = isCover ? 4000 : 3000
  const titleY = isCover ? 1900000 : 520000
  const bodyY = isCover ? 3300000 : 1750000
  const bodyParas = subtitleOrBullets
    .map((line) => {
      const text = isCover ? line : `•  ${line}`
      const color = isCover ? '475569' : '1E293B'
      const sz = isCover ? 2000 : 1800
      return `<a:p><a:pPr marL="0"><a:spcAft><a:spcPts val="1200"/></a:spcAft></a:pPr><a:r><a:rPr lang="pt-BR" sz="${sz}" dirty="0"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:rPr><a:t>${xmlEscape(text)}</a:t></a:r></a:p>`
    })
    .join('')

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="${titleY}"/><a:ext cx="10668000" cy="1100000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody>
          <a:bodyPr wrap="square"/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="pt-BR" sz="${titleSize}" b="1" dirty="0"><a:solidFill><a:srgbClr val="1E3A8A"/></a:solidFill></a:rPr><a:t>${xmlEscape(title)}</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="762000" y="${bodyY}"/><a:ext cx="10668000" cy="4200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody>
          <a:bodyPr wrap="square"/>
          <a:lstStyle/>
          ${bodyParas}
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`
}

async function buildExecutiveSpSlide(): Promise<Buffer> {
  const base = await createBlankPptx()
  const zip = await JSZip.loadAsync(base)
  const slideRels = await zip.file('ppt/slides/_rels/slide1.xml.rels')?.async('string')
  const slides = [
    buildSlideXml(
      'Apresentação Executiva',
      ['Visão Geral, Resultados e Próximos Passos', 'Preparado no SuitePerfect  •  [Mês / Ano]'],
      true,
    ),
    buildSlideXml('1. Principais Resultados', [
      'Crescimento de receita acima da meta do trimestre',
      'Redução de custos operacionais com automação de processos',
      'Aumento na satisfação e retenção de clientes',
    ]),
    buildSlideXml('2. Próximos Passos', [
      'Priorizar entregas estratégicas para os próximos 90 dias',
      'Alinhar responsáveis e prazos com cada equipe',
      'Revisar indicadores na próxima reunião mensal',
    ]),
  ]

  slides.forEach((xml, idx) => {
    const num = idx + 1
    zip.file(`ppt/slides/slide${num}.xml`, xml)
    if (num > 1 && slideRels) {
      zip.file(`ppt/slides/_rels/slide${num}.xml.rels`, slideRels)
    }
  })

  const ct = await zip.file('[Content_Types].xml')?.async('string')
  if (ct) {
    const extraOverrides = slides
      .slice(1)
      .map(
        (_, i) =>
          `<Override PartName="/ppt/slides/slide${i + 2}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
      )
      .join('')
    zip.file('[Content_Types].xml', ct.replace('</Types>', `${extraOverrides}</Types>`))
  }

  const presRels = await zip.file('ppt/_rels/presentation.xml.rels')?.async('string')
  if (presRels) {
    const extraRels = slides
      .slice(1)
      .map(
        (_, i) =>
          `<Relationship Id="rIdSlide${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 2}.xml"/>`,
      )
      .join('')
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      presRels.replace('</Relationships>', `${extraRels}</Relationships>`),
    )
  }

  const pres = await zip.file('ppt/presentation.xml')?.async('string')
  if (pres) {
    const extraIds = slides
      .slice(1)
      .map((_, i) => `<p:sldId id="${257 + i}" r:id="rIdSlide${i + 2}"/>`)
      .join('')
    zip.file('ppt/presentation.xml', pres.replace('</p:sldIdLst>', `${extraIds}</p:sldIdLst>`))
  }

  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

function buildWebReportSpHtml(): Buffer {
  const html = `<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Relatório Executivo — SuitePerfect</title>
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; margin: 0; background: #f8fafc; color: #0f172a; line-height: 1.6; }
    .container { max-width: 860px; margin: 36px auto; background: #ffffff; padding: 40px; border-radius: 14px; border: 1px solid #e2e8f0; }
    h1 { margin: 0 0 6px; font-size: 28px; color: #1e3a8a; }
    .subtitle { margin: 0 0 28px; color: #64748b; font-size: 14px; }
    .kpis { display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; margin-bottom: 28px; }
    .kpi { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 10px; padding: 16px; }
    .kpi-label { font-size: 12px; color: #64748b; text-transform: uppercase; letter-spacing: 0.04em; }
    .kpi-value { font-size: 24px; font-weight: 700; color: #0f172a; margin-top: 4px; }
    h2 { font-size: 18px; margin: 28px 0 10px; color: #0f172a; }
    table { width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 14px; }
    th, td { text-align: left; padding: 10px 12px; border-bottom: 1px solid #e2e8f0; }
    th { background: #f1f5f9; font-weight: 600; }
    .footer { margin-top: 32px; font-size: 12px; color: #64748b; text-align: center; }
  </style>
</head>
<body>
  <main class="container">
    <h1>Relatório Executivo</h1>
    <p class="subtitle">Período: [Mês / Ano] • Responsável: [Seu Nome] • Criado no SuitePerfect</p>

    <section class="kpis">
      <div class="kpi"><div class="kpi-label">Receita</div><div class="kpi-value">R$ 48.500</div></div>
      <div class="kpi"><div class="kpi-label">Projetos Entregues</div><div class="kpi-value">12</div></div>
      <div class="kpi"><div class="kpi-label">Satisfação</div><div class="kpi-value">98%</div></div>
    </section>

    <h2>Resumo do Período</h2>
    <p>Descreva aqui os principais destaques, conquistas e pontos de atenção do período analisado.</p>

    <h2>Entregas e Status</h2>
    <table>
      <thead>
        <tr><th>Iniciativa</th><th>Responsável</th><th>Status</th></tr>
      </thead>
      <tbody>
        <tr><td>Implantação do novo fluxo</td><td>Equipe A</td><td>Concluído</td></tr>
        <tr><td>Otimização de custos</td><td>Equipe B</td><td>Em andamento</td></tr>
        <tr><td>Planejamento do próximo ciclo</td><td>Gestão</td><td>Previsto</td></tr>
      </tbody>
    </table>

    <div class="footer">Documento HTML gerado com SuitePerfect (.sphtml)</div>
  </main>
</body>
</html>
`
  return Buffer.from(html, 'utf8')
}

export async function generatePtBrTemplate(id: SuiteTemplateId): Promise<SuiteTemplateOutput> {
  if (id === 'proposta') {
    const bytes = await buildSpDoc([
      { kind: 'title', text: 'Proposta Comercial' },
      { kind: 'subtitle', text: 'Cliente: [Nome do Cliente]  •  Data: [dd/mm/aaaa]' },
      { kind: 'h1', text: '1. Resumo Executivo' },
      {
        kind: 'body',
        text: 'Apresentamos nossa proposta para atender às necessidades descritas, com foco em qualidade, prazo e resultado mensurável.',
      },
      { kind: 'h1', text: '2. Escopo e Entregáveis' },
      { kind: 'bullet', text: 'Diagnóstico inicial e levantamento de requisitos' },
      { kind: 'bullet', text: 'Implementação completa da solução proposta' },
      { kind: 'bullet', text: 'Validação, entrega final e acompanhamento' },
      { kind: 'h1', text: '3. Cronograma e Investimento' },
      { kind: 'body', text: 'Prazo estimado: [X semanas]  |  Investimento total: R$ [0.000,00]' },
      { kind: 'h1', text: '4. Condições Comerciais' },
      { kind: 'body', text: 'Validade desta proposta: 15 dias corridos.' },
    ])
    return { fileName: 'Proposta Comercial.spdoc', bytes }
  }

  if (id === 'curriculo') {
    const bytes = await buildSpDoc([
      { kind: 'title', text: 'Seu Nome Completo' },
      {
        kind: 'subtitle',
        text: 'Cargo / Especialidade  •  Cidade/UF  •  email@exemplo.com  •  (11) 99999-9999',
      },
      { kind: 'h1', text: 'Resumo Profissional' },
      {
        kind: 'body',
        text: 'Profissional com experiência em [sua área], focado em resultados, organização e entrega contínua de valor.',
      },
      { kind: 'h1', text: 'Experiência Profissional' },
      { kind: 'bullet', text: 'Empresa Atual — Cargo (2023 – Atual): principais entregas e impactos.' },
      { kind: 'bullet', text: 'Empresa Anterior — Cargo (2020 – 2023): projetos relevantes liderados.' },
      { kind: 'h1', text: 'Formação Acadêmica' },
      { kind: 'bullet', text: 'Curso / Graduação — Instituição (Ano de conclusão)' },
      { kind: 'h1', text: 'Principais Habilidades' },
      { kind: 'body', text: 'Gestão de projetos • Análise de dados • Comunicação • SuitePerfect' },
    ])
    return { fileName: 'Curriculo Profissional.spdoc', bytes }
  }

  if (id === 'fluxo-caixa') {
    const bytes = await buildCashflowSpSheet()
    return { fileName: 'Fluxo de Caixa Mensal.spsheet', bytes }
  }

  if (id === 'apresentacao') {
    const bytes = await buildExecutiveSpSlide()
    return { fileName: 'Apresentacao Executiva.spslide', bytes }
  }

  if (id === 'relatorio-web') {
    return { fileName: 'Relatorio Web.sphtml', bytes: buildWebReportSpHtml() }
  }

  // ata-reuniao (.spmd)
  const md = `# Ata de Reunião

**Data:** dd/mm/aaaa  
**Horário:** 10:00 – 11:00  
**Participantes:** Nome 1, Nome 2, Nome 3

---

## 1. Pauta
- Alinhamento de metas do trimestre
- Revisão de prazos e prioridades
- Pontos de bloqueio

## 2. Decisões Tomadas
1. Definir cronograma revisado até sexta-feira.
2. Centralizar os documentos no **SuitePerfect**.

## 3. Próximos Passos
| Responsável | Ação | Prazo |
| :--- | :--- | :--- |
| Nome 1 | Enviar proposta atualizada | dd/mm |
| Nome 2 | Validar orçamento na planilha | dd/mm |
`
  return { fileName: 'Ata de Reuniao.spmd', bytes: Buffer.from(md, 'utf8') }
}
