import JSZip from 'jszip'

export type SuiteTemplateId = 'proposta' | 'curriculo' | 'fluxo-caixa' | 'ata-reuniao'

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
