import { afterEach, describe, expect, it } from 'vitest'

import {
  CANONICAL_SEPARATORS,
  separatorsForLocale,
  setNumberSeparators,
} from '../src/renderer/number-separators'
import { cellForEditor, cellFromEditor } from '../src/renderer/number-separators-runtime'
import {
  formulaFromPtBr,
  formulaToPtBr,
  setPtBrFormulaMode,
} from '../src/renderer/ptbr-formulas'

afterEach(() => {
  setNumberSeparators(CANONICAL_SEPARATORS)
  setPtBrFormulaMode(true)
})

describe('PT-BR Excel formula translation', () => {
  it('translates basic PT-BR formulas like =soma(A1:G17) to canonical English and back', () => {
    expect(formulaFromPtBr('=soma(A1:G17)')).toBe('=SUM(A1:G17)')
    expect(formulaFromPtBr('=SOMA(A1:G17)')).toBe('=SUM(A1:G17)')
    expect(formulaToPtBr('=SUM(A1:G17)')).toBe('=SOMA(A1:G17)')
  })

  it('handles Excel Brazil semicolon separators and nested functions', () => {
    expect(formulaFromPtBr('=SE(A1>10; "Sim"; "Não")')).toBe('=IF(A1>10, "Sim", "Não")')
    expect(formulaToPtBr('=IF(A1>10, "Sim", "Não")')).toBe('=SE(A1>10; "Sim"; "Não")')

    const nestedPt = '=SEERRO(PROCV(A2; Dados!A:C; 3; FALSO()); "Não encontrado")'
    const nestedEn = '=IFERROR(VLOOKUP(A2, Dados!A:C, 3, FALSE()), "Não encontrado")'
    expect(formulaFromPtBr(nestedPt)).toBe(nestedEn)
    expect(formulaToPtBr(nestedEn)).toBe(nestedPt)
  })

  it('accepts unaccented PT-BR input and outputs canonical accented PT-BR spelling', () => {
    expect(formulaFromPtBr('=media(A1:A10)')).toBe('=AVERAGE(A1:A10)')
    expect(formulaFromPtBr('=MÉDIA(A1:A10)')).toBe('=AVERAGE(A1:A10)')
    expect(formulaToPtBr('=AVERAGE(A1:A10)')).toBe('=MÉDIA(A1:A10)')

    expect(formulaFromPtBr('=maximo(B1:B5)+minimo(B1:B5)')).toBe('=MAX(B1:B5)+MIN(B1:B5)')
    expect(formulaToPtBr('=MAX(B1:B5)+MIN(B1:B5)')).toBe('=MÁXIMO(B1:B5)+MÍNIMO(B1:B5)')
  })

  it('supports dotted PT-BR function names like CONT.SE and ARREDONDAR.PARA.CIMA', () => {
    expect(formulaFromPtBr('=CONT.SE(A1:A20; ">100")')).toBe('=COUNTIF(A1:A20, ">100")')
    expect(formulaToPtBr('=COUNTIF(A1:A20, ">100")')).toBe('=CONT.SE(A1:A20; ">100")')
    expect(formulaFromPtBr('=ARREDONDAR.PARA.CIMA(C3; 2)')).toBe('=ROUNDUP(C3, 2)')
    expect(formulaToPtBr('=ROUNDUP(C3, 2)')).toBe('=ARREDONDAR.PARA.CIMA(C3; 2)')
  })

  it('never alters string literals, quoted sheet names, or cell references', () => {
    expect(formulaFromPtBr('=SE(A1="SOMA(1;2)"; \'SOMA\'!B1; C1)')).toBe(
      '=IF(A1="SOMA(1;2)", \'SOMA\'!B1, C1)',
    )
    expect(formulaToPtBr('=IF(A1="SUM(1,2)", \'SUM\'!B1, C1)')).toBe(
      '=SE(A1="SUM(1,2)"; \'SUM\'!B1; C1)',
    )
  })

  it('keeps canonical English formulas working on input', () => {
    expect(formulaFromPtBr('=SUM(A1:G17)')).toBe('=SUM(A1:G17)')
    expect(formulaFromPtBr('=IF(A1>0, SUM(B1:B5), 0)')).toBe('=IF(A1>0, SUM(B1:B5), 0)')
  })

  it('integrates with cellForEditor and cellFromEditor in both pt-BR and en-US OS locales', () => {
    // pt-BR OS locale (decimal comma + semicolon)
    setNumberSeparators(separatorsForLocale('pt-BR'))
    expect(cellFromEditor({ f: '=soma(1,5; 2,5)' })).toEqual({ f: '=SUM(1.5, 2.5)' })
    expect(cellForEditor({ f: '=SUM(1.5, 2.5)' })).toEqual({ f: '=SOMA(1,5; 2,5)' })

    // en-US OS locale (decimal dot, still Excel Brazil semicolons & PT-BR names)
    setNumberSeparators(CANONICAL_SEPARATORS)
    expect(cellFromEditor({ f: '=SE(A1>10; "Sim"; "Não")' })).toEqual({
      f: '=IF(A1>10, "Sim", "Não")',
    })
    expect(cellForEditor({ f: '=IF(A1>10, "Sim", "Não")' })).toEqual({
      f: '=SE(A1>10; "Sim"; "Não")',
    })
  })
})
