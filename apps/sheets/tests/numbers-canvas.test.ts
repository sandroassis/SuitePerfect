import { describe, expect, it } from 'vitest'
import {
  autoCloseFormulaParens,
  clampTableDimensions,
  columnIndexToLetters,
  computeAutoFillEntry,
  expandBoundsForMerges,
  isFormulaExpectingRef,
  lettersToColumnIndex,
  nextTableOriginRow,
  normalizeSelectionBounds,
  parseFormulaReferences,
  parseSpreadsheetInput,
  resolveTableMerges,
  shiftBlockFormulaRefs,
  shiftFormulaForFill,
  type NumbersTableModel,
} from '../src/renderer/NumbersCanvas'

describe('NumbersCanvas helpers', () => {
  it('converts 0-based column indices to spreadsheet letters', () => {
    expect(columnIndexToLetters(0)).toBe('A')
    expect(columnIndexToLetters(3)).toBe('D')
    expect(columnIndexToLetters(25)).toBe('Z')
    expect(columnIndexToLetters(26)).toBe('AA')
  })

  it('clamps table dimensions within safe bounds (min 1x1 cell)', () => {
    expect(clampTableDimensions(0, 0)).toEqual({ rows: 1, cols: 1 })
    expect(clampTableDimensions(1, 1)).toEqual({ rows: 1, cols: 1 })
    expect(clampTableDimensions(100, 40)).toEqual({ rows: 80, cols: 30 })
    expect(clampTableDimensions(10, 4)).toEqual({ rows: 10, cols: 4 })
  })

  it('computes non-overlapping backing origin rows for additional tables', () => {
    const tables: NumbersTableModel[] = [
      { id: 't1', title: 'Tabela 1', x: 48, y: 36, originRow: 0, originCol: 0, rows: 10, cols: 4 },
      { id: 't2', title: 'Tabela 2', x: 48, y: 400, originRow: 12, originCol: 0, rows: 6, cols: 4 },
    ]
    expect(nextTableOriginRow([])).toBe(0)
    expect(nextTableOriginRow(tables)).toBe(20)
  })

  it('normalizes multi-cell range, row, and column selections', () => {
    const tbl: NumbersTableModel = {
      id: 't1',
      title: 'Tabela 1',
      x: 48,
      y: 36,
      originRow: 0,
      originCol: 0,
      rows: 8,
      cols: 5,
    }
    expect(
      normalizeSelectionBounds(
        { tableId: 't1', anchorR: 4, anchorC: 3, focusR: 1, focusC: 1, mode: 'range' },
        tbl,
      ),
    ).toEqual({ minR: 1, maxR: 4, minC: 1, maxC: 3 })
    expect(
      normalizeSelectionBounds(
        { tableId: 't1', anchorR: 2, anchorC: 0, focusR: 5, focusC: 0, mode: 'row' },
        tbl,
      ),
    ).toEqual({ minR: 2, maxR: 5, minC: 0, maxC: 4 })
    expect(
      normalizeSelectionBounds(
        { tableId: 't1', anchorR: 0, anchorC: 3, focusR: 0, focusC: 1, mode: 'col' },
        tbl,
      ),
    ).toEqual({ minR: 0, maxR: 7, minC: 1, maxC: 3 })
  })

  it('detects when a formula draft expects a clicked cell/range reference', () => {
    expect(isFormulaExpectingRef('=SOMA(')).toBe(true)
    expect(isFormulaExpectingRef('=SE(A1>0; ')).toBe(true)
    expect(isFormulaExpectingRef('=A1+')).toBe(true)
    expect(isFormulaExpectingRef('=')).toBe(true)
    expect(isFormulaExpectingRef('=SOMA(A1:A5)')).toBe(false)
    expect(isFormulaExpectingRef('texto comum')).toBe(false)
  })

  it('auto-closes unclosed parentheses on formula commit', () => {
    expect(autoCloseFormulaParens('=SOMA(A1:A5')).toBe('=SOMA(A1:A5)')
    expect(autoCloseFormulaParens('=SE(SOMA(A1:A5)>10;"Sim";"Não"')).toBe(
      '=SE(SOMA(A1:A5)>10;"Sim";"Não")',
    )
    expect(autoCloseFormulaParens('=SOMA(A1:A5)')).toBe('=SOMA(A1:A5)')
    expect(autoCloseFormulaParens('123')).toBe('123')
  })

  it('extracts multi-color cell and range references from existing formulas', () => {
    expect(lettersToColumnIndex('A')).toBe(0)
    expect(lettersToColumnIndex('E')).toBe(4)
    expect(lettersToColumnIndex('AA')).toBe(26)

    const refs = parseFormulaReferences('=SOMASE(D4:D7; "Entrada B2"; $E$4:$E$7) + LOG10(E9)')
    expect(refs).toHaveLength(3)
    expect(refs[0]).toMatchObject({ token: 'D4:D7', minR: 3, maxR: 6, minC: 3, maxC: 3, colorIndex: 0 })
    expect(refs[1]).toMatchObject({
      token: '$E$4:$E$7',
      minR: 3,
      maxR: 6,
      minC: 4,
      maxC: 4,
      colorIndex: 1,
    })
    expect(refs[2]).toMatchObject({ token: 'E9', minR: 8, maxR: 8, minC: 4, maxC: 4, colorIndex: 2 })
  })

  it('shifts relative formula references on Auto-Fill while respecting $ locks', () => {
    expect(shiftFormulaForFill('=SOMA(B2:D2)+$E$1+$A2+B$1', 2, 1)).toBe(
      '=SOMA(C4:E4)+$E$1+$A4+C$1',
    )
  })

  it('parses Brazilian numbers, currency, percentages, and auto-fill progressions', () => {
    expect(parseSpreadsheetInput('1.250,50')).toEqual({ kind: 'number', value: 1250.5 })
    expect(parseSpreadsheetInput('R$ 4.500,00')).toEqual({ kind: 'number', value: 4500 })
    expect(parseSpreadsheetInput('12,5%')).toEqual({ kind: 'number', value: 0.125, percent: true })
    expect(parseSpreadsheetInput("'00123")).toEqual({ kind: 'text', value: '00123' })

    // Linear series 10, 20 -> 30, 40
    const slice = [
      { value: '10', formula: '' },
      { value: '20', formula: '' },
    ]
    expect(computeAutoFillEntry(slice, 0, 1, true)).toBe('30')
    expect(computeAutoFillEntry(slice, 1, 1, true)).toBe('40')

    // Formula fill down
    const fSlice = [{ value: '100', formula: '=SOMA(B2:D2)' }]
    expect(computeAutoFillEntry(fSlice, 0, 1, true)).toBe('=SOMA(B3:D3)')
    expect(computeAutoFillEntry(fSlice, 1, 1, true)).toBe('=SOMA(B4:D4)')

    // Structural row insert shifts formula references inside the table block
    expect(shiftBlockFormulaRefs('=SUM(E4:E7)+E9', 'row', 5, 11, 1)).toBe('=SUM(E4:E8)+E10')
  })

  it('resolves sheet merges into local table coordinates and expands selections across merges', () => {
    const tbl: NumbersTableModel = {
      id: 't1',
      title: 'Tabela 1',
      x: 56,
      y: 44,
      originRow: 0,
      originCol: 0,
      rows: 10,
      cols: 6,
    }
    const localMerges = resolveTableMerges(
      [{ startRow: 1, endRow: 3, startColumn: 1, endColumn: 4 }],
      tbl,
    )
    expect(localMerges).toEqual([{ minR: 1, maxR: 3, minC: 1, maxC: 4 }])

    // Clicking a single cell (2, 2) inside merged B2:E4 expands selection to the whole merged cell!
    expect(
      normalizeSelectionBounds(
        { tableId: 't1', anchorR: 2, anchorC: 2, focusR: 2, focusC: 2, mode: 'range' },
        tbl,
        localMerges,
      ),
    ).toEqual({ minR: 1, maxR: 3, minC: 1, maxC: 4 })

    // Dragging across part of a merged cell absorbs the full merge
    expect(
      expandBoundsForMerges({ minR: 0, maxR: 1, minC: 0, maxC: 1 }, localMerges),
    ).toEqual({ minR: 0, maxR: 3, minC: 0, maxC: 4 })
  })
})
