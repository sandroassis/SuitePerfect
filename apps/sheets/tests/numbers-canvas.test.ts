import { describe, expect, it } from 'vitest'
import {
  autoCloseFormulaParens,
  clampTableDimensions,
  columnIndexToLetters,
  isFormulaExpectingRef,
  nextTableOriginRow,
  normalizeSelectionBounds,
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
    expect(clampTableDimensions(100, 40)).toEqual({ rows: 60, cols: 26 })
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
})
