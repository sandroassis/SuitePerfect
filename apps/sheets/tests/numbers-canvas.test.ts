import { describe, expect, it } from 'vitest'
import {
  clampTableDimensions,
  columnIndexToLetters,
  nextTableOriginRow,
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
})
