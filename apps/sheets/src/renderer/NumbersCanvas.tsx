import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'

export interface NumbersCellStyle {
  readonly fontFamily?: string
  readonly bold?: boolean
  readonly italic?: boolean
  readonly underline?: boolean
  readonly strikethrough?: boolean
  readonly valignScript?: 'super' | 'sub'
  readonly color?: string
  readonly bg?: string
  readonly align?: 'left' | 'center' | 'right'
  readonly valign?: 'top' | 'middle' | 'bottom'
  readonly wrap?: boolean
  readonly indentPx?: number
  readonly rotationDeg?: number
  readonly fontSize?: number
  readonly borderTop?: string
  readonly borderBottom?: string
  readonly borderLeft?: string
  readonly borderRight?: string
}

export interface NumbersMergedSpan {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

export interface NumbersLocalMerge {
  readonly minR: number
  readonly maxR: number
  readonly minC: number
  readonly maxC: number
}

export interface NumbersCellData {
  readonly value: string
  readonly formula: string
  readonly style?: NumbersCellStyle
}

export interface NumbersTableModel {
  readonly id: string
  readonly title: string
  /** Canvas position in px */
  readonly x: number
  readonly y: number
  /** Backing origin in the underlying Univer worksheet (0-based) */
  readonly originRow: number
  readonly originCol: number
  readonly rows: number
  readonly cols: number
  /** Custom column widths in px (keyed by 0-based col offset inside table) */
  readonly colWidths?: Record<number, number>
  /** Custom row heights in px (keyed by 0-based row offset inside table) */
  readonly rowHeights?: Record<number, number>
}

export interface NumbersTextItem {
  readonly id: string
  readonly x: number
  readonly y: number
  readonly width: number
  readonly text: string
  readonly fontSize: 'sm' | 'md' | 'lg'
  readonly bold: boolean
}

export interface NumbersImageItem {
  readonly id: string
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly src: string
  readonly alt: string
}

interface NumbersSavedState {
  readonly tables: NumbersTableModel[]
  readonly texts: NumbersTextItem[]
  readonly images: NumbersImageItem[]
}

export interface NumbersSheetTabInfo {
  readonly id: string
  readonly name: string
  readonly active: boolean
}

export interface NumbersSheetBridge {
  /** Read a rectangular block of cells (values, formulas, styles) from the active worksheet. */
  readBlock(
    startRow: number,
    startCol: number,
    rows: number,
    cols: number,
  ): NumbersCellData[][]
  /** Read all merged cell ranges on the active worksheet (0-based sheet coords). */
  readMerges?(): readonly NumbersMergedSpan[]
  /** Write a user-entered value or PT-BR/EN formula to a single cell (0-based). */
  writeCell(row: number, col: number, rawInput: string): void
  /** Sync the Numbers mode selection back to Univer so Ribbon tools & functions act on it. */
  syncSelection(startRow: number, startCol: number, numRows: number, numCols: number): void
  /** Persist column width to the underlying Univer worksheet. */
  setColumnWidth(col: number, widthPx: number): void
  /** Persist row height to the underlying Univer worksheet. */
  setRowHeight(row: number, heightPx: number): void
  /** Subscribe to external worksheet edits & formula recalculation completion. */
  subscribeChanges(listener: () => void): () => void
  /** Insert a blank row inside a table's backing block, shifting lower rows down by 1. */
  insertRowInBlock(
    originRow: number,
    originCol: number,
    rows: number,
    cols: number,
    atRowOffset: number,
  ): void
  /** Delete a row inside a table's backing block, shifting lower rows up by 1. */
  deleteRowInBlock(
    originRow: number,
    originCol: number,
    rows: number,
    cols: number,
    atRowOffset: number,
  ): void
  /** Insert a blank column inside a table's backing block, shifting right columns by 1. */
  insertColInBlock(
    originRow: number,
    originCol: number,
    rows: number,
    cols: number,
    atColOffset: number,
  ): void
  /** Delete a column inside a table's backing block, shifting right columns left by 1. */
  deleteColInBlock(
    originRow: number,
    originCol: number,
    rows: number,
    cols: number,
    atColOffset: number,
  ): void
  /** Detect used data bounds on the active worksheet so Table 1 wraps existing data. */
  detectUsedBounds(): { rows: number; cols: number } | null
  /** Stable identifier for the current workbook+sheet (for persisting layout). */
  getSheetKey(): string
  /** List visible worksheet tabs so multi-sheet workbooks can switch sheets in Numbers mode. */
  listSheets?(): readonly NumbersSheetTabInfo[]
  /** Switch active worksheet tab. */
  activateSheet?(sheetId: string): void
  /** Create a new worksheet tab. */
  addSheet?(): void
}

export function columnIndexToLetters(colIndex: number): string {
  let n = colIndex + 1
  let out = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    out = String.fromCharCode(65 + rem) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

export function lettersToColumnIndex(letters: string): number {
  const clean = letters.replace(/\$/g, '').toUpperCase()
  let n = 0
  for (let i = 0; i < clean.length; i++) {
    const code = clean.charCodeAt(i)
    if (code < 65 || code > 90) return -1
    n = n * 26 + (code - 64)
  }
  return n - 1
}

export function clampTableDimensions(rows: number, cols: number): { rows: number; cols: number } {
  return {
    rows: Math.max(1, Math.min(80, Math.round(rows))),
    cols: Math.max(1, Math.min(30, Math.round(cols))),
  }
}

export function nextTableOriginRow(tables: readonly NumbersTableModel[]): number {
  if (tables.length === 0) return 0
  let maxBottom = 0
  for (const t of tables) {
    maxBottom = Math.max(maxBottom, t.originRow + t.rows)
  }
  return maxBottom + 2
}

/** True when a formula draft (up to cursor) is ready to accept a clicked cell/range reference. */
export function isFormulaExpectingRef(draftBeforeCursor: string): boolean {
  const trimmed = draftBeforeCursor.trimStart()
  if (!trimmed.startsWith('=')) return false
  return /[=(;,+\-*/^&<>:]\s*$/.test(trimmed)
}

/** Balances any unclosed '(' in a formula before committing (just like Excel/Numbers). */
export function autoCloseFormulaParens(formula: string): string {
  const trimmed = formula.trim()
  if (!trimmed.startsWith('=')) return formula
  let depth = 0
  let inQuotes = false
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i]
    if (ch === '"') inQuotes = !inQuotes
    else if (!inQuotes) {
      if (ch === '(') depth++
      else if (ch === ')' && depth > 0) depth--
    }
  }
  return depth > 0 ? trimmed + ')'.repeat(depth) : trimmed
}

export interface FormulaReferenceSpan {
  readonly token: string
  readonly start: number
  readonly end: number
  /** 0-based inclusive sheet coordinates */
  readonly minR: number
  readonly maxR: number
  readonly minC: number
  readonly maxC: number
  /** Color palette index 0..3 */
  readonly colorIndex: number
}

const REF_PALETTE_SIZE = 4

/**
 * Extracts all A1 cell and range references from a formula (e.g. `=SOMASE(D4:D7;"Entrada";E4:E7)`
 * or `=E9-E10` or `=SOMA($B$2:$B$10)`), ignoring string literals and function names like `LOG10(`.
 */
export function parseFormulaReferences(formula: string): FormulaReferenceSpan[] {
  if (!formula || !formula.trimStart().startsWith('=')) return []

  // Mask out double-quoted string literals with spaces of identical length so indices stay exact
  let masked = ''
  let inQuotes = false
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]!
    if (ch === '"') {
      inQuotes = !inQuotes
      masked += ' '
    } else {
      masked += inQuotes ? ' ' : ch
    }
  }

  const results: FormulaReferenceSpan[] = []
  const colorByKey = new Map<string, number>()
  let nextColor = 0

  // Matches A1 or A1:B5 (with optional $ markers), or Col:Col (B:B), or Row:Row (4:4)
  const re =
    /(\$?[A-Za-z]{1,3}\$?[1-9]\d*)(?::(\$?[A-Za-z]{1,3}\$?[1-9]\d*))?|(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})|(\$?[1-9]\d*):(\$?[1-9]\d*)/g

  let m: RegExpExecArray | null
  while ((m = re.exec(masked)) !== null) {
    const token = m[0]
    const start = m.index
    const end = start + token.length
    const prevCh = start > 0 ? masked[start - 1]! : ''
    const nextCh = end < masked.length ? masked[end]! : ''

    // Skip if embedded inside an identifier/sheet prefix or followed by '(' (function call like LOG10()
    if (/[A-Za-z0-9_.]/.test(prevCh)) continue
    if (/[A-Za-z0-9_(]/.test(nextCh)) continue
    // Ignore sheet-qualified prefix before '!' for foreign sheets; local refs have no '!' after
    if (nextCh === '!') continue

    let minR = 0
    let maxR = 0
    let minC = 0
    let maxC = 0

    if (m[1]) {
      const p1 = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(m[1])
      if (!p1) continue
      const c1 = lettersToColumnIndex(p1[1]!)
      const r1 = Number(p1[2]) - 1
      if (c1 < 0 || c1 > 16383 || r1 < 0) continue
      if (m[2]) {
        const p2 = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(m[2])
        if (!p2) continue
        const c2 = lettersToColumnIndex(p2[1]!)
        const r2 = Number(p2[2]) - 1
        if (c2 < 0 || c2 > 16383 || r2 < 0) continue
        minC = Math.min(c1, c2)
        maxC = Math.max(c1, c2)
        minR = Math.min(r1, r2)
        maxR = Math.max(r1, r2)
      } else {
        minC = maxC = c1
        minR = maxR = r1
      }
    } else if (m[3] && m[4]) {
      const c1 = lettersToColumnIndex(m[3])
      const c2 = lettersToColumnIndex(m[4])
      if (c1 < 0 || c2 < 0 || c1 > 16383 || c2 > 16383) continue
      minC = Math.min(c1, c2)
      maxC = Math.max(c1, c2)
      minR = 0
      maxR = 9999
    } else if (m[5] && m[6]) {
      const r1 = Number(m[5].replace(/\$/g, '')) - 1
      const r2 = Number(m[6].replace(/\$/g, '')) - 1
      if (r1 < 0 || r2 < 0) continue
      minR = Math.min(r1, r2)
      maxR = Math.max(r1, r2)
      minC = 0
      maxC = 9999
    } else {
      continue
    }

    const normKey = `${minR}:${minC}:${maxR}:${maxC}`
    let colorIndex = colorByKey.get(normKey)
    if (colorIndex === undefined) {
      colorIndex = nextColor % REF_PALETTE_SIZE
      nextColor++
      colorByKey.set(normKey, colorIndex)
    }

    results.push({
      token: formula.slice(start, end),
      start,
      end,
      minR,
      maxR,
      minC,
      maxC,
      colorIndex,
    })
  }

  return results
}

/** Shifts relative A1 references for Auto-Fill / Copy-Paste while respecting `$` locks. */
export function shiftFormulaForFill(formula: string, rowDelta: number, colDelta: number): string {
  if (!formula.trimStart().startsWith('=') || (rowDelta === 0 && colDelta === 0)) return formula

  // Split preserving double-quoted string literals untouched
  const parts: { text: string; quoted: boolean }[] = []
  let cur = ''
  let inQuotes = false
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]!
    if (ch === '"') {
      if (inQuotes) {
        cur += ch
        parts.push({ text: cur, quoted: true })
        cur = ''
        inQuotes = false
      } else {
        if (cur) parts.push({ text: cur, quoted: false })
        cur = '"'
        inQuotes = true
      }
    } else {
      cur += ch
    }
  }
  if (cur) parts.push({ text: cur, quoted: inQuotes })

  const shiftSingle = (colDollar: string, colLetters: string, rowDollar: string, rowDigits: string): string => {
    const origC = lettersToColumnIndex(colLetters)
    const origR = Number(rowDigits) - 1
    const nextC = colDollar ? origC : Math.max(0, origC + colDelta)
    const nextR = rowDollar ? origR : Math.max(0, origR + rowDelta)
    return `${colDollar}${columnIndexToLetters(nextC)}${rowDollar}${nextR + 1}`
  }

  return parts
    .map((part) => {
      if (part.quoted) return part.text
      return part.text.replace(
        /(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)/g,
        (match, cDollar: string, cLet: string, rDollar: string, rDig: string, offset: number, full: string) => {
          const prev = offset > 0 ? full[offset - 1]! : ''
          const next = offset + match.length < full.length ? full[offset + match.length]! : ''
          if (/[A-Za-z0-9_.]/.test(prev) || /[A-Za-z0-9_(]/.test(next)) return match
          return shiftSingle(cDollar, cLet, rDollar, rDig)
        },
      )
    })
    .join('')
}

/**
 * Rewrites A1 references inside `[blockStart .. blockEnd]` (0-based inclusive) when a row or column
 * is inserted (`delta = +1`) or deleted (`delta = -1`) at `atIndex` (0-based sheet coordinate).
 */
export function shiftBlockFormulaRefs(
  formula: string,
  axis: 'row' | 'col',
  atIndex: number,
  blockEnd: number,
  delta: 1 | -1,
): string {
  if (!formula.trimStart().startsWith('=')) return formula
  const parts: { text: string; quoted: boolean }[] = []
  let cur = ''
  let inQuotes = false
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]!
    if (ch === '"') {
      if (inQuotes) {
        cur += ch
        parts.push({ text: cur, quoted: true })
        cur = ''
        inQuotes = false
      } else {
        if (cur) parts.push({ text: cur, quoted: false })
        cur = '"'
        inQuotes = true
      }
    } else {
      cur += ch
    }
  }
  if (cur) parts.push({ text: cur, quoted: inQuotes })

  return parts
    .map((part) => {
      if (part.quoted) return part.text
      return part.text.replace(
        /(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d*)/g,
        (match, cDollar: string, cLet: string, rDollar: string, rDig: string, offset: number, full: string) => {
          const prev = offset > 0 ? full[offset - 1]! : ''
          const next = offset + match.length < full.length ? full[offset + match.length]! : ''
          if (/[A-Za-z0-9_.]/.test(prev) || /[A-Za-z0-9_(]/.test(next)) return match
          let colIdx = lettersToColumnIndex(cLet)
          let rowIdx = Number(rDig) - 1
          if (axis === 'row') {
            if (rowIdx >= atIndex && rowIdx <= blockEnd) {
              if (delta === -1 && rowIdx === atIndex) return '#REF!'
              rowIdx = Math.max(0, rowIdx + delta)
            }
          } else {
            if (colIdx >= atIndex && colIdx <= blockEnd) {
              if (delta === -1 && colIdx === atIndex) return '#REF!'
              colIdx = Math.max(0, colIdx + delta)
            }
          }
          return `${cDollar}${columnIndexToLetters(colIdx)}${rDollar}${rowIdx + 1}`
        },
      )
    })
    .join('')
}

/** Parses Brazilian & standard numeric inputs (`1.250,50`, `12,50`, `15%`, `R$ 420,00`) cleanly. */
export function parseSpreadsheetInput(
  rawInput: string,
):
  | { readonly kind: 'empty' }
  | { readonly kind: 'formula'; readonly formula: string }
  | { readonly kind: 'number'; readonly value: number; readonly percent?: boolean }
  | { readonly kind: 'text'; readonly value: string } {
  const trimmed = rawInput.trim()
  if (trimmed === '') return { kind: 'empty' }
  if (rawInput.startsWith("'")) return { kind: 'text', value: rawInput.slice(1) }
  if (trimmed.startsWith('=')) return { kind: 'formula', formula: trimmed }

  // Percentage (e.g. 15%, 12,5%, -3.4%)
  const pctMatch = /^([+-]?\d+(?:[.,]\d+)?)\s*%$/.exec(trimmed)
  if (pctMatch) {
    const n = Number(pctMatch[1]!.replace(',', '.'))
    if (Number.isFinite(n)) return { kind: 'number', value: n / 100, percent: true }
  }

  // Strip optional R$ currency prefix
  const uncur = trimmed.replace(/^([+-]?)\s*R\$\s*/i, '$1')

  // Brazilian thousands dot + decimal comma: 1.250,50 or -12.345.678,9
  if (/^[+-]?\d{1,3}(?:\.\d{3})+,\d+$/.test(uncur)) {
    const n = Number(uncur.replace(/\./g, '').replace(',', '.'))
    if (Number.isFinite(n)) return { kind: 'number', value: n }
  }

  // Brazilian thousands dot without decimals: 1.250 or 12.000
  if (/^[+-]?\d{1,3}(?:\.\d{3})+$/.test(uncur)) {
    const n = Number(uncur.replace(/\./g, ''))
    if (Number.isFinite(n)) return { kind: 'number', value: n }
  }

  // Plain integer or single decimal separator (comma or dot): 12,50 / 12.50 / 4500
  if (/^[+-]?\d+(?:[.,]\d+)?$/.test(uncur)) {
    const n = Number(uncur.replace(',', '.'))
    if (Number.isFinite(n)) return { kind: 'number', value: n }
  }

  return { kind: 'text', value: rawInput }
}

function parseDisplayNumber(val: string): number | null {
  const parsed = parseSpreadsheetInput(val)
  if (parsed.kind === 'number') return parsed.percent ? parsed.value * 100 : parsed.value
  return null
}

/** Smart Auto-Fill value generator for a 1D slice along the fill direction. */
export function computeAutoFillEntry(
  sourceSlice: readonly NumbersCellData[],
  targetOffsetFromEnd: number,
  direction: 1 | -1,
  isVertical: boolean,
): string {
  const len = sourceSlice.length
  if (len === 0) return ''

  const idx =
    direction === 1
      ? targetOffsetFromEnd % len
      : ((len - 1 - (targetOffsetFromEnd % len)) % len + len) % len
  const src = sourceSlice[idx]!

  // 1. Formula: shift relative references from source cell to target cell
  if (src.formula) {
    const dist =
      direction === 1 ? len - idx + targetOffsetFromEnd : -(idx + 1 + targetOffsetFromEnd)
    return shiftFormulaForFill(src.formula, isVertical ? dist : 0, isVertical ? 0 : dist)
  }

  // 2. Multi-cell linear numeric progression (e.g. [1, 2] -> 3, 4, 5 or [10, 20] -> 30, 40)
  if (len >= 2) {
    const nums = sourceSlice.map((c) => parseDisplayNumber(c.value))
    if (nums.every((n): n is number => n !== null)) {
      const step = nums[1]! - nums[0]!
      const isLinear = nums.every((n, i) => i === 0 || Math.abs(n - nums[i - 1]! - step) < 1e-6)
      if (isLinear) {
        const nextVal =
          direction === 1
            ? nums[len - 1]! + step * (targetOffsetFromEnd + 1)
            : nums[0]! - step * (targetOffsetFromEnd + 1)
        return Number.isInteger(nextVal) ? String(nextVal) : String(Number(nextVal.toFixed(6))).replace('.', ',')
      }
    }
  }

  // 3. Text + trailing integer series (e.g. "Item 1" -> "Item 2", "Mês 1" -> "Mês 2")
  const textNum = /^(.*?\D)(\d+)$/.exec(src.value.trim())
  if (textNum) {
    const prefix = textNum[1]!
    const digits = textNum[2]!
    const baseNum = Number(digits)
    const stepCount = Math.floor(targetOffsetFromEnd / len) + 1
    const nextNum = Math.max(0, baseNum + direction * stepCount)
    const padded = String(nextNum).padStart(digits.length, '0')
    return `${prefix}${padded}`
  }

  // 4. Plain copy
  return src.value
}

const STORAGE_PREFIX = 'suiteperfect-numbers-layout:'
const DEFAULT_ROWS = 10
const DEFAULT_COLS = 4
const DEFAULT_COL_W = 132
const DEFAULT_ROW_H = 32
const MIN_COL_W = 48
const MAX_COL_W = 480
const MIN_ROW_H = 22
const MAX_ROW_H = 240

function getColW(table: NumbersTableModel, c: number): number {
  return table.colWidths?.[c] ?? DEFAULT_COL_W
}

function getRowH(table: NumbersTableModel, r: number): number {
  return table.rowHeights?.[r] ?? DEFAULT_ROW_H
}

function isValidTable(item: unknown): item is NumbersTableModel {
  const t = item as Partial<NumbersTableModel> | null
  return (
    typeof t?.id === 'string' &&
    typeof t?.title === 'string' &&
    typeof t?.x === 'number' &&
    typeof t?.y === 'number' &&
    typeof t?.originRow === 'number' &&
    typeof t?.originCol === 'number' &&
    typeof t?.rows === 'number' &&
    typeof t?.cols === 'number'
  )
}

function loadSavedState(key: string): NumbersSavedState | null {
  try {
    const raw = localStorage.getItem(STORAGE_PREFIX + key)
    if (!raw) return null
    const parsed = JSON.parse(raw)
    if (Array.isArray(parsed)) {
      const tables = parsed.filter(isValidTable)
      return tables.length > 0 ? { tables, texts: [], images: [] } : null
    }
    if (parsed && typeof parsed === 'object' && Array.isArray(parsed.tables)) {
      const tables = parsed.tables.filter(isValidTable)
      if (tables.length === 0) return null
      const texts: NumbersTextItem[] = Array.isArray(parsed.texts) ? parsed.texts : []
      const images: NumbersImageItem[] = Array.isArray(parsed.images) ? parsed.images : []
      return { tables, texts, images }
    }
    return null
  } catch {
    return null
  }
}

function saveState(key: string, state: NumbersSavedState): void {
  try {
    localStorage.setItem(STORAGE_PREFIX + key, JSON.stringify(state))
  } catch {
    // ignore storage quota errors
  }
}

export interface NumbersSelection {
  readonly tableId: string
  readonly anchorR: number
  readonly anchorC: number
  readonly focusR: number
  readonly focusC: number
  readonly mode: 'range' | 'row' | 'col'
}

export function normalizeSelectionBounds(
  sel: NumbersSelection,
  table: NumbersTableModel,
  localMerges: readonly NumbersLocalMerge[] = [],
): { minR: number; maxR: number; minC: number; maxC: number } {
  let raw: { minR: number; maxR: number; minC: number; maxC: number }
  if (sel.mode === 'row') {
    const minR = Math.max(0, Math.min(sel.anchorR, sel.focusR))
    const maxR = Math.min(table.rows - 1, Math.max(sel.anchorR, sel.focusR))
    raw = { minR, maxR, minC: 0, maxC: table.cols - 1 }
  } else if (sel.mode === 'col') {
    const minC = Math.max(0, Math.min(sel.anchorC, sel.focusC))
    const maxC = Math.min(table.cols - 1, Math.max(sel.anchorC, sel.focusC))
    raw = { minR: 0, maxR: table.rows - 1, minC, maxC }
  } else {
    raw = {
      minR: Math.max(0, Math.min(sel.anchorR, sel.focusR)),
      maxR: Math.min(table.rows - 1, Math.max(sel.anchorR, sel.focusR)),
      minC: Math.max(0, Math.min(sel.anchorC, sel.focusC)),
      maxC: Math.min(table.cols - 1, Math.max(sel.anchorC, sel.focusC)),
    }
  }
  return localMerges.length > 0 ? expandBoundsForMerges(raw, localMerges) : raw
}

/** Maps sheet-level merged ranges into a table's local 0-based coordinates. */
export function resolveTableMerges(
  sheetMerges: readonly NumbersMergedSpan[],
  table: Pick<NumbersTableModel, 'originRow' | 'originCol' | 'rows' | 'cols'>,
): NumbersLocalMerge[] {
  if (sheetMerges.length === 0) return []
  const tMinR = table.originRow
  const tMaxR = table.originRow + table.rows - 1
  const tMinC = table.originCol
  const tMaxC = table.originCol + table.cols - 1
  const out: NumbersLocalMerge[] = []
  for (const m of sheetMerges) {
    if (m.endRow < tMinR || m.startRow > tMaxR || m.endColumn < tMinC || m.startColumn > tMaxC) {
      continue
    }
    const minR = Math.max(0, m.startRow - table.originRow)
    const maxR = Math.min(table.rows - 1, m.endRow - table.originRow)
    const minC = Math.max(0, m.startColumn - table.originCol)
    const maxC = Math.min(table.cols - 1, m.endColumn - table.originCol)
    if (maxR > minR || maxC > minC) {
      out.push({ minR, maxR, minC, maxC })
    }
  }
  return out
}

/** Iteratively expands a selection rectangle to absorb any partially overlapped merged cells. */
export function expandBoundsForMerges(
  initial: { minR: number; maxR: number; minC: number; maxC: number },
  merges: readonly NumbersLocalMerge[],
): { minR: number; maxR: number; minC: number; maxC: number } {
  let { minR, maxR, minC, maxC } = initial
  let changed = true
  while (changed) {
    changed = false
    for (const m of merges) {
      const overlaps = m.minR <= maxR && m.maxR >= minR && m.minC <= maxC && m.maxC >= minC
      if (!overlaps) continue
      if (m.minR < minR || m.maxR > maxR || m.minC < minC || m.maxC > maxC) {
        minR = Math.min(minR, m.minR)
        maxR = Math.max(maxR, m.maxR)
        minC = Math.min(minC, m.minC)
        maxC = Math.max(maxC, m.maxC)
        changed = true
      }
    }
  }
  return { minR, maxR, minC, maxC }
}

function findMergeContaining(
  merges: readonly NumbersLocalMerge[],
  r: number,
  c: number,
): NumbersLocalMerge | undefined {
  return merges.find((m) => r >= m.minR && r <= m.maxR && c >= m.minC && c <= m.maxC)
}

function buildCellInlineStyle(
  st: NumbersCellStyle | undefined,
  width: number,
  height: number,
  shownText: string,
): React.CSSProperties {
  const autoRight =
    !st?.align && shownText.trim() !== '' && parseDisplayNumber(shownText) !== null
  const hAlign = st?.align ?? (autoRight ? 'right' : undefined)
  const vAlign = st?.valign
  return {
    width,
    height,
    ...(st?.fontFamily ? { fontFamily: st.fontFamily } : {}),
    ...(st?.bold ? { fontWeight: 700 } : {}),
    ...(st?.italic ? { fontStyle: 'italic' } : {}),
    ...(st?.underline || st?.strikethrough
      ? {
          textDecoration: [
            st.underline ? 'underline' : '',
            st.strikethrough ? 'line-through' : '',
          ]
            .filter(Boolean)
            .join(' '),
        }
      : {}),
    ...(st?.color ? { color: st.color } : {}),
    ...(st?.bg ? { backgroundColor: st.bg } : {}),
    ...(hAlign
      ? {
          justifyContent:
            hAlign === 'center' ? 'center' : hAlign === 'right' ? 'flex-end' : 'flex-start',
          textAlign: hAlign,
        }
      : {}),
    ...(vAlign
      ? {
          alignItems:
            vAlign === 'top' ? 'flex-start' : vAlign === 'bottom' ? 'flex-end' : 'center',
        }
      : {}),
    ...(st?.indentPx ? { paddingLeft: `${8 + st.indentPx}px` } : {}),
    ...(st?.fontSize ? { fontSize: `${st.fontSize}px` } : {}),
    ...(st?.borderTop ? { borderTop: st.borderTop } : {}),
    ...(st?.borderBottom ? { borderBottom: st.borderBottom } : {}),
    ...(st?.borderLeft ? { borderLeft: st.borderLeft } : {}),
    ...(st?.borderRight ? { borderRight: st.borderRight } : {}),
  }
}

interface EditingCellRef {
  readonly tableId: string
  readonly r: number
  readonly c: number
}

interface HeaderContextMenu {
  readonly kind: 'row' | 'col' | 'cell'
  readonly tableId: string
  readonly index: number
  readonly colIndex?: number
  readonly x: number
  readonly y: number
}

interface FillPreviewState {
  readonly tableId: string
  readonly minR: number
  readonly maxR: number
  readonly minC: number
  readonly maxC: number
}

interface NumbersCanvasProps {
  readonly bridge: NumbersSheetBridge
  readonly ptBrFormulas: boolean
  readonly showFormulas?: boolean
  readonly zoomPercent?: number
  readonly onDispatchCommand?: (command: string) => void
  readonly onExitNumbersMode: () => void
}

export function NumbersCanvas({
  bridge,
  ptBrFormulas,
  showFormulas = false,
  zoomPercent = 100,
  onDispatchCommand,
  onExitNumbersMode,
}: NumbersCanvasProps): React.JSX.Element {
  const sheetKey = bridge.getSheetKey()

  const buildInitialState = useCallback((): NumbersSavedState => {
    const saved = loadSavedState(sheetKey)
    if (saved) return saved
    const bounds = bridge.detectUsedBounds()
    const dims = bounds
      ? clampTableDimensions(Math.max(bounds.rows, 6), Math.max(bounds.cols, 4))
      : { rows: DEFAULT_ROWS, cols: DEFAULT_COLS }
    return {
      tables: [
        {
          id: 'tbl-1',
          title: 'Tabela 1',
          x: 56,
          y: 44,
          originRow: 0,
          originCol: 0,
          rows: dims.rows,
          cols: dims.cols,
        },
      ],
      texts: [],
      images: [],
    }
  }, [bridge, sheetKey])

  const initial = useMemo(() => buildInitialState(), [buildInitialState])
  const [tables, setTables] = useState<NumbersTableModel[]>(initial.tables)
  const [texts, setTexts] = useState<NumbersTextItem[]>(initial.texts)
  const [images, setImages] = useState<NumbersImageItem[]>(initial.images)

  const [selection, setSelection] = useState<NumbersSelection | null>(() => {
    const first = initial.tables[0]
    if (!first) return null
    const r = Math.min(1, first.rows - 1)
    const c = Math.min(1, first.cols - 1)
    return { tableId: first.id, anchorR: r, anchorC: c, focusR: r, focusC: c, mode: 'range' }
  })
  const [isDraggingSelection, setIsDraggingSelection] = useState(false)
  const [fillPreview, setFillPreview] = useState<FillPreviewState | null>(null)
  const [headerMenu, setHeaderMenu] = useState<HeaderContextMenu | null>(null)
  const [selectedItemId, setSelectedItemId] = useState<string | null>(null)
  const [editingTextId, setEditingTextId] = useState<string | null>(null)
  const [editing, setEditing] = useState<EditingCellRef | null>(null)
  const [draft, setDraft] = useState('')
  const [editingTitleId, setEditingTitleId] = useState<string | null>(null)
  const [titleDraft, setTitleDraft] = useState('')
  const [refreshTick, setRefreshTick] = useState(0)

  const canvasShellRef = useRef<HTMLDivElement | null>(null)
  const committingRef = useRef(false)
  const draftRef = useRef(draft)
  draftRef.current = draft
  const dragSelectRef = useRef<{
    tableId: string
    mode: 'range' | 'row' | 'col'
    anchorR: number
    anchorC: number
  } | null>(null)
  const formulaPickRef = useRef<{
    tableId: string
    anchorR: number
    anchorC: number
    startPos: number
    endPos: number
    dragging: boolean
  } | null>(null)
  const fillDragRef = useRef<{
    tableId: string
    srcMinR: number
    srcMaxR: number
    srcMinC: number
    srcMaxC: number
  } | null>(null)

  const cellInputRef = useRef<HTMLInputElement | null>(null)
  const formulaBarInputRef = useRef<HTMLInputElement | null>(null)
  const activeEditorSourceRef = useRef<'cell' | 'bar'>('cell')
  const imageInputRef = useRef<HTMLInputElement | null>(null)

  const getActiveInput = useCallback((): HTMLInputElement | null => {
    return activeEditorSourceRef.current === 'bar'
      ? formulaBarInputRef.current
      : cellInputRef.current
  }, [])

  const focusCanvas = useCallback(() => {
    requestAnimationFrame(() => {
      canvasShellRef.current?.focus({ preventScroll: true })
    })
  }, [])

  useEffect(() => {
    const next = buildInitialState()
    setTables(next.tables)
    setTexts(next.texts)
    setImages(next.images)
    setEditing(null)
    setHeaderMenu(null)
    setSelectedItemId(null)
    setEditingTextId(null)
    setFillPreview(null)
    const first = next.tables[0]
    if (first) {
      const r = Math.min(1, first.rows - 1)
      const c = Math.min(1, first.cols - 1)
      setSelection({ tableId: first.id, anchorR: r, anchorC: c, focusR: r, focusC: c, mode: 'range' })
    }
    setRefreshTick((n) => n + 1)
  }, [sheetKey, buildInitialState])

  useEffect(() => {
    saveState(sheetKey, { tables, texts, images })
  }, [sheetKey, tables, texts, images])

  useEffect(() => {
    setRefreshTick((n) => n + 1)
  }, [ptBrFormulas, showFormulas])

  // Subscribe to Ribbon formatting, AutoSum, Undo/Redo, and async formula recalculation completion
  useEffect(() => {
    return bridge.subscribeChanges(() => {
      setRefreshTick((n) => n + 1)
    })
  }, [bridge])

  const triggerRefresh = useCallback(() => {
    setRefreshTick((n) => n + 1)
    window.setTimeout(() => setRefreshTick((n) => n + 1), 60)
  }, [])

  const tableMergesMap = useMemo(() => {
    void refreshTick
    const sheetMerges = bridge.readMerges?.() ?? []
    const map = new Map<string, NumbersLocalMerge[]>()
    for (const tbl of tables) {
      map.set(tbl.id, resolveTableMerges(sheetMerges, tbl))
    }
    return map
  }, [bridge, tables, refreshTick])

  const activeTable = useMemo(
    () => (selection ? tables.find((t) => t.id === selection.tableId) ?? null : null),
    [selection, tables],
  )

  const activeMerges = useMemo(
    () => (activeTable ? (tableMergesMap.get(activeTable.id) ?? []) : []),
    [activeTable, tableMergesMap],
  )

  const activeBounds = useMemo(
    () =>
      selection && activeTable
        ? normalizeSelectionBounds(selection, activeTable, activeMerges)
        : null,
    [selection, activeTable, activeMerges],
  )

  const activeSingleMerge = useMemo(() => {
    if (!activeBounds) return undefined
    return activeMerges.find(
      (m) =>
        m.minR === activeBounds.minR &&
        m.maxR === activeBounds.maxR &&
        m.minC === activeBounds.minC &&
        m.maxC === activeBounds.maxC,
    )
  }, [activeBounds, activeMerges])

  const activeHasAnyMerge = useMemo(() => {
    if (!activeBounds) return false
    return activeMerges.some(
      (m) =>
        m.minR <= activeBounds.maxR &&
        m.maxR >= activeBounds.minR &&
        m.minC <= activeBounds.maxC &&
        m.maxC >= activeBounds.minC,
    )
  }, [activeBounds, activeMerges])

  // Sync Numbers selection to Univer so EVERY Ribbon tool (Bold, Fill, Color, AutoSum, Undo/Redo) works!
  useEffect(() => {
    if (!activeTable || !activeBounds) return
    bridge.syncSelection(
      activeTable.originRow + activeBounds.minR,
      activeTable.originCol + activeBounds.minC,
      activeBounds.maxR - activeBounds.minR + 1,
      activeBounds.maxC - activeBounds.minC + 1,
    )
  }, [bridge, activeTable, activeBounds])

  const tableData = useMemo(() => {
    void refreshTick
    const map = new Map<string, NumbersCellData[][]>()
    for (const tbl of tables) {
      map.set(tbl.id, bridge.readBlock(tbl.originRow, tbl.originCol, tbl.rows, tbl.cols))
    }
    return map
  }, [bridge, tables, refreshTick])

  const sheetTabs = useMemo(() => {
    void refreshTick
    return bridge.listSheets?.() ?? []
  }, [bridge, refreshTick])

  // Live parsed formula references whenever editing a formula (double-click, F2, typing, or formula bar!)
  const liveFormulaRefs = useMemo<readonly FormulaReferenceSpan[]>(() => {
    if (!editing) return []
    return parseFormulaReferences(draft)
  }, [editing, draft])

  // Commit Auto-Fill drag on mouseup
  useEffect(() => {
    const stopDrag = (): void => {
      if (dragSelectRef.current) {
        dragSelectRef.current = null
        setIsDraggingSelection(false)
      }
      if (formulaPickRef.current) {
        formulaPickRef.current.dragging = false
      }
      if (fillDragRef.current) {
        const fd = fillDragRef.current
        fillDragRef.current = null
        setFillPreview((preview) => {
          if (preview && preview.tableId === fd.tableId) {
            const tbl = tables.find((t) => t.id === fd.tableId)
            const grid = tableData.get(fd.tableId)
            if (tbl && grid) {
              // Expand table automatically if user dragged autofill beyond table bounds
              const neededRows = Math.max(tbl.rows, preview.maxR + 1)
              const neededCols = Math.max(tbl.cols, preview.maxC + 1)
              if (neededRows !== tbl.rows || neededCols !== tbl.cols) {
                const nextDims = clampTableDimensions(neededRows, neededCols)
                setTables((prev) =>
                  prev.map((t) =>
                    t.id === tbl.id ? { ...t, rows: nextDims.rows, cols: nextDims.cols } : t,
                  ),
                )
              }

              // Vertical fill (down or up)
              if (preview.maxR > fd.srcMaxR) {
                const count = preview.maxR - fd.srcMaxR
                for (let c = fd.srcMinC; c <= fd.srcMaxC; c++) {
                  const slice: NumbersCellData[] = []
                  for (let r = fd.srcMinR; r <= fd.srcMaxR; r++) {
                    slice.push(grid[r]?.[c] ?? { value: '', formula: '' })
                  }
                  for (let step = 0; step < count; step++) {
                    const targetR = fd.srcMaxR + 1 + step
                    const val = computeAutoFillEntry(slice, step, 1, true)
                    bridge.writeCell(tbl.originRow + targetR, tbl.originCol + c, val)
                  }
                }
              } else if (preview.minR < fd.srcMinR) {
                const count = fd.srcMinR - preview.minR
                for (let c = fd.srcMinC; c <= fd.srcMaxC; c++) {
                  const slice: NumbersCellData[] = []
                  for (let r = fd.srcMinR; r <= fd.srcMaxR; r++) {
                    slice.push(grid[r]?.[c] ?? { value: '', formula: '' })
                  }
                  for (let step = 0; step < count; step++) {
                    const targetR = fd.srcMinR - 1 - step
                    const val = computeAutoFillEntry(slice, step, -1, true)
                    bridge.writeCell(tbl.originRow + targetR, tbl.originCol + c, val)
                  }
                }
              }

              // Horizontal fill (right or left)
              if (preview.maxC > fd.srcMaxC) {
                const count = preview.maxC - fd.srcMaxC
                for (let r = fd.srcMinR; r <= fd.srcMaxR; r++) {
                  const slice: NumbersCellData[] = []
                  for (let c = fd.srcMinC; c <= fd.srcMaxC; c++) {
                    slice.push(grid[r]?.[c] ?? { value: '', formula: '' })
                  }
                  for (let step = 0; step < count; step++) {
                    const targetC = fd.srcMaxC + 1 + step
                    const val = computeAutoFillEntry(slice, step, 1, false)
                    bridge.writeCell(tbl.originRow + r, tbl.originCol + targetC, val)
                  }
                }
              } else if (preview.minC < fd.srcMinC) {
                const count = fd.srcMinC - preview.minC
                for (let r = fd.srcMinR; r <= fd.srcMaxR; r++) {
                  const slice: NumbersCellData[] = []
                  for (let c = fd.srcMinC; c <= fd.srcMaxC; c++) {
                    slice.push(grid[r]?.[c] ?? { value: '', formula: '' })
                  }
                  for (let step = 0; step < count; step++) {
                    const targetC = fd.srcMinC - 1 - step
                    const val = computeAutoFillEntry(slice, step, -1, false)
                    bridge.writeCell(tbl.originRow + r, tbl.originCol + targetC, val)
                  }
                }
              }

              setSelection({
                tableId: tbl.id,
                anchorR: preview.minR,
                anchorC: preview.minC,
                focusR: preview.maxR,
                focusC: preview.maxC,
                mode: 'range',
              })
              triggerRefresh()
            }
          }
          return null
        })
      }
    }
    window.addEventListener('mouseup', stopDrag)
    return () => window.removeEventListener('mouseup', stopDrag)
  }, [bridge, tableData, tables, triggerRefresh])

  // Close header context menu on outside click or Escape
  useEffect(() => {
    if (!headerMenu) return
    const close = (): void => setHeaderMenu(null)
    const onKey = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') setHeaderMenu(null)
    }
    window.addEventListener('mousedown', close)
    window.addEventListener('keydown', onKey)
    return () => {
      window.removeEventListener('mousedown', close)
      window.removeEventListener('keydown', onKey)
    }
  }, [headerMenu])

  const activeCellData = useMemo(() => {
    if (!selection) return { value: '', formula: '' }
    const grid = tableData.get(selection.tableId)
    return grid?.[selection.anchorR]?.[selection.anchorC] ?? { value: '', formula: '' }
  }, [selection, tableData])

  const activeAddress = useMemo(() => {
    if (!selection || !activeTable || !activeBounds) return ''
    const c1 = columnIndexToLetters(activeTable.originCol + activeBounds.minC)
    const c2 = columnIndexToLetters(activeTable.originCol + activeBounds.maxC)
    const r1 = activeTable.originRow + activeBounds.minR + 1
    const r2 = activeTable.originRow + activeBounds.maxR + 1
    if (selection.mode === 'col') {
      return c1 === c2 ? `Col ${c1}` : `Cols ${c1}:${c2}`
    }
    if (selection.mode === 'row') {
      return r1 === r2 ? `Linha ${r1}` : `Linhas ${r1}:${r2}`
    }
    return c1 === c2 && r1 === r2 ? `${c1}${r1}` : `${c1}${r1}:${c2}${r2}`
  }, [selection, activeTable, activeBounds])

  const rangeStats = useMemo(() => {
    if (!activeTable || !activeBounds) return null
    const cellCount =
      (activeBounds.maxR - activeBounds.minR + 1) * (activeBounds.maxC - activeBounds.minC + 1)
    if (cellCount <= 1) return null
    const grid = tableData.get(activeTable.id)
    if (!grid) return null
    let sum = 0
    let numCount = 0
    let nonEmpty = 0
    for (let r = activeBounds.minR; r <= activeBounds.maxR; r++) {
      for (let c = activeBounds.minC; c <= activeBounds.maxC; c++) {
        const raw = grid[r]?.[c]?.value ?? ''
        if (raw.trim() !== '') nonEmpty++
        const n = parseDisplayNumber(raw)
        if (n !== null) {
          sum += n
          numCount++
        }
      }
    }
    if (numCount >= 2) {
      const fmt = (n: number) => n.toLocaleString('pt-BR', { maximumFractionDigits: 2 })
      return `Soma: ${fmt(sum)} · Média: ${fmt(sum / numCount)} · Cont: ${numCount}`
    }
    if (nonEmpty >= 2) return `Cont.Valores: ${nonEmpty}`
    return null
  }, [activeTable, activeBounds, tableData])

  const startEditing = useCallback(
    (
      ref: EditingCellRef,
      seed?: string,
      preserveSelection = false,
      source: 'cell' | 'bar' = 'cell',
    ) => {
      const grid = tableData.get(ref.tableId)
      const cell = grid?.[ref.r]?.[ref.c] ?? { value: '', formula: '' }
      committingRef.current = false
      formulaPickRef.current = null
      activeEditorSourceRef.current = source
      setSelectedItemId(null)
      setHeaderMenu(null)
      if (!preserveSelection) {
        setSelection({
          tableId: ref.tableId,
          anchorR: ref.r,
          anchorC: ref.c,
          focusR: ref.r,
          focusC: ref.c,
          mode: 'range',
        })
      }
      const initialText = seed !== undefined ? seed : cell.formula || cell.value
      setEditing(ref)
      setDraft(initialText)
      requestAnimationFrame(() => {
        const input = source === 'bar' ? formulaBarInputRef.current : cellInputRef.current
        if (!input) return
        input.focus()
        if (seed === undefined) {
          // For formulas, place caret at end so user sees all colored range highlights immediately
          // without accidentally overwriting on arrow/click; for plain values, select all.
          if (initialText.trimStart().startsWith('=')) {
            input.setSelectionRange(initialText.length, initialText.length)
          } else {
            input.select()
          }
        } else {
          input.setSelectionRange(seed.length, seed.length)
        }
      })
    },
    [tableData],
  )

  const commitEdit = useCallback(
    (
      ref: EditingCellRef | null,
      text: string,
      restoreCanvasFocus = false,
      fillEntireSelection = false,
    ) => {
      if (!ref || committingRef.current) return
      committingRef.current = true
      const tbl = tables.find((t) => t.id === ref.tableId)
      formulaPickRef.current = null
      if (tbl) {
        const finalText = autoCloseFormulaParens(text)
        if (fillEntireSelection && activeBounds && selection?.tableId === tbl.id) {
          for (let r = activeBounds.minR; r <= activeBounds.maxR; r++) {
            for (let c = activeBounds.minC; c <= activeBounds.maxC; c++) {
              const cellText = finalText.trimStart().startsWith('=')
                ? shiftFormulaForFill(finalText, r - ref.r, c - ref.c)
                : finalText
              bridge.writeCell(tbl.originRow + r, tbl.originCol + c, cellText)
            }
          }
        } else {
          bridge.writeCell(tbl.originRow + ref.r, tbl.originCol + ref.c, finalText)
        }
      }
      setEditing(null)
      triggerRefresh()
      if (restoreCanvasFocus) focusCanvas()
      queueMicrotask(() => {
        committingRef.current = false
      })
    },
    [activeBounds, bridge, focusCanvas, selection?.tableId, tables, triggerRefresh],
  )

  const cancelEdit = useCallback(() => {
    committingRef.current = true
    formulaPickRef.current = null
    setEditing(null)
    focusCanvas()
    queueMicrotask(() => {
      committingRef.current = false
    })
  }, [focusCanvas])

  const formatCellRef = useCallback(
    (table: NumbersTableModel, r1: number, c1: number, r2 = r1, c2 = c1): string => {
      const minR = Math.min(r1, r2)
      const maxR = Math.max(r1, r2)
      const minC = Math.min(c1, c2)
      const maxC = Math.max(c1, c2)
      const a1 = `${columnIndexToLetters(table.originCol + minC)}${table.originRow + minR + 1}`
      if (minR === maxR && minC === maxC) return a1
      const a2 = `${columnIndexToLetters(table.originCol + maxC)}${table.originRow + maxR + 1}`
      return `${a1}:${a2}`
    },
    [],
  )

  // Click or drag cells (or row/col headers) to insert OR replace a formula reference
  const applyFormulaPick = useCallback(
    (
      table: NumbersTableModel,
      r1: number,
      c1: number,
      r2: number,
      c2: number,
      isDragExtend: boolean,
    ): boolean => {
      if (!editing) return false
      const currentDraft = draftRef.current
      if (!currentDraft.trimStart().startsWith('=')) return false

      const focusBackToEditor = (caretPos: number): void => {
        requestAnimationFrame(() => {
          const inp = getActiveInput()
          if (inp) {
            inp.focus()
            inp.setSelectionRange(caretPos, caretPos)
          }
        })
      }

      if (isDragExtend) {
        const pick = formulaPickRef.current
        if (!pick || !pick.dragging || pick.tableId !== table.id) return false
        const refText = formatCellRef(table, pick.anchorR, pick.anchorC, r2, c2)
        const nextDraft =
          currentDraft.slice(0, pick.startPos) + refText + currentDraft.slice(pick.endPos)
        pick.endPos = pick.startPos + refText.length
        setDraft(nextDraft)
        focusBackToEditor(pick.endPos)
        return true
      }

      const inp = getActiveInput()
      const selStart =
        inp && typeof inp.selectionStart === 'number' ? inp.selectionStart : currentDraft.length
      const selEnd =
        inp && typeof inp.selectionEnd === 'number' ? inp.selectionEnd : selStart

      const prevPick = formulaPickRef.current
      const beforeCursor = currentDraft.slice(0, selStart)
      const expectingAtCursor = isFormulaExpectingRef(beforeCursor)

      // Check if caret/selection sits inside or right at the boundary of an existing reference token!
      const parsedRefs = parseFormulaReferences(currentDraft)
      const touchingRef = !expectingAtCursor
        ? parsedRefs.find(
            (span) =>
              (selStart >= span.start && selEnd <= span.end) ||
              (selStart === span.end && selStart === selEnd),
          )
        : undefined

      if (!expectingAtCursor && !prevPick && !touchingRef) return false

      const refText = formatCellRef(table, r1, c1, r2, c2)
      let startPos: number
      let endPos: number
      let nextDraft: string

      if (prevPick && !expectingAtCursor && prevPick.endPos <= currentDraft.length) {
        startPos = prevPick.startPos
        nextDraft =
          currentDraft.slice(0, prevPick.startPos) + refText + currentDraft.slice(prevPick.endPos)
        endPos = startPos + refText.length
      } else if (touchingRef) {
        // Replace the existing reference under the cursor!
        startPos = touchingRef.start
        nextDraft =
          currentDraft.slice(0, touchingRef.start) + refText + currentDraft.slice(touchingRef.end)
        endPos = startPos + refText.length
      } else {
        startPos = selStart
        nextDraft = currentDraft.slice(0, selStart) + refText + currentDraft.slice(selEnd)
        endPos = startPos + refText.length
      }

      formulaPickRef.current = {
        tableId: table.id,
        anchorR: r1,
        anchorC: c1,
        startPos,
        endPos,
        dragging: true,
      }
      setDraft(nextDraft)
      focusBackToEditor(endPos)
      return true
    },
    [editing, formatCellRef, getActiveInput],
  )

  const moveSelection = useCallback(
    (table: NumbersTableModel, r: number, c: number, extend = false) => {
      const nextR = Math.max(0, Math.min(table.rows - 1, r))
      const nextC = Math.max(0, Math.min(table.cols - 1, c))
      const tblMerges = tableMergesMap.get(table.id) ?? []
      setSelection((prev) => {
        if (extend && prev && prev.tableId === table.id) {
          return { ...prev, focusR: nextR, focusC: nextC, mode: 'range' }
        }
        const hitMerge = findMergeContaining(tblMerges, nextR, nextC)
        if (hitMerge) {
          return {
            tableId: table.id,
            anchorR: hitMerge.minR,
            anchorC: hitMerge.minC,
            focusR: hitMerge.maxR,
            focusC: hitMerge.maxC,
            mode: 'range',
          }
        }
        return {
          tableId: table.id,
          anchorR: nextR,
          anchorC: nextC,
          focusR: nextR,
          focusC: nextC,
          mode: 'range',
        }
      })
    },
    [tableMergesMap],
  )

  // Step anchor inside an active multi-cell selection on Enter/Tab (classic Excel/Numbers behavior!)
  const stepAnchorInsideOrMove = useCallback(
    (table: NumbersTableModel, axis: 'vertical' | 'horizontal', backward: boolean) => {
      const tblMerges = tableMergesMap.get(table.id) ?? []
      setSelection((prev) => {
        if (!prev || prev.tableId !== table.id) return prev
        const b = normalizeSelectionBounds(prev, table, tblMerges)
        const singleMerged = tblMerges.find(
          (m) =>
            m.minR === b.minR && m.maxR === b.maxR && m.minC === b.minC && m.maxC === b.maxC,
        )
        const isMultiUnmerged = !singleMerged && (b.maxR > b.minR || b.maxC > b.minC)
        if (!isMultiUnmerged) {
          let nr = prev.anchorR
          let nc = prev.anchorC
          if (axis === 'vertical') {
            nr = singleMerged
              ? backward
                ? singleMerged.minR - 1
                : singleMerged.maxR + 1
              : prev.anchorR + (backward ? -1 : 1)
          } else {
            nc = singleMerged
              ? backward
                ? singleMerged.minC - 1
                : singleMerged.maxC + 1
              : prev.anchorC + (backward ? -1 : 1)
          }
          nr = Math.max(0, Math.min(table.rows - 1, nr))
          nc = Math.max(0, Math.min(table.cols - 1, nc))
          const hitMerge = findMergeContaining(tblMerges, nr, nc)
          if (hitMerge) {
            return {
              tableId: table.id,
              anchorR: hitMerge.minR,
              anchorC: hitMerge.minC,
              focusR: hitMerge.maxR,
              focusC: hitMerge.maxC,
              mode: 'range',
            }
          }
          return { tableId: table.id, anchorR: nr, anchorC: nc, focusR: nr, focusC: nc, mode: 'range' }
        }
        let r = prev.anchorR
        let c = prev.anchorC
        if (axis === 'vertical') {
          r += backward ? -1 : 1
          if (r > b.maxR) {
            r = b.minR
            c = c + 1 > b.maxC ? b.minC : c + 1
          } else if (r < b.minR) {
            r = b.maxR
            c = c - 1 < b.minC ? b.maxC : c - 1
          }
        } else {
          c += backward ? -1 : 1
          if (c > b.maxC) {
            c = b.minC
            r = r + 1 > b.maxR ? b.minR : r + 1
          } else if (c < b.minC) {
            c = b.maxC
            r = r - 1 < b.minR ? b.maxR : r - 1
          }
        }
        const hit = findMergeContaining(tblMerges, r, c)
        if (hit) {
          r = hit.minR
          c = hit.minC
        }
        return { ...prev, anchorR: r, anchorC: c }
      })
    },
    [tableMergesMap],
  )

  const updateTable = useCallback(
    (id: string, updater: (t: NumbersTableModel) => NumbersTableModel) => {
      setTables((prev) => prev.map((t) => (t.id === id ? updater(t) : t)))
    },
    [],
  )

  const handleInsertRowAt = useCallback(
    (tableId: string, atRowOffset: number) => {
      const tbl = tables.find((t) => t.id === tableId)
      if (!tbl) return
      const next = clampTableDimensions(tbl.rows + 1, tbl.cols)
      if (next.rows === tbl.rows) return
      bridge.insertRowInBlock(tbl.originRow, tbl.originCol, tbl.rows, tbl.cols, atRowOffset)
      updateTable(tableId, (t) => ({ ...t, rows: next.rows }))
      const r = Math.min(atRowOffset, next.rows - 1)
      setSelection({ tableId, anchorR: r, anchorC: 0, focusR: r, focusC: tbl.cols - 1, mode: 'row' })
      setHeaderMenu(null)
      triggerRefresh()
    },
    [bridge, tables, triggerRefresh, updateTable],
  )

  const handleDeleteRowAt = useCallback(
    (tableId: string, atRowOffset: number) => {
      const tbl = tables.find((t) => t.id === tableId)
      if (!tbl || tbl.rows <= 1) return
      const next = clampTableDimensions(tbl.rows - 1, tbl.cols)
      bridge.deleteRowInBlock(tbl.originRow, tbl.originCol, tbl.rows, tbl.cols, atRowOffset)
      updateTable(tableId, (t) => ({ ...t, rows: next.rows }))
      const r = Math.min(atRowOffset, next.rows - 1)
      setSelection({ tableId, anchorR: r, anchorC: 0, focusR: r, focusC: tbl.cols - 1, mode: 'row' })
      setHeaderMenu(null)
      triggerRefresh()
    },
    [bridge, tables, triggerRefresh, updateTable],
  )

  const handleInsertColAt = useCallback(
    (tableId: string, atColOffset: number) => {
      const tbl = tables.find((t) => t.id === tableId)
      if (!tbl) return
      const next = clampTableDimensions(tbl.rows, tbl.cols + 1)
      if (next.cols === tbl.cols) return
      bridge.insertColInBlock(tbl.originRow, tbl.originCol, tbl.rows, tbl.cols, atColOffset)
      updateTable(tableId, (t) => ({ ...t, cols: next.cols }))
      const c = Math.min(atColOffset, next.cols - 1)
      setSelection({ tableId, anchorR: 0, anchorC: c, focusR: tbl.rows - 1, focusC: c, mode: 'col' })
      setHeaderMenu(null)
      triggerRefresh()
    },
    [bridge, tables, triggerRefresh, updateTable],
  )

  const handleDeleteColAt = useCallback(
    (tableId: string, atColOffset: number) => {
      const tbl = tables.find((t) => t.id === tableId)
      if (!tbl || tbl.cols <= 1) return
      const next = clampTableDimensions(tbl.rows, tbl.cols - 1)
      bridge.deleteColInBlock(tbl.originRow, tbl.originCol, tbl.rows, tbl.cols, atColOffset)
      updateTable(tableId, (t) => ({ ...t, cols: next.cols }))
      const c = Math.min(atColOffset, next.cols - 1)
      setSelection({ tableId, anchorR: 0, anchorC: c, focusR: tbl.rows - 1, focusC: c, mode: 'col' })
      setHeaderMenu(null)
      triggerRefresh()
    },
    [bridge, tables, triggerRefresh, updateTable],
  )

  const startResizeColumn = useCallback(
    (table: NumbersTableModel, colOffset: number, e: React.MouseEvent) => {
      e.preventDefault()
      e.stopPropagation()
      const startX = e.clientX
      const origW = getColW(table, colOffset)
      let lastW = origW

      const onMove = (ev: MouseEvent): void => {
        lastW = Math.max(MIN_COL_W, Math.min(MAX_COL_W, Math.round(origW + (ev.clientX - startX))))
        updateTable(table.id, (t) => ({
          ...t,
          colWidths: { ...(t.colWidths ?? {}), [colOffset]: lastW },
        }))
      }
      const onUp = (): void => {
        window.removeEventListener('mousemove', onMove)
        window.removeEventListener('mouseup', onUp)
        bridge.setColumnWidth(table.originCol + colOffset, lastW)
      }
      window.addEventListener('mousemove', onMove)
      window.addEventListener('mouseup', onUp)
    },
    [bridge, updateTable],
  )

  const autoFitColumn = useCallback(
    (table: NumbersTableModel, colOffset: number) => {
      const grid = tableData.get(table.id)
      let maxChars = 6
      if (grid) {
        for (let r = 0; r < table.rows; r++) {
          const cell = grid[r]?.[colOffset]
          const text = (showFormulas && cell?.formula ? cell.formula : cell?.value) ?? ''
          if (text.length > maxChars) maxChars = text.length
        }
      }
      const fitW = Math.max(MIN_COL_W, Math.min(MAX_COL_W, maxChars * 9 + 28))
      updateTable(table.id, (t) => ({
        ...t,
        colWidths: { ...(t.colWidths ?? {}), [colOffset]: fitW },
      }))
      bridge.setColumnWidth(table.originCol + colOffset, fitW)
    },
    [bridge, showFormulas, tableData, updateTable],
  )

  const startResizeRow = useCallback(
    (table: NumbersTableModel, rowOffset: number, e: React.MouseEvent) => {
      e.preventDefault()
      e.stopPropagation()
      const startY = e.clientY
      const origH = getRowH(table, rowOffset)
      let lastH = origH

      const onMove = (ev: MouseEvent): void => {
        lastH = Math.max(MIN_ROW_H, Math.min(MAX_ROW_H, Math.round(origH + (ev.clientY - startY))))
        updateTable(table.id, (t) => ({
          ...t,
          rowHeights: { ...(t.rowHeights ?? {}), [rowOffset]: lastH },
        }))
      }
      const onUp = (): void => {
        window.removeEventListener('mousemove', onMove)
        window.removeEventListener('mouseup', onUp)
        bridge.setRowHeight(table.originRow + rowOffset, lastH)
      }
      window.addEventListener('mousemove', onMove)
      window.addEventListener('mouseup', onUp)
    },
    [bridge, updateTable],
  )

  const startAutoFillDrag = useCallback(
    (
      table: NumbersTableModel,
      bounds: { minR: number; maxR: number; minC: number; maxC: number },
      e: React.MouseEvent,
    ) => {
      e.preventDefault()
      e.stopPropagation()
      fillDragRef.current = {
        tableId: table.id,
        srcMinR: bounds.minR,
        srcMaxR: bounds.maxR,
        srcMinC: bounds.minC,
        srcMaxC: bounds.maxC,
      }
      setFillPreview({
        tableId: table.id,
        minR: bounds.minR,
        maxR: bounds.maxR,
        minC: bounds.minC,
        maxC: bounds.maxC,
      })
    },
    [],
  )

  const addNewTable = useCallback(() => {
    setSelectedItemId(null)
    setHeaderMenu(null)
    setTables((prev) => {
      const num = prev.length + 1
      const last = prev[prev.length - 1]
      const nextX = last ? Math.min(last.x + 48, 340) : 56
      const nextY = last ? last.y + last.rows * DEFAULT_ROW_H + 110 : 44
      const newTbl: NumbersTableModel = {
        id: `tbl-${Date.now()}`,
        title: `Tabela ${num}`,
        x: nextX,
        y: nextY,
        originRow: nextTableOriginRow(prev),
        originCol: 0,
        rows: 6,
        cols: 4,
      }
      setSelection({
        tableId: newTbl.id,
        anchorR: 1,
        anchorC: 1,
        focusR: 1,
        focusC: 1,
        mode: 'range',
      })
      return [...prev, newTbl]
    })
  }, [])

  const addTextBox = useCallback(() => {
    const id = `txt-${Date.now()}`
    const offset = (texts.length % 5) * 28
    const item: NumbersTextItem = {
      id,
      x: 56 + offset,
      y: 20 + offset,
      width: 280,
      text: 'Digite seu texto aqui…',
      fontSize: 'md',
      bold: false,
    }
    setTexts((prev) => [...prev, item])
    setSelection(null)
    setHeaderMenu(null)
    setSelectedItemId(id)
    setEditingTextId(id)
  }, [texts.length])

  const handleImageFileSelected = useCallback((e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    e.target.value = ''
    if (!file) return
    const reader = new FileReader()
    reader.onload = () => {
      const src = typeof reader.result === 'string' ? reader.result : ''
      if (!src) return
      const probe = new Image()
      probe.onload = () => {
        const maxW = 360
        const ratio = probe.naturalHeight > 0 ? probe.naturalWidth / probe.naturalHeight : 16 / 9
        const width = Math.min(maxW, Math.max(120, probe.naturalWidth || 280))
        const height = Math.round(width / ratio)
        const id = `img-${Date.now()}`
        setImages((prev) => [
          ...prev,
          { id, x: 520, y: 48 + (prev.length % 4) * 32, width, height, src, alt: file.name },
        ])
        setSelection(null)
        setHeaderMenu(null)
        setSelectedItemId(id)
      }
      probe.src = src
    }
    reader.readAsDataURL(file)
  }, [])

  const organizeTables = useCallback(() => {
    setTables((prev) => {
      let yCursor = 44
      return prev.map((tbl) => {
        const placed = { ...tbl, x: 56, y: yCursor }
        yCursor += tbl.rows * DEFAULT_ROW_H + 120
        return placed
      })
    })
  }, [])

  const removeTable = useCallback((id: string) => {
    setTables((prev) => {
      if (prev.length <= 1) return prev
      const next = prev.filter((t) => t.id !== id)
      setSelection((cur) =>
        cur?.tableId === id
          ? { tableId: next[0]!.id, anchorR: 0, anchorC: 0, focusR: 0, focusC: 0, mode: 'range' }
          : cur,
      )
      return next
    })
  }, [])

  const startDragTable = useCallback(
    (table: NumbersTableModel, e: React.MouseEvent) => {
      e.preventDefault()
      e.stopPropagation()
      const startX = e.clientX
      const startY = e.clientY
      const origX = table.x
      const origY = table.y

      const onMove = (ev: MouseEvent): void => {
        const nextX = Math.max(12, origX + (ev.clientX - startX))
        const nextY = Math.max(12, origY + (ev.clientY - startY))
        updateTable(table.id, (t) => ({ ...t, x: nextX, y: nextY }))
      }
      const onUp = (): void => {
        window.removeEventListener('mousemove', onMove)
        window.removeEventListener('mouseup', onUp)
      }
      window.addEventListener('mousemove', onMove)
      window.addEventListener('mouseup', onUp)
    },
    [updateTable],
  )

  const startDragElement = useCallback(
    (
      kind: 'text' | 'image',
      id: string,
      origX: number,
      origY: number,
      e: React.MouseEvent,
    ) => {
      e.preventDefault()
      e.stopPropagation()
      const startX = e.clientX
      const startY = e.clientY

      const onMove = (ev: MouseEvent): void => {
        const nextX = Math.max(12, origX + (ev.clientX - startX))
        const nextY = Math.max(12, origY + (ev.clientY - startY))
        if (kind === 'text') {
          setTexts((prev) => prev.map((it) => (it.id === id ? { ...it, x: nextX, y: nextY } : it)))
        } else {
          setImages((prev) => prev.map((it) => (it.id === id ? { ...it, x: nextX, y: nextY } : it)))
        }
      }
      const onUp = (): void => {
        window.removeEventListener('mousemove', onMove)
        window.removeEventListener('mouseup', onUp)
      }
      window.addEventListener('mousemove', onMove)
      window.addEventListener('mouseup', onUp)
    },
    [],
  )

  const startResizeImage = useCallback((img: NumbersImageItem, e: React.MouseEvent) => {
    e.preventDefault()
    e.stopPropagation()
    const startX = e.clientX
    const origW = img.width
    const ratio = img.height > 0 ? img.width / img.height : 1

    const onMove = (ev: MouseEvent): void => {
      const nextW = Math.max(60, Math.min(960, origW + (ev.clientX - startX)))
      const nextH = Math.max(40, Math.round(nextW / ratio))
      setImages((prev) =>
        prev.map((it) => (it.id === img.id ? { ...it, width: nextW, height: nextH } : it)),
      )
    }
    const onUp = (): void => {
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
  }, [])

  const startResizeTable = useCallback(
    (table: NumbersTableModel, axis: 'cols' | 'rows' | 'both', e: React.MouseEvent) => {
      e.preventDefault()
      e.stopPropagation()
      const startX = e.clientX
      const startY = e.clientY
      const origRows = table.rows
      const origCols = table.cols
      let dragged = false

      const onMove = (ev: MouseEvent): void => {
        const dx = ev.clientX - startX
        const dy = ev.clientY - startY
        if (Math.abs(dx) > 6 || Math.abs(dy) > 6) dragged = true
        const deltaCols = axis === 'rows' ? 0 : Math.round(dx / DEFAULT_COL_W)
        const deltaRows = axis === 'cols' ? 0 : Math.round(dy / DEFAULT_ROW_H)
        const next = clampTableDimensions(origRows + deltaRows, origCols + deltaCols)
        updateTable(table.id, (t) => ({ ...t, rows: next.rows, cols: next.cols }))
        setSelection((cur) =>
          cur && cur.tableId === table.id
            ? {
                ...cur,
                anchorR: Math.min(cur.anchorR, next.rows - 1),
                anchorC: Math.min(cur.anchorC, next.cols - 1),
                focusR: Math.min(cur.focusR, next.rows - 1),
                focusC: Math.min(cur.focusC, next.cols - 1),
              }
            : cur,
        )
      }
      const onUp = (): void => {
        window.removeEventListener('mousemove', onMove)
        window.removeEventListener('mouseup', onUp)
        if (!dragged) {
          updateTable(table.id, (t) => {
            const next = clampTableDimensions(
              t.rows + (axis === 'cols' ? 0 : 1),
              t.cols + (axis === 'rows' ? 0 : 1),
            )
            return { ...t, rows: next.rows, cols: next.cols }
          })
        }
      }
      window.addEventListener('mousemove', onMove)
      window.addEventListener('mouseup', onUp)
    },
    [updateTable],
  )

  // Complete spreadsheet keyboard handling (Copy, Cut, Auto-expand Paste, Select All, Fill Down/Right, Arrows, Enter/Tab cycling)
  const handleCanvasKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      if (editing || editingTitleId || editingTextId) return
      if (selectedItemId && (e.key === 'Backspace' || e.key === 'Delete')) {
        e.preventDefault()
        setTexts((prev) => prev.filter((it) => it.id !== selectedItemId))
        setImages((prev) => prev.filter((it) => it.id !== selectedItemId))
        setSelectedItemId(null)
        return
      }
      if (!selection || !activeTable || !activeBounds) return

      const mod = e.metaKey || e.ctrlKey
      const keyLower = e.key.toLowerCase()

      // Cmd/Ctrl + A: select entire active table
      if (mod && !e.shiftKey && !e.altKey && keyLower === 'a') {
        e.preventDefault()
        setSelection({
          tableId: activeTable.id,
          anchorR: 0,
          anchorC: 0,
          focusR: activeTable.rows - 1,
          focusC: activeTable.cols - 1,
          mode: 'range',
        })
        return
      }

      // Cmd/Ctrl + C or Cmd/Ctrl + X (Copy / Cut)
      if (mod && !e.shiftKey && !e.altKey && (keyLower === 'c' || keyLower === 'x')) {
        e.preventDefault()
        const grid = tableData.get(activeTable.id)
        if (!grid) return
        const lines: string[] = []
        for (let r = activeBounds.minR; r <= activeBounds.maxR; r++) {
          const cols: string[] = []
          for (let c = activeBounds.minC; c <= activeBounds.maxC; c++) {
            const cell = grid[r]?.[c]
            cols.push(cell?.formula || cell?.value || '')
          }
          lines.push(cols.join('\t'))
        }
        void navigator.clipboard?.writeText(lines.join('\n'))
        if (keyLower === 'x') {
          for (let r = activeBounds.minR; r <= activeBounds.maxR; r++) {
            for (let c = activeBounds.minC; c <= activeBounds.maxC; c++) {
              bridge.writeCell(activeTable.originRow + r, activeTable.originCol + c, '')
            }
          }
          triggerRefresh()
        }
        return
      }

      // Cmd/Ctrl + V (Paste with auto-expand of Numbers table if pasted block exceeds current size!)
      if (mod && !e.shiftKey && !e.altKey && keyLower === 'v') {
        e.preventDefault()
        void navigator.clipboard?.readText().then((clip) => {
          if (!clip) return
          const rawLines = clip.replace(/\r\n/g, '\n').replace(/\n$/, '').split('\n')
          let maxColsNeeded = activeTable.cols
          rawLines.forEach((line) => {
            const cols = line.split('\t')
            maxColsNeeded = Math.max(maxColsNeeded, activeBounds.minC + cols.length)
          })
          const maxRowsNeeded = Math.max(activeTable.rows, activeBounds.minR + rawLines.length)
          const expanded = clampTableDimensions(maxRowsNeeded, maxColsNeeded)
          if (expanded.rows !== activeTable.rows || expanded.cols !== activeTable.cols) {
            updateTable(activeTable.id, (t) => ({ ...t, rows: expanded.rows, cols: expanded.cols }))
          }
          rawLines.forEach((line, dr) => {
            const cols = line.split('\t')
            cols.forEach((val, dc) => {
              const targetR = activeBounds.minR + dr
              const targetC = activeBounds.minC + dc
              if (targetR < expanded.rows && targetC < expanded.cols) {
                bridge.writeCell(
                  activeTable.originRow + targetR,
                  activeTable.originCol + targetC,
                  val,
                )
              }
            })
          })
          setSelection({
            tableId: activeTable.id,
            anchorR: activeBounds.minR,
            anchorC: activeBounds.minC,
            focusR: Math.min(expanded.rows - 1, activeBounds.minR + rawLines.length - 1),
            focusC: Math.min(
              expanded.cols - 1,
              activeBounds.minC + (rawLines[0]?.split('\t').length ?? 1) - 1,
            ),
            mode: 'range',
          })
          triggerRefresh()
        })
        return
      }

      // Cmd/Ctrl + D (Fill Down)
      if (mod && !e.shiftKey && !e.altKey && keyLower === 'd' && activeBounds.maxR > activeBounds.minR) {
        e.preventDefault()
        const grid = tableData.get(activeTable.id)
        if (!grid) return
        for (let c = activeBounds.minC; c <= activeBounds.maxC; c++) {
          const src = grid[activeBounds.minR]?.[c] ?? { value: '', formula: '' }
          for (let r = activeBounds.minR + 1; r <= activeBounds.maxR; r++) {
            const val = src.formula
              ? shiftFormulaForFill(src.formula, r - activeBounds.minR, 0)
              : src.value
            bridge.writeCell(activeTable.originRow + r, activeTable.originCol + c, val)
          }
        }
        triggerRefresh()
        return
      }

      // Cmd/Ctrl + R (Fill Right)
      if (mod && !e.shiftKey && !e.altKey && keyLower === 'r' && activeBounds.maxC > activeBounds.minC) {
        e.preventDefault()
        const grid = tableData.get(activeTable.id)
        if (!grid) return
        for (let r = activeBounds.minR; r <= activeBounds.maxR; r++) {
          const src = grid[r]?.[activeBounds.minC] ?? { value: '', formula: '' }
          for (let c = activeBounds.minC + 1; c <= activeBounds.maxC; c++) {
            const val = src.formula
              ? shiftFormulaForFill(src.formula, 0, c - activeBounds.minC)
              : src.value
            bridge.writeCell(activeTable.originRow + r, activeTable.originCol + c, val)
          }
        }
        triggerRefresh()
        return
      }

      if (e.key === 'ArrowDown') {
        e.preventDefault()
        const nextR = e.shiftKey
          ? selection.focusR + 1
          : activeSingleMerge
            ? activeSingleMerge.maxR + 1
            : selection.anchorR + 1
        const baseC = e.shiftKey ? selection.focusC : selection.anchorC
        moveSelection(activeTable, nextR, baseC, e.shiftKey)
      } else if (e.key === 'ArrowUp') {
        e.preventDefault()
        const nextR = e.shiftKey
          ? selection.focusR - 1
          : activeSingleMerge
            ? activeSingleMerge.minR - 1
            : selection.anchorR - 1
        const baseC = e.shiftKey ? selection.focusC : selection.anchorC
        moveSelection(activeTable, nextR, baseC, e.shiftKey)
      } else if (e.key === 'ArrowRight') {
        e.preventDefault()
        const baseR = e.shiftKey ? selection.focusR : selection.anchorR
        const nextC = e.shiftKey
          ? selection.focusC + 1
          : activeSingleMerge
            ? activeSingleMerge.maxC + 1
            : selection.anchorC + 1
        moveSelection(activeTable, baseR, nextC, e.shiftKey)
      } else if (e.key === 'ArrowLeft') {
        e.preventDefault()
        const baseR = e.shiftKey ? selection.focusR : selection.anchorR
        const nextC = e.shiftKey
          ? selection.focusC - 1
          : activeSingleMerge
            ? activeSingleMerge.minC - 1
            : selection.anchorC - 1
        moveSelection(activeTable, baseR, nextC, e.shiftKey)
      } else if (e.key === 'Tab') {
        e.preventDefault()
        stepAnchorInsideOrMove(activeTable, 'horizontal', e.shiftKey)
      } else if (e.key === 'Enter') {
        e.preventDefault()
        stepAnchorInsideOrMove(activeTable, 'vertical', e.shiftKey)
      } else if (e.key === 'F2') {
        e.preventDefault()
        startEditing({
          tableId: activeTable.id,
          r: selection.anchorR,
          c: selection.anchorC,
        })
      } else if (e.key === 'Backspace' || e.key === 'Delete') {
        e.preventDefault()
        for (let r = activeBounds.minR; r <= activeBounds.maxR; r++) {
          for (let c = activeBounds.minC; c <= activeBounds.maxC; c++) {
            bridge.writeCell(activeTable.originRow + r, activeTable.originCol + c, '')
          }
        }
        triggerRefresh()
      } else if (e.key.length === 1 && !mod && !e.altKey) {
        e.preventDefault()
        const isMulti =
          activeBounds.maxR > activeBounds.minR || activeBounds.maxC > activeBounds.minC
        startEditing(
          { tableId: activeTable.id, r: selection.anchorR, c: selection.anchorC },
          e.key,
          isMulti,
          'cell',
        )
      }
    },
    [
      activeBounds,
      activeSingleMerge,
      activeTable,
      bridge,
      editing,
      editingTextId,
      editingTitleId,
      moveSelection,
      selectedItemId,
      selection,
      startEditing,
      stepAnchorInsideOrMove,
      tableData,
      triggerRefresh,
      updateTable,
    ],
  )

  const formulaBarDisplay = editing ? draft : activeCellData.formula || activeCellData.value

  return (
    <div
      ref={canvasShellRef}
      className="numbers-canvas-shell"
      tabIndex={0}
      onKeyDown={handleCanvasKeyDown}
      aria-label="Modo Numbers"
    >
      <input
        ref={imageInputRef}
        type="file"
        accept="image/*"
        style={{ display: 'none' }}
        onChange={handleImageFileSelected}
      />

      <div className="numbers-toolbar">
        <div className="numbers-toolbar-left">
          <button
            type="button"
            className="numbers-tool-btn numbers-tool-btn-primary"
            onClick={addNewTable}
          >
            + Tabela
          </button>
          <button type="button" className="numbers-tool-btn" onClick={addTextBox}>
            + Texto
          </button>
          <button
            type="button"
            className="numbers-tool-btn"
            onClick={() => imageInputRef.current?.click()}
          >
            + Imagem
          </button>
          <button type="button" className="numbers-tool-btn" onClick={organizeTables}>
            Organizar
          </button>

          {onDispatchCommand &&
            activeBounds &&
            (activeHasAnyMerge ||
              activeBounds.maxR > activeBounds.minR ||
              activeBounds.maxC > activeBounds.minC) && (
              <button
                type="button"
                className="numbers-tool-btn"
                title={
                  activeHasAnyMerge
                    ? 'Desfazer mesclagem das células selecionadas'
                    : 'Mesclar e centralizar as células selecionadas'
                }
                onClick={() => {
                  onDispatchCommand(activeHasAnyMerge ? 'merge:unmerge' : 'merge:center')
                  triggerRefresh()
                }}
              >
                {activeHasAnyMerge ? 'Desmesclar' : 'Mesclar'}
              </button>
            )}

          {selection && activeTable && selection.mode === 'row' && (
            <>
              <span className="numbers-toolbar-sep" aria-hidden="true" />
              <button
                type="button"
                className="numbers-tool-btn"
                onClick={() => handleInsertRowAt(activeTable.id, selection.anchorR)}
              >
                + Linha acima
              </button>
              <button
                type="button"
                className="numbers-tool-btn"
                onClick={() => handleInsertRowAt(activeTable.id, selection.anchorR + 1)}
              >
                + Linha abaixo
              </button>
              {activeTable.rows > 1 && (
                <button
                  type="button"
                  className="numbers-tool-btn"
                  onClick={() => handleDeleteRowAt(activeTable.id, selection.anchorR)}
                >
                  Excluir linha
                </button>
              )}
            </>
          )}
          {selection && activeTable && selection.mode === 'col' && (
            <>
              <span className="numbers-toolbar-sep" aria-hidden="true" />
              <button
                type="button"
                className="numbers-tool-btn"
                onClick={() => handleInsertColAt(activeTable.id, selection.anchorC)}
              >
                + Coluna antes
              </button>
              <button
                type="button"
                className="numbers-tool-btn"
                onClick={() => handleInsertColAt(activeTable.id, selection.anchorC + 1)}
              >
                + Coluna depois
              </button>
              {activeTable.cols > 1 && (
                <button
                  type="button"
                  className="numbers-tool-btn"
                  onClick={() => handleDeleteColAt(activeTable.id, selection.anchorC)}
                >
                  Excluir coluna
                </button>
              )}
            </>
          )}

          <span className="numbers-toolbar-sep" aria-hidden="true" />
          <span className="numbers-cell-ref" title="Seleção atual na planilha">
            {activeAddress || '—'}
          </span>
          <span className="numbers-fx-badge" aria-hidden="true">
            fx
          </span>
          <input
            ref={formulaBarInputRef}
            type="text"
            className="numbers-formula-input"
            value={formulaBarDisplay}
            placeholder={
              ptBrFormulas
                ? 'Valor ou fórmula (ex.: =SOMA(B2:B10))'
                : 'Value or formula (e.g. =SUM(B2:B10))'
            }
            onFocus={() => {
              activeEditorSourceRef.current = 'bar'
              if (selection && !editing) {
                setEditing({
                  tableId: selection.tableId,
                  r: selection.anchorR,
                  c: selection.anchorC,
                })
                setDraft(activeCellData.formula || activeCellData.value)
              }
            }}
            onChange={(e) => {
              activeEditorSourceRef.current = 'bar'
              formulaPickRef.current = null
              setDraft(e.target.value)
            }}
            onKeyDown={(e) => {
              e.stopPropagation()
              if (e.key === 'Enter' && selection) {
                e.preventDefault()
                const fillAll = e.metaKey || e.ctrlKey
                commitEdit(
                  { tableId: selection.tableId, r: selection.anchorR, c: selection.anchorC },
                  draft,
                  true,
                  fillAll,
                )
                if (activeTable && !fillAll) {
                  stepAnchorInsideOrMove(activeTable, 'vertical', e.shiftKey)
                }
              } else if (e.key === 'Tab' && selection && activeTable) {
                e.preventDefault()
                commitEdit(
                  { tableId: selection.tableId, r: selection.anchorR, c: selection.anchorC },
                  draft,
                  true,
                )
                stepAnchorInsideOrMove(activeTable, 'horizontal', e.shiftKey)
              } else if (e.key === 'Escape') {
                e.preventDefault()
                cancelEdit()
              }
            }}
            onBlur={() => {
              if (
                editing &&
                activeEditorSourceRef.current === 'bar' &&
                !formulaPickRef.current?.dragging
              ) {
                commitEdit(editing, draft)
              }
            }}
          />

          {/* Live colored formula reference chips matching the highlighted cells on the grid */}
          {editing && liveFormulaRefs.length > 0 && (
            <div className="numbers-formula-chips" aria-label="Intervalos referenciados na fórmula">
              {liveFormulaRefs.map((ref, idx) => (
                <span
                  key={`${ref.start}-${idx}`}
                  className={`numbers-ref-chip ref-color-${ref.colorIndex}`}
                  title={`Referência ${ref.token}`}
                >
                  {ref.token}
                </span>
              ))}
            </div>
          )}
        </div>
        <div className="numbers-toolbar-right">
          {rangeStats && <span className="numbers-sync-hint">{rangeStats}</span>}
          <button
            type="button"
            className="numbers-tool-btn"
            onClick={onExitNumbersMode}
            title="Voltar para a grade completa estilo Excel"
          >
            Voltar ao Excel
          </button>
        </div>
      </div>

      {/* Pure page canvas (no cards!) */}
      <div
        className="numbers-stage"
        style={zoomPercent !== 100 ? ({ zoom: zoomPercent / 100 } as React.CSSProperties) : undefined}
        onMouseDown={(e) => {
          if (e.target === e.currentTarget) {
            if (editing) commitEdit(editing, draft)
            setSelection(null)
            setHeaderMenu(null)
            setSelectedItemId(null)
            setEditingTextId(null)
          }
        }}
      >
        {/* Freeform Text elements on the page */}
        {texts.map((item) => {
          const isSelected = selectedItemId === item.id
          const isEditingThis = editingTextId === item.id
          return (
            <div
              key={item.id}
              className={`numbers-text-item numbers-text-${item.fontSize}${item.bold ? ' is-bold' : ''}${isSelected ? ' is-selected' : ''}`}
              style={{ left: item.x, top: item.y, width: item.width }}
              onMouseDown={(e) => {
                e.stopPropagation()
                if (editing) commitEdit(editing, draft)
                setSelection(null)
                setHeaderMenu(null)
                setSelectedItemId(item.id)
                if (!isEditingThis) startDragElement('text', item.id, item.x, item.y, e)
              }}
              onDoubleClick={(e) => {
                e.stopPropagation()
                setEditingTextId(item.id)
              }}
            >
              {isSelected && (
                <div className="numbers-item-controls" onMouseDown={(e) => e.stopPropagation()}>
                  <button
                    type="button"
                    className={`numbers-item-chip${item.fontSize === 'sm' ? ' is-on' : ''}`}
                    onClick={() =>
                      setTexts((prev) =>
                        prev.map((it) => (it.id === item.id ? { ...it, fontSize: 'sm' } : it)),
                      )
                    }
                  >
                    P
                  </button>
                  <button
                    type="button"
                    className={`numbers-item-chip${item.fontSize === 'md' ? ' is-on' : ''}`}
                    onClick={() =>
                      setTexts((prev) =>
                        prev.map((it) => (it.id === item.id ? { ...it, fontSize: 'md' } : it)),
                      )
                    }
                  >
                    M
                  </button>
                  <button
                    type="button"
                    className={`numbers-item-chip${item.fontSize === 'lg' ? ' is-on' : ''}`}
                    onClick={() =>
                      setTexts((prev) =>
                        prev.map((it) => (it.id === item.id ? { ...it, fontSize: 'lg' } : it)),
                      )
                    }
                  >
                    G
                  </button>
                  <button
                    type="button"
                    className={`numbers-item-chip${item.bold ? ' is-on' : ''}`}
                    onClick={() =>
                      setTexts((prev) =>
                        prev.map((it) => (it.id === item.id ? { ...it, bold: !it.bold } : it)),
                      )
                    }
                  >
                    <strong>N</strong>
                  </button>
                  <button
                    type="button"
                    className="numbers-item-chip numbers-item-del"
                    title="Remover texto"
                    onClick={() => {
                      setTexts((prev) => prev.filter((it) => it.id !== item.id))
                      setSelectedItemId(null)
                      setEditingTextId(null)
                    }}
                  >
                    ×
                  </button>
                </div>
              )}

              {isEditingThis ? (
                <textarea
                  className="numbers-text-editor"
                  value={item.text}
                  autoFocus
                  rows={2}
                  onMouseDown={(e) => e.stopPropagation()}
                  onChange={(e) =>
                    setTexts((prev) =>
                      prev.map((it) => (it.id === item.id ? { ...it, text: e.target.value } : it)),
                    )
                  }
                  onKeyDown={(e) => {
                    e.stopPropagation()
                    if (e.key === 'Escape') setEditingTextId(null)
                  }}
                  onBlur={() => setEditingTextId(null)}
                />
              ) : (
                <div className="numbers-text-content">{item.text}</div>
              )}
            </div>
          )
        })}

        {/* Freeform Image elements on the page */}
        {images.map((img) => {
          const isSelected = selectedItemId === img.id
          return (
            <div
              key={img.id}
              className={`numbers-image-item${isSelected ? ' is-selected' : ''}`}
              style={{ left: img.x, top: img.y, width: img.width, height: img.height }}
              onMouseDown={(e) => {
                e.stopPropagation()
                if (editing) commitEdit(editing, draft)
                setSelection(null)
                setHeaderMenu(null)
                setEditingTextId(null)
                setSelectedItemId(img.id)
                startDragElement('image', img.id, img.x, img.y, e)
              }}
            >
              <img src={img.src} alt={img.alt} draggable={false} className="numbers-image-el" />
              {isSelected && (
                <>
                  <button
                    type="button"
                    className="numbers-image-del"
                    title="Remover imagem"
                    onMouseDown={(e) => e.stopPropagation()}
                    onClick={() => {
                      setImages((prev) => prev.filter((it) => it.id !== img.id))
                      setSelectedItemId(null)
                    }}
                  >
                    ×
                  </button>
                  <span
                    className="numbers-image-resize"
                    title="Arraste para redimensionar"
                    onMouseDown={(e) => startResizeImage(img, e)}
                  />
                </>
              )}
            </div>
          )
        })}

        {/* Floating Apple Numbers-style tables directly on the clean page */}
        {tables.map((table) => {
          const isTableActive = selection?.tableId === table.id
          const localMerges = tableMergesMap.get(table.id) ?? []
          const tblBounds =
            isTableActive && selection
              ? normalizeSelectionBounds(selection, table, localMerges)
              : null
          const tblSingleMerge = tblBounds
            ? localMerges.find(
                (m) =>
                  m.minR === tblBounds.minR &&
                  m.maxR === tblBounds.maxR &&
                  m.minC === tblBounds.minC &&
                  m.maxC === tblBounds.maxC,
              )
            : undefined
          const isMultiSelection =
            tblBounds !== null &&
            !tblSingleMerge &&
            (tblBounds.maxR > tblBounds.minR || tblBounds.maxC > tblBounds.minC)
          const grid = tableData.get(table.id) ?? []

          // Exact pixel offsets for razor-sharp unified selection & formula-reference overlays
          const colOffsets: number[] = [0]
          for (let c = 0; c < table.cols; c++) {
            colOffsets.push(colOffsets[c]! + getColW(table, c))
          }
          const rowOffsets: number[] = [0]
          for (let r = 0; r < table.rows; r++) {
            rowOffsets.push(rowOffsets[r]! + getRowH(table, r))
          }
          const rectFor = (minR: number, minC: number, maxR: number, maxC: number) => {
            const left = colOffsets[minC] ?? 0
            const top = rowOffsets[minR] ?? 0
            const width = Math.max(0, (colOffsets[maxC + 1] ?? left) - left)
            const height = Math.max(0, (rowOffsets[maxR + 1] ?? top) - top)
            return { left, top, width, height }
          }

          const tableFormulaBoxes = liveFormulaRefs
            .map((span, idx) => {
              const minR = Math.max(0, span.minR - table.originRow)
              const maxR = Math.min(table.rows - 1, span.maxR - table.originRow)
              const minC = Math.max(0, span.minC - table.originCol)
              const maxC = Math.min(table.cols - 1, span.maxC - table.originCol)
              if (minR > maxR || minC > maxC) return null
              return {
                key: `${span.start}-${idx}`,
                label: span.token.replace(/\$/g, ''),
                colorIndex: span.colorIndex,
                rect: rectFor(minR, minC, maxR, maxC),
              }
            })
            .filter((b): b is NonNullable<typeof b> => b !== null)

          return (
            <div
              key={table.id}
              className={`numbers-table-object${isTableActive ? ' is-active' : ''}`}
              style={{ left: table.x, top: table.y }}
              onMouseDown={(e) => {
                e.stopPropagation()
                setSelectedItemId(null)
                setEditingTextId(null)
              }}
            >
              {/* Top chrome: move handle + column headers with width resizers + add/resize cols handle */}
              <div className="numbers-top-chrome">
                <button
                  type="button"
                  className="numbers-circle-handle numbers-move-handle"
                  title="Arraste para mover a tabela na página"
                  aria-label="Mover tabela"
                  onMouseDown={(e) => startDragTable(table, e)}
                >
                  <span className="numbers-move-ring" />
                </button>

                <div className="numbers-col-headers">
                  {Array.from({ length: table.cols }, (_, c) => {
                    const inColBounds =
                      tblBounds !== null && c >= tblBounds.minC && c <= tblBounds.maxC
                    const colWholeSelected =
                      isTableActive && selection?.mode === 'col' && inColBounds
                    const colActive =
                      isTableActive && selection?.mode === 'range' && inColBounds
                    return (
                      <div
                        key={c}
                        className={`numbers-col-pill${colActive ? ' is-active' : ''}${colWholeSelected ? ' is-whole' : ''}`}
                        style={{ width: getColW(table, c) }}
                        title="Clique ou arraste para selecionar colunas • Arraste a borda direita para ajustar largura • Botão direito para inserir/excluir"
                        onMouseDown={(e) => {
                          if (e.button !== 0) return
                          e.stopPropagation()
                          setHeaderMenu(null)
                          // Clicking a column header while typing a formula picks the whole column in this table!
                          if (editing && draftRef.current.trimStart().startsWith('=')) {
                            const startR = table.rows > 1 ? 1 : 0
                            if (applyFormulaPick(table, startR, c, table.rows - 1, c, false)) {
                              e.preventDefault()
                              return
                            }
                          }
                          if (editing) commitEdit(editing, draft)
                          e.preventDefault()
                          canvasShellRef.current?.focus({ preventScroll: true })
                          if (e.shiftKey && isTableActive && selection) {
                            setSelection({
                              tableId: table.id,
                              anchorR: 0,
                              anchorC: selection.anchorC,
                              focusR: table.rows - 1,
                              focusC: c,
                              mode: 'col',
                            })
                          } else {
                            setSelection({
                              tableId: table.id,
                              anchorR: 0,
                              anchorC: c,
                              focusR: table.rows - 1,
                              focusC: c,
                              mode: 'col',
                            })
                            dragSelectRef.current = {
                              tableId: table.id,
                              mode: 'col',
                              anchorR: 0,
                              anchorC: c,
                            }
                            setIsDraggingSelection(true)
                          }
                        }}
                        onMouseEnter={() => {
                          const drag = dragSelectRef.current
                          if (drag && drag.tableId === table.id && drag.mode === 'col') {
                            setSelection({
                              tableId: table.id,
                              anchorR: 0,
                              anchorC: drag.anchorC,
                              focusR: table.rows - 1,
                              focusC: c,
                              mode: 'col',
                            })
                          }
                        }}
                        onContextMenu={(e) => {
                          e.preventDefault()
                          e.stopPropagation()
                          setSelection({
                            tableId: table.id,
                            anchorR: 0,
                            anchorC: c,
                            focusR: table.rows - 1,
                            focusC: c,
                            mode: 'col',
                          })
                          setHeaderMenu({
                            kind: 'col',
                            tableId: table.id,
                            index: c,
                            x: e.clientX,
                            y: e.clientY,
                          })
                        }}
                      >
                        <span>{columnIndexToLetters(table.originCol + c)}</span>
                        <span
                          className="numbers-col-resizer"
                          title="Arraste para ajustar a largura da coluna (duplo clique para auto-ajustar)"
                          onMouseDown={(e) => startResizeColumn(table, c, e)}
                          onDoubleClick={(e) => {
                            e.stopPropagation()
                            autoFitColumn(table, c)
                          }}
                        />
                      </div>
                    )
                  })}
                </div>

                <button
                  type="button"
                  className="numbers-circle-handle"
                  title="Clique para adicionar coluna ou arraste para aumentar/diminuir colunas"
                  aria-label="Adicionar ou redimensionar colunas"
                  onMouseDown={(e) => startResizeTable(table, 'cols', e)}
                >
                  ‖
                </button>
              </div>

              {/* Table title */}
              <div className="numbers-title-row">
                {editingTitleId === table.id ? (
                  <input
                    type="text"
                    className="numbers-title-input"
                    value={titleDraft}
                    autoFocus
                    onChange={(e) => setTitleDraft(e.target.value)}
                    onKeyDown={(e) => {
                      e.stopPropagation()
                      if (e.key === 'Enter') {
                        const clean = titleDraft.trim() || table.title
                        updateTable(table.id, (t) => ({ ...t, title: clean }))
                        setEditingTitleId(null)
                      } else if (e.key === 'Escape') {
                        setEditingTitleId(null)
                      }
                    }}
                    onBlur={() => {
                      const clean = titleDraft.trim() || table.title
                      updateTable(table.id, (t) => ({ ...t, title: clean }))
                      setEditingTitleId(null)
                    }}
                  />
                ) : (
                  <span
                    className="numbers-table-title"
                    title="Clique duas vezes para renomear a tabela"
                    onDoubleClick={() => {
                      setEditingTitleId(table.id)
                      setTitleDraft(table.title)
                    }}
                  >
                    {table.title}
                  </span>
                )}
                {tables.length > 1 && isTableActive && (
                  <button
                    type="button"
                    className="numbers-remove-table"
                    title="Remover tabela da página"
                    aria-label={`Remover ${table.title}`}
                    onClick={() => removeTable(table.id)}
                  >
                    ×
                  </button>
                )}
              </div>

              {/* Middle: row headers with height resizers + bounded grid */}
              <div className="numbers-body-row">
                <div className="numbers-row-headers">
                  {Array.from({ length: table.rows }, (_, r) => {
                    const inRowBounds =
                      tblBounds !== null && r >= tblBounds.minR && r <= tblBounds.maxR
                    const rowWholeSelected =
                      isTableActive && selection?.mode === 'row' && inRowBounds
                    const rowActive =
                      isTableActive && selection?.mode === 'range' && inRowBounds
                    return (
                      <div
                        key={r}
                        className={`numbers-row-pill${rowActive ? ' is-active' : ''}${rowWholeSelected ? ' is-whole' : ''}`}
                        style={{ height: getRowH(table, r) }}
                        title="Clique ou arraste para selecionar linhas • Arraste a borda inferior para ajustar altura • Botão direito para inserir/excluir"
                        onMouseDown={(e) => {
                          if (e.button !== 0) return
                          e.stopPropagation()
                          setHeaderMenu(null)
                          if (editing && draftRef.current.trimStart().startsWith('=')) {
                            const startC = table.cols > 1 ? 1 : 0
                            if (applyFormulaPick(table, r, startC, r, table.cols - 1, false)) {
                              e.preventDefault()
                              return
                            }
                          }
                          if (editing) commitEdit(editing, draft)
                          e.preventDefault()
                          canvasShellRef.current?.focus({ preventScroll: true })
                          if (e.shiftKey && isTableActive && selection) {
                            setSelection({
                              tableId: table.id,
                              anchorR: selection.anchorR,
                              anchorC: 0,
                              focusR: r,
                              focusC: table.cols - 1,
                              mode: 'row',
                            })
                          } else {
                            setSelection({
                              tableId: table.id,
                              anchorR: r,
                              anchorC: 0,
                              focusR: r,
                              focusC: table.cols - 1,
                              mode: 'row',
                            })
                            dragSelectRef.current = {
                              tableId: table.id,
                              mode: 'row',
                              anchorR: r,
                              anchorC: 0,
                            }
                            setIsDraggingSelection(true)
                          }
                        }}
                        onMouseEnter={() => {
                          const drag = dragSelectRef.current
                          if (drag && drag.tableId === table.id && drag.mode === 'row') {
                            setSelection({
                              tableId: table.id,
                              anchorR: drag.anchorR,
                              anchorC: 0,
                              focusR: r,
                              focusC: table.cols - 1,
                              mode: 'row',
                            })
                          }
                        }}
                        onContextMenu={(e) => {
                          e.preventDefault()
                          e.stopPropagation()
                          setSelection({
                            tableId: table.id,
                            anchorR: r,
                            anchorC: 0,
                            focusR: r,
                            focusC: table.cols - 1,
                            mode: 'row',
                          })
                          setHeaderMenu({
                            kind: 'row',
                            tableId: table.id,
                            index: r,
                            x: e.clientX,
                            y: e.clientY,
                          })
                        }}
                      >
                        <span>{table.originRow + r + 1}</span>
                        <span
                          className="numbers-row-resizer"
                          title="Arraste para ajustar a altura da linha"
                          onMouseDown={(e) => startResizeRow(table, r, e)}
                        />
                      </div>
                    )
                  })}
                </div>

                <div className="numbers-grid" role="grid" aria-label={table.title}>
                  {Array.from({ length: table.rows }, (_, r) => {
                    const rowH = getRowH(table, r)
                    return (
                      <div key={r} className="numbers-grid-row" role="row">
                        {Array.from({ length: table.cols }, (_, c) => {
                          const coveringMerge = findMergeContaining(localMerges, r, c)
                          if (coveringMerge) {
                            // Covered by a merged region (rendered below as a spanning cell overlay)
                            return (
                              <div
                                key={c}
                                role="presentation"
                                className="numbers-cell is-merge-slot"
                                style={{ width: getColW(table, c), height: rowH }}
                              />
                            )
                          }

                          const cell = grid[r]?.[c] ?? { value: '', formula: '' }

                          const inRange =
                            tblBounds !== null &&
                            r >= tblBounds.minR &&
                            r <= tblBounds.maxR &&
                            c >= tblBounds.minC &&
                            c <= tblBounds.maxC
                          const isWholeAxisMode =
                            selection?.mode === 'row' || selection?.mode === 'col'
                          const isRangeAnchor =
                            isTableActive &&
                            selection?.mode === 'range' &&
                            selection.anchorR === r &&
                            selection.anchorC === c
                          const shouldTintCell =
                            inRange && (isWholeAxisMode || (isMultiSelection && !isRangeAnchor))

                          const isEditingCell =
                            editing?.tableId === table.id && editing.r === r && editing.c === c
                          const isHeaderRow = r === 0 && table.rows > 1
                          const isHeaderCol = c === 0 && r > 0 && table.cols > 1

                          const shownCellText =
                            showFormulas && cell.formula ? cell.formula : cell.value
                          const st = cell.style
                          const inlineStyle = buildCellInlineStyle(
                            st,
                            getColW(table, c),
                            rowH,
                            shownCellText,
                          )

                          return (
                            <div
                              key={c}
                              role="gridcell"
                              className={[
                                'numbers-cell',
                                isHeaderRow ? 'is-header-row' : '',
                                isHeaderCol ? 'is-header-col' : '',
                                shouldTintCell ? 'is-range-tint' : '',
                                inRange && isRangeAnchor && isMultiSelection
                                  ? 'is-range-anchor'
                                  : '',
                              ]
                                .filter(Boolean)
                                .join(' ')}
                              style={inlineStyle}
                              onMouseDown={(e) => {
                                if (e.button !== 0) return
                                e.stopPropagation()
                                setHeaderMenu(null)
                                if (
                                  editing &&
                                  (editing.tableId !== table.id ||
                                    editing.r !== r ||
                                    editing.c !== c ||
                                    activeEditorSourceRef.current === 'bar') &&
                                  draftRef.current.trimStart().startsWith('=')
                                ) {
                                  if (applyFormulaPick(table, r, c, r, c, false)) {
                                    e.preventDefault()
                                    return
                                  }
                                }
                                if (
                                  editing &&
                                  (editing.tableId !== table.id ||
                                    editing.r !== r ||
                                    editing.c !== c)
                                ) {
                                  commitEdit(editing, draft)
                                }
                                if (!isEditingCell) {
                                  e.preventDefault()
                                  canvasShellRef.current?.focus({ preventScroll: true })
                                }
                                if (e.shiftKey && isTableActive && selection) {
                                  setSelection({
                                    tableId: table.id,
                                    anchorR: selection.anchorR,
                                    anchorC: selection.anchorC,
                                    focusR: r,
                                    focusC: c,
                                    mode: 'range',
                                  })
                                } else {
                                  setSelection({
                                    tableId: table.id,
                                    anchorR: r,
                                    anchorC: c,
                                    focusR: r,
                                    focusC: c,
                                    mode: 'range',
                                  })
                                  dragSelectRef.current = {
                                    tableId: table.id,
                                    mode: 'range',
                                    anchorR: r,
                                    anchorC: c,
                                  }
                                  setIsDraggingSelection(true)
                                }
                              }}
                              onMouseEnter={() => {
                                const fd = fillDragRef.current
                                if (fd && fd.tableId === table.id) {
                                  const dDown = Math.max(0, r - fd.srcMaxR)
                                  const dUp = Math.max(0, fd.srcMinR - r)
                                  const dRight = Math.max(0, c - fd.srcMaxC)
                                  const dLeft = Math.max(0, fd.srcMinC - c)
                                  const vDist = Math.max(dDown, dUp)
                                  const hDist = Math.max(dRight, dLeft)
                                  if (vDist >= hDist && vDist > 0) {
                                    setFillPreview({
                                      tableId: table.id,
                                      minR: dUp > 0 ? r : fd.srcMinR,
                                      maxR: dDown > 0 ? r : fd.srcMaxR,
                                      minC: fd.srcMinC,
                                      maxC: fd.srcMaxC,
                                    })
                                  } else if (hDist > 0) {
                                    setFillPreview({
                                      tableId: table.id,
                                      minR: fd.srcMinR,
                                      maxR: fd.srcMaxR,
                                      minC: dLeft > 0 ? c : fd.srcMinC,
                                      maxC: dRight > 0 ? c : fd.srcMaxC,
                                    })
                                  } else {
                                    setFillPreview({
                                      tableId: table.id,
                                      minR: fd.srcMinR,
                                      maxR: fd.srcMaxR,
                                      minC: fd.srcMinC,
                                      maxC: fd.srcMaxC,
                                    })
                                  }
                                  return
                                }

                                if (formulaPickRef.current?.dragging) {
                                  applyFormulaPick(table, r, c, r, c, true)
                                  return
                                }
                                const drag = dragSelectRef.current
                                if (drag && drag.tableId === table.id && drag.mode === 'range') {
                                  setSelection({
                                    tableId: table.id,
                                    anchorR: drag.anchorR,
                                    anchorC: drag.anchorC,
                                    focusR: r,
                                    focusC: c,
                                    mode: 'range',
                                  })
                                }
                              }}
                              onContextMenu={(e) => {
                                e.preventDefault()
                                e.stopPropagation()
                                if (!inRange) {
                                  setSelection({
                                    tableId: table.id,
                                    anchorR: r,
                                    anchorC: c,
                                    focusR: r,
                                    focusC: c,
                                    mode: 'range',
                                  })
                                }
                                setHeaderMenu({
                                  kind: 'cell',
                                  tableId: table.id,
                                  index: r,
                                  colIndex: c,
                                  x: e.clientX,
                                  y: e.clientY,
                                })
                              }}
                              onDoubleClick={() => startEditing({ tableId: table.id, r, c })}
                            >
                              {isEditingCell ? (
                                <input
                                  ref={cellInputRef}
                                  type="text"
                                  className="numbers-cell-input"
                                  value={draft}
                                  onFocus={() => {
                                    activeEditorSourceRef.current = 'cell'
                                  }}
                                  onMouseDown={(e) => e.stopPropagation()}
                                  onChange={(e) => {
                                    activeEditorSourceRef.current = 'cell'
                                    formulaPickRef.current = null
                                    setDraft(e.target.value)
                                  }}
                                  onKeyDown={(e) => {
                                    e.stopPropagation()
                                    if (e.key === 'Enter') {
                                      e.preventDefault()
                                      const fillAll = e.metaKey || e.ctrlKey
                                      commitEdit(editing, draft, true, fillAll)
                                      if (!fillAll) {
                                        stepAnchorInsideOrMove(table, 'vertical', e.shiftKey)
                                      }
                                    } else if (e.key === 'Tab') {
                                      e.preventDefault()
                                      commitEdit(editing, draft, true)
                                      stepAnchorInsideOrMove(table, 'horizontal', e.shiftKey)
                                    } else if (e.key === 'Escape') {
                                      e.preventDefault()
                                      cancelEdit()
                                    }
                                  }}
                                  onBlur={() => {
                                    if (
                                      activeEditorSourceRef.current === 'cell' &&
                                      !formulaPickRef.current?.dragging
                                    ) {
                                      commitEdit(editing, draft)
                                    }
                                  }}
                                />
                              ) : (
                                <span
                                  className={`numbers-cell-text${st?.wrap ? ' is-wrapped' : ''}${
                                    st?.valignScript ? ` is-${st.valignScript}` : ''
                                  }`}
                                  style={
                                    st?.rotationDeg
                                      ? {
                                          display: 'inline-block',
                                          transform: `rotate(${-st.rotationDeg}deg)`,
                                        }
                                      : undefined
                                  }
                                >
                                  {shownCellText}
                                </span>
                              )}
                            </div>
                          )
                        })}
                      </div>
                    )
                  })}

                  {/* Merged cell spanning overlays */}
                  {localMerges.map((m) => {
                    const r = m.minR
                    const c = m.minC
                    const cell = grid[r]?.[c] ?? { value: '', formula: '' }
                    const mr = rectFor(m.minR, m.minC, m.maxR, m.maxC)
                    const inRange =
                      tblBounds !== null &&
                      m.minR >= tblBounds.minR &&
                      m.maxR <= tblBounds.maxR &&
                      m.minC >= tblBounds.minC &&
                      m.maxC <= tblBounds.maxC
                    const isWholeAxisMode =
                      selection?.mode === 'row' || selection?.mode === 'col'
                    const isMergeAnchor =
                      isTableActive &&
                      selection?.mode === 'range' &&
                      selection.anchorR >= m.minR &&
                      selection.anchorR <= m.maxR &&
                      selection.anchorC >= m.minC &&
                      selection.anchorC <= m.maxC
                    const shouldTintMerge =
                      inRange && (isWholeAxisMode || (isMultiSelection && !isMergeAnchor))
                    const isEditingMerge =
                      editing?.tableId === table.id && editing.r === r && editing.c === c
                    const isHeaderRow = r === 0 && m.maxR === 0 && table.rows > 1

                    const shownCellText =
                      showFormulas && cell.formula ? cell.formula : cell.value
                    const st = cell.style
                    const mergedStyle: React.CSSProperties = {
                      ...buildCellInlineStyle(st, mr.width, mr.height, shownCellText),
                      left: mr.left,
                      top: mr.top,
                    }

                    return (
                      <div
                        key={`merge-${m.minR}-${m.minC}`}
                        role="gridcell"
                        aria-colspan={m.maxC - m.minC + 1}
                        aria-rowspan={m.maxR - m.minR + 1}
                        className={[
                          'numbers-cell',
                          'numbers-merged-cell',
                          isHeaderRow ? 'is-header-row' : '',
                          m.maxC === table.cols - 1 ? 'is-at-right-edge' : '',
                          m.maxR === table.rows - 1 ? 'is-at-bottom-edge' : '',
                          shouldTintMerge ? 'is-range-tint' : '',
                          inRange && isMergeAnchor && isMultiSelection ? 'is-range-anchor' : '',
                        ]
                          .filter(Boolean)
                          .join(' ')}
                        style={mergedStyle}
                        onMouseDown={(e) => {
                          if (e.button !== 0) return
                          e.stopPropagation()
                          setHeaderMenu(null)
                          if (
                            editing &&
                            (editing.tableId !== table.id ||
                              editing.r !== r ||
                              editing.c !== c ||
                              activeEditorSourceRef.current === 'bar') &&
                            draftRef.current.trimStart().startsWith('=')
                          ) {
                            if (applyFormulaPick(table, m.minR, m.minC, m.maxR, m.maxC, false)) {
                              e.preventDefault()
                              return
                            }
                          }
                          if (
                            editing &&
                            (editing.tableId !== table.id || editing.r !== r || editing.c !== c)
                          ) {
                            commitEdit(editing, draft)
                          }
                          if (!isEditingMerge) {
                            e.preventDefault()
                            canvasShellRef.current?.focus({ preventScroll: true })
                          }
                          if (e.shiftKey && isTableActive && selection) {
                            setSelection({
                              tableId: table.id,
                              anchorR: selection.anchorR,
                              anchorC: selection.anchorC,
                              focusR: m.maxR,
                              focusC: m.maxC,
                              mode: 'range',
                            })
                          } else {
                            setSelection({
                              tableId: table.id,
                              anchorR: m.minR,
                              anchorC: m.minC,
                              focusR: m.maxR,
                              focusC: m.maxC,
                              mode: 'range',
                            })
                            dragSelectRef.current = {
                              tableId: table.id,
                              mode: 'range',
                              anchorR: m.minR,
                              anchorC: m.minC,
                            }
                            setIsDraggingSelection(true)
                          }
                        }}
                        onMouseEnter={() => {
                          if (formulaPickRef.current?.dragging) {
                            applyFormulaPick(table, m.minR, m.minC, m.maxR, m.maxC, true)
                            return
                          }
                          const drag = dragSelectRef.current
                          if (drag && drag.tableId === table.id && drag.mode === 'range') {
                            setSelection({
                              tableId: table.id,
                              anchorR: drag.anchorR,
                              anchorC: drag.anchorC,
                              focusR: m.maxR,
                              focusC: m.maxC,
                              mode: 'range',
                            })
                          }
                        }}
                        onContextMenu={(e) => {
                          e.preventDefault()
                          e.stopPropagation()
                          if (!inRange) {
                            setSelection({
                              tableId: table.id,
                              anchorR: m.minR,
                              anchorC: m.minC,
                              focusR: m.maxR,
                              focusC: m.maxC,
                              mode: 'range',
                            })
                          }
                          setHeaderMenu({
                            kind: 'cell',
                            tableId: table.id,
                            index: r,
                            colIndex: c,
                            x: e.clientX,
                            y: e.clientY,
                          })
                        }}
                        onDoubleClick={() => startEditing({ tableId: table.id, r, c })}
                      >
                        {isEditingMerge ? (
                          <input
                            ref={cellInputRef}
                            type="text"
                            className="numbers-cell-input"
                            value={draft}
                            onFocus={() => {
                              activeEditorSourceRef.current = 'cell'
                            }}
                            onMouseDown={(e) => e.stopPropagation()}
                            onChange={(e) => {
                              activeEditorSourceRef.current = 'cell'
                              formulaPickRef.current = null
                              setDraft(e.target.value)
                            }}
                            onKeyDown={(e) => {
                              e.stopPropagation()
                              if (e.key === 'Enter') {
                                e.preventDefault()
                                commitEdit(editing, draft, true)
                                stepAnchorInsideOrMove(table, 'vertical', e.shiftKey)
                              } else if (e.key === 'Tab') {
                                e.preventDefault()
                                commitEdit(editing, draft, true)
                                stepAnchorInsideOrMove(table, 'horizontal', e.shiftKey)
                              } else if (e.key === 'Escape') {
                                e.preventDefault()
                                cancelEdit()
                              }
                            }}
                            onBlur={() => {
                              if (
                                activeEditorSourceRef.current === 'cell' &&
                                !formulaPickRef.current?.dragging
                              ) {
                                commitEdit(editing, draft)
                              }
                            }}
                          />
                        ) : (
                          <span
                            className={`numbers-cell-text${st?.wrap ? ' is-wrapped' : ''}${
                              st?.valignScript ? ` is-${st.valignScript}` : ''
                            }`}
                          >
                            {shownCellText}
                          </span>
                        )}
                      </div>
                    )
                  })}

                  {/* Single unbroken multi-color formula reference boxes */}
                  {tableFormulaBoxes.map((box) => (
                    <div
                      key={box.key}
                      className={`numbers-formula-ref-box ref-color-${box.colorIndex}`}
                      style={box.rect}
                      aria-hidden="true"
                    >
                      <span className={`numbers-ref-badge ref-color-${box.colorIndex}`}>
                        {box.label}
                      </span>
                    </div>
                  ))}

                  {/* Auto-fill drag preview rectangle */}
                  {fillPreview &&
                    fillPreview.tableId === table.id &&
                    (() => {
                      const pr = rectFor(
                        Math.max(0, fillPreview.minR),
                        Math.max(0, fillPreview.minC),
                        Math.min(table.rows - 1, fillPreview.maxR),
                        Math.min(table.cols - 1, fillPreview.maxC),
                      )
                      return <div className="numbers-fill-preview-box" style={pr} aria-hidden="true" />
                    })()}

                  {/* Single unbroken Apple Numbers selection rectangle + corner knobs */}
                  {tblBounds &&
                    (() => {
                      const sr = rectFor(
                        tblBounds.minR,
                        tblBounds.minC,
                        tblBounds.maxR,
                        tblBounds.maxC,
                      )
                      return (
                        <div className="numbers-selection-box" style={sr}>
                          {!editing && <span className="numbers-selection-knob-tl" />}
                          {!editing && (
                            <span
                              className="numbers-fill-handle"
                              title="Arraste para autopreencher fórmulas ou séries"
                              onMouseDown={(e) => startAutoFillDrag(table, tblBounds, e)}
                            />
                          )}
                          {isDraggingSelection && isMultiSelection && (
                            <span className="numbers-selection-dim">
                              {tblBounds.maxR - tblBounds.minR + 1}L ×{' '}
                              {tblBounds.maxC - tblBounds.minC + 1}C
                            </span>
                          )}
                        </div>
                      )
                    })()}
                </div>
              </div>

              {/* Bottom chrome: add/resize rows handle + corner both-axis resize handle */}
              <div className="numbers-bottom-chrome">
                <button
                  type="button"
                  className="numbers-circle-handle"
                  title="Clique para adicionar linha ou arraste para aumentar/diminuir linhas"
                  aria-label="Adicionar ou redimensionar linhas"
                  onMouseDown={(e) => startResizeTable(table, 'rows', e)}
                >
                  =
                </button>

                <button
                  type="button"
                  className="numbers-circle-handle numbers-corner-handle"
                  title="Arraste para aumentar ou diminuir linhas e colunas ao mesmo tempo"
                  aria-label="Redimensionar linhas e colunas"
                  onMouseDown={(e) => startResizeTable(table, 'both', e)}
                >
                  ┘
                </button>
              </div>
            </div>
          )
        })}

        {/* Context menu for cells, rows, and columns */}
        {headerMenu && (
          <div
            className="numbers-context-menu"
            style={{ left: headerMenu.x, top: headerMenu.y }}
            onMouseDown={(e) => e.stopPropagation()}
          >
            {headerMenu.kind === 'cell' ? (
              <>
                {onDispatchCommand &&
                  activeBounds &&
                  (activeHasAnyMerge ||
                    activeBounds.maxR > activeBounds.minR ||
                    activeBounds.maxC > activeBounds.minC) && (
                    <>
                      {!activeHasAnyMerge && (
                        <>
                          <button
                            type="button"
                            className="numbers-context-item"
                            onClick={() => {
                              setHeaderMenu(null)
                              onDispatchCommand('merge:center')
                              triggerRefresh()
                            }}
                          >
                            Mesclar e centralizar
                          </button>
                          <button
                            type="button"
                            className="numbers-context-item"
                            onClick={() => {
                              setHeaderMenu(null)
                              onDispatchCommand('merge:cells')
                              triggerRefresh()
                            }}
                          >
                            Mesclar células
                          </button>
                        </>
                      )}
                      {activeHasAnyMerge && (
                        <button
                          type="button"
                          className="numbers-context-item"
                          onClick={() => {
                            setHeaderMenu(null)
                            onDispatchCommand('merge:unmerge')
                            triggerRefresh()
                          }}
                        >
                          Desfazer mesclagem
                        </button>
                      )}
                      <span className="numbers-context-sep" aria-hidden="true" />
                    </>
                  )}
                {onDispatchCommand && (
                  <>
                    <button
                      type="button"
                      className="numbers-context-item"
                      onClick={() => {
                        setHeaderMenu(null)
                        onDispatchCommand('format-cells-open')
                      }}
                    >
                      Formatar células…
                    </button>
                    <button
                      type="button"
                      className="numbers-context-item"
                      onClick={() => {
                        setHeaderMenu(null)
                        onDispatchCommand('insert-function-open')
                      }}
                    >
                      Inserir função (fx)…
                    </button>
                    <span className="numbers-context-sep" aria-hidden="true" />
                  </>
                )}
                <button
                  type="button"
                  className="numbers-context-item"
                  onClick={() => handleInsertRowAt(headerMenu.tableId, headerMenu.index)}
                >
                  Inserir linha acima
                </button>
                <button
                  type="button"
                  className="numbers-context-item"
                  onClick={() => handleInsertRowAt(headerMenu.tableId, headerMenu.index + 1)}
                >
                  Inserir linha abaixo
                </button>
                {typeof headerMenu.colIndex === 'number' && (
                  <>
                    <button
                      type="button"
                      className="numbers-context-item"
                      onClick={() =>
                        handleInsertColAt(headerMenu.tableId, headerMenu.colIndex!)
                      }
                    >
                      Inserir coluna antes
                    </button>
                    <button
                      type="button"
                      className="numbers-context-item"
                      onClick={() =>
                        handleInsertColAt(headerMenu.tableId, headerMenu.colIndex! + 1)
                      }
                    >
                      Inserir coluna depois
                    </button>
                  </>
                )}
                <span className="numbers-context-sep" aria-hidden="true" />
                <button
                  type="button"
                  className="numbers-context-item is-danger"
                  onClick={() => {
                    setHeaderMenu(null)
                    if (activeTable && activeBounds) {
                      for (let r = activeBounds.minR; r <= activeBounds.maxR; r++) {
                        for (let c = activeBounds.minC; c <= activeBounds.maxC; c++) {
                          bridge.writeCell(
                            activeTable.originRow + r,
                            activeTable.originCol + c,
                            '',
                          )
                        }
                      }
                      triggerRefresh()
                    }
                  }}
                >
                  Limpar conteúdo
                </button>
              </>
            ) : headerMenu.kind === 'row' ? (
              <>
                <button
                  type="button"
                  className="numbers-context-item"
                  onClick={() => handleInsertRowAt(headerMenu.tableId, headerMenu.index)}
                >
                  Inserir linha acima
                </button>
                <button
                  type="button"
                  className="numbers-context-item"
                  onClick={() => handleInsertRowAt(headerMenu.tableId, headerMenu.index + 1)}
                >
                  Inserir linha abaixo
                </button>
                {(tables.find((t) => t.id === headerMenu.tableId)?.rows ?? 1) > 1 && (
                  <button
                    type="button"
                    className="numbers-context-item is-danger"
                    onClick={() => handleDeleteRowAt(headerMenu.tableId, headerMenu.index)}
                  >
                    Excluir linha
                  </button>
                )}
              </>
            ) : (
              <>
                <button
                  type="button"
                  className="numbers-context-item"
                  onClick={() => handleInsertColAt(headerMenu.tableId, headerMenu.index)}
                >
                  Inserir coluna antes
                </button>
                <button
                  type="button"
                  className="numbers-context-item"
                  onClick={() => handleInsertColAt(headerMenu.tableId, headerMenu.index + 1)}
                >
                  Inserir coluna depois
                </button>
                {(tables.find((t) => t.id === headerMenu.tableId)?.cols ?? 1) > 1 && (
                  <button
                    type="button"
                    className="numbers-context-item is-danger"
                    onClick={() => handleDeleteColAt(headerMenu.tableId, headerMenu.index)}
                  >
                    Excluir coluna
                  </button>
                )}
              </>
            )}
          </div>
        )}
      </div>

      {/* Bottom Sheet Tabs bar so multi-sheet workbooks work identically to Excel/Numbers */}
      {sheetTabs.length > 0 && (
        <div className="numbers-sheet-tabs" role="tablist" aria-label="Abas da planilha">
          {sheetTabs.map((tab) => (
            <button
              key={tab.id}
              type="button"
              role="tab"
              aria-selected={tab.active}
              className={`numbers-sheet-tab${tab.active ? ' is-active' : ''}`}
              onClick={() => {
                if (editing) commitEdit(editing, draft)
                bridge.activateSheet?.(tab.id)
                triggerRefresh()
              }}
            >
              {tab.name}
            </button>
          ))}
          {bridge.addSheet && (
            <button
              type="button"
              className="numbers-sheet-tab-add"
              title="Nova aba de planilha"
              aria-label="Nova aba"
              onClick={() => {
                if (editing) commitEdit(editing, draft)
                bridge.addSheet?.()
                triggerRefresh()
              }}
            >
              +
            </button>
          )}
        </div>
      )}
    </div>
  )
}
