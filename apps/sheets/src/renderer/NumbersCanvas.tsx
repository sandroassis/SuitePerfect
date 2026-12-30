import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'

export interface NumbersCellStyle {
  readonly bold?: boolean
  readonly italic?: boolean
  readonly underline?: boolean
  readonly strikethrough?: boolean
  readonly color?: string
  readonly bg?: string
  readonly align?: 'left' | 'center' | 'right'
  readonly fontSize?: number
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

export interface NumbersSheetBridge {
  /** Read a rectangular block of cells (values, formulas, styles) from the active worksheet. */
  readBlock(
    startRow: number,
    startCol: number,
    rows: number,
    cols: number,
  ): NumbersCellData[][]
  /** Write a user-entered value or PT-BR/EN formula to a single cell (0-based). */
  writeCell(row: number, col: number, rawInput: string): void
  /** Sync the Numbers mode selection back to Univer so Ribbon tools & functions act on it. */
  syncSelection(startRow: number, startCol: number, numRows: number, numCols: number): void
  /** Persist column width to the underlying Univer worksheet. */
  setColumnWidth(col: number, widthPx: number): void
  /** Persist row height to the underlying Univer worksheet. */
  setRowHeight(row: number, heightPx: number): void
  /** Subscribe to external worksheet edits (Ribbon formatting, AutoSum, Undo/Redo, AI). */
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

export function clampTableDimensions(rows: number, cols: number): { rows: number; cols: number } {
  return {
    rows: Math.max(1, Math.min(60, Math.round(rows))),
    cols: Math.max(1, Math.min(26, Math.round(cols))),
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

/** True when a formula draft is ready to accept a cell/range reference by clicking cells. */
export function isFormulaExpectingRef(draft: string): boolean {
  const trimmed = draft.trimStart()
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
): { minR: number; maxR: number; minC: number; maxC: number } {
  if (sel.mode === 'row') {
    const minR = Math.max(0, Math.min(sel.anchorR, sel.focusR))
    const maxR = Math.min(table.rows - 1, Math.max(sel.anchorR, sel.focusR))
    return { minR, maxR, minC: 0, maxC: table.cols - 1 }
  }
  if (sel.mode === 'col') {
    const minC = Math.max(0, Math.min(sel.anchorC, sel.focusC))
    const maxC = Math.min(table.cols - 1, Math.max(sel.anchorC, sel.focusC))
    return { minR: 0, maxR: table.rows - 1, minC, maxC }
  }
  return {
    minR: Math.max(0, Math.min(sel.anchorR, sel.focusR)),
    maxR: Math.min(table.rows - 1, Math.max(sel.anchorR, sel.focusR)),
    minC: Math.max(0, Math.min(sel.anchorC, sel.focusC)),
    maxC: Math.min(table.cols - 1, Math.max(sel.anchorC, sel.focusC)),
  }
}

interface EditingCellRef {
  readonly tableId: string
  readonly r: number
  readonly c: number
}

interface HeaderContextMenu {
  readonly kind: 'row' | 'col'
  readonly tableId: string
  readonly index: number
  readonly x: number
  readonly y: number
}

interface NumbersCanvasProps {
  readonly bridge: NumbersSheetBridge
  readonly ptBrFormulas: boolean
  readonly onExitNumbersMode: () => void
}

export function NumbersCanvas({
  bridge,
  ptBrFormulas,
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
  const [headerMenu, setHeaderMenu] = useState<HeaderContextMenu | null>(null)
  const [selectedItemId, setSelectedItemId] = useState<string | null>(null)
  const [editingTextId, setEditingTextId] = useState<string | null>(null)
  const [editing, setEditing] = useState<EditingCellRef | null>(null)
  const [draft, setDraft] = useState('')
  const [formulaHighlight, setFormulaHighlight] = useState<{
    tableId: string
    minR: number
    maxR: number
    minC: number
    maxC: number
  } | null>(null)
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
  const editInputRef = useRef<HTMLInputElement | null>(null)
  const imageInputRef = useRef<HTMLInputElement | null>(null)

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
    setRefreshTick((n) => n + 1)
  }, [sheetKey, buildInitialState])

  useEffect(() => {
    saveState(sheetKey, { tables, texts, images })
  }, [sheetKey, tables, texts, images])

  useEffect(() => {
    setRefreshTick((n) => n + 1)
  }, [ptBrFormulas])

  // Subscribe to Ribbon formatting, AutoSum, Undo/Redo, formula recalc changes in Univer
  useEffect(() => {
    return bridge.subscribeChanges(() => {
      setRefreshTick((n) => n + 1)
    })
  }, [bridge])

  // End mouse drag selection / formula range drag on global mouseup
  useEffect(() => {
    const stopDrag = (): void => {
      dragSelectRef.current = null
      if (formulaPickRef.current) {
        formulaPickRef.current.dragging = false
      }
    }
    window.addEventListener('mouseup', stopDrag)
    return () => window.removeEventListener('mouseup', stopDrag)
  }, [])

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

  const activeTable = useMemo(
    () => (selection ? tables.find((t) => t.id === selection.tableId) ?? null : null),
    [selection, tables],
  )

  const activeBounds = useMemo(
    () => (selection && activeTable ? normalizeSelectionBounds(selection, activeTable) : null),
    [selection, activeTable],
  )

  // Sync Numbers selection to Univer so EVERY Ribbon tool (Bold, Fill, Color, AutoSum, etc.) works!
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

  // Live summary stats when multiple numeric cells are selected
  const rangeStats = useMemo(() => {
    if (!activeTable || !activeBounds) return null
    const cellCount =
      (activeBounds.maxR - activeBounds.minR + 1) * (activeBounds.maxC - activeBounds.minC + 1)
    if (cellCount <= 1) return null
    const grid = tableData.get(activeTable.id)
    if (!grid) return null
    let sum = 0
    let count = 0
    for (let r = activeBounds.minR; r <= activeBounds.maxR; r++) {
      for (let c = activeBounds.minC; c <= activeBounds.maxC; c++) {
        const raw = grid[r]?.[c]?.value ?? ''
        const cleaned = raw.replace(/[R$\s.]/g, '').replace(',', '.')
        if (cleaned !== '' && /^-?\d+(\.\d+)?$/.test(cleaned)) {
          const n = Number(cleaned)
          if (Number.isFinite(n)) {
            sum += n
            count++
          }
        }
      }
    }
    if (count < 2) return null
    const fmt = (n: number) =>
      n.toLocaleString('pt-BR', { maximumFractionDigits: 2 })
    return `Soma: ${fmt(sum)} · Média: ${fmt(sum / count)} · Cont: ${count}`
  }, [activeTable, activeBounds, tableData])

  const triggerRefresh = useCallback(() => {
    setRefreshTick((n) => n + 1)
    window.setTimeout(() => setRefreshTick((n) => n + 1), 80)
  }, [])

  const startEditing = useCallback(
    (ref: EditingCellRef, seed?: string) => {
      const grid = tableData.get(ref.tableId)
      const cell = grid?.[ref.r]?.[ref.c] ?? { value: '', formula: '' }
      committingRef.current = false
      formulaPickRef.current = null
      setFormulaHighlight(null)
      setSelectedItemId(null)
      setHeaderMenu(null)
      setSelection({
        tableId: ref.tableId,
        anchorR: ref.r,
        anchorC: ref.c,
        focusR: ref.r,
        focusC: ref.c,
        mode: 'range',
      })
      setEditing(ref)
      setDraft(seed !== undefined ? seed : cell.formula || cell.value)
      requestAnimationFrame(() => {
        const input = editInputRef.current
        if (!input) return
        input.focus()
        if (seed === undefined) input.select()
        else input.setSelectionRange(seed.length, seed.length)
      })
    },
    [tableData],
  )

  const commitEdit = useCallback(
    (ref: EditingCellRef | null, text: string, restoreCanvasFocus = false) => {
      if (!ref || committingRef.current) return
      committingRef.current = true
      const tbl = tables.find((t) => t.id === ref.tableId)
      formulaPickRef.current = null
      setFormulaHighlight(null)
      if (tbl) {
        const finalText = autoCloseFormulaParens(text)
        bridge.writeCell(tbl.originRow + ref.r, tbl.originCol + ref.c, finalText)
      }
      setEditing(null)
      triggerRefresh()
      if (restoreCanvasFocus) focusCanvas()
      queueMicrotask(() => {
        committingRef.current = false
      })
    },
    [bridge, focusCanvas, tables, triggerRefresh],
  )

  const cancelEdit = useCallback(() => {
    committingRef.current = true
    formulaPickRef.current = null
    setFormulaHighlight(null)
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

  const applyFormulaPick = useCallback(
    (table: NumbersTableModel, r: number, c: number, isDragExtend: boolean): boolean => {
      if (!editing) return false
      const currentDraft = draftRef.current
      if (!currentDraft.trimStart().startsWith('=')) return false

      if (isDragExtend) {
        const pick = formulaPickRef.current
        if (!pick || !pick.dragging || pick.tableId !== table.id) return false
        const refText = formatCellRef(table, pick.anchorR, pick.anchorC, r, c)
        const nextDraft =
          currentDraft.slice(0, pick.startPos) + refText + currentDraft.slice(pick.endPos)
        pick.endPos = pick.startPos + refText.length
        setDraft(nextDraft)
        setFormulaHighlight({
          tableId: table.id,
          minR: Math.min(pick.anchorR, r),
          maxR: Math.max(pick.anchorR, r),
          minC: Math.min(pick.anchorC, c),
          maxC: Math.max(pick.anchorC, c),
        })
        requestAnimationFrame(() => {
          const inp = editInputRef.current
          if (inp) {
            inp.focus()
            inp.setSelectionRange(pick.endPos, pick.endPos)
          }
        })
        return true
      }

      const prevPick = formulaPickRef.current
      const expecting = isFormulaExpectingRef(currentDraft)
      if (!expecting && !prevPick) return false

      const refText = formatCellRef(table, r, c)
      let startPos: number
      let endPos: number
      let nextDraft: string

      if (prevPick && !expecting && prevPick.endPos <= currentDraft.length) {
        // User clicked a different cell right after picking one — swap the picked reference
        startPos = prevPick.startPos
        nextDraft =
          currentDraft.slice(0, prevPick.startPos) + refText + currentDraft.slice(prevPick.endPos)
        endPos = startPos + refText.length
      } else {
        // Append at end (or cursor position if inside formula)
        const inp = editInputRef.current
        const cursor =
          inp && typeof inp.selectionStart === 'number' ? inp.selectionStart : currentDraft.length
        startPos = cursor
        nextDraft = currentDraft.slice(0, cursor) + refText + currentDraft.slice(cursor)
        endPos = startPos + refText.length
      }

      formulaPickRef.current = {
        tableId: table.id,
        anchorR: r,
        anchorC: c,
        startPos,
        endPos,
        dragging: true,
      }
      setDraft(nextDraft)
      setFormulaHighlight({ tableId: table.id, minR: r, maxR: r, minC: c, maxC: c })
      requestAnimationFrame(() => {
        const inp = editInputRef.current
        if (inp) {
          inp.focus()
          inp.setSelectionRange(endPos, endPos)
        }
      })
      return true
    },
    [editing, formatCellRef],
  )

  const moveSelection = useCallback(
    (table: NumbersTableModel, r: number, c: number, extend = false) => {
      const nextR = Math.max(0, Math.min(table.rows - 1, r))
      const nextC = Math.max(0, Math.min(table.cols - 1, c))
      setSelection((prev) => {
        if (extend && prev && prev.tableId === table.id) {
          return { ...prev, focusR: nextR, focusC: nextC, mode: 'range' }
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
    [],
  )

  const updateTable = useCallback(
    (id: string, updater: (t: NumbersTableModel) => NumbersTableModel) => {
      setTables((prev) => prev.map((t) => (t.id === id ? updater(t) : t)))
    },
    [],
  )

  // Insert/delete rows or columns at any index inside a table
  const handleInsertRowAt = useCallback(
    (tableId: string, atRowOffset: number) => {
      const tbl = tables.find((t) => t.id === tableId)
      if (!tbl) return
      const next = clampTableDimensions(tbl.rows + 1, tbl.cols)
      if (next.rows === tbl.rows) return
      bridge.insertRowInBlock(tbl.originRow, tbl.originCol, tbl.rows, tbl.cols, atRowOffset)
      updateTable(tableId, (t) => ({ ...t, rows: next.rows }))
      const r = Math.min(atRowOffset, next.rows - 1)
      setSelection({ tableId, anchorR: r, anchorC: 0, focusR: r, focusC: 0, mode: 'row' })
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
      setSelection({ tableId, anchorR: r, anchorC: 0, focusR: r, focusC: 0, mode: 'row' })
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
      setSelection({ tableId, anchorR: 0, anchorC: c, focusR: 0, focusC: c, mode: 'col' })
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
      setSelection({ tableId, anchorR: 0, anchorC: c, focusR: 0, focusC: c, mode: 'col' })
      setHeaderMenu(null)
      triggerRefresh()
    },
    [bridge, tables, triggerRefresh, updateTable],
  )

  // Column width & Row height resize handlers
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
          const text = grid[r]?.[colOffset]?.value ?? ''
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
    [bridge, tableData, updateTable],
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

  // Copy & Paste TSV for multi-cell ranges + keyboard nav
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
      if (mod && e.key.toLowerCase() === 'c') {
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
        return
      }
      if (mod && e.key.toLowerCase() === 'v') {
        e.preventDefault()
        void navigator.clipboard?.readText().then((clip) => {
          if (!clip) return
          const rows = clip.replace(/\r\n/g, '\n').split('\n')
          rows.forEach((line, dr) => {
            const cols = line.split('\t')
            cols.forEach((val, dc) => {
              const targetR = activeBounds.minR + dr
              const targetC = activeBounds.minC + dc
              if (targetR < activeTable.rows && targetC < activeTable.cols) {
                bridge.writeCell(
                  activeTable.originRow + targetR,
                  activeTable.originCol + targetC,
                  val,
                )
              }
            })
          })
          triggerRefresh()
        })
        return
      }

      if (e.key === 'ArrowDown') {
        e.preventDefault()
        moveSelection(activeTable, selection.focusR + 1, selection.focusC, e.shiftKey)
      } else if (e.key === 'ArrowUp') {
        e.preventDefault()
        moveSelection(activeTable, selection.focusR - 1, selection.focusC, e.shiftKey)
      } else if (e.key === 'ArrowRight' || (e.key === 'Tab' && !e.shiftKey)) {
        e.preventDefault()
        moveSelection(
          activeTable,
          selection.focusR,
          selection.focusC + 1,
          e.key === 'ArrowRight' && e.shiftKey,
        )
      } else if (e.key === 'ArrowLeft' || (e.key === 'Tab' && e.shiftKey)) {
        e.preventDefault()
        moveSelection(
          activeTable,
          selection.focusR,
          selection.focusC - 1,
          e.key === 'ArrowLeft' && e.shiftKey,
        )
      } else if (e.key === 'Enter') {
        e.preventDefault()
        moveSelection(activeTable, selection.anchorR + (e.shiftKey ? -1 : 1), selection.anchorC)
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
        startEditing(
          { tableId: activeTable.id, r: selection.anchorR, c: selection.anchorC },
          e.key,
        )
      }
    },
    [
      activeBounds,
      activeTable,
      bridge,
      editing,
      editingTextId,
      editingTitleId,
      moveSelection,
      selectedItemId,
      selection,
      startEditing,
      tableData,
      triggerRefresh,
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
            type="text"
            className="numbers-formula-input"
            value={formulaBarDisplay}
            placeholder={
              ptBrFormulas
                ? 'Valor ou fórmula (ex.: =SOMA(B2:B10))'
                : 'Value or formula (e.g. =SUM(B2:B10))'
            }
            onFocus={() => {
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
              formulaPickRef.current = null
              setFormulaHighlight(null)
              setDraft(e.target.value)
            }}
            onKeyDown={(e) => {
              e.stopPropagation()
              if (e.key === 'Enter' && selection) {
                e.preventDefault()
                commitEdit(
                  { tableId: selection.tableId, r: selection.anchorR, c: selection.anchorC },
                  draft,
                  true,
                )
                if (activeTable) {
                  moveSelection(
                    activeTable,
                    selection.anchorR + (e.shiftKey ? -1 : 1),
                    selection.anchorC,
                  )
                }
              } else if (e.key === 'Escape') {
                e.preventDefault()
                cancelEdit()
              }
            }}
            onBlur={() => {
              if (editing && !formulaPickRef.current) commitEdit(editing, draft)
            }}
          />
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
          const tblBounds =
            isTableActive && selection ? normalizeSelectionBounds(selection, table) : null
          const grid = tableData.get(table.id) ?? []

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
                    const colActive =
                      tblBounds !== null && c >= tblBounds.minC && c <= tblBounds.maxC
                    const colWholeSelected =
                      isTableActive && selection?.mode === 'col' && colActive
                    return (
                      <div
                        key={c}
                        className={`numbers-col-pill${colActive ? ' is-active' : ''}${colWholeSelected ? ' is-whole' : ''}`}
                        style={{ width: getColW(table, c) }}
                        title="Clique ou arraste para selecionar colunas • Arraste a borda direita para ajustar largura • Botão direito para inserir/excluir"
                        onMouseDown={(e) => {
                          if (e.button !== 0) return
                          e.stopPropagation()
                          if (editing) commitEdit(editing, draft)
                          setHeaderMenu(null)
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
                    const rowActive =
                      tblBounds !== null && r >= tblBounds.minR && r <= tblBounds.maxR
                    const rowWholeSelected =
                      isTableActive && selection?.mode === 'row' && rowActive
                    return (
                      <div
                        key={r}
                        className={`numbers-row-pill${rowActive ? ' is-active' : ''}${rowWholeSelected ? ' is-whole' : ''}`}
                        style={{ height: getRowH(table, r) }}
                        title="Clique ou arraste para selecionar linhas • Arraste a borda inferior para ajustar altura • Botão direito para inserir/excluir"
                        onMouseDown={(e) => {
                          if (e.button !== 0) return
                          e.stopPropagation()
                          if (editing) commitEdit(editing, draft)
                          setHeaderMenu(null)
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
                          const cell = grid[r]?.[c] ?? { value: '', formula: '' }
                          const inRange =
                            tblBounds !== null &&
                            r >= tblBounds.minR &&
                            r <= tblBounds.maxR &&
                            c >= tblBounds.minC &&
                            c <= tblBounds.maxC
                          const isSingleAnchor =
                            isTableActive &&
                            selection?.mode === 'range' &&
                            selection.anchorR === r &&
                            selection.anchorC === c
                          const isMultiSelection =
                            tblBounds !== null &&
                            (tblBounds.maxR > tblBounds.minR || tblBounds.maxC > tblBounds.minC)
                          const isEditingCell =
                            editing?.tableId === table.id && editing.r === r && editing.c === c
                          const isFormulaPicked =
                            formulaHighlight !== null &&
                            formulaHighlight.tableId === table.id &&
                            r >= formulaHighlight.minR &&
                            r <= formulaHighlight.maxR &&
                            c >= formulaHighlight.minC &&
                            c <= formulaHighlight.maxC
                          const isHeaderRow = r === 0 && table.rows > 1
                          const isHeaderCol = c === 0 && r > 0 && table.cols > 1

                          const st = cell.style
                          const inlineStyle: React.CSSProperties = {
                            width: getColW(table, c),
                            height: rowH,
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
                            ...(st?.bg && !inRange ? { backgroundColor: st.bg } : {}),
                            ...(st?.align
                              ? {
                                  justifyContent:
                                    st.align === 'center'
                                      ? 'center'
                                      : st.align === 'right'
                                        ? 'flex-end'
                                        : 'flex-start',
                                  textAlign: st.align,
                                }
                              : {}),
                            ...(st?.fontSize ? { fontSize: `${st.fontSize}px` } : {}),
                          }

                          return (
                            <div
                              key={c}
                              role="gridcell"
                              className={[
                                'numbers-cell',
                                isHeaderRow ? 'is-header-row' : '',
                                isHeaderCol ? 'is-header-col' : '',
                                isSingleAnchor && !isMultiSelection ? 'is-selected' : '',
                                inRange && isMultiSelection ? 'is-in-range' : '',
                                inRange && isSingleAnchor && isMultiSelection ? 'is-selected' : '',
                                isFormulaPicked ? 'is-formula-ref' : '',
                              ]
                                .filter(Boolean)
                                .join(' ')}
                              style={inlineStyle}
                              onMouseDown={(e) => {
                                if (e.button !== 0) return
                                e.stopPropagation()
                                setHeaderMenu(null)
                                // Formula range picking: clicking another cell while typing `=SOMA(`
                                // inserts its cell/range reference without committing or blurring!
                                if (
                                  editing &&
                                  (editing.tableId !== table.id ||
                                    editing.r !== r ||
                                    editing.c !== c) &&
                                  draftRef.current.trimStart().startsWith('=')
                                ) {
                                  if (applyFormulaPick(table, r, c, false)) {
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
                                }
                              }}
                              onMouseEnter={() => {
                                if (formulaPickRef.current?.dragging) {
                                  applyFormulaPick(table, r, c, true)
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
                              onDoubleClick={() => startEditing({ tableId: table.id, r, c })}
                            >
                              {isEditingCell ? (
                                <input
                                  ref={editInputRef}
                                  type="text"
                                  className="numbers-cell-input"
                                  value={draft}
                                  onMouseDown={(e) => e.stopPropagation()}
                                  onChange={(e) => {
                                    formulaPickRef.current = null
                                    setFormulaHighlight(null)
                                    setDraft(e.target.value)
                                  }}
                                  onKeyDown={(e) => {
                                    e.stopPropagation()
                                    if (e.key === 'Enter') {
                                      e.preventDefault()
                                      commitEdit(editing, draft, true)
                                      moveSelection(table, r + (e.shiftKey ? -1 : 1), c)
                                    } else if (e.key === 'Tab') {
                                      e.preventDefault()
                                      commitEdit(editing, draft, true)
                                      moveSelection(table, r, c + (e.shiftKey ? -1 : 1))
                                    } else if (e.key === 'Escape') {
                                      e.preventDefault()
                                      cancelEdit()
                                    }
                                  }}
                                  onBlur={() => {
                                    if (!formulaPickRef.current?.dragging) {
                                      commitEdit(editing, draft)
                                    }
                                  }}
                                />
                              ) : (
                                <span className="numbers-cell-text">{cell.value}</span>
                              )}
                            </div>
                          )
                        })}
                      </div>
                    )
                  })}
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

        {/* Context menu for inserting/deleting rows or columns in the middle of a table */}
        {headerMenu && (
          <div
            className="numbers-context-menu"
            style={{ left: headerMenu.x, top: headerMenu.y }}
            onMouseDown={(e) => e.stopPropagation()}
          >
            {headerMenu.kind === 'row' ? (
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
    </div>
  )
}
