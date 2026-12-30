import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'

export interface NumbersCellData {
  readonly value: string
  readonly formula: string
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
  /** Read a rectangular block of cells from the active worksheet (0-based). */
  readBlock(
    startRow: number,
    startCol: number,
    rows: number,
    cols: number,
  ): NumbersCellData[][]
  /** Write a user-entered value or PT-BR/EN formula to a single cell (0-based). */
  writeCell(row: number, col: number, rawInput: string): void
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

const STORAGE_PREFIX = 'suiteperfect-numbers-layout:'
const DEFAULT_ROWS = 10
const DEFAULT_COLS = 4
const CELL_W = 132
const CELL_H = 32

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

interface ActiveCellRef {
  readonly tableId: string
  readonly r: number
  readonly c: number
  readonly mode: 'cell' | 'row' | 'col'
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

  const [active, setActive] = useState<ActiveCellRef | null>(() => {
    const first = initial.tables[0]
    if (!first) return null
    return {
      tableId: first.id,
      r: Math.min(1, first.rows - 1),
      c: Math.min(1, first.cols - 1),
      mode: 'cell',
    }
  })
  const [headerMenu, setHeaderMenu] = useState<HeaderContextMenu | null>(null)
  const [selectedItemId, setSelectedItemId] = useState<string | null>(null)
  const [editingTextId, setEditingTextId] = useState<string | null>(null)
  const [editing, setEditing] = useState<ActiveCellRef | null>(null)
  const [draft, setDraft] = useState('')
  const [editingTitleId, setEditingTitleId] = useState<string | null>(null)
  const [titleDraft, setTitleDraft] = useState('')
  const [refreshTick, setRefreshTick] = useState(0)

  const editInputRef = useRef<HTMLInputElement | null>(null)
  const imageInputRef = useRef<HTMLInputElement | null>(null)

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

  const tableData = useMemo(() => {
    void refreshTick
    const map = new Map<string, NumbersCellData[][]>()
    for (const tbl of tables) {
      map.set(tbl.id, bridge.readBlock(tbl.originRow, tbl.originCol, tbl.rows, tbl.cols))
    }
    return map
  }, [bridge, tables, refreshTick])

  const activeTable = useMemo(
    () => (active ? tables.find((t) => t.id === active.tableId) ?? null : null),
    [active, tables],
  )

  const activeCellData = useMemo(() => {
    if (!active) return { value: '', formula: '' }
    const grid = tableData.get(active.tableId)
    return grid?.[active.r]?.[active.c] ?? { value: '', formula: '' }
  }, [active, tableData])

  const activeAddress = useMemo(() => {
    if (!active || !activeTable) return ''
    if (active.mode === 'col') {
      const colLetter = columnIndexToLetters(activeTable.originCol + active.c)
      return `Col ${colLetter}`
    }
    if (active.mode === 'row') {
      return `Linha ${activeTable.originRow + active.r + 1}`
    }
    return `${columnIndexToLetters(activeTable.originCol + active.c)}${activeTable.originRow + active.r + 1}`
  }, [active, activeTable])

  const triggerRefresh = useCallback(() => {
    setRefreshTick((n) => n + 1)
    window.setTimeout(() => setRefreshTick((n) => n + 1), 80)
  }, [])

  const startEditing = useCallback(
    (ref: ActiveCellRef, seed?: string) => {
      const grid = tableData.get(ref.tableId)
      const cell = grid?.[ref.r]?.[ref.c] ?? { value: '', formula: '' }
      const cellRef: ActiveCellRef = { tableId: ref.tableId, r: ref.r, c: ref.c, mode: 'cell' }
      setSelectedItemId(null)
      setHeaderMenu(null)
      setActive(cellRef)
      setEditing(cellRef)
      setDraft(seed !== undefined ? seed : cell.formula || cell.value)
      requestAnimationFrame(() => {
        editInputRef.current?.focus()
        if (seed === undefined) editInputRef.current?.select()
      })
    },
    [tableData],
  )

  const commitEdit = useCallback(
    (ref: ActiveCellRef | null, text: string) => {
      if (!ref) return
      const tbl = tables.find((t) => t.id === ref.tableId)
      if (!tbl) return
      bridge.writeCell(tbl.originRow + ref.r, tbl.originCol + ref.c, text)
      setEditing(null)
      triggerRefresh()
    },
    [bridge, tables, triggerRefresh],
  )

  const moveSelection = useCallback(
    (table: NumbersTableModel, r: number, c: number) => {
      const nextR = Math.max(0, Math.min(table.rows - 1, r))
      const nextC = Math.max(0, Math.min(table.cols - 1, c))
      setActive({ tableId: table.id, r: nextR, c: nextC, mode: 'cell' })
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
      setActive({
        tableId,
        r: Math.min(atRowOffset, next.rows - 1),
        c: 0,
        mode: 'row',
      })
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
      setActive({
        tableId,
        r: Math.min(atRowOffset, next.rows - 1),
        c: 0,
        mode: 'row',
      })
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
      setActive({
        tableId,
        r: 0,
        c: Math.min(atColOffset, next.cols - 1),
        mode: 'col',
      })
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
      setActive({
        tableId,
        r: 0,
        c: Math.min(atColOffset, next.cols - 1),
        mode: 'col',
      })
      setHeaderMenu(null)
      triggerRefresh()
    },
    [bridge, tables, triggerRefresh, updateTable],
  )

  const addNewTable = useCallback(() => {
    setSelectedItemId(null)
    setHeaderMenu(null)
    setTables((prev) => {
      const num = prev.length + 1
      const last = prev[prev.length - 1]
      const nextX = last ? Math.min(last.x + 48, 340) : 56
      const nextY = last ? last.y + last.rows * CELL_H + 110 : 44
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
      setActive({ tableId: newTbl.id, r: 1, c: 1, mode: 'cell' })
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
    setActive(null)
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
        setActive(null)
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
        yCursor += tbl.rows * CELL_H + 120
        return placed
      })
    })
  }, [])

  const removeTable = useCallback((id: string) => {
    setTables((prev) => {
      if (prev.length <= 1) return prev
      const next = prev.filter((t) => t.id !== id)
      setActive((cur) =>
        cur?.tableId === id ? { tableId: next[0]!.id, r: 0, c: 0, mode: 'cell' } : cur,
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
        const deltaCols = axis === 'rows' ? 0 : Math.round(dx / CELL_W)
        const deltaRows = axis === 'cols' ? 0 : Math.round(dy / CELL_H)
        const next = clampTableDimensions(origRows + deltaRows, origCols + deltaCols)
        updateTable(table.id, (t) => ({ ...t, rows: next.rows, cols: next.cols }))
        setActive((cur) =>
          cur && cur.tableId === table.id
            ? {
                ...cur,
                r: Math.min(cur.r, next.rows - 1),
                c: Math.min(cur.c, next.cols - 1),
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
      if (!active || !activeTable) return
      if (e.key === 'ArrowDown') {
        e.preventDefault()
        moveSelection(activeTable, active.r + 1, active.c)
      } else if (e.key === 'ArrowUp') {
        e.preventDefault()
        moveSelection(activeTable, active.r - 1, active.c)
      } else if (e.key === 'ArrowRight' || (e.key === 'Tab' && !e.shiftKey)) {
        e.preventDefault()
        moveSelection(activeTable, active.r, active.c + 1)
      } else if (e.key === 'ArrowLeft' || (e.key === 'Tab' && e.shiftKey)) {
        e.preventDefault()
        moveSelection(activeTable, active.r, active.c - 1)
      } else if (e.key === 'Enter' || e.key === 'F2') {
        e.preventDefault()
        startEditing(active)
      } else if (e.key === 'Backspace' || e.key === 'Delete') {
        e.preventDefault()
        if (active.mode === 'row') {
          for (let c = 0; c < activeTable.cols; c++) {
            bridge.writeCell(activeTable.originRow + active.r, activeTable.originCol + c, '')
          }
        } else if (active.mode === 'col') {
          for (let r = 0; r < activeTable.rows; r++) {
            bridge.writeCell(activeTable.originRow + r, activeTable.originCol + active.c, '')
          }
        } else {
          bridge.writeCell(activeTable.originRow + active.r, activeTable.originCol + active.c, '')
        }
        triggerRefresh()
      } else if (e.key.length === 1 && !e.metaKey && !e.ctrlKey && !e.altKey) {
        e.preventDefault()
        startEditing(active, e.key)
      }
    },
    [
      active,
      activeTable,
      bridge,
      editing,
      editingTextId,
      editingTitleId,
      moveSelection,
      selectedItemId,
      startEditing,
      triggerRefresh,
    ],
  )

  const formulaBarDisplay = editing ? draft : activeCellData.formula || activeCellData.value

  return (
    <div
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

          {/* Contextual quick insert/delete buttons when a row or column is selected */}
          {active && activeTable && active.mode === 'row' && (
            <>
              <span className="numbers-toolbar-sep" aria-hidden="true" />
              <button
                type="button"
                className="numbers-tool-btn"
                onClick={() => handleInsertRowAt(activeTable.id, active.r)}
              >
                + Linha acima
              </button>
              <button
                type="button"
                className="numbers-tool-btn"
                onClick={() => handleInsertRowAt(activeTable.id, active.r + 1)}
              >
                + Linha abaixo
              </button>
              {activeTable.rows > 1 && (
                <button
                  type="button"
                  className="numbers-tool-btn"
                  onClick={() => handleDeleteRowAt(activeTable.id, active.r)}
                >
                  Excluir linha
                </button>
              )}
            </>
          )}
          {active && activeTable && active.mode === 'col' && (
            <>
              <span className="numbers-toolbar-sep" aria-hidden="true" />
              <button
                type="button"
                className="numbers-tool-btn"
                onClick={() => handleInsertColAt(activeTable.id, active.c)}
              >
                + Coluna antes
              </button>
              <button
                type="button"
                className="numbers-tool-btn"
                onClick={() => handleInsertColAt(activeTable.id, active.c + 1)}
              >
                + Coluna depois
              </button>
              {activeTable.cols > 1 && (
                <button
                  type="button"
                  className="numbers-tool-btn"
                  onClick={() => handleDeleteColAt(activeTable.id, active.c)}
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
              if (active && !editing) {
                setEditing({ ...active, mode: 'cell' })
                setDraft(activeCellData.formula || activeCellData.value)
              }
            }}
            onChange={(e) => setDraft(e.target.value)}
            onKeyDown={(e) => {
              e.stopPropagation()
              if (e.key === 'Enter' && active) {
                commitEdit(active, draft)
                if (activeTable) moveSelection(activeTable, active.r + 1, active.c)
              } else if (e.key === 'Escape') {
                setEditing(null)
              }
            }}
            onBlur={() => {
              if (editing) commitEdit(editing, draft)
            }}
          />
        </div>
        <div className="numbers-toolbar-right">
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
            setActive(null)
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
                setActive(null)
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
                setActive(null)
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
          const isTableActive = active?.tableId === table.id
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
                if (!isTableActive) {
                  setActive({ tableId: table.id, r: 0, c: 0, mode: 'cell' })
                }
              }}
            >
              {/* Top chrome: move circle handle + detached column header pills + add/resize columns handle */}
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
                      isTableActive &&
                      (active?.mode === 'col' ? active.c === c : active?.c === c)
                    const colWholeSelected = isTableActive && active?.mode === 'col' && active.c === c
                    return (
                      <div
                        key={c}
                        className={`numbers-col-pill${colActive ? ' is-active' : ''}${colWholeSelected ? ' is-whole' : ''}`}
                        style={{ width: CELL_W }}
                        title="Clique para selecionar a coluna inteira • Botão direito para inserir/excluir coluna"
                        onClick={(e) => {
                          e.stopPropagation()
                          if (editing) commitEdit(editing, draft)
                          setHeaderMenu(null)
                          setActive({ tableId: table.id, r: 0, c, mode: 'col' })
                        }}
                        onContextMenu={(e) => {
                          e.preventDefault()
                          e.stopPropagation()
                          setActive({ tableId: table.id, r: 0, c, mode: 'col' })
                          setHeaderMenu({
                            kind: 'col',
                            tableId: table.id,
                            index: c,
                            x: e.clientX,
                            y: e.clientY,
                          })
                        }}
                      >
                        {columnIndexToLetters(table.originCol + c)}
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

              {/* Middle: detached row headers + actual bounded grid */}
              <div className="numbers-body-row">
                <div className="numbers-row-headers">
                  {Array.from({ length: table.rows }, (_, r) => {
                    const rowActive =
                      isTableActive &&
                      (active?.mode === 'row' ? active.r === r : active?.r === r)
                    const rowWholeSelected = isTableActive && active?.mode === 'row' && active.r === r
                    return (
                      <div
                        key={r}
                        className={`numbers-row-pill${rowActive ? ' is-active' : ''}${rowWholeSelected ? ' is-whole' : ''}`}
                        style={{ height: CELL_H }}
                        title="Clique para selecionar a linha inteira • Botão direito para inserir/excluir linha"
                        onClick={(e) => {
                          e.stopPropagation()
                          if (editing) commitEdit(editing, draft)
                          setHeaderMenu(null)
                          setActive({ tableId: table.id, r, c: 0, mode: 'row' })
                        }}
                        onContextMenu={(e) => {
                          e.preventDefault()
                          e.stopPropagation()
                          setActive({ tableId: table.id, r, c: 0, mode: 'row' })
                          setHeaderMenu({
                            kind: 'row',
                            tableId: table.id,
                            index: r,
                            x: e.clientX,
                            y: e.clientY,
                          })
                        }}
                      >
                        {table.originRow + r + 1}
                      </div>
                    )
                  })}
                </div>

                <div className="numbers-grid" role="grid" aria-label={table.title}>
                  {Array.from({ length: table.rows }, (_, r) => (
                    <div key={r} className="numbers-grid-row" role="row">
                      {Array.from({ length: table.cols }, (_, c) => {
                        const cell = grid[r]?.[c] ?? { value: '', formula: '' }
                        const isCellSelected =
                          isTableActive && active?.mode === 'cell' && active.r === r && active.c === c
                        const isBandSelected =
                          isTableActive &&
                          ((active?.mode === 'row' && active.r === r) ||
                            (active?.mode === 'col' && active.c === c))
                        const isEditingCell =
                          editing?.tableId === table.id && editing.r === r && editing.c === c
                        const isHeaderRow = r === 0 && table.rows > 1
                        const isHeaderCol = c === 0 && r > 0 && table.cols > 1

                        return (
                          <div
                            key={c}
                            role="gridcell"
                            className={[
                              'numbers-cell',
                              isHeaderRow ? 'is-header-row' : '',
                              isHeaderCol ? 'is-header-col' : '',
                              isCellSelected ? 'is-selected' : '',
                              isBandSelected ? 'is-band-selected' : '',
                            ]
                              .filter(Boolean)
                              .join(' ')}
                            style={{ width: CELL_W, height: CELL_H }}
                            onClick={(e) => {
                              e.stopPropagation()
                              setHeaderMenu(null)
                              if (
                                editing &&
                                (editing.tableId !== table.id ||
                                  editing.r !== r ||
                                  editing.c !== c)
                              ) {
                                commitEdit(editing, draft)
                              }
                              setActive({ tableId: table.id, r, c, mode: 'cell' })
                            }}
                            onDoubleClick={() =>
                              startEditing({ tableId: table.id, r, c, mode: 'cell' })
                            }
                          >
                            {isEditingCell ? (
                              <input
                                ref={editInputRef}
                                type="text"
                                className="numbers-cell-input"
                                value={draft}
                                onChange={(e) => setDraft(e.target.value)}
                                onKeyDown={(e) => {
                                  e.stopPropagation()
                                  if (e.key === 'Enter') {
                                    commitEdit(editing, draft)
                                    moveSelection(table, r + 1, c)
                                  } else if (e.key === 'Tab') {
                                    e.preventDefault()
                                    commitEdit(editing, draft)
                                    moveSelection(table, r, c + (e.shiftKey ? -1 : 1))
                                  } else if (e.key === 'Escape') {
                                    setEditing(null)
                                  }
                                }}
                                onBlur={() => commitEdit(editing, draft)}
                              />
                            ) : (
                              <span className="numbers-cell-text">{cell.value}</span>
                            )}
                          </div>
                        )
                      })}
                    </div>
                  ))}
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
