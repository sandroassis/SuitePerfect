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
    rows: Math.max(2, Math.min(60, Math.round(rows))),
    cols: Math.max(2, Math.min(26, Math.round(cols))),
  }
}

export function nextTableOriginRow(tables: readonly NumbersTableModel[]): number {
  if (tables.length === 0) return 0
  let maxBottom = 0
  for (const t of tables) {
    maxBottom = Math.max(maxBottom, t.originRow + t.rows)
  }
  // Leave a 2-row visual gap in the underlying Excel sheet between tables
  return maxBottom + 2
}

const STORAGE_PREFIX = 'suiteperfect-numbers-layout:'
const DEFAULT_ROWS = 10
const DEFAULT_COLS = 4
const CELL_W = 132
const CELL_H = 32

function loadSavedTables(key: string): NumbersTableModel[] | null {
  try {
    const raw = localStorage.getItem(STORAGE_PREFIX + key)
    if (!raw) return null
    const parsed = JSON.parse(raw)
    if (!Array.isArray(parsed) || parsed.length === 0) return null
    return parsed.filter(
      (item): item is NumbersTableModel =>
        typeof item?.id === 'string' &&
        typeof item?.title === 'string' &&
        typeof item?.x === 'number' &&
        typeof item?.y === 'number' &&
        typeof item?.originRow === 'number' &&
        typeof item?.originCol === 'number' &&
        typeof item?.rows === 'number' &&
        typeof item?.cols === 'number',
    )
  } catch {
    return null
  }
}

function saveTables(key: string, tables: readonly NumbersTableModel[]): void {
  try {
    localStorage.setItem(STORAGE_PREFIX + key, JSON.stringify(tables))
  } catch {
    // ignore storage quota errors
  }
}

interface ActiveCellRef {
  readonly tableId: string
  readonly r: number
  readonly c: number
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

  const buildInitialTables = useCallback((): NumbersTableModel[] => {
    const saved = loadSavedTables(sheetKey)
    if (saved && saved.length > 0) return saved
    const bounds = bridge.detectUsedBounds()
    const dims = bounds
      ? clampTableDimensions(Math.max(bounds.rows, 6), Math.max(bounds.cols, 4))
      : { rows: DEFAULT_ROWS, cols: DEFAULT_COLS }
    return [
      {
        id: 'tbl-1',
        title: 'Tabela 1',
        x: 48,
        y: 36,
        originRow: 0,
        originCol: 0,
        rows: dims.rows,
        cols: dims.cols,
      },
    ]
  }, [bridge, sheetKey])

  const [tables, setTables] = useState<NumbersTableModel[]>(buildInitialTables)
  const [active, setActive] = useState<ActiveCellRef | null>(() => ({
    tableId: 'tbl-1',
    r: 1,
    c: 1,
  }))
  const [editing, setEditing] = useState<ActiveCellRef | null>(null)
  const [draft, setDraft] = useState('')
  const [editingTitleId, setEditingTitleId] = useState<string | null>(null)
  const [titleDraft, setTitleDraft] = useState('')
  const [refreshTick, setRefreshTick] = useState(0)
  const editInputRef = useRef<HTMLInputElement | null>(null)

  // Re-initialize if user switches sheets/workbooks while in Numbers mode
  useEffect(() => {
    setTables(buildInitialTables())
    setEditing(null)
    setRefreshTick((n) => n + 1)
  }, [sheetKey, buildInitialTables])

  // Persist layout changes
  useEffect(() => {
    saveTables(sheetKey, tables)
  }, [sheetKey, tables])

  // Refresh cell values when formula language toggles
  useEffect(() => {
    setRefreshTick((n) => n + 1)
  }, [ptBrFormulas])

  // Snapshot of all table cell matrices from the real Univer worksheet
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
    return `${columnIndexToLetters(activeTable.originCol + active.c)}${activeTable.originRow + active.r + 1}`
  }, [active, activeTable])

  const startEditing = useCallback(
    (ref: ActiveCellRef, seed?: string) => {
      const grid = tableData.get(ref.tableId)
      const cell = grid?.[ref.r]?.[ref.c] ?? { value: '', formula: '' }
      setActive(ref)
      setEditing(ref)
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
      // Give Univer's async formula engine a brief tick to recalculate dependent cells
      setRefreshTick((n) => n + 1)
      window.setTimeout(() => setRefreshTick((n) => n + 1), 80)
    },
    [bridge, tables],
  )

  const moveSelection = useCallback(
    (table: NumbersTableModel, r: number, c: number) => {
      const nextR = Math.max(0, Math.min(table.rows - 1, r))
      const nextC = Math.max(0, Math.min(table.cols - 1, c))
      setActive({ tableId: table.id, r: nextR, c: nextC })
    },
    [],
  )

  const updateTable = useCallback(
    (id: string, updater: (t: NumbersTableModel) => NumbersTableModel) => {
      setTables((prev) => prev.map((t) => (t.id === id ? updater(t) : t)))
    },
    [],
  )

  const addNewTable = useCallback(() => {
    setTables((prev) => {
      const num = prev.length + 1
      const last = prev[prev.length - 1]
      const nextX = last ? Math.min(last.x + 56, 360) : 48
      const nextY = last ? last.y + last.rows * CELL_H + 110 : 36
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
      setActive({ tableId: newTbl.id, r: 1, c: 1 })
      return [...prev, newTbl]
    })
  }, [])

  const organizeTables = useCallback(() => {
    setTables((prev) => {
      let yCursor = 36
      return prev.map((tbl) => {
        const placed = { ...tbl, x: 48, y: yCursor }
        yCursor += tbl.rows * CELL_H + 120
        return placed
      })
    })
  }, [])

  const removeTable = useCallback((id: string) => {
    setTables((prev) => {
      if (prev.length <= 1) return prev
      const next = prev.filter((t) => t.id !== id)
      setActive((cur) => (cur?.tableId === id ? { tableId: next[0]!.id, r: 0, c: 0 } : cur))
      return next
    })
  }, [])

  // Dragging a table by its top-left circle handle
  const startDragTable = useCallback(
    (table: NumbersTableModel, e: React.MouseEvent) => {
      e.preventDefault()
      e.stopPropagation()
      const startX = e.clientX
      const startY = e.clientY
      const origX = table.x
      const origY = table.y

      const onMove = (ev: MouseEvent): void => {
        const nextX = Math.max(16, origX + (ev.clientX - startX))
        const nextY = Math.max(16, origY + (ev.clientY - startY))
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

  // Dragging a resize handle (cols, rows, or both)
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
      }
      const onUp = (): void => {
        window.removeEventListener('mousemove', onMove)
        window.removeEventListener('mouseup', onUp)
        // A quick click (without drag) adds 1 column / 1 row just like a quick-add button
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

  // Keyboard navigation on the active table when not editing an input
  const handleCanvasKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      if (editing || editingTitleId || !active || !activeTable) return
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
        bridge.writeCell(activeTable.originRow + active.r, activeTable.originCol + active.c, '')
        setRefreshTick((n) => n + 1)
      } else if (e.key.length === 1 && !e.metaKey && !e.ctrlKey && !e.altKey) {
        e.preventDefault()
        startEditing(active, e.key)
      }
    },
    [active, activeTable, bridge, editing, editingTitleId, moveSelection, startEditing],
  )

  const formulaBarDisplay = editing ? draft : activeCellData.formula || activeCellData.value

  return (
    <div
      className="numbers-canvas-shell"
      tabIndex={0}
      onKeyDown={handleCanvasKeyDown}
      aria-label="Modo Numbers"
    >
      <div className="numbers-toolbar">
        <div className="numbers-toolbar-left">
          <button
            type="button"
            className="numbers-tool-btn numbers-tool-btn-primary"
            onClick={addNewTable}
          >
            + Nova Tabela
          </button>
          <button type="button" className="numbers-tool-btn" onClick={organizeTables}>
            Organizar tabelas
          </button>
          <span className="numbers-toolbar-sep" aria-hidden="true" />
          <span className="numbers-cell-ref" title="Célula selecionada na planilha">
            {activeAddress || 'A1'}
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
                ? 'Digite um valor ou fórmula (ex.: =SOMA(B2:B10))'
                : 'Enter value or formula (e.g. =SUM(B2:B10))'
            }
            onFocus={() => {
              if (active && !editing) {
                setEditing(active)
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
          <span className="numbers-sync-hint">
            Arraste ○ para mover • || colunas • = linhas
          </span>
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

      <div className="numbers-stage">
        {tables.map((table) => {
          const isTableActive = active?.tableId === table.id
          const grid = tableData.get(table.id) ?? []

          return (
            <div
              key={table.id}
              className={`numbers-table-card${isTableActive ? ' is-active' : ''}`}
              style={{ left: table.x, top: table.y }}
              onMouseDown={() => {
                if (!isTableActive) setActive({ tableId: table.id, r: 0, c: 0 })
              }}
            >
              {/* Top row: move circle handle + detached column header pills + add-column handle */}
              <div className="numbers-top-chrome">
                <button
                  type="button"
                  className="numbers-circle-handle numbers-move-handle"
                  title="Arraste para mover a tabela na tela"
                  aria-label="Mover tabela"
                  onMouseDown={(e) => startDragTable(table, e)}
                >
                  <span className="numbers-move-ring" />
                </button>

                <div className="numbers-col-headers">
                  {Array.from({ length: table.cols }, (_, c) => {
                    const colActive = isTableActive && active?.c === c
                    return (
                      <div
                        key={c}
                        className={`numbers-col-pill${colActive ? ' is-active' : ''}`}
                        style={{ width: CELL_W }}
                        onClick={() => setActive({ tableId: table.id, r: 0, c })}
                      >
                        {columnIndexToLetters(table.originCol + c)}
                      </div>
                    )
                  })}
                </div>

                <div className="numbers-handle-group">
                  <button
                    type="button"
                    className="numbers-circle-handle"
                    title="Clique para adicionar coluna ou arraste para redimensionar"
                    aria-label="Adicionar ou redimensionar colunas"
                    onMouseDown={(e) => startResizeTable(table, 'cols', e)}
                  >
                    ‖
                  </button>
                  {table.cols > 2 && (
                    <button
                      type="button"
                      className="numbers-mini-minus"
                      title="Remover última coluna"
                      aria-label="Remover coluna"
                      onClick={(e) => {
                        e.stopPropagation()
                        updateTable(table.id, (t) => ({ ...t, cols: Math.max(2, t.cols - 1) }))
                      }}
                    >
                      −
                    </button>
                  )}
                </div>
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
                {tables.length > 1 && (
                  <button
                    type="button"
                    className="numbers-remove-table"
                    title="Remover tabela da tela"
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
                    const rowActive = isTableActive && active?.r === r
                    return (
                      <div
                        key={r}
                        className={`numbers-row-pill${rowActive ? ' is-active' : ''}`}
                        style={{ height: CELL_H }}
                        onClick={() => setActive({ tableId: table.id, r, c: 0 })}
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
                        const isSelected = isTableActive && active?.r === r && active?.c === c
                        const isEditingCell =
                          editing?.tableId === table.id && editing.r === r && editing.c === c
                        const isHeaderRow = r === 0
                        const isHeaderCol = c === 0 && r > 0

                        return (
                          <div
                            key={c}
                            role="gridcell"
                            className={[
                              'numbers-cell',
                              isHeaderRow ? 'is-header-row' : '',
                              isHeaderCol ? 'is-header-col' : '',
                              isSelected ? 'is-selected' : '',
                            ]
                              .filter(Boolean)
                              .join(' ')}
                            style={{ width: CELL_W, height: CELL_H }}
                            onClick={() => {
                              if (editing && (editing.tableId !== table.id || editing.r !== r || editing.c !== c)) {
                                commitEdit(editing, draft)
                              }
                              setActive({ tableId: table.id, r, c })
                            }}
                            onDoubleClick={() => startEditing({ tableId: table.id, r, c })}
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

              {/* Bottom chrome: add-row circle handle + corner both-axis resize handle */}
              <div className="numbers-bottom-chrome">
                <div className="numbers-handle-group">
                  <button
                    type="button"
                    className="numbers-circle-handle"
                    title="Clique para adicionar linha ou arraste para redimensionar"
                    aria-label="Adicionar ou redimensionar linhas"
                    onMouseDown={(e) => startResizeTable(table, 'rows', e)}
                  >
                    =
                  </button>
                  {table.rows > 2 && (
                    <button
                      type="button"
                      className="numbers-mini-minus"
                      title="Remover última linha"
                      aria-label="Remover linha"
                      onClick={(e) => {
                        e.stopPropagation()
                        updateTable(table.id, (t) => ({ ...t, rows: Math.max(2, t.rows - 1) }))
                      }}
                    >
                      −
                    </button>
                  )}
                </div>

                <button
                  type="button"
                  className="numbers-circle-handle numbers-corner-handle"
                  title="Arraste para adicionar ou remover linhas e colunas ao mesmo tempo"
                  aria-label="Redimensionar linhas e colunas"
                  onMouseDown={(e) => startResizeTable(table, 'both', e)}
                >
                  ┘
                </button>
              </div>
            </div>
          )
        })}
      </div>
    </div>
  )
}
