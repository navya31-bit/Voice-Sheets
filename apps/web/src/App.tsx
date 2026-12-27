import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import {
  addSheet,
  clearFilters,
  copyFormat,
  createInitialWorkbook,
  deleteSheet,
  formatCellValue,
  getActiveSheet,
  getCell,
  getVisibleRows,
  removeColumnFilter,
  renameSheet,
  setActiveSheet,
  setCellFormat,
  setCellRaw,
  setColumnFilter,
  sheetToCsv,
  sortRows,
  toCellRef,
  WorkbookHistory,
  type CellCoord,
  type CellFormat,
  type ColumnFilter,
  type SortDirection,
  type WorkbookState,
} from '@voice-sheets/engine'
import { FormattingToolbar } from './components/FormattingToolbar'
import { FormulaBar } from './components/FormulaBar'
import { SheetTabBar } from './components/SheetTabBar'
import { SortFilterBar } from './components/SortFilterBar'
import { SpreadsheetGrid } from './components/SpreadsheetGrid'
import './App.css'

interface EditDraft {
  coord: CellCoord
  value: string
}

interface FormatPainterSource {
  sheetId: string
  ref: string
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value))
}

function isEditableTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) {
    return false
  }
  const tag = target.tagName
  return (
    tag === 'INPUT' ||
    tag === 'TEXTAREA' ||
    tag === 'SELECT' ||
    target.isContentEditable
  )
}

function App() {
  const [history, setHistory] = useState<WorkbookHistory>(() =>
    WorkbookHistory.create(createInitialWorkbook(), 100),
  )
  const [selectedCoord, setSelectedCoord] = useState<CellCoord>({
    row: 0,
    col: 0,
  })
  const [inlineEdit, setInlineEdit] = useState<EditDraft | null>(null)
  const [formulaEdit, setFormulaEdit] = useState<EditDraft | null>(null)
  const [formatPainterSource, setFormatPainterSource] =
    useState<FormatPainterSource | null>(null)

  const historyRef = useRef<WorkbookHistory>(history)
  const selectedCoordRef = useRef<CellCoord>(selectedCoord)
  const inlineEditRef = useRef<EditDraft | null>(null)
  const formulaEditRef = useRef<EditDraft | null>(null)
  const formatPainterRef = useRef<FormatPainterSource | null>(null)

  const gridRef = useRef<HTMLDivElement>(null)
  const formulaInputRef = useRef<HTMLInputElement>(null)

  const workbook = history.present
  const activeSheet = getActiveSheet(workbook)
  const visibleRows = useMemo(() => getVisibleRows(activeSheet), [activeSheet])
  const selectedRef = toCellRef(selectedCoord.row, selectedCoord.col)
  const selectedCell = getCell(activeSheet, selectedRef)

  const focusGrid = useCallback(() => {
    gridRef.current?.focus({ preventScroll: true })
  }, [])

  const updateSelectedCoord = useCallback((nextCoord: CellCoord) => {
    selectedCoordRef.current = nextCoord
    setSelectedCoord(nextCoord)
  }, [])

  const clearFormatPainter = useCallback(() => {
    formatPainterRef.current = null
    setFormatPainterSource(null)
  }, [])

  const clampSelectionToWorkbook = useCallback(
    (wb: WorkbookState) => {
      const sheet = getActiveSheet(wb)
      const nextVisible = getVisibleRows(sheet)
      const current = selectedCoordRef.current
      let nextRow = clamp(current.row, 0, sheet.rowCount - 1)
      if (nextVisible.length > 0 && !nextVisible.includes(nextRow)) {
        nextRow = nextVisible[0]
      }
      const clampedCol = clamp(current.col, 0, sheet.colCount - 1)
      if (nextRow !== current.row || clampedCol !== current.col) {
        updateSelectedCoord({ row: nextRow, col: clampedCol })
      }
    },
    [updateSelectedCoord],
  )

  const commitWorkbookUpdate = useCallback(
    (updater: (prev: WorkbookState) => WorkbookState) => {
      const nextWorkbook = updater(historyRef.current.present)
      const nextHistory = historyRef.current.commit(nextWorkbook)
      if (nextHistory !== historyRef.current) {
        historyRef.current = nextHistory
        setHistory(nextHistory)
      }
      return nextHistory.present
    },
    [],
  )

  const replaceActiveWorkbook = useCallback(
    (updater: (prev: WorkbookState) => WorkbookState) => {
      const nextWorkbook = updater(historyRef.current.present)
      const nextHistory = historyRef.current.replacePresent(nextWorkbook)
      if (nextHistory !== historyRef.current) {
        historyRef.current = nextHistory
        setHistory(nextHistory)
      }
      return nextHistory.present
    },
    [],
  )

  const commitDraft = useCallback(
    (draft: EditDraft) => {
      const ref = toCellRef(draft.coord.row, draft.coord.col)
      commitWorkbookUpdate((prev) => setCellRaw(prev, ref, draft.value))
    },
    [commitWorkbookUpdate],
  )

  const flushActiveEdits = useCallback(() => {
    if (inlineEditRef.current) {
      commitDraft(inlineEditRef.current)
      inlineEditRef.current = null
      setInlineEdit(null)
    }
    if (formulaEditRef.current) {
      commitDraft(formulaEditRef.current)
      formulaEditRef.current = null
      setFormulaEdit(null)
    }
  }, [commitDraft])

  const handleUndo = useCallback(() => {
    clearFormatPainter()
    const nextHistory = historyRef.current.undo()
    if (nextHistory !== historyRef.current) {
      historyRef.current = nextHistory
      setHistory(nextHistory)
      clampSelectionToWorkbook(nextHistory.present)
    }
    focusGrid()
  }, [clampSelectionToWorkbook, clearFormatPainter, focusGrid])

  const handleRedo = useCallback(() => {
    clearFormatPainter()
    const nextHistory = historyRef.current.redo()
    if (nextHistory !== historyRef.current) {
      historyRef.current = nextHistory
      setHistory(nextHistory)
      clampSelectionToWorkbook(nextHistory.present)
    }
    focusGrid()
  }, [clampSelectionToWorkbook, clearFormatPainter, focusGrid])

  useEffect(() => {
    const handleWindowKeyDown = (e: KeyboardEvent) => {
      if (
        inlineEditRef.current !== null ||
        formulaEditRef.current !== null ||
        isEditableTarget(e.target)
      ) {
        return
      }

      if (!(e.ctrlKey || e.metaKey) || e.altKey) {
        return
      }

      const key = e.key.toLowerCase()
      if (key === 'z') {
        e.preventDefault()
        if (e.shiftKey) {
          handleRedo()
        } else {
          handleUndo()
        }
      } else if (key === 'y' && !e.shiftKey) {
        e.preventDefault()
        handleRedo()
      }
    }

    window.addEventListener('keydown', handleWindowKeyDown)
    return () => {
      window.removeEventListener('keydown', handleWindowKeyDown)
    }
  }, [handleRedo, handleUndo])

  const moveSelection = useCallback(
    (deltaRow: number, deltaCol: number, wrap = false) => {
      const sheet = getActiveSheet(historyRef.current.present)
      const currentVisible = getVisibleRows(sheet)
      const current = selectedCoordRef.current
      let nextRow = current.row
      let nextCol = current.col + deltaCol

      if (wrap) {
        if (nextCol >= sheet.colCount) {
          const idx = currentVisible.indexOf(current.row)
          if (idx !== -1 && idx < currentVisible.length - 1) {
            nextRow = currentVisible[idx + 1]
            nextCol = 0
          } else {
            nextCol = sheet.colCount - 1
          }
        } else if (nextCol < 0) {
          const idx = currentVisible.indexOf(current.row)
          if (idx > 0) {
            nextRow = currentVisible[idx - 1]
            nextCol = sheet.colCount - 1
          } else {
            nextCol = 0
          }
        }
      } else if (deltaRow !== 0 && currentVisible.length > 0) {
        const idx = currentVisible.indexOf(current.row)
        if (idx === -1) {
          nextRow = currentVisible[0]
        } else {
          const nextIdx = clamp(idx + deltaRow, 0, currentVisible.length - 1)
          nextRow = currentVisible[nextIdx]
        }
      }

      updateSelectedCoord({
        row: clamp(nextRow, 0, sheet.rowCount - 1),
        col: clamp(nextCol, 0, sheet.colCount - 1),
      })
    },
    [updateSelectedCoord],
  )

  const handleSelectCell = useCallback(
    (row: number, col: number) => {
      flushActiveEdits()
      const painterSource = formatPainterRef.current
      if (painterSource) {
        const destRef = toCellRef(row, col)
        const targetSheetId = getActiveSheet(historyRef.current.present).id
        commitWorkbookUpdate((prev) =>
          copyFormat(
            prev,
            painterSource.ref,
            destRef,
            painterSource.sheetId,
            targetSheetId,
          ),
        )
        clearFormatPainter()
      }
      updateSelectedCoord({ row, col })
      focusGrid()
    },
    [
      clearFormatPainter,
      commitWorkbookUpdate,
      flushActiveEdits,
      focusGrid,
      updateSelectedCoord,
    ],
  )

  const handleJumpSelection = useCallback(
    (row: number, col: number) => {
      const sheet = getActiveSheet(historyRef.current.present)
      const currentVisible = getVisibleRows(sheet)
      let targetRow = clamp(row, 0, sheet.rowCount - 1)
      if (currentVisible.length > 0 && !currentVisible.includes(targetRow)) {
        targetRow =
          targetRow <= currentVisible[0]
            ? currentVisible[0]
            : currentVisible[currentVisible.length - 1]
      }
      updateSelectedCoord({
        row: targetRow,
        col: clamp(col, 0, sheet.colCount - 1),
      })
    },
    [updateSelectedCoord],
  )

  const handleStartInlineEdit = useCallback(
    (row: number, col: number, initialValue?: string) => {
      clearFormatPainter()
      if (formulaEditRef.current) {
        commitDraft(formulaEditRef.current)
        formulaEditRef.current = null
        setFormulaEdit(null)
      }
      if (
        inlineEditRef.current &&
        (inlineEditRef.current.coord.row !== row ||
          inlineEditRef.current.coord.col !== col)
      ) {
        commitDraft(inlineEditRef.current)
      }

      const sheet = getActiveSheet(historyRef.current.present)
      const ref = toCellRef(row, col)
      const existingRaw = getCell(sheet, ref)?.raw ?? ''
      const nextDraft: EditDraft = {
        coord: { row, col },
        value: initialValue !== undefined ? initialValue : existingRaw,
      }

      updateSelectedCoord({ row, col })
      inlineEditRef.current = nextDraft
      setInlineEdit(nextDraft)
    },
    [clearFormatPainter, commitDraft, updateSelectedCoord],
  )

  const handleInlineEditChange = useCallback((value: string) => {
    if (!inlineEditRef.current) {
      return
    }
    const updated: EditDraft = {
      coord: inlineEditRef.current.coord,
      value,
    }
    inlineEditRef.current = updated
    setInlineEdit(updated)
  }, [])

  const handleCommitInlineEdit = useCallback(
    (moveRow: number, moveCol: number) => {
      if (inlineEditRef.current) {
        commitDraft(inlineEditRef.current)
        inlineEditRef.current = null
        setInlineEdit(null)
      }
      if (moveRow !== 0 || moveCol !== 0) {
        moveSelection(moveRow, moveCol, moveCol !== 0)
      }
      focusGrid()
    },
    [commitDraft, focusGrid, moveSelection],
  )

  const handleCancelInlineEdit = useCallback(() => {
    inlineEditRef.current = null
    setInlineEdit(null)
    focusGrid()
  }, [focusGrid])

  const handleBlurInlineEdit = useCallback(() => {
    if (inlineEditRef.current) {
      commitDraft(inlineEditRef.current)
      inlineEditRef.current = null
      setInlineEdit(null)
    }
  }, [commitDraft])

  const handleClearSelected = useCallback(() => {
    const coord = selectedCoordRef.current
    const ref = toCellRef(coord.row, coord.col)
    commitWorkbookUpdate((prev) => setCellRaw(prev, ref, ''))
  }, [commitWorkbookUpdate])

  const handleFormulaFocus = useCallback(() => {
    if (inlineEditRef.current) {
      commitDraft(inlineEditRef.current)
      inlineEditRef.current = null
      setInlineEdit(null)
    }
    const coord = selectedCoordRef.current
    const sheet = getActiveSheet(historyRef.current.present)
    const raw = getCell(sheet, toCellRef(coord.row, coord.col))?.raw ?? ''
    const draft: EditDraft = { coord, value: raw }
    formulaEditRef.current = draft
    setFormulaEdit(draft)
  }, [commitDraft])

  const handleFormulaChange = useCallback((value: string) => {
    const coord = formulaEditRef.current?.coord ?? selectedCoordRef.current
    const draft: EditDraft = { coord, value }
    formulaEditRef.current = draft
    setFormulaEdit(draft)
  }, [])

  const handleFormulaCommit = useCallback(
    (moveRow: number, moveCol: number) => {
      if (formulaEditRef.current) {
        commitDraft(formulaEditRef.current)
        formulaEditRef.current = null
        setFormulaEdit(null)
      }
      if (moveRow !== 0 || moveCol !== 0) {
        moveSelection(moveRow, moveCol, moveCol !== 0)
      }
      focusGrid()
    },
    [commitDraft, focusGrid, moveSelection],
  )

  const handleFormulaCancel = useCallback(() => {
    formulaEditRef.current = null
    setFormulaEdit(null)
    focusGrid()
  }, [focusGrid])

  const handleFormulaBlur = useCallback(() => {
    if (formulaEditRef.current) {
      commitDraft(formulaEditRef.current)
      formulaEditRef.current = null
      setFormulaEdit(null)
    }
  }, [commitDraft])

  const handleUpdateFormat = useCallback(
    (patch: Partial<CellFormat>) => {
      flushActiveEdits()
      const coord = selectedCoordRef.current
      const ref = toCellRef(coord.row, coord.col)
      commitWorkbookUpdate((prev) => setCellFormat(prev, ref, patch))
    },
    [commitWorkbookUpdate, flushActiveEdits],
  )

  const handleToggleFormatPainter = useCallback(() => {
    flushActiveEdits()
    if (formatPainterRef.current) {
      clearFormatPainter()
      focusGrid()
      return
    }
    const sheet = getActiveSheet(historyRef.current.present)
    const coord = selectedCoordRef.current
    const nextSource: FormatPainterSource = {
      sheetId: sheet.id,
      ref: toCellRef(coord.row, coord.col),
    }
    formatPainterRef.current = nextSource
    setFormatPainterSource(nextSource)
    focusGrid()
  }, [clearFormatPainter, flushActiveEdits, focusGrid])

  const handleSort = useCallback(
    (col: number, direction: SortDirection, hasHeader: boolean) => {
      flushActiveEdits()
      const nextWb = commitWorkbookUpdate((prev) =>
        sortRows(prev, [{ col, direction }], { hasHeader }),
      )
      clampSelectionToWorkbook(nextWb)
      focusGrid()
    },
    [clampSelectionToWorkbook, commitWorkbookUpdate, flushActiveEdits, focusGrid],
  )

  const handleApplyFilter = useCallback(
    (filter: ColumnFilter) => {
      flushActiveEdits()
      const nextWb = commitWorkbookUpdate((prev) =>
        setColumnFilter(prev, filter),
      )
      clampSelectionToWorkbook(nextWb)
      focusGrid()
    },
    [clampSelectionToWorkbook, commitWorkbookUpdate, flushActiveEdits, focusGrid],
  )

  const handleRemoveFilter = useCallback(
    (col: number) => {
      flushActiveEdits()
      const nextWb = commitWorkbookUpdate((prev) =>
        removeColumnFilter(prev, col),
      )
      clampSelectionToWorkbook(nextWb)
      focusGrid()
    },
    [clampSelectionToWorkbook, commitWorkbookUpdate, flushActiveEdits, focusGrid],
  )

  const handleClearFilters = useCallback(() => {
    flushActiveEdits()
    const nextWb = commitWorkbookUpdate((prev) => clearFilters(prev))
    clampSelectionToWorkbook(nextWb)
    focusGrid()
  }, [
    clampSelectionToWorkbook,
    commitWorkbookUpdate,
    flushActiveEdits,
    focusGrid,
  ])

  const handleSelectSheet = useCallback(
    (sheetId: string) => {
      flushActiveEdits()
      const nextWb = replaceActiveWorkbook((prev) =>
        setActiveSheet(prev, sheetId),
      )
      clampSelectionToWorkbook(nextWb)
      focusGrid()
    },
    [
      clampSelectionToWorkbook,
      flushActiveEdits,
      focusGrid,
      replaceActiveWorkbook,
    ],
  )

  const handleAddSheet = useCallback(() => {
    flushActiveEdits()
    const nextWb = commitWorkbookUpdate((prev) => addSheet(prev))
    clampSelectionToWorkbook(nextWb)
    focusGrid()
  }, [
    clampSelectionToWorkbook,
    commitWorkbookUpdate,
    flushActiveEdits,
    focusGrid,
  ])

  const handleRenameSheet = useCallback(
    (sheetId: string, name: string) => {
      commitWorkbookUpdate((prev) => renameSheet(prev, sheetId, name))
      focusGrid()
    },
    [commitWorkbookUpdate, focusGrid],
  )

  const handleDeleteSheet = useCallback(
    (sheetId: string) => {
      flushActiveEdits()
      const nextWb = commitWorkbookUpdate((prev) => deleteSheet(prev, sheetId))
      clampSelectionToWorkbook(nextWb)
      focusGrid()
    },
    [
      clampSelectionToWorkbook,
      commitWorkbookUpdate,
      flushActiveEdits,
      focusGrid,
    ],
  )

  const handleExportCsv = useCallback(() => {
    flushActiveEdits()
    const sheet = getActiveSheet(historyRef.current.present)
    const csvContent = sheetToCsv(sheet)
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' })
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    const baseName =
      sheet.name.trim().toLowerCase().replace(/\s+/g, '-') || 'sheet'
    link.href = url
    link.download = `${baseName}.csv`
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    URL.revokeObjectURL(url)
  }, [flushActiveEdits])

  const formulaBarValue =
    inlineEdit !== null &&
    inlineEdit.coord.row === selectedCoord.row &&
    inlineEdit.coord.col === selectedCoord.col
      ? inlineEdit.value
      : formulaEdit !== null &&
          formulaEdit.coord.row === selectedCoord.row &&
          formulaEdit.coord.col === selectedCoord.col
        ? formulaEdit.value
        : (selectedCell?.raw ?? '')

  const populatedCount = Object.values(activeSheet.cells).filter(
    (cell) => cell.raw !== '',
  ).length

  return (
    <div className="spreadsheet-app">
      <header className="app-toolbar">
        <div className="toolbar-brand">
          <span className="brand-mark" aria-hidden="true">
            VS
          </span>
          <div className="brand-text">
            <h1 className="app-title">Voice Sheets</h1>
            <span className="sheet-meta">
              {activeSheet.name} · {activeSheet.rowCount}×{activeSheet.colCount}
            </span>
          </div>
        </div>
        <div className="toolbar-actions">
          <div className="history-controls" role="group" aria-label="Undo and redo">
            <button
              type="button"
              className="toolbar-btn"
              onClick={handleUndo}
              disabled={!history.canUndo}
              title="Undo (Ctrl+Z / Cmd+Z)"
              aria-label="Undo"
            >
              Undo
            </button>
            <button
              type="button"
              className="toolbar-btn"
              onClick={handleRedo}
              disabled={!history.canRedo}
              title="Redo (Ctrl+Y / Ctrl+Shift+Z)"
              aria-label="Redo"
            >
              Redo
            </button>
          </div>
          <button
            type="button"
            className="export-csv-btn"
            onClick={handleExportCsv}
          >
            Export CSV
          </button>
        </div>
      </header>

      <FormattingToolbar
        format={selectedCell?.format}
        isFormatPainterActive={formatPainterSource !== null}
        onUpdateFormat={handleUpdateFormat}
        onToggleFormatPainter={handleToggleFormatPainter}
      />

      <SortFilterBar
        colCount={activeSheet.colCount}
        selectedCol={selectedCoord.col}
        activeFilters={activeSheet.filters ?? []}
        visibleRowCount={visibleRows.length}
        totalRowCount={activeSheet.rowCount}
        onSort={handleSort}
        onApplyFilter={handleApplyFilter}
        onRemoveFilter={handleRemoveFilter}
        onClearFilters={handleClearFilters}
      />

      <FormulaBar
        cellRef={selectedRef}
        value={formulaBarValue}
        inputRef={formulaInputRef}
        onFocus={handleFormulaFocus}
        onChange={handleFormulaChange}
        onCommit={handleFormulaCommit}
        onCancel={handleFormulaCancel}
        onBlur={handleFormulaBlur}
      />

      <SpreadsheetGrid
        sheet={activeSheet}
        selectedCoord={selectedCoord}
        editingCoord={inlineEdit ? inlineEdit.coord : null}
        editValue={inlineEdit ? inlineEdit.value : ''}
        isFormatPainterActive={formatPainterSource !== null}
        gridRef={gridRef}
        onSelect={handleSelectCell}
        onStartEdit={handleStartInlineEdit}
        onEditChange={handleInlineEditChange}
        onCommitEdit={handleCommitInlineEdit}
        onCancelEdit={handleCancelInlineEdit}
        onBlurEdit={handleBlurInlineEdit}
        onMoveSelection={moveSelection}
        onJumpSelection={handleJumpSelection}
        onClearSelected={handleClearSelected}
        onCancelFormatPainter={clearFormatPainter}
        onClearFilters={handleClearFilters}
      />

      <SheetTabBar
        sheets={workbook.sheets}
        activeSheetId={activeSheet.id}
        onSelectSheet={handleSelectSheet}
        onAddSheet={handleAddSheet}
        onRenameSheet={handleRenameSheet}
        onDeleteSheet={handleDeleteSheet}
        onFocusGrid={focusGrid}
      />

      <footer className="status-bar">
        <span className="status-hints">
          {formatPainterSource
            ? `Format Painter active (copied from ${formatPainterSource.ref}) — click a destination cell or press Esc`
            : 'Click or Arrow keys to navigate · Double-click or Enter to edit · Esc to cancel'}
        </span>
        <span className="status-summary">
          {selectedRef}
          {selectedCell && selectedCell.raw !== ''
            ? ` = ${formatCellValue(selectedCell)}`
            : ''}{' '}
          · {populatedCount} {populatedCount === 1 ? 'cell' : 'cells'} populated
        </span>
      </footer>
    </div>
  )
}

export default App
