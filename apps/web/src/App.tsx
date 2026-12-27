import { useCallback, useEffect, useRef, useState } from 'react'
import {
  addSheet,
  createInitialWorkbook,
  deleteSheet,
  formatCellValue,
  getActiveSheet,
  getCell,
  renameSheet,
  setActiveSheet,
  setCellRaw,
  sheetToCsv,
  toCellRef,
  WorkbookHistory,
  type CellCoord,
  type WorkbookState,
} from '@voice-sheets/engine'
import { FormulaBar } from './components/FormulaBar'
import { SheetTabBar } from './components/SheetTabBar'
import { SpreadsheetGrid } from './components/SpreadsheetGrid'
import './App.css'

interface EditDraft {
  coord: CellCoord
  value: string
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value))
}

function isEditableTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) {
    return false
  }
  const tag = target.tagName
  return tag === 'INPUT' || tag === 'TEXTAREA' || target.isContentEditable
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

  const historyRef = useRef<WorkbookHistory>(history)
  const selectedCoordRef = useRef<CellCoord>(selectedCoord)
  const inlineEditRef = useRef<EditDraft | null>(null)
  const formulaEditRef = useRef<EditDraft | null>(null)

  const gridRef = useRef<HTMLDivElement>(null)
  const formulaInputRef = useRef<HTMLInputElement>(null)

  const workbook = history.present
  const activeSheet = getActiveSheet(workbook)
  const selectedRef = toCellRef(selectedCoord.row, selectedCoord.col)
  const selectedCell = getCell(activeSheet, selectedRef)

  const focusGrid = useCallback(() => {
    gridRef.current?.focus({ preventScroll: true })
  }, [])

  const updateSelectedCoord = useCallback((nextCoord: CellCoord) => {
    selectedCoordRef.current = nextCoord
    setSelectedCoord(nextCoord)
  }, [])

  const clampSelectionToWorkbook = useCallback(
    (wb: WorkbookState) => {
      const sheet = getActiveSheet(wb)
      const current = selectedCoordRef.current
      const clampedRow = clamp(current.row, 0, sheet.rowCount - 1)
      const clampedCol = clamp(current.col, 0, sheet.colCount - 1)
      if (clampedRow !== current.row || clampedCol !== current.col) {
        updateSelectedCoord({ row: clampedRow, col: clampedCol })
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
    const nextHistory = historyRef.current.undo()
    if (nextHistory !== historyRef.current) {
      historyRef.current = nextHistory
      setHistory(nextHistory)
      clampSelectionToWorkbook(nextHistory.present)
    }
    focusGrid()
  }, [clampSelectionToWorkbook, focusGrid])

  const handleRedo = useCallback(() => {
    const nextHistory = historyRef.current.redo()
    if (nextHistory !== historyRef.current) {
      historyRef.current = nextHistory
      setHistory(nextHistory)
      clampSelectionToWorkbook(nextHistory.present)
    }
    focusGrid()
  }, [clampSelectionToWorkbook, focusGrid])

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
      const current = selectedCoordRef.current
      let nextRow = current.row + deltaRow
      let nextCol = current.col + deltaCol

      if (wrap) {
        if (nextCol >= sheet.colCount) {
          if (current.row < sheet.rowCount - 1) {
            nextRow = current.row + 1
            nextCol = 0
          } else {
            nextCol = sheet.colCount - 1
          }
        } else if (nextCol < 0) {
          if (current.row > 0) {
            nextRow = current.row - 1
            nextCol = sheet.colCount - 1
          } else {
            nextCol = 0
          }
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
      updateSelectedCoord({ row, col })
      focusGrid()
    },
    [flushActiveEdits, focusGrid, updateSelectedCoord],
  )

  const handleJumpSelection = useCallback(
    (row: number, col: number) => {
      const sheet = getActiveSheet(historyRef.current.present)
      updateSelectedCoord({
        row: clamp(row, 0, sheet.rowCount - 1),
        col: clamp(col, 0, sheet.colCount - 1),
      })
    },
    [updateSelectedCoord],
  )

  const handleStartInlineEdit = useCallback(
    (row: number, col: number, initialValue?: string) => {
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
    [commitDraft, updateSelectedCoord],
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

  const populatedCount = Object.keys(activeSheet.cells).length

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
          Click or Arrow keys to navigate · Double-click or Enter to edit · Esc to cancel
        </span>
        <span className="status-summary">
          {selectedRef}
          {selectedCell ? ` = ${formatCellValue(selectedCell)}` : ''} ·{' '}
          {populatedCount} {populatedCount === 1 ? 'cell' : 'cells'} populated
        </span>
      </footer>
    </div>
  )
}

export default App
