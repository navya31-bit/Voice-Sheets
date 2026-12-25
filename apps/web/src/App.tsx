import { useCallback, useRef, useState } from 'react'
import {
  createInitialWorkbook,
  formatCellValue,
  getActiveSheet,
  getCell,
  setCellRaw,
  sheetToCsv,
  toCellRef,
  type CellCoord,
  type WorkbookState,
} from '@voice-sheets/engine'
import { FormulaBar } from './components/FormulaBar'
import { SpreadsheetGrid } from './components/SpreadsheetGrid'
import './App.css'

interface EditDraft {
  coord: CellCoord
  value: string
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value))
}

function App() {
  const [workbook, setWorkbook] = useState<WorkbookState>(() =>
    createInitialWorkbook(),
  )
  const [selectedCoord, setSelectedCoord] = useState<CellCoord>({
    row: 0,
    col: 0,
  })
  const [inlineEdit, setInlineEdit] = useState<EditDraft | null>(null)
  const [formulaEdit, setFormulaEdit] = useState<EditDraft | null>(null)

  const workbookRef = useRef<WorkbookState>(workbook)
  const selectedCoordRef = useRef<CellCoord>(selectedCoord)
  const inlineEditRef = useRef<EditDraft | null>(null)
  const formulaEditRef = useRef<EditDraft | null>(null)

  const gridRef = useRef<HTMLDivElement>(null)
  const formulaInputRef = useRef<HTMLInputElement>(null)

  const activeSheet = getActiveSheet(workbook)
  const selectedRef = toCellRef(selectedCoord.row, selectedCoord.col)
  const selectedCell = getCell(activeSheet, selectedRef)

  const focusGrid = useCallback(() => {
    gridRef.current?.focus({ preventScroll: true })
  }, [])

  const applyWorkbookUpdate = useCallback(
    (updater: (prev: WorkbookState) => WorkbookState) => {
      const next = updater(workbookRef.current)
      workbookRef.current = next
      setWorkbook(next)
      return next
    },
    [],
  )

  const commitDraft = useCallback(
    (draft: EditDraft) => {
      const ref = toCellRef(draft.coord.row, draft.coord.col)
      applyWorkbookUpdate((prev) => setCellRaw(prev, ref, draft.value))
    },
    [applyWorkbookUpdate],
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

  const updateSelectedCoord = useCallback((nextCoord: CellCoord) => {
    selectedCoordRef.current = nextCoord
    setSelectedCoord(nextCoord)
  }, [])

  const moveSelection = useCallback(
    (deltaRow: number, deltaCol: number, wrap = false) => {
      const sheet = getActiveSheet(workbookRef.current)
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
      const sheet = getActiveSheet(workbookRef.current)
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

      const sheet = getActiveSheet(workbookRef.current)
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
    applyWorkbookUpdate((prev) => setCellRaw(prev, ref, ''))
  }, [applyWorkbookUpdate])

  const handleFormulaFocus = useCallback(() => {
    if (inlineEditRef.current) {
      commitDraft(inlineEditRef.current)
      inlineEditRef.current = null
      setInlineEdit(null)
    }
    const coord = selectedCoordRef.current
    const sheet = getActiveSheet(workbookRef.current)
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

  const handleExportCsv = useCallback(() => {
    let latestWorkbook = workbookRef.current
    if (inlineEditRef.current) {
      const draft = inlineEditRef.current
      inlineEditRef.current = null
      setInlineEdit(null)
      latestWorkbook = applyWorkbookUpdate((prev) =>
        setCellRaw(prev, toCellRef(draft.coord.row, draft.coord.col), draft.value),
      )
    }
    if (formulaEditRef.current) {
      const draft = formulaEditRef.current
      formulaEditRef.current = null
      setFormulaEdit(null)
      latestWorkbook = applyWorkbookUpdate((prev) =>
        setCellRaw(prev, toCellRef(draft.coord.row, draft.coord.col), draft.value),
      )
    }

    const sheet = getActiveSheet(latestWorkbook)
    const csvContent = sheetToCsv(sheet)
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' })
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    const baseName = sheet.name.trim().toLowerCase().replace(/\s+/g, '-') || 'sheet'
    link.href = url
    link.download = `${baseName}.csv`
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    URL.revokeObjectURL(url)
  }, [applyWorkbookUpdate])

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
