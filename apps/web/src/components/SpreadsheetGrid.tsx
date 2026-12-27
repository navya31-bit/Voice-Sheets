import { memo, useEffect, useMemo, useRef } from 'react'
import type { CSSProperties, KeyboardEvent, RefObject } from 'react'
import {
  colToLabel,
  formatCellValue,
  getVisibleRows,
  toCellRef,
  type CellCoord,
  type CellData,
  type CellFormat,
  type SheetData,
} from '@voice-sheets/engine'

function buildBorderBoxShadow(
  borders: CellFormat['borders'],
): string | undefined {
  if (!borders) {
    return undefined
  }
  if (borders === true) {
    return 'inset 0 0 0 1px #334155'
  }
  const shadows: string[] = []
  if (borders.top) shadows.push('inset 0 1px 0 0 #334155')
  if (borders.right) shadows.push('inset -1px 0 0 0 #334155')
  if (borders.bottom) shadows.push('inset 0 -1px 0 0 #334155')
  if (borders.left) shadows.push('inset 1px 0 0 0 #334155')
  return shadows.length > 0 ? shadows.join(', ') : undefined
}

function buildCellStyle(
  format: CellFormat | undefined,
  isError: boolean,
): CSSProperties | undefined {
  if (!format) {
    return undefined
  }
  const style: CSSProperties = {}
  if (format.fillColor) {
    style.backgroundColor = format.fillColor
  }
  if (!isError && format.textColor) {
    style.color = format.textColor
  }
  if (format.bold) {
    style.fontWeight = 700
  }
  if (format.italic) {
    style.fontStyle = 'italic'
  }
  if (format.align) {
    style.textAlign = format.align
  }
  const borderShadow = buildBorderBoxShadow(format.borders)
  if (borderShadow) {
    style.boxShadow = borderShadow
  }
  return Object.keys(style).length > 0 ? style : undefined
}

interface GridCellProps {
  row: number
  col: number
  cellRef: string
  cell: CellData | undefined
  isSelected: boolean
  isEditing: boolean
  editValue: string
  onSelect: (row: number, col: number) => void
  onStartEdit: (row: number, col: number) => void
  onEditChange: (value: string) => void
  onCommitEdit: (moveRow: number, moveCol: number) => void
  onCancelEdit: () => void
  onBlurEdit: () => void
}

const GridCell = memo(function GridCell({
  row,
  col,
  cellRef,
  cell,
  isSelected,
  isEditing,
  editValue,
  onSelect,
  onStartEdit,
  onEditChange,
  onCommitEdit,
  onCancelEdit,
  onBlurEdit,
}: GridCellProps) {
  const inputRef = useRef<HTMLInputElement>(null)
  const cellElRef = useRef<HTMLTableCellElement>(null)

  useEffect(() => {
    if (isEditing && inputRef.current) {
      inputRef.current.focus()
      const len = inputRef.current.value.length
      inputRef.current.setSelectionRange(len, len)
    }
  }, [isEditing])

  useEffect(() => {
    if (isSelected && !isEditing && cellElRef.current) {
      cellElRef.current.scrollIntoView({
        block: 'nearest',
        inline: 'nearest',
      })
    }
  }, [isSelected, isEditing])

  const displayValue = formatCellValue(cell)
  const isError = Boolean(cell?.error)
  const isNumeric = !isError && typeof cell?.value === 'number'
  const cellStyle = buildCellStyle(cell?.format, isError)
  const hasCustomAlign = Boolean(cell?.format?.align)

  const handleInputKeyDown = (e: KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') {
      e.preventDefault()
      e.stopPropagation()
      onCommitEdit(1, 0)
    } else if (e.key === 'Tab') {
      e.preventDefault()
      e.stopPropagation()
      onCommitEdit(0, e.shiftKey ? -1 : 1)
    } else if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      onCancelEdit()
    } else if (
      e.key === 'ArrowUp' ||
      e.key === 'ArrowDown' ||
      e.key === 'ArrowLeft' ||
      e.key === 'ArrowRight'
    ) {
      e.stopPropagation()
    }
  }

  return (
    <td
      ref={cellElRef}
      role="gridcell"
      aria-selected={isSelected}
      data-cell-ref={cellRef}
      style={cellStyle}
      className={[
        'grid-cell',
        isSelected ? 'is-selected' : '',
        isEditing ? 'is-editing' : '',
        isError ? 'is-error' : '',
        isNumeric && !hasCustomAlign ? 'is-numeric' : '',
      ]
        .filter(Boolean)
        .join(' ')}
      title={cell?.error ?? (cell?.raw && cell.raw !== displayValue ? cell.raw : undefined)}
      onMouseDown={(e) => {
        if (!isEditing) {
          e.preventDefault()
          onSelect(row, col)
        }
      }}
      onDoubleClick={() => onStartEdit(row, col)}
    >
      {isEditing ? (
        <input
          ref={inputRef}
          type="text"
          className="cell-inline-input"
          aria-label={`Edit cell ${cellRef}`}
          value={editValue}
          onChange={(e) => onEditChange(e.target.value)}
          onKeyDown={handleInputKeyDown}
          onBlur={onBlurEdit}
          spellCheck={false}
        />
      ) : (
        <span className="cell-value">{displayValue}</span>
      )}
    </td>
  )
})

interface SpreadsheetGridProps {
  sheet: SheetData
  selectedCoord: CellCoord
  editingCoord: CellCoord | null
  editValue: string
  isFormatPainterActive?: boolean
  gridRef: RefObject<HTMLDivElement | null>
  onSelect: (row: number, col: number) => void
  onStartEdit: (row: number, col: number, initialValue?: string) => void
  onEditChange: (value: string) => void
  onCommitEdit: (moveRow: number, moveCol: number) => void
  onCancelEdit: () => void
  onBlurEdit: () => void
  onMoveSelection: (deltaRow: number, deltaCol: number, wrap?: boolean) => void
  onJumpSelection: (row: number, col: number) => void
  onClearSelected: () => void
  onCancelFormatPainter?: () => void
  onClearFilters?: () => void
}

export function SpreadsheetGrid({
  sheet,
  selectedCoord,
  editingCoord,
  editValue,
  isFormatPainterActive = false,
  gridRef,
  onSelect,
  onStartEdit,
  onEditChange,
  onCommitEdit,
  onCancelEdit,
  onBlurEdit,
  onMoveSelection,
  onJumpSelection,
  onClearSelected,
  onCancelFormatPainter,
  onClearFilters,
}: SpreadsheetGridProps) {
  const cols = useMemo(
    () => Array.from({ length: sheet.colCount }, (_, c) => c),
    [sheet.colCount],
  )
  const visibleRows = useMemo(() => getVisibleRows(sheet), [sheet])

  const handleGridKeyDown = (e: KeyboardEvent<HTMLDivElement>) => {
    if (editingCoord !== null) {
      return
    }

    switch (e.key) {
      case 'Escape':
        if (isFormatPainterActive && onCancelFormatPainter) {
          e.preventDefault()
          onCancelFormatPainter()
        }
        break
      case 'ArrowUp':
        e.preventDefault()
        onMoveSelection(-1, 0)
        break
      case 'ArrowDown':
        e.preventDefault()
        onMoveSelection(1, 0)
        break
      case 'ArrowLeft':
        e.preventDefault()
        onMoveSelection(0, -1)
        break
      case 'ArrowRight':
        e.preventDefault()
        onMoveSelection(0, 1)
        break
      case 'Tab':
        e.preventDefault()
        onMoveSelection(0, e.shiftKey ? -1 : 1, true)
        break
      case 'Home':
        e.preventDefault()
        onJumpSelection(e.ctrlKey || e.metaKey ? 0 : selectedCoord.row, 0)
        break
      case 'End':
        e.preventDefault()
        onJumpSelection(
          e.ctrlKey || e.metaKey ? sheet.rowCount - 1 : selectedCoord.row,
          sheet.colCount - 1,
        )
        break
      case 'Enter':
      case 'F2':
        e.preventDefault()
        onStartEdit(selectedCoord.row, selectedCoord.col)
        break
      case 'Backspace':
      case 'Delete':
        e.preventDefault()
        onClearSelected()
        break
      default:
        if (
          e.key.length === 1 &&
          !e.ctrlKey &&
          !e.metaKey &&
          !e.altKey
        ) {
          e.preventDefault()
          onStartEdit(selectedCoord.row, selectedCoord.col, e.key)
        }
        break
    }
  }

  return (
    <div
      ref={gridRef}
      className={`grid-scroll-container ${isFormatPainterActive ? 'is-format-painter' : ''}`}
      tabIndex={0}
      role="grid"
      aria-label={`${sheet.name} spreadsheet grid`}
      aria-rowcount={sheet.rowCount}
      aria-colcount={sheet.colCount}
      onKeyDown={handleGridKeyDown}
    >
      <table className="sheet-table">
        <colgroup>
          <col className="row-header-col" />
          {cols.map((col) => (
            <col key={col} className="data-col" />
          ))}
        </colgroup>
        <thead>
          <tr>
            <th className="corner-header" scope="col" aria-label="Row and column corner" />
            {cols.map((col) => (
              <th
                key={col}
                scope="col"
                className={`col-header ${selectedCoord.col === col ? 'is-active-header' : ''}`}
              >
                {colToLabel(col)}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {visibleRows.length === 0 ? (
            <tr className="empty-filter-row">
              <td colSpan={sheet.colCount + 1} className="empty-filter-cell">
                <span>No rows match the active filters.</span>
                {onClearFilters ? (
                  <button
                    type="button"
                    className="sf-btn"
                    onClick={onClearFilters}
                  >
                    Clear Filters
                  </button>
                ) : null}
              </td>
            </tr>
          ) : (
            visibleRows.map((row, visibleIndex) => {
              const hasHiddenGap =
                visibleIndex > 0 && visibleRows[visibleIndex - 1] !== row - 1
              return (
                <tr
                  key={row}
                  aria-rowindex={row + 1}
                  className={hasHiddenGap ? 'has-hidden-gap' : undefined}
                >
                  <th
                    scope="row"
                    className={`row-header ${selectedCoord.row === row ? 'is-active-header' : ''}`}
                    title={`Row ${row + 1}`}
                  >
                    {row + 1}
                  </th>
                  {cols.map((col) => {
                    const cellRef = toCellRef(row, col)
                    const isSelected =
                      selectedCoord.row === row && selectedCoord.col === col
                    const isEditing =
                      editingCoord !== null &&
                      editingCoord.row === row &&
                      editingCoord.col === col

                    return (
                      <GridCell
                        key={cellRef}
                        row={row}
                        col={col}
                        cellRef={cellRef}
                        cell={sheet.cells[cellRef]}
                        isSelected={isSelected}
                        isEditing={isEditing}
                        editValue={isEditing ? editValue : ''}
                        onSelect={onSelect}
                        onStartEdit={onStartEdit}
                        onEditChange={onEditChange}
                        onCommitEdit={onCommitEdit}
                        onCancelEdit={onCancelEdit}
                        onBlurEdit={onBlurEdit}
                      />
                    )
                  })}
                </tr>
              )
            })
          )}
        </tbody>
      </table>
    </div>
  )
}
