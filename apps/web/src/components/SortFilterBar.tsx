import { useState } from 'react'
import type { KeyboardEvent } from 'react'
import {
  colToLabel,
  type ColumnFilter,
  type FilterOperator,
  type SortDirection,
} from '@voice-sheets/engine'

interface SortFilterBarProps {
  colCount: number
  selectedCol: number
  activeFilters: readonly ColumnFilter[]
  visibleRowCount: number
  totalRowCount: number
  onSort: (col: number, direction: SortDirection, hasHeader: boolean) => void
  onApplyFilter: (filter: ColumnFilter) => void
  onRemoveFilter: (col: number) => void
  onClearFilters: () => void
}

const OPERATOR_LABELS: Record<FilterOperator, string> = {
  eq: '=',
  neq: '≠',
  gt: '>',
  lt: '<',
  contains: 'contains',
}

export function SortFilterBar({
  colCount,
  selectedCol,
  activeFilters,
  visibleRowCount,
  totalRowCount,
  onSort,
  onApplyFilter,
  onRemoveFilter,
  onClearFilters,
}: SortFilterBarProps) {
  const [filterColOverride, setFilterColOverride] = useState<number | null>(
    null,
  )
  const [operator, setOperator] = useState<FilterOperator>('contains')
  const [filterValue, setFilterValue] = useState('')
  const [hasHeader, setHasHeader] = useState(false)

  const filterCol =
    filterColOverride !== null && filterColOverride < colCount
      ? filterColOverride
      : selectedCol
  const selectedColLabel = colToLabel(selectedCol)

  const handleApply = () => {
    onApplyFilter({
      col: filterCol,
      operator,
      value: filterValue,
    })
  }

  const handleFilterKeyDown = (e: KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') {
      e.preventDefault()
      handleApply()
    }
  }

  const isFiltered = activeFilters.length > 0

  return (
    <div
      className="sort-filter-bar"
      role="region"
      aria-label="Sort and filter controls"
    >
      <div className="sf-group" role="group" aria-label="Sort controls">
        <button
          type="button"
          className="sf-btn"
          aria-label={`Sort column ${selectedColLabel} ascending`}
          title={`Sort column ${selectedColLabel} ascending`}
          onClick={() => onSort(selectedCol, 'asc', hasHeader)}
        >
          Sort {selectedColLabel} ↑
        </button>
        <button
          type="button"
          className="sf-btn"
          aria-label={`Sort column ${selectedColLabel} descending`}
          title={`Sort column ${selectedColLabel} descending`}
          onClick={() => onSort(selectedCol, 'desc', hasHeader)}
        >
          Sort {selectedColLabel} ↓
        </button>
        <label className="sf-checkbox-label" title="Keep row 1 fixed as header">
          <input
            type="checkbox"
            checked={hasHeader}
            onChange={(e) => setHasHeader(e.target.checked)}
          />
          <span>Header row</span>
        </label>
      </div>

      <div className="fmt-divider" aria-hidden="true" />

      <div className="sf-group" role="group" aria-label="Filter controls">
        <select
          className="sf-select"
          aria-label="Filter column"
          value={filterCol}
          onChange={(e) => setFilterColOverride(Number(e.target.value))}
        >
          {Array.from({ length: colCount }, (_, c) => (
            <option key={c} value={c}>
              Col {colToLabel(c)}
            </option>
          ))}
        </select>

        <select
          className="sf-select"
          aria-label="Filter operator"
          value={operator}
          onChange={(e) => setOperator(e.target.value as FilterOperator)}
        >
          <option value="contains">Contains</option>
          <option value="eq">Equals (=)</option>
          <option value="neq">Not equals (≠)</option>
          <option value="gt">Greater than (&gt;)</option>
          <option value="lt">Less than (&lt;)</option>
        </select>

        <input
          type="text"
          className="sf-input"
          aria-label="Filter value"
          placeholder="Filter value..."
          value={filterValue}
          onChange={(e) => setFilterValue(e.target.value)}
          onKeyDown={handleFilterKeyDown}
          spellCheck={false}
        />

        <button
          type="button"
          className="sf-btn sf-apply-btn"
          onClick={handleApply}
        >
          Filter
        </button>

        <button
          type="button"
          className="sf-btn"
          disabled={!isFiltered}
          onClick={() => {
            setFilterValue('')
            setFilterColOverride(null)
            onClearFilters()
          }}
        >
          Clear Filters
        </button>
      </div>

      {isFiltered ? (
        <div className="sf-active-filters" aria-label="Active filters">
          {activeFilters.map((f) => (
            <span key={f.col} className="sf-chip">
              <span>
                {colToLabel(f.col)} {OPERATOR_LABELS[f.operator]} &quot;{f.value}&quot;
              </span>
              <button
                type="button"
                className="sf-chip-remove"
                aria-label={`Remove filter on column ${colToLabel(f.col)}`}
                onClick={() => onRemoveFilter(f.col)}
              >
                ×
              </button>
            </span>
          ))}
          <span className="sf-row-count">
            {visibleRowCount}/{totalRowCount} rows
          </span>
        </div>
      ) : null}
    </div>
  )
}
