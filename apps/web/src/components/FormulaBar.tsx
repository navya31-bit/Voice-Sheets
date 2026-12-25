import type { KeyboardEvent, RefObject } from 'react'

interface FormulaBarProps {
  cellRef: string
  value: string
  inputRef: RefObject<HTMLInputElement | null>
  onFocus: () => void
  onChange: (value: string) => void
  onCommit: (moveRow: number, moveCol: number) => void
  onCancel: () => void
  onBlur: () => void
}

export function FormulaBar({
  cellRef,
  value,
  inputRef,
  onFocus,
  onChange,
  onCommit,
  onCancel,
  onBlur,
}: FormulaBarProps) {
  const handleKeyDown = (e: KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') {
      e.preventDefault()
      onCommit(1, 0)
    } else if (e.key === 'Tab') {
      e.preventDefault()
      onCommit(0, e.shiftKey ? -1 : 1)
    } else if (e.key === 'Escape') {
      e.preventDefault()
      onCancel()
    }
  }

  return (
    <div className="formula-bar" role="region" aria-label="Formula bar">
      <div
        className="formula-cell-ref"
        aria-label="Selected cell reference"
        title={`Selected cell ${cellRef}`}
      >
        {cellRef}
      </div>
      <div className="formula-fx" aria-hidden="true">
        fx
      </div>
      <input
        ref={inputRef}
        type="text"
        className="formula-input"
        aria-label="Formula or cell raw input"
        placeholder="Enter value or formula (e.g. =SUM(A1:A5))"
        value={value}
        onFocus={onFocus}
        onChange={(e) => onChange(e.target.value)}
        onKeyDown={handleKeyDown}
        onBlur={onBlur}
        spellCheck={false}
      />
    </div>
  )
}
