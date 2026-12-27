import { useEffect, useRef, useState } from 'react'
import type { KeyboardEvent } from 'react'
import type { SheetData } from '@voice-sheets/engine'

interface SheetTabBarProps {
  sheets: readonly SheetData[]
  activeSheetId: string
  onSelectSheet: (sheetId: string) => void
  onAddSheet: () => void
  onRenameSheet: (sheetId: string, name: string) => void
  onDeleteSheet: (sheetId: string) => void
  onFocusGrid: () => void
}

export function SheetTabBar({
  sheets,
  activeSheetId,
  onSelectSheet,
  onAddSheet,
  onRenameSheet,
  onDeleteSheet,
  onFocusGrid,
}: SheetTabBarProps) {
  const [editingSheetId, setEditingSheetId] = useState<string | null>(null)
  const [renameValue, setRenameValue] = useState('')
  const renameInputRef = useRef<HTMLInputElement>(null)
  const skipBlurCommitRef = useRef(false)

  useEffect(() => {
    if (editingSheetId && renameInputRef.current) {
      renameInputRef.current.focus()
      renameInputRef.current.select()
    }
  }, [editingSheetId])

  const startRename = (sheet: SheetData) => {
    skipBlurCommitRef.current = false
    setEditingSheetId(sheet.id)
    setRenameValue(sheet.name)
  }

  const commitRename = (sheetId: string) => {
    if (skipBlurCommitRef.current) {
      skipBlurCommitRef.current = false
      return
    }
    const trimmed = renameValue.trim()
    setEditingSheetId(null)
    if (trimmed.length > 0) {
      onRenameSheet(sheetId, trimmed)
    }
  }

  const cancelRename = () => {
    skipBlurCommitRef.current = true
    setEditingSheetId(null)
    onFocusGrid()
  }

  const handleRenameKeyDown = (
    e: KeyboardEvent<HTMLInputElement>,
    sheetId: string,
  ) => {
    if (e.key === 'Enter') {
      e.preventDefault()
      skipBlurCommitRef.current = true
      const trimmed = renameValue.trim()
      setEditingSheetId(null)
      if (trimmed.length > 0) {
        onRenameSheet(sheetId, trimmed)
      }
      onFocusGrid()
    } else if (e.key === 'Escape') {
      e.preventDefault()
      cancelRename()
    }
  }

  const canDelete = sheets.length > 1

  return (
    <div className="sheet-tabs-bar" role="tablist" aria-label="Sheets">
      <div className="sheet-tabs-list">
        {sheets.map((sheet) => {
          const isActive = sheet.id === activeSheetId
          const isEditing = editingSheetId === sheet.id

          return (
            <div
              key={sheet.id}
              className={`sheet-tab ${isActive ? 'is-active' : ''}`}
              role="tab"
              aria-selected={isActive}
              onDoubleClick={() => startRename(sheet)}
            >
              {isEditing ? (
                <input
                  ref={renameInputRef}
                  type="text"
                  className="sheet-tab-rename-input"
                  aria-label={`Rename ${sheet.name}`}
                  value={renameValue}
                  onChange={(e) => setRenameValue(e.target.value)}
                  onKeyDown={(e) => handleRenameKeyDown(e, sheet.id)}
                  onBlur={() => commitRename(sheet.id)}
                  spellCheck={false}
                />
              ) : (
                <>
                  <button
                    type="button"
                    className="sheet-tab-btn"
                    onClick={() => onSelectSheet(sheet.id)}
                    title={`${sheet.name} (double-click to rename)`}
                  >
                    {sheet.name}
                  </button>
                  {canDelete ? (
                    <button
                      type="button"
                      className="sheet-tab-delete"
                      aria-label={`Delete ${sheet.name}`}
                      title={`Delete ${sheet.name}`}
                      onMouseDown={(e) => e.stopPropagation()}
                      onDoubleClick={(e) => e.stopPropagation()}
                      onClick={(e) => {
                        e.stopPropagation()
                        onDeleteSheet(sheet.id)
                      }}
                    >
                      ×
                    </button>
                  ) : null}
                </>
              )}
            </div>
          )
        })}
      </div>

      <button
        type="button"
        className="sheet-add-btn"
        aria-label="Add sheet"
        title="Add sheet"
        onClick={onAddSheet}
      >
        +
      </button>
    </div>
  )
}
