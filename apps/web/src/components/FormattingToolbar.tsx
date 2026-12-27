import type {
  CellAlign,
  CellFormat,
  NumberFormatType,
} from '@voice-sheets/engine'

interface FormattingToolbarProps {
  format: CellFormat | undefined
  isFormatPainterActive: boolean
  onUpdateFormat: (patch: Partial<CellFormat>) => void
  onToggleFormatPainter: () => void
}

const ALIGN_OPTIONS: ReadonlyArray<{ value: CellAlign; label: string; short: string }> = [
  { value: 'left', label: 'Align left', short: 'L' },
  { value: 'center', label: 'Align center', short: 'C' },
  { value: 'right', label: 'Align right', short: 'R' },
]

export function FormattingToolbar({
  format,
  isFormatPainterActive,
  onUpdateFormat,
  onToggleFormatPainter,
}: FormattingToolbarProps) {
  const numberFormat: NumberFormatType = format?.numberFormat ?? 'general'
  const isBold = Boolean(format?.bold)
  const isItalic = Boolean(format?.italic)
  const hasBorders = Boolean(
    format?.borders === true ||
      (typeof format?.borders === 'object' &&
        (format.borders.top ||
          format.borders.right ||
          format.borders.bottom ||
          format.borders.left)),
  )

  return (
    <div
      className="formatting-toolbar"
      role="toolbar"
      aria-label="Cell formatting"
    >
      <label className="fmt-select-wrap">
        <span className="sr-only">Number format</span>
        <select
          className="fmt-select"
          aria-label="Number format"
          value={numberFormat}
          onChange={(e) =>
            onUpdateFormat({
              numberFormat: e.target.value as NumberFormatType,
            })
          }
        >
          <option value="general">General</option>
          <option value="number">Number (1,234.00)</option>
          <option value="currency">Currency ($1,234.00)</option>
          <option value="percentage">Percent (25%)</option>
          <option value="date">Date (Dec 27, 2026)</option>
        </select>
      </label>

      <div className="fmt-divider" aria-hidden="true" />

      <div className="fmt-group" role="group" aria-label="Text style">
        <button
          type="button"
          className={`fmt-btn fmt-bold ${isBold ? 'is-active' : ''}`}
          aria-label="Bold"
          aria-pressed={isBold}
          title="Bold"
          onClick={() => onUpdateFormat({ bold: !isBold })}
        >
          B
        </button>
        <button
          type="button"
          className={`fmt-btn fmt-italic ${isItalic ? 'is-active' : ''}`}
          aria-label="Italic"
          aria-pressed={isItalic}
          title="Italic"
          onClick={() => onUpdateFormat({ italic: !isItalic })}
        >
          I
        </button>
      </div>

      <div className="fmt-divider" aria-hidden="true" />

      <div className="fmt-group" role="group" aria-label="Horizontal alignment">
        {ALIGN_OPTIONS.map((opt) => {
          const isActive = format?.align === opt.value
          return (
            <button
              key={opt.value}
              type="button"
              className={`fmt-btn ${isActive ? 'is-active' : ''}`}
              aria-label={opt.label}
              aria-pressed={isActive}
              title={opt.label}
              onClick={() =>
                onUpdateFormat({
                  align: isActive ? undefined : opt.value,
                })
              }
            >
              {opt.short}
            </button>
          )
        })}
      </div>

      <div className="fmt-divider" aria-hidden="true" />

      <div className="fmt-group" role="group" aria-label="Colors and borders">
        <div className="fmt-color-control">
          <label className="fmt-color-label" title="Fill color">
            <span className="fmt-color-caption">Fill</span>
            <input
              type="color"
              className="fmt-color-input"
              aria-label="Fill color"
              value={format?.fillColor ?? '#ffffff'}
              onChange={(e) => onUpdateFormat({ fillColor: e.target.value })}
            />
          </label>
          {format?.fillColor ? (
            <button
              type="button"
              className="fmt-color-clear"
              aria-label="Clear fill color"
              title="Reset fill color"
              onClick={() => onUpdateFormat({ fillColor: undefined })}
            >
              ×
            </button>
          ) : null}
        </div>

        <div className="fmt-color-control">
          <label className="fmt-color-label" title="Text color">
            <span className="fmt-color-caption">Text</span>
            <input
              type="color"
              className="fmt-color-input"
              aria-label="Text color"
              value={format?.textColor ?? '#0f172a'}
              onChange={(e) => onUpdateFormat({ textColor: e.target.value })}
            />
          </label>
          {format?.textColor ? (
            <button
              type="button"
              className="fmt-color-clear"
              aria-label="Clear text color"
              title="Reset text color"
              onClick={() => onUpdateFormat({ textColor: undefined })}
            >
              ×
            </button>
          ) : null}
        </div>

        <button
          type="button"
          className={`fmt-btn fmt-border-btn ${hasBorders ? 'is-active' : ''}`}
          aria-label="Cell borders"
          aria-pressed={hasBorders}
          title="Toggle cell borders"
          onClick={() => onUpdateFormat({ borders: !hasBorders })}
        >
          Borders
        </button>
      </div>

      <div className="fmt-divider" aria-hidden="true" />

      <button
        type="button"
        className={`fmt-btn fmt-painter-btn ${isFormatPainterActive ? 'is-active' : ''}`}
        aria-label="Copy format (Format painter)"
        aria-pressed={isFormatPainterActive}
        title="Copy format (click a destination cell to apply)"
        onClick={onToggleFormatPainter}
      >
        Format Painter
      </button>
    </div>
  )
}
