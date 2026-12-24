import { useMemo, useState } from 'react'
import { API } from '../api'

type ExcelSource = {
  id: string
  name: string
  sheets: Record<string, unknown[][]>
}

type ValidationIssue = {
  severity: 'error' | 'warning'
  code: string
  message: string
  sheet: string
  cell: string
}

type ValidationResult = {
  valid: boolean
  values: Record<string, string>
  issues: ValidationIssue[]
}

type MappingField = 'indicator' | 'period' | 'actual' | 'plan' | 'prior' | 'unit'

const mappingLabels: Record<MappingField, string> = {
  indicator: 'Chỉ tiêu',
  period: 'Kỳ',
  actual: 'Thực tế',
  plan: 'Kế hoạch',
  prior: 'Cùng kỳ',
  unit: 'Đơn vị',
}

export function ExcelWizard({
  source,
  onClose,
  onConfirm,
}: {
  source: ExcelSource
  onClose: () => void
  onConfirm: (message: string) => void
}) {
  const sheetNames = Object.keys(source.sheets)
  const [sheet, setSheet] = useState(sheetNames[0] || '')
  const [mappings, setMappings] = useState<Record<MappingField, { row: number; column: number }>>({
    indicator: { row: 2, column: 1 },
    period: { row: 2, column: 2 },
    actual: { row: 2, column: 3 },
    plan: { row: 2, column: 4 },
    prior: { row: 2, column: 5 },
    unit: { row: 2, column: 6 },
  })
  const [validation, setValidation] = useState<ValidationResult | null>(null)
  const [error, setError] = useState('')
  const [busy, setBusy] = useState(false)

  const preview = useMemo(() => source.sheets[sheet]?.slice(0, 12) || [], [source.sheets, sheet])

  const validate = async () => {
    setBusy(true)
    setError('')
    try {
      const response = await fetch(`${API}/api/excel/${source.id}/validate`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          mappings: Object.entries(mappings).map(([field, mapping]) => ({
            field,
            sheet,
            row: mapping.row,
            column: mapping.column,
          })),
        }),
      })
      if (!response.ok) throw new Error(await response.text())
      setValidation(await response.json())
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught))
    } finally {
      setBusy(false)
    }
  }

  const confirm = () => {
    if (!validation?.valid) return
    onConfirm(`${source.name}: ${Object.entries(validation.values).map(([field, value]) => `${field}=${value}`).join(', ')}`)
  }

  return (
    <div className="modal-backdrop" role="presentation">
      <section className="excel-wizard" role="dialog" aria-modal="true" aria-labelledby="excel-wizard-title">
        <header>
          <div>
            <span className="panel-kicker">Nhập Excel</span>
            <h2 id="excel-wizard-title">{source.name}</h2>
          </div>
          <button type="button" onClick={onClose} aria-label="Đóng" title="Đóng">×</button>
        </header>
        <div className="excel-wizard-body">
          <label>
            Sheet
            <select value={sheet} onChange={(event) => { setSheet(event.target.value); setValidation(null) }}>
              {sheetNames.map((name) => <option key={name} value={name}>{name}</option>)}
            </select>
          </label>
          <div className="excel-preview" aria-label="Xem trước dữ liệu">
            <table>
              <tbody>
                {preview.map((row, rowIndex) => (
                  <tr key={rowIndex}>
                    {row.map((value, columnIndex) => <td key={columnIndex}>{String(value ?? '')}</td>)}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="excel-mappings">
            {(Object.keys(mappingLabels) as MappingField[]).map((field) => (
              <div className="mapping-row" key={field}>
                <strong>{mappingLabels[field]}</strong>
                <label>Hàng<input type="number" min="1" value={mappings[field].row} onChange={(event) => setMappings({ ...mappings, [field]: { ...mappings[field], row: Number(event.target.value) } })} /></label>
                <label>Cột<input type="number" min="1" value={mappings[field].column} onChange={(event) => setMappings({ ...mappings, [field]: { ...mappings[field], column: Number(event.target.value) } })} /></label>
              </div>
            ))}
          </div>
          {validation && (
            <div className={validation.valid ? 'validation-result valid' : 'validation-result invalid'}>
              <strong>{validation.valid ? 'Dữ liệu hợp lệ' : 'Còn lỗi nghiêm trọng'}</strong>
              {validation.issues.map((issue, index) => (
                <p key={`${issue.code}-${index}`}>{issue.sheet}!{issue.cell}: {issue.message}</p>
              ))}
            </div>
          )}
          {error && <p className="wizard-error">{error}</p>}
        </div>
        <footer>
          <button type="button" onClick={onClose} title="Đóng trình hướng dẫn">Quay lại</button>
          <button type="button" onClick={() => void validate()} disabled={busy} title="Kiểm tra map và dữ liệu">
            {busy ? 'Đang kiểm tra...' : 'Kiểm tra'}
          </button>
          <button type="button" className="primary" disabled={!validation?.valid || busy} onClick={confirm} title="Xác nhận nhập dữ liệu">
            Xác nhận nhập
          </button>
        </footer>
      </section>
    </div>
  )
}
