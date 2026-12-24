import { useState } from 'react'
import { API } from '../api'
import type { ProjectData } from '../types/project'
import { measureTextLayout } from '../utils/textLayout'

type PreflightIssue = {
  severity: 'error' | 'warning'
  code: string
  elementId: string
  message: string
  slideIndex?: number
  elementName?: string
  bounds?: { x: number; y: number; width: number; height: number }
  details?: { lines?: number; contentHeight?: number }
}

export function ExportDialog({
  projectId,
  projectName,
  project,
  slideIndex,
  onClose,
  onIssueClick,
}: {
  projectId: string
  projectName: string
  project: ProjectData
  slideIndex: number
  onClose: () => void
  onIssueClick: (issue: PreflightIssue) => void
}) {
  const [scope, setScope] = useState<'all' | 'selected'>('all')
  const [issues, setIssues] = useState<PreflightIssue[]>([])
  const [valid, setValid] = useState<boolean | null>(null)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const blockingIssues = issues.filter((issue) => issue.severity === 'error')
  const warnings = issues.filter((issue) => issue.severity === 'warning')

  const renderIssue = (issue: PreflightIssue, index: number) => (
    <button
      key={`${issue.code}-${issue.elementId}-${index}`}
      className={`preflight-issue ${issue.severity}`}
      type="button"
      onClick={() => onIssueClick(issue)}
    >
      <span className="preflight-issue-heading">
        <strong>{issue.severity === 'error' ? 'Lỗi' : 'Cảnh báo'}</strong>
        {issue.slideIndex && <span>Slide {issue.slideIndex}</span>}
        <span>{issue.elementName || issue.elementId}</span>
      </span>
      <span>{issue.message}</span>
      {issue.bounds && (
        <small>
          Vị trí {Math.round(issue.bounds.x)}, {Math.round(issue.bounds.y)} · Kích thước{' '}
          {Math.round(issue.bounds.width)} × {Math.round(issue.bounds.height)}
        </small>
      )}
      {issue.details?.contentHeight !== undefined && issue.bounds && (
        <small>
          Ước lượng chiều cao chữ {Math.round(issue.details.contentHeight)} px / khung{' '}
          {Math.round(issue.bounds.height)} px
        </small>
      )}
      <code>{issue.elementId}</code>
    </button>
  )

  const check = async () => {
    setBusy(true)
    setError('')
    try {
      const response = await fetch(`${API}/api/projects/${projectId}/preflight`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ textMeasurements: await measureTextLayout(project) }),
      })
      if (!response.ok) throw new Error(await response.text())
      const data = await response.json()
      setValid(data.valid)
      setIssues(Array.isArray(data.issues) ? data.issues : [])
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught))
    } finally {
      setBusy(false)
    }
  }

  const exportPptx = async () => {
    setBusy(true)
    setError('')
    try {
      const response = await fetch(
        `${API}/api/projects/${projectId}/export?scope=${scope}&slide_index=${slideIndex}`,
        { method: 'POST' },
      )
      if (!response.ok) throw new Error(await response.text())
      const blob = await response.blob()
      const url = URL.createObjectURL(blob)
      const link = document.createElement('a')
      link.href = url
      link.download = `${projectName}.pptx`
      document.body.appendChild(link)
      link.click()
      link.remove()
      URL.revokeObjectURL(url)
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught))
    } finally {
      setBusy(false)
    }
  }

  return (
    <div className="modal-backdrop" role="presentation">
      <section className="export-dialog" role="dialog" aria-modal="true" aria-labelledby="export-dialog-title">
        <header>
          <div>
            <span className="panel-kicker">Xuất PPTX</span>
            <h2 id="export-dialog-title">{projectName}</h2>
          </div>
          <button type="button" onClick={onClose} aria-label="Đóng" title="Đóng">×</button>
        </header>
        <div>
          <label>Phạm vi
            <select value={scope} onChange={(event) => setScope(event.target.value as 'all' | 'selected')}>
              <option value="all">Tất cả slide</option>
              <option value="selected">Slide đã chọn ({slideIndex + 1})</option>
            </select>
          </label>
          <button type="button" onClick={() => void check()} disabled={busy} title="Kiểm tra trước xuất">
            {busy ? 'Đang kiểm tra...' : 'Kiểm tra trước xuất'}
          </button>
          {valid !== null && (
            <div className={valid ? 'validation-result valid' : 'validation-result invalid'}>
              <strong>
                {valid ? 'Sẵn sàng xuất' : `Còn ${blockingIssues.length} lỗi chặn xuất`}
              </strong>
              <p>
                {warnings.length
                  ? `${warnings.length} cảnh báo không chặn xuất.`
                  : 'Không có cảnh báo.'}
              </p>
              {blockingIssues.length > 0 && (
                <section className="preflight-issue-section">
                  <h3>Lỗi cần xử lý</h3>
                  {blockingIssues.map(renderIssue)}
                </section>
              )}
              {warnings.length > 0 && (
                <details className="preflight-warnings">
                  <summary>{warnings.length} cảnh báo (không chặn xuất)</summary>
                  <section className="preflight-issue-section">
                    {warnings.map(renderIssue)}
                  </section>
                </details>
              )}
            </div>
          )}
          {error && <p className="wizard-error">{error}</p>}
        </div>
        <footer>
          <button type="button" onClick={onClose} title="Đóng hộp thoại">Đóng</button>
          <button type="button" className="primary" disabled={valid !== true || busy} onClick={() => void exportPptx()} title="Xuất PPTX">
            Xuất
          </button>
        </footer>
      </section>
    </div>
  )
}
