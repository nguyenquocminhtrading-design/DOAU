import { useEffect, useRef, useState } from 'react'
import type { DragEvent as ReactDragEvent } from 'react'
import { Group, Image as KonvaImage, Layer, Rect, Stage, Text, Transformer } from 'react-konva'
import type Konva from 'konva'
import type { Presentation as PresentationType } from 'pptx-wasm'
import { useProjectStore } from './stores/projectStore'
import type { ChartData, ElementData } from './types/project'
import { ExcelWizard } from './components/ExcelWizard'
import { EditableChart } from './components/EditableChart'
import { ExportDialog } from './components/ExportDialog'
import { API } from './api'
import './App.css'

type AssetData = {
  name: string
  url: string
  downloadUrl?: string
  size: number
  kind: 'page' | 'chart'
  chartData?: ChartData
}
type CanvasBounds = { x: number; y: number; width: number; height: number }
type ExcelSource = {
  id: string
  name: string
  sheets: Record<string, unknown[][]>
}

function isChartData(value: unknown): value is ChartData {
  if (!value || typeof value !== 'object') return false
  const chart = value as Partial<ChartData>
  const supportedTypes = ['column', 'bar', 'line', 'pie', 'combo', 'waterfall']
  return supportedTypes.includes(chart.type || '') &&
    Array.isArray(chart.categories) &&
    chart.categories.length > 0 &&
    chart.categories.every((category) => typeof category === 'string') &&
    Array.isArray(chart.series) &&
    chart.series.length > 0 &&
    chart.series.every((series) =>
      typeof series.name === 'string' &&
      Array.isArray(series.values) &&
      series.values.length === chart.categories?.length &&
      series.values.every((value) => typeof value === 'number' && Number.isFinite(value)),
    )
}

function App() {
  const project = useProjectStore((state) => state.project)
  const slideWidth = project?.slideWidth
  const slideHeight = project?.slideHeight
  const slideIndex = useProjectStore((state) => state.slideIndex)
  const selectedId = useProjectStore((state) => state.selectedId)
  const setProject = useProjectStore((state) => state.setProject)
  const setSlideIndex = useProjectStore((state) => state.setSlideIndex)
  const setSelectedId = useProjectStore((state) => state.setSelectedId)
  const updateElement = useProjectStore((state) => state.updateElement)
  const addElement = useProjectStore((state) => state.addElement)
  const [status, setStatus] = useState('Ready')
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [excelInfo, setExcelInfo] = useState('')
  const [excelSource, setExcelSource] = useState<ExcelSource | null>(null)
  const [exportOpen, setExportOpen] = useState(false)
  const [assetsOpen, setAssetsOpen] = useState(false)
  const [assets, setAssets] = useState<AssetData[]>([])
  const [assetFolder, setAssetFolder] = useState('')
  const [chartFolder, setChartFolder] = useState('')
  const [textBoxMode, setTextBoxMode] = useState(false)
  const [textBoxDraft, setTextBoxDraft] = useState<CanvasBounds | null>(null)
  const [previewPresentation, setPreviewPresentation] = useState<{
    sourceDeckId: string
    deck: PresentationType
  } | null>(null)
  const [renderedSource, setRenderedSource] = useState<{
    sourceDeckId: string
    slideIndex: number
    canvas: HTMLCanvasElement
  } | null>(null)
  const [sourceImages, setSourceImages] = useState<Record<string, HTMLImageElement>>({})
  const [canvasScale, setCanvasScale] = useState(1)
  const stageRef = useRef<Konva.Stage>(null)
  const transformerRef = useRef<Konva.Transformer>(null)
  const selectedRef = useRef<Konva.Node | null>(null)
  const sourceCanvasRef = useRef<HTMLCanvasElement>(null)
  const canvasAreaRef = useRef<HTMLDivElement>(null)
  const textBoxStartRef = useRef<{ x: number; y: number } | null>(null)
  const pptxInputRef = useRef<HTMLInputElement>(null)
  const excelInputRef = useRef<HTMLInputElement>(null)
  const slide = project?.slides[slideIndex]
  const selected = slide?.elements.find((element) => element.id === selectedId)
  const selectedChart = selected?.type === 'chart' ? selected.chart : undefined
  const previewDeck = previewPresentation && previewPresentation.sourceDeckId === project?.sourceDeckId
    ? previewPresentation.deck
    : null
  const sourceCanvas = renderedSource &&
    renderedSource.sourceDeckId === project?.sourceDeckId &&
    renderedSource.slideIndex === slideIndex
    ? renderedSource.canvas
    : null
  const hasSourceDeck = Boolean(project?.sourceDeckId)
  const unlinkedImageCount = project?.slides.reduce(
    (count, currentSlide) => count + currentSlide.elements.filter((element) =>
      element.type === 'image' &&
      element.nativeEditable === false &&
      (!hasSourceDeck || !element.sourceRef?.assetUrl),
    ).length,
    0,
  ) || 0

  useEffect(() => {
    const area = canvasAreaRef.current
    if (!area || !slideWidth || !slideHeight) return

    const updateScale = () => {
      const style = window.getComputedStyle(area)
      const number = (value: string) => Number.parseFloat(value) || 0
      const metadata = area.querySelector<HTMLElement>('.canvas-meta')
      const availableWidth = area.clientWidth -
        number(style.paddingLeft) - number(style.paddingRight)
      const availableHeight = area.clientHeight -
        number(style.paddingTop) - number(style.paddingBottom) -
        (metadata?.offsetHeight || 0) - number(style.rowGap)
      if (availableWidth <= 0 || availableHeight <= 0) return

      const scale = Math.min(
        1,
        availableWidth / slideWidth,
        availableHeight / slideHeight,
      )
      setCanvasScale((current) => Math.abs(current - scale) < 0.001 ? current : scale)
    }

    const observer = new ResizeObserver(updateScale)
    observer.observe(area)
    updateScale()
    return () => observer.disconnect()
  }, [assetsOpen, slideWidth, slideHeight])

  useEffect(() => {
    let cancelled = false
    let deck: PresentationType | null = null
    const sourceDeckId = project?.sourceDeckId
    if (!sourceDeckId) return

    void (async () => {
      const { Presentation } = await import('pptx-wasm')
      const response = await fetch(`${API}/api/source-decks/${sourceDeckId}/preview`)
      if (!response.ok) throw new Error(`Could not load template preview: ${await response.text()}`)
      deck = await Presentation.open(await response.arrayBuffer(), { useEmbeddedFonts: false })
      if (cancelled) {
        deck.destroy()
        return
      }
      setPreviewPresentation({ sourceDeckId, deck })
    })().catch((caught: unknown) => {
      if (!cancelled) setError(caught instanceof Error ? caught.message : String(caught))
    })

    return () => {
      cancelled = true
      deck?.destroy()
    }
  }, [project?.sourceDeckId])

  useEffect(() => {
    const canvas = sourceCanvasRef.current
    if (!previewDeck || !canvas) return
    let cancelled = false
    const sourceDeckId = project?.sourceDeckId
    void previewDeck.render(slideIndex, canvas, {
      width: 1280,
      height: 720,
      dpr: 1,
      fit: 'fill',
    }).then((result) => {
      if (cancelled) return
      if (!result.complete) {
        let unsubscribe: (() => void) | null = null
        unsubscribe = previewDeck.onAssetsReady(() => {
          unsubscribe?.()
          if (!cancelled) {
            void previewDeck.render(slideIndex, canvas, {
              width: 1280,
              height: 720,
              dpr: 1,
              fit: 'fill',
            }).then(() => {
              if (sourceDeckId) setRenderedSource({ sourceDeckId, slideIndex, canvas })
            })
          }
        })
      } else {
        if (sourceDeckId) setRenderedSource({ sourceDeckId, slideIndex, canvas })
      }
    }).catch((caught: unknown) => {
      if (!cancelled) setError(caught instanceof Error ? caught.message : String(caught))
    })
    return () => { cancelled = true }
  }, [previewDeck, project?.sourceDeckId, slideIndex])

  useEffect(() => {
    let cancelled = false
    const pending = slide?.elements.filter(
      (element) =>
        element.type === 'image' &&
        !element.sourceRef?.imageInBackground &&
        element.sourceRef?.assetUrl &&
        !sourceImages[element.id],
    ) || []

    for (const element of pending) {
      const image = new window.Image()
      image.crossOrigin = 'anonymous'
      image.onload = () => {
        if (!cancelled) setSourceImages((current) => ({ ...current, [element.id]: image }))
      }
      image.onerror = () => {
        if (!cancelled) setError(`Could not load source image for ${element.name || element.id}.`)
      }
      image.src = `${API}${element.sourceRef?.assetUrl}`
    }
    return () => { cancelled = true }
  }, [project?.id, slideIndex, sourceImages, slide])

  useEffect(() => {
    const node = selectedRef.current
    if (node && transformerRef.current) {
      transformerRef.current.nodes([node])
      transformerRef.current.getLayer()?.batchDraw()
    } else {
      transformerRef.current?.nodes([])
    }
  }, [selectedId, slideIndex, project])

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      const target = event.target as HTMLElement
      if (target.matches('input, textarea, select')) return
      if (event.key === 'Escape') {
        textBoxStartRef.current = null
        setTextBoxDraft(null)
        setTextBoxMode(false)
        setSelectedId(null)
      }
      if (!project) return
      if (event.key === 'ArrowLeft') {
        event.preventDefault()
        setSlideIndex((index) => Math.max(0, index - 1))
        setSelectedId(null)
      }
      if (event.key === 'ArrowRight') {
        event.preventDefault()
        setSlideIndex((index) => Math.min(project.slides.length - 1, index + 1))
        setSelectedId(null)
      }
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [project, setSlideIndex, setSelectedId])

  const runAction = async (label: string, action: () => Promise<void>) => {
    setBusy(true)
    setError('')
    setStatus(label)
    try {
      await action()
    } catch (caught) {
      const message = caught instanceof Error ? caught.message : String(caught)
      setError(message)
      setStatus('Action failed')
    } finally {
      setBusy(false)
    }
  }

  const importTemplate = () => pptxInputRef.current?.click()

  const importSelectedTemplate = (file?: File) => {
    if (!file) return
    void runAction('Importing template...', async () => {
      const form = new FormData()
      form.append('file', file)
      const response = await fetch(`${API}/api/template/import-file`, { method: 'POST', body: form })
      if (!response.ok) {
        const payload = await response.json().catch(() => null)
        throw new Error(payload?.detail || await response.text())
      }
      setProject(await response.json())
      setSlideIndex(0)
      setSelectedId(null)
      setStatus('Template imported')
    })
  }

  const openAssets = async () => {
    setAssetsOpen(true)
    try {
      const period = project?.period || project?.name.match(/(?<!\d)\d{4}-(?:0[1-9]|1[0-2])(?!\d)/)?.[0]
      const query = period ? `?period=${encodeURIComponent(period)}` : ''
      const response = await fetch(`${API}/api/assets${query}`)
      if (!response.ok) throw new Error(await response.text())
      const data = await response.json()
      setAssets(data.files)
      setAssetFolder(data.folder)
      setChartFolder(data.chartFolder)
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught))
    }
  }

  const createTextBox = (start: { x: number; y: number }, end: { x: number; y: number }) => {
    if (!project || !slide) return
    const defaultWidth = Math.min(320, project.slideWidth)
    const defaultHeight = Math.min(96, project.slideHeight)
    const draggedWidth = Math.abs(end.x - start.x)
    const draggedHeight = Math.abs(end.y - start.y)
    const width = Math.min(
      project.slideWidth,
      draggedWidth < 8 && draggedHeight < 8 ? defaultWidth : Math.max(80, draggedWidth),
    )
    const height = Math.min(
      project.slideHeight,
      draggedWidth < 8 && draggedHeight < 8 ? defaultHeight : Math.max(32, draggedHeight),
    )
    const left = draggedWidth < 8 && draggedHeight < 8
      ? start.x
      : Math.min(start.x, end.x)
    const top = draggedWidth < 8 && draggedHeight < 8
      ? start.y
      : Math.min(start.y, end.y)
    const element: ElementData = {
      id: `e-${crypto.randomUUID()}`,
      type: 'text',
      name: 'Text box',
      x: Math.round(Math.max(0, Math.min(left, project.slideWidth - width))),
      y: Math.round(Math.max(0, Math.min(top, project.slideHeight - height))),
      width: Math.round(width),
      height: Math.round(height),
      rotation: 0,
      zIndex: Math.max(-1, ...slide.elements.map((item) => item.zIndex)) + 1,
      groupId: null,
      locked: false,
      style: { fill: '#111827', fontFamily: 'Arial', fontSize: 18, textAlign: 'left', verticalAlign: 'top' },
      dataBinding: null,
      text: 'New text',
      nativeEditable: true,
    }
    addElement(element)
    setSelectedId(element.id)
    setTextBoxMode(false)
    setTextBoxDraft(null)
  }

  const placeChartAsset = (
    name: string,
    chartData: ChartData,
    clientPoint?: { x: number; y: number },
  ) => {
    if (!project || !slide) return
    const container = stageRef.current?.container()
    const bounds = container?.getBoundingClientRect()
    if (clientPoint && (!bounds || bounds.width <= 0 || bounds.height <= 0)) {
      setError('Cannot place the chart because the slide canvas is not ready.')
      return
    }

    const width = Math.min(480, project.slideWidth)
    const height = Math.min(280, project.slideHeight)
    const point = clientPoint && bounds
      ? {
          x: (clientPoint.x - bounds.left) * project.slideWidth / bounds.width,
          y: (clientPoint.y - bounds.top) * project.slideHeight / bounds.height,
        }
      : { x: project.slideWidth / 2, y: project.slideHeight / 2 }
    const element: ElementData = {
      id: `e-${crypto.randomUUID()}`,
      type: 'chart',
      name: name.replace(/\.svg$/i, ''),
      x: Math.round(Math.max(0, Math.min(point.x - width / 2, project.slideWidth - width))),
      y: Math.round(Math.max(0, Math.min(point.y - height / 2, project.slideHeight - height))),
      width,
      height,
      rotation: 0,
      zIndex: Math.max(-1, ...slide.elements.map((item) => item.zIndex)) + 1,
      groupId: null,
      locked: false,
      style: {},
      dataBinding: null,
      nativeEditable: true,
      chart: {
        ...chartData,
        categories: [...chartData.categories],
        series: chartData.series.map((series) => ({ ...series, values: [...series.values] })),
      },
    }
    addElement(element)
    setSelectedId(element.id)
    setError('')
    setStatus('Chart inserted')
  }

  const handleChartDragStart = (event: ReactDragEvent<HTMLDivElement>, asset: AssetData) => {
    if (!project || !asset.chartData) {
      event.preventDefault()
      return
    }
    event.dataTransfer.effectAllowed = 'copy'
    event.dataTransfer.setData(
      'application/x-doau-chart',
      JSON.stringify({ name: asset.name, chartData: asset.chartData }),
    )
  }

  const handleChartDrop = (event: ReactDragEvent<HTMLDivElement>) => {
    const encoded = event.dataTransfer.getData('application/x-doau-chart')
    if (!encoded) return
    event.preventDefault()
    if (textBoxMode) {
      setError('Cancel text-box placement before adding a chart.')
      return
    }
    try {
      const payload: unknown = JSON.parse(encoded)
      if (
        !payload ||
        typeof payload !== 'object' ||
        !('name' in payload) ||
        typeof payload.name !== 'string' ||
        !('chartData' in payload) ||
        !isChartData(payload.chartData)
      ) {
        throw new Error('The dropped asset does not contain editable chart data.')
      }
      placeChartAsset(payload.name, payload.chartData, { x: event.clientX, y: event.clientY })
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught))
    }
  }

  const saveProject = () => {
    if (!project) return
    void runAction('Saving...', async () => {
      const response = await fetch(`${API}/api/projects/${project.id}`, {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(project),
      })
      if (!response.ok) throw new Error(await response.text())
      setStatus('Saved')
    })
  }

  const updateSelectedChart = (patch: Partial<ChartData>) => {
    if (!selected?.chart) return
    updateElement(selected.id, { chart: { ...selected.chart, ...patch } })
  }

  const uploadExcel = (file?: File) => {
    if (!file) return
    void runAction('Uploading Excel...', async () => {
      const form = new FormData()
      form.append('file', file)
      const response = await fetch(`${API}/api/excel/upload`, { method: 'POST', body: form })
      if (!response.ok) throw new Error(await response.text())
      const data = await response.json()
      setExcelSource(data)
      setStatus('Excel uploaded')
    })
  }

  return (
    <main className="app-shell">
      <header className="topbar">
        <div className="brand">
          <div className="brand-mark" aria-hidden="true">FP</div>
          <div>
            <h1>Financial Presentation Studio</h1>
            <p className={`status-line ${busy ? 'is-busy' : ''}`} role="status" aria-live="polite">
              {busy && <span className="status-dot" />} {status}
            </p>
          </div>
        </div>
        <div className="toolbar" aria-label="Project actions">
          <div className="toolbar-group" role="group" aria-label="Template">
            <span className="toolbar-group-label">Template</span>
            <button className="tool-button primary" onClick={importTemplate} disabled={busy} title="Import the DOAU template" aria-label="Import template">
              <span aria-hidden="true">↓</span> Import
            </button>
            <input
              ref={pptxInputRef}
              className="file-input"
              type="file"
              accept=".pptx,.pptx.pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation"
              disabled={busy}
              onChange={(event) => {
                importSelectedTemplate(event.target.files?.[0])
                event.target.value = ''
              }}
            />
          </div>
          <div className="toolbar-group" role="group" aria-label="Canvas tools">
            <span className="toolbar-group-label">Canvas</span>
            <button
              className={textBoxMode ? 'tool-button is-active' : 'tool-button'}
              type="button"
              disabled={!project || busy}
              aria-label={textBoxMode ? 'Cancel text box' : 'Add text box'}
              aria-pressed={textBoxMode}
              title={textBoxMode ? 'Cancel text box creation' : 'Draw a new editable text box'}
              onClick={() => {
                textBoxStartRef.current = null
                setTextBoxDraft(null)
                setSelectedId(null)
                setTextBoxMode((current) => !current)
              }}
            >
              <span aria-hidden="true">T+</span> {textBoxMode ? 'Cancel' : 'Text box'}
            </button>
            <button className="tool-button" type="button" onClick={() => void openAssets()} title="Open rendered pages and chart SVG assets">
              <span aria-hidden="true">▦</span> Pages &amp; charts
            </button>
          </div>
          <div className="toolbar-group" role="group" aria-label="Data">
            <span className="toolbar-group-label">Data</span>
            <button
              className="upload-button"
              type="button"
              disabled={busy}
              title="Upload Excel workbook"
              aria-label="Upload Excel"
              onClick={() => excelInputRef.current?.click()}
            >
              <span aria-hidden="true">↑</span> Excel
            </button>
            <input
              ref={excelInputRef}
              className="file-input"
              type="file"
              accept=".xlsx,.xlsm"
              disabled={busy}
              onChange={(event) => {
                uploadExcel(event.target.files?.[0])
                event.target.value = ''
              }}
            />
          </div>
          <div className="toolbar-group" role="group" aria-label="Output">
            <span className="toolbar-group-label">Output</span>
            <button className="tool-button" onClick={saveProject} disabled={!project || busy} title="Save project" aria-label="Save project">
              <span aria-hidden="true">▣</span> Save
            </button>
            <button className="tool-button" onClick={() => setExportOpen(true)} disabled={!project || busy} title="Export project as PPTX" aria-label="Export PPTX">
              <span aria-hidden="true">⇧</span> Export
            </button>
          </div>
        </div>
      </header>

      <div className="app-notices">
        <div className={`notice ${error ? 'notice-error' : ''} ${!excelInfo && !error ? 'notice-empty' : ''}`} role={error ? 'alert' : 'status'}>
          {error || excelInfo}
          {error && <button onClick={() => setError('')} aria-label="Dismiss error">×</button>}
        </div>

        {project && unlinkedImageCount > 0 && (
          <div className="source-warning" role="alert">
            <span>
              {unlinkedImageCount} ảnh không còn liên kết với PPTX nguồn. Hãy import lại file gốc
              trước khi export để khôi phục hình ảnh và bố cục.
            </span>
            <button type="button" onClick={importTemplate} disabled={busy}>Import lại template</button>
          </div>
        )}
      </div>

      {excelSource && (
        <ExcelWizard
          source={excelSource}
          onClose={() => setExcelSource(null)}
          onConfirm={(message) => {
            setExcelInfo(message)
            setExcelSource(null)
            setStatus('Excel imported')
          }}
        />
      )}

      {exportOpen && project && (
        <ExportDialog
          projectId={project.id}
          projectName={project.name}
          project={project}
          slideIndex={slideIndex}
          onClose={() => setExportOpen(false)}
          onIssueClick={(issue) => {
            const issueSlideIndex = issue.slideIndex
              ? issue.slideIndex - 1
              : project.slides.findIndex((item) =>
                item.elements.some((element) => element.id === issue.elementId),
              )
            if (issueSlideIndex >= 0) setSlideIndex(issueSlideIndex)
            setSelectedId(issue.elementId || null)
            setExportOpen(false)
          }}
        />
      )}

      <section className={`workspace ${assetsOpen ? 'with-assets' : ''}`}>
        <aside className="slides-panel" aria-label="Slides">
          <div className="panel-heading">
            <div>
              <span className="panel-kicker">Slides</span>
              <strong>{project ? project.slides.length : 0}</strong>
            </div>
          </div>
          <div className="slide-list">
            {project?.slides.map((item, index) => (
              <button
                className={index === slideIndex ? 'slide-thumb active' : 'slide-thumb'}
                key={item.id}
                onClick={() => { setSlideIndex(index); setSelectedId(null) }}
                aria-current={index === slideIndex ? 'page' : undefined}
                title={`Go to slide ${index + 1}`}
              >
                <span className="slide-number">{index + 1}</span>
                <div className="mini-slide" aria-hidden="true">
                  {item.elements.slice(0, 12).map((element) => (
                    <i
                      key={element.id}
                      className={element.type === 'text' ? 'mini-text' : 'mini-object'}
                      style={{
                        left: `${(element.x / project.slideWidth) * 100}%`,
                        top: `${(element.y / project.slideHeight) * 100}%`,
                        width: `${(element.width / project.slideWidth) * 100}%`,
                        height: `${(element.height / project.slideHeight) * 100}%`,
                      }}
                    />
                  ))}
                </div>
              </button>
            ))}
            {!project && <p className="panel-empty">Slides appear here after import.</p>}
          </div>
        </aside>

        <div className="canvas-area" ref={canvasAreaRef}>
          {project ? (
            <>
              <div className="canvas-meta">
                <span>Slide {slideIndex + 1} of {project.slides.length}</span>
                <span>{project.slideWidth} × {project.slideHeight}</span>
                {textBoxMode && <span className="creation-hint">Drag to place a text box; click to add a default box.</span>}
              </div>
              <div
                className="canvas-stage-viewport"
                data-canvas-scale={canvasScale}
                style={{
                  width: project.slideWidth * canvasScale,
                  height: project.slideHeight * canvasScale,
                }}
                onDragOver={(event) => {
                  if (event.dataTransfer.types.includes('application/x-doau-chart')) {
                    event.preventDefault()
                  }
                }}
                onDrop={handleChartDrop}
              >
                <div
                  className={`canvas-frame ${textBoxMode ? 'is-creating-text' : ''}`}
                  data-preview-ready={Boolean(sourceCanvas)}
                  style={{
                    width: project.slideWidth,
                    height: project.slideHeight,
                    transform: `scale(${canvasScale})`,
                  }}
                >
                  <canvas
                    ref={sourceCanvasRef}
                    width={1280}
                    height={720}
                    aria-hidden="true"
                    className="source-render-canvas"
                  />
                  <Stage
                    ref={stageRef}
                    width={project.slideWidth}
                    height={project.slideHeight}
                    style={{ cursor: textBoxMode ? 'crosshair' : 'default' }}
                    onMouseDown={(event) => {
                      if (textBoxMode) {
                        const point = stageRef.current?.getPointerPosition()
                        if (!point) return
                        textBoxStartRef.current = point
                        setTextBoxDraft({ x: point.x, y: point.y, width: 0, height: 0 })
                      } else if (event.target === event.target.getStage()) {
                        setSelectedId(null)
                      }
                    }}
                    onMouseMove={() => {
                      const start = textBoxStartRef.current
                      const point = stageRef.current?.getPointerPosition()
                      if (!textBoxMode || !start || !point) return
                      setTextBoxDraft({
                        x: Math.min(start.x, point.x),
                        y: Math.min(start.y, point.y),
                        width: Math.abs(point.x - start.x),
                        height: Math.abs(point.y - start.y),
                      })
                    }}
                    onMouseUp={() => {
                      const start = textBoxStartRef.current
                      const point = stageRef.current?.getPointerPosition()
                      if (!textBoxMode || !start || !point) return
                      textBoxStartRef.current = null
                      createTextBox(start, point)
                    }}
                  >
                  <Layer>
                    {sourceCanvas && (
                      <KonvaImage
                        image={sourceCanvas}
                        x={0}
                        y={0}
                        width={project.slideWidth}
                        height={project.slideHeight}
                        listening={false}
                      />
                    )}
                    {slide?.elements.map((element) => {
                      const common = {
                        id: element.id,
                        x: element.x,
                        y: element.y,
                        width: element.width,
                        height: element.height,
                        rotation: element.rotation,
                        draggable: !textBoxMode && !element.locked && (
                          element.nativeEditable !== false ||
                          (element.type === 'image' && !element.sourceRef?.imageInBackground)
                        ),
                        onClick: () => { if (!textBoxMode) setSelectedId(element.id) },
                        onTap: () => { if (!textBoxMode) setSelectedId(element.id) },
                        onDragEnd: (event: Konva.KonvaEventObject<DragEvent>) =>
                          updateElement(element.id, { x: event.target.x(), y: event.target.y() }),
                        onTransformEnd: (event: Konva.KonvaEventObject<Event>) => {
                          const node = event.target
                          updateElement(element.id, {
                            x: node.x(),
                            y: node.y(),
                            width: Math.max(20, element.width * node.scaleX()),
                            height: Math.max(12, element.height * node.scaleY()),
                          })
                          node.scaleX(1)
                          node.scaleY(1)
                        },
                      }
                      if (element.type === 'text') {
                        const textProps = {
                          text: element.text || '',
                          fontFamily: element.style.fontFamily || 'Arial',
                          fontSize: (element.style.fontSize || 18) * (96 / 72),
                          fontStyle: `${element.style.bold ? 'bold ' : ''}${element.style.italic ? 'italic' : ''}`.trim(),
                          fill: element.style.fill || '#111827',
                          align: element.style.textAlign || 'left',
                          verticalAlign: element.style.verticalAlign === 'bottom'
                            ? 'bottom'
                            : element.style.verticalAlign === 'top' ? 'top' : 'middle',
                          padding: Math.max(
                            element.style.marginLeft || 0,
                            element.style.marginRight || 0,
                            element.style.marginTop || 0,
                            element.style.marginBottom || 0,
                          ),
                          wrap: 'word' as const,
                        }
                        if (element.style.backgroundFill) {
                          return (
                            <Group key={element.id} {...common} ref={(node) => { if (element.id === selectedId) selectedRef.current = node }}>
                              <Rect width={element.width} height={element.height} fill={element.style.backgroundFill} listening={false} />
                              <Text x={0} y={0} width={element.width} height={element.height} {...textProps} listening={false} />
                            </Group>
                          )
                        }
                        return <Text key={element.id} {...common} ref={(node) => { if (element.id === selectedId) selectedRef.current = node }} {...textProps} />
                      }
                      if (element.type === 'image') {
                        if (element.sourceRef?.imageInBackground) {
                          return sourceCanvas
                            ? <Rect key={element.id} {...common} ref={(node) => { if (element.id === selectedId) selectedRef.current = node }} fill="rgba(15, 23, 42, 0.001)" />
                            : <Rect key={element.id} {...common} ref={(node) => { if (element.id === selectedId) selectedRef.current = node }} fill="#FFF7ED" stroke="#C2410C" dash={[8, 6]} />
                        }
                        const image = sourceImages[element.id]
                        if (!image) {
                          return (
                            <Group key={element.id} {...common} ref={(node) => { if (element.id === selectedId) selectedRef.current = node }}>
                              <Rect width={element.width} height={element.height} fill="#FFF7ED" stroke="#C2410C" dash={[8, 6]} />
                              {element.width >= 120 && element.height >= 36 && (
                                <Text
                                  x={8}
                                  y={8}
                                  width={Math.max(1, element.width - 16)}
                                  height={Math.max(1, element.height - 16)}
                                  text={`Source image unavailable\n${element.name || element.id}`}
                                  fontFamily="Arial"
                                  fontSize={16}
                                  fill="#9A3412"
                                  align="center"
                                  verticalAlign="middle"
                                  listening={false}
                                />
                              )}
                            </Group>
                          )
                        }
                        const crop = element.sourceRef?.imageCrop
                        const cropX = (crop?.left || 0) * image.width
                        const cropY = (crop?.top || 0) * image.height
                        const cropWidth = image.width * (1 - (crop?.left || 0) - (crop?.right || 0))
                        const cropHeight = image.height * (1 - (crop?.top || 0) - (crop?.bottom || 0))
                        return <KonvaImage key={element.id} {...common} ref={(node) => { if (element.id === selectedId) selectedRef.current = node }} image={image} crop={{ x: cropX, y: cropY, width: cropWidth, height: cropHeight }} />
                      }
                      if (element.type === 'chart') {
                        return (
                          <EditableChart
                            key={element.id}
                            {...common}
                            chart={element.chart}
                            onNode={(node) => { if (element.id === selectedId) selectedRef.current = node }}
                          />
                        )
                      }
                      if (element.type === 'table') {
                        const rows = element.rows || []
                        const columnCount = Math.max(1, ...rows.map((row) => row.length))
                        const rawColumnWidths = element.tableLayout?.columnWidths || []
                        const rawRowHeights = element.tableLayout?.rowHeights || []
                        const totalColumnWidth = rawColumnWidths.reduce((sum, width) => sum + width, 0)
                        const totalRowHeight = rawRowHeights.reduce((sum, height) => sum + height, 0)
                        const columnWidths = Array.from({ length: columnCount }, (_, columnIndex) =>
                          totalColumnWidth > 0
                            ? (rawColumnWidths[columnIndex] || 0) / totalColumnWidth * element.width
                            : element.width / columnCount,
                        )
                        const rowHeights = rows.map((_, rowIndex) =>
                          totalRowHeight > 0
                            ? (rawRowHeights[rowIndex] || 0) / totalRowHeight * element.height
                            : element.height / Math.max(1, rows.length),
                        )
                        return (
                          <Group
                            key={element.id}
                            x={element.x}
                            y={element.y}
                            rotation={element.rotation}
                            draggable={!textBoxMode && !element.locked}
                            onClick={() => { if (!textBoxMode) setSelectedId(element.id) }}
                            onTap={() => { if (!textBoxMode) setSelectedId(element.id) }}
                            onDragEnd={(event) => updateElement(element.id, { x: event.target.x(), y: event.target.y() })}
                            onTransformEnd={(event) => {
                              const node = event.target
                              updateElement(element.id, {
                                x: node.x(),
                                y: node.y(),
                                width: Math.max(20, element.width * node.scaleX()),
                                height: Math.max(12, element.height * node.scaleY()),
                              })
                              node.scaleX(1)
                              node.scaleY(1)
                            }}
                            ref={(node) => { if (element.id === selectedId) selectedRef.current = node }}
                          >
                            <Rect width={element.width} height={element.height} fill="rgba(15, 23, 42, 0.001)" stroke={element.sourceRef ? undefined : '#64748B'} />
                            {rows.flatMap((row, rowIndex) => {
                              const y = rowHeights.slice(0, rowIndex).reduce((sum, height) => sum + height, 0)
                              let cellX = 0
                              return Array.from({ length: columnCount }, (_, columnIndex) => {
                                const cellStyle = element.tableLayout?.cells[rowIndex]?.[columnIndex] || {}
                                const cellWidth = columnWidths[columnIndex]
                                const cellHeight = rowHeights[rowIndex]
                                const cell = (
                                  <Text
                                    key={`${rowIndex}-${columnIndex}`}
                                    x={cellX + 3}
                                    y={y + 1}
                                    width={Math.max(1, cellWidth - 6)}
                                    height={Math.max(1, cellHeight - 2)}
                                    text={row[columnIndex] || ''}
                                    fontFamily={cellStyle.fontFamily || 'Arial'}
                                    fontSize={(cellStyle.fontSize || 10) * (96 / 72)}
                                    fontStyle={`${cellStyle.bold ? 'bold ' : ''}${cellStyle.italic ? 'italic' : ''}`.trim()}
                                    fill={cellStyle.fill || '#111827'}
                                    align={cellStyle.alignment || 'left'}
                                    verticalAlign={cellStyle.verticalAlign === 'top' ? 'top' : 'middle'}
                                    wrap="word"
                                    listening={false}
                                  />
                                )
                                cellX += cellWidth
                                return cell
                              })
                            })}
                          </Group>
                        )
                      }
                      if (element.nativeEditable === false && element.sourceRef) {
                        return <Rect key={element.id} {...common} ref={(node) => { if (element.id === selectedId) selectedRef.current = node }} fill="rgba(15, 23, 42, 0.001)" />
                      }
                      return <Rect key={element.id} {...common} ref={(node) => { if (element.id === selectedId) selectedRef.current = node }} fill={element.style.fill || '#CBD5E1'} stroke={element.style.stroke || '#94A3B8'} strokeWidth={element.style.strokeWidth || 1} />
                    })}
                    {textBoxDraft && (
                      <Rect
                        x={textBoxDraft.x}
                        y={textBoxDraft.y}
                        width={Math.max(1, textBoxDraft.width)}
                        height={Math.max(1, textBoxDraft.height)}
                        fill="rgba(37, 99, 235, 0.08)"
                        stroke="#2563EB"
                        dash={[6, 4]}
                        listening={false}
                      />
                    )}
                    {selectedId && (
                      <Transformer
                        ref={transformerRef}
                        rotateEnabled={false}
                        enabledAnchors={
                          selected?.nativeEditable === false &&
                          !(selected.type === 'image' && !selected.sourceRef?.imageInBackground)
                            ? []
                            : undefined
                        }
                      />
                    )}
                  </Layer>
                  </Stage>
                </div>
              </div>
            </>
          ) : (
            <div className="empty-state">
              <div className="empty-copy">
                <span className="empty-eyebrow"><span aria-hidden="true" /> DOAU · PRESENTATION WORKSPACE</span>
                <h2>Make your next financial story clear.</h2>
                <p>Bring in a PowerPoint, refine the story and financial data, then export a presentation ready to share.</p>
                <div className="empty-actions">
                  <button className="tool-button primary" onClick={importTemplate} disabled={busy}>
                    <span aria-hidden="true">↑</span> Import a PowerPoint
                  </button>
                  <span className="format-hint">PPTX files supported</span>
                </div>
                <ul className="empty-capabilities" aria-label="Studio capabilities">
                  <li><span aria-hidden="true">↗</span><span><strong>Start from your deck</strong><small>Keep your source slides</small></span></li>
                  <li><span aria-hidden="true">T</span><span><strong>Shape the story</strong><small>Edit text, tables and layout</small></span></li>
                  <li><span aria-hidden="true">⇧</span><span><strong>Export with confidence</strong><small>Check, then export to PPTX</small></span></li>
                </ul>
              </div>
              <div className="empty-preview" aria-hidden="true">
                <div className="preview-window">
                  <div className="preview-window-bar"><span /><span /><span /><i>Slide preview</i></div>
                  <div className="preview-slide">
                    <div className="preview-slide-heading"><span>FINANCIAL REVIEW</span><strong>Performance overview</strong></div>
                    <div className="preview-slide-content">
                      <div className="preview-chart">
                        <div className="preview-chart-title">Revenue trend</div>
                        <div className="preview-chart-bars">
                          <i /><i /><i /><i /><i /><i /><i />
                        </div>
                        <div className="preview-chart-axis"><span>JAN</span><span>APR</span><span>JUL</span><span>OCT</span></div>
                      </div>
                      <div className="preview-kpis"><i /><i /><i /></div>
                    </div>
                    <div className="preview-slide-footer"><span /><span>DOAU · MANAGEMENT REPORT</span></div>
                  </div>
                </div>
                <div className="preview-note"><span>✓</span> Editable where it matters</div>
              </div>
            </div>
          )}
        </div>

        {assetsOpen && (
          <aside className="assets-panel" aria-label="Asset library">
            <div className="assets-heading">
              <div>
                <span className="panel-kicker">Assets</span>
                <strong>{assets.length}</strong>
              </div>
              <button type="button" onClick={() => setAssetsOpen(false)} aria-label="Close assets">×</button>
            </div>
            <p className="asset-folder" title={assetFolder}>Rendered pages: {assetFolder}</p>
            <p className="asset-folder" title={chartFolder}>Editable chart SVGs: {chartFolder}</p>
            <div className="asset-grid">
              {assets.map((asset) => asset.kind === 'page' ? (
                <a key={asset.url} href={`${API}${asset.url}`} target="_blank" rel="noreferrer" title={asset.name}>
                  <img src={`${API}${asset.url}`} alt={asset.name} />
                  <span><small>Rendered page</small>{asset.name}</span>
                </a>
              ) : (
                <div
                  key={asset.url}
                  className={`asset-card chart-asset ${asset.chartData ? 'is-editable' : 'is-static'}`}
                  draggable={Boolean(project && asset.chartData)}
                  onDragStart={(event) => handleChartDragStart(event, asset)}
                >
                  <img src={`${API}${asset.url}`} alt="" draggable={false} />
                  <span>
                    <small>{asset.chartData ? 'Native chart · drag to slide' : 'SVG preview · data unavailable'}</small>
                    {asset.name}
                  </span>
                  {asset.chartData ? (
                    <button
                      type="button"
                      className="asset-insert-button"
                      disabled={!project || busy}
                      onClick={() => {
                        if (asset.chartData) placeChartAsset(asset.name, asset.chartData)
                      }}
                      title="Add this editable chart to the current slide"
                    >
                      Add to slide
                    </button>
                  ) : (
                    <span className="asset-unavailable">Cannot insert as editable chart</span>
                  )}
                  <a
                    className="asset-download"
                    href={`${API}${asset.downloadUrl || asset.url}`}
                    download={asset.name}
                  >
                    Download SVG
                  </a>
                </div>
              ))}
            </div>
            {assets.length === 0 && <p className="panel-empty">No rendered pages or chart SVGs for this reporting month yet.</p>}
          </aside>
        )}

        <aside className="properties-panel" aria-label="Properties">
          <div className="panel-heading">
            <span className="panel-kicker">Properties</span>
          </div>
          {selected ? (
            <div className="property-content">
              <div className="selection-summary">
                <span className="selection-icon" aria-hidden="true">{selected.type === 'text' ? 'T' : '▣'}</span>
                <div><strong>{selected.name || selected.type}</strong><small>{selected.type} object</small></div>
              </div>
              {selected.type === 'text' && (
                <label>Text<textarea value={selected.text || ''} onChange={(event) => updateElement(selected.id, { text: event.target.value, manualText: true })} /></label>
              )}
              {selected.type === 'table' && (
                <div className="table-cell-editor" aria-label="Table cell values">
                  {selected.rows?.map((row, rowIndex) => row.map((value, columnIndex) => (
                    <label key={`${rowIndex}-${columnIndex}`}>
                      R{rowIndex + 1} C{columnIndex + 1}
                      <input
                        aria-label={`Row ${rowIndex + 1}, column ${columnIndex + 1}`}
                        value={value}
                        onChange={(event) => {
                          const rows = selected.rows?.map((currentRow) => [...currentRow]) || []
                          rows[rowIndex][columnIndex] = event.target.value
                          updateElement(selected.id, { rows })
                        }}
                      />
                    </label>
                  )))}
                </div>
              )}
              {selectedChart && (
                <div className="chart-editor" aria-label="Chart data editor">
                  <label>
                    Chart title
                    <input
                      value={selectedChart.title || ''}
                      onChange={(event) => updateSelectedChart({ title: event.target.value })}
                    />
                  </label>
                  <label>
                    Chart type
                    <select
                      value={selectedChart.type}
                      onChange={(event) => updateSelectedChart({ type: event.target.value as ChartData['type'] })}
                    >
                      <option value="column">Column</option>
                      <option value="bar">Bar</option>
                      <option value="line">Line</option>
                      <option value="pie">Pie</option>
                      <option value="combo">Combo</option>
                      <option value="waterfall">Waterfall</option>
                    </select>
                  </label>
                  <label className="property-checkbox">
                    Show legend
                    <input
                      type="checkbox"
                      checked={selectedChart.legend !== false}
                      onChange={(event) => updateSelectedChart({ legend: event.target.checked })}
                    />
                  </label>
                  <div className="chart-data-editor">
                    <div
                      className="chart-data-row chart-data-heading"
                      style={{ gridTemplateColumns: `minmax(96px, 1.2fr) repeat(${selectedChart.series.length}, minmax(68px, 1fr))` }}
                    >
                      <span>Category</span>
                      {selectedChart.series.map((series) => <span key={series.name}>{series.name}</span>)}
                    </div>
                    {selectedChart.categories.map((category, categoryIndex) => (
                      <div
                        className="chart-data-row"
                        key={`category-${categoryIndex}`}
                        style={{ gridTemplateColumns: `minmax(96px, 1.2fr) repeat(${selectedChart.series.length}, minmax(68px, 1fr))` }}
                      >
                        <input
                          aria-label={`Category ${categoryIndex + 1}`}
                          value={category}
                          onChange={(event) => {
                            const categories = [...selectedChart.categories]
                            categories[categoryIndex] = event.target.value
                            updateSelectedChart({ categories })
                          }}
                        />
                        {selectedChart.series.map((series, seriesIndex) => (
                          <input
                            key={`${series.name}-${categoryIndex}`}
                            type="number"
                            step="any"
                            aria-label={`${series.name}, ${category}`}
                            value={series.values[categoryIndex] ?? 0}
                            onChange={(event) => {
                              const updatedSeries = selectedChart.series.map((current, index) =>
                                index === seriesIndex
                                  ? {
                                      ...current,
                                      values: current.values.map((value, valueIndex) =>
                                        valueIndex === categoryIndex ? Number(event.target.value) : value,
                                      ),
                                    }
                                  : current,
                              )
                              updateSelectedChart({ series: updatedSeries })
                            }}
                          />
                        ))}
                      </div>
                    ))}
                  </div>
                </div>
              )}
              {selected.type === 'chart' && !selected.chart && (
                <p className="chart-data-warning" role="alert">This chart has no structured data and cannot be edited.</p>
              )}
              <div className="property-grid">
                <label>X<input type="number" value={Math.round(selected.x)} onChange={(event) => updateElement(selected.id, { x: Number(event.target.value) })} /></label>
                <label>Y<input type="number" value={Math.round(selected.y)} onChange={(event) => updateElement(selected.id, { y: Number(event.target.value) })} /></label>
                <label>Width<input type="number" min="1" value={Math.round(selected.width)} onChange={(event) => updateElement(selected.id, { width: Number(event.target.value) })} /></label>
                <label>Height<input type="number" min="1" value={Math.round(selected.height)} onChange={(event) => updateElement(selected.id, { height: Number(event.target.value) })} /></label>
              </div>
              {(selected.type === 'text' || selected.type === 'rect' || selected.type === 'shape') && (
                <label>{selected.type === 'text' ? 'Font size' : 'Object fill'}
                  {selected.type === 'text'
                    ? <input type="number" min="8" value={selected.style.fontSize || 18} onChange={(event) => updateElement(selected.id, { style: { ...selected.style, fontSize: Number(event.target.value) } })} />
                    : <input type="color" value={/^#[0-9A-F]{6}$/i.test(selected.style.fill || '') ? selected.style.fill : '#CBD5E1'} onChange={(event) => updateElement(selected.id, { style: { ...selected.style, fill: event.target.value } })} />}
                </label>
              )}
              {selected.type === 'text' && (
                <>
                  <label>Font family<input value={selected.style.fontFamily || 'Arial'} onChange={(event) => updateElement(selected.id, { style: { ...selected.style, fontFamily: event.target.value } })} /></label>
                  <label>Text color<input type="color" value={/^#[0-9A-F]{6}$/i.test(selected.style.fill || '') ? selected.style.fill : '#111827'} onChange={(event) => updateElement(selected.id, { style: { ...selected.style, fill: event.target.value } })} /></label>
                  <label className="property-checkbox">Bold<input type="checkbox" checked={Boolean(selected.style.bold)} onChange={(event) => updateElement(selected.id, { style: { ...selected.style, bold: event.target.checked } })} /></label>
                  <label className="property-checkbox">Italic<input type="checkbox" checked={Boolean(selected.style.italic)} onChange={(event) => updateElement(selected.id, { style: { ...selected.style, italic: event.target.checked } })} /></label>
                  <label>Alignment
                    <select value={selected.style.textAlign || 'left'} onChange={(event) => updateElement(selected.id, { style: { ...selected.style, textAlign: event.target.value as 'left' | 'center' | 'right' | 'justify' } })}>
                      <option value="left">Left</option>
                      <option value="center">Center</option>
                      <option value="right">Right</option>
                      <option value="justify">Justify</option>
                    </select>
                  </label>
                </>
              )}
              <label>Data field<input value={selected.dataBinding?.field || ''} onChange={(event) => updateElement(selected.id, { dataBinding: { ...selected.dataBinding, field: event.target.value || undefined } })} /></label>
              <p className="hint">
                {selected.type === 'image' && selected.sourceRef?.imageInBackground
                  ? 'Image fill is preserved by the template and is not independently editable.'
                  : selected.type === 'image'
                    ? 'Image pixels are not editable; position, size, and crop are preserved.'
                    : selected.nativeEditable === false
                      ? 'Complex source shape is preserved but not native-editable.'
                      : 'Drag or resize the object on the canvas.'}
              </p>
            </div>
          ) : <div className="properties-empty"><span aria-hidden="true">↖</span><p>Select an object to edit it.</p></div>}
        </aside>
      </section>
      <footer className="workspace-footer">
        <span>← → Navigate slides</span><span>Esc Clear selection</span>
      </footer>
    </main>
  )
}

export default App
