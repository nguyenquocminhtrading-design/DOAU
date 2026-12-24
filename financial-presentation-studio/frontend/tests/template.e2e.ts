import { mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import path from 'node:path'
import { expect, test } from '@playwright/test'

const backendUrl = `http://127.0.0.1:${process.env.STUDIO_E2E_BACKEND_PORT || 8108}`
const templatePath = path.resolve(
  process.cwd(),
  '..',
  '..',
  '04_reports',
  '2026-11',
  'DOAU_Exco_Report_2026-11_hybrid_editable_text.pptx.pptx',
)

async function pixelDifference(
  page: import('@playwright/test').Page,
  left: Buffer,
  right: Buffer,
) {
  return page.evaluate(async ({ leftPng, rightPng }) => {
    const decode = (encoded: string) => new Promise<HTMLImageElement>((resolve, reject) => {
      const image = new Image()
      image.onload = () => resolve(image)
      image.onerror = reject
      image.src = `data:image/png;base64,${encoded}`
    })
    const [leftImage, rightImage] = await Promise.all([
      decode(leftPng),
      decode(rightPng),
    ])
    const canvas = document.createElement('canvas')
    canvas.width = leftImage.width
    canvas.height = leftImage.height
    const context = canvas.getContext('2d')
    if (!context) throw new Error('Canvas 2D context is unavailable for visual comparison.')
    context.drawImage(leftImage, 0, 0)
    const leftPixels = context.getImageData(0, 0, canvas.width, canvas.height).data
    context.clearRect(0, 0, canvas.width, canvas.height)
    context.drawImage(rightImage, 0, 0)
    const rightPixels = context.getImageData(0, 0, canvas.width, canvas.height).data
    let totalDifference = 0
    let changedPixels = 0
    for (let index = 0; index < leftPixels.length; index += 4) {
      const difference = Math.abs(leftPixels[index] - rightPixels[index])
        + Math.abs(leftPixels[index + 1] - rightPixels[index + 1])
        + Math.abs(leftPixels[index + 2] - rightPixels[index + 2])
      totalDifference += difference
      if (difference > 30) changedPixels += 1
    }
    return {
      meanChannelDifference: totalDifference / (leftPixels.length / 4 * 3),
      changedPixelRatio: changedPixels / (leftPixels.length / 4),
    }
  }, {
    leftPng: left.toString('base64'),
    rightPng: right.toString('base64'),
  })
}

test('imports, edits, saves, preflights, exports, and compares the template', async ({ page, context, request }) => {
  const healthResponse = await request.get(`${backendUrl}/api/health`)
  expect(healthResponse.ok()).toBeTruthy()
  expect((await healthResponse.json()).buildId).toMatch(/^[a-f0-9]{12}$/)

  await page.goto('/')
  await expect(page.getByRole('heading', { name: 'Financial Presentation Studio' })).toBeVisible()
  await expect(page.getByRole('group', { name: 'Template' })).toBeVisible()
  await expect(page.getByRole('group', { name: 'Canvas tools' })).toBeVisible()
  await expect(page.getByRole('group', { name: 'Data' })).toBeVisible()
  await expect(page.getByRole('group', { name: 'Output' })).toBeVisible()
  await expect(page.getByRole('heading', { name: 'Make your next financial story clear.' })).toBeVisible()
  await expect(page.getByRole('button', { name: 'Import a PowerPoint' })).toBeVisible()
  await expect(page.getByRole('list', { name: 'Studio capabilities' }).getByText('Export with confidence')).toBeVisible()
  await page.setViewportSize({ width: 375, height: 812 })
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)).toBe(true)
  await page.setViewportSize({ width: 1920, height: 1080 })

  const textLayoutProbe = await page.evaluate(async () => {
    const moduleUrl = new URL('/src/utils/textLayout.ts', location.origin).href
    const { measureTextLayout } = await import(moduleUrl)
    return measureTextLayout({
      id: 'measurement-probe',
      name: 'Measurement probe',
      slideWidth: 1280,
      slideHeight: 720,
      slides: [{
        id: 'measurement-slide',
        index: 0,
        elements: [{
          id: 'two-line-text',
          type: 'text',
          x: 0,
          y: 0,
          width: 400,
          height: 50,
          rotation: 0,
          zIndex: 0,
          groupId: null,
          locked: false,
          style: { fill: '#111827', fontSize: 18 },
          dataBinding: null,
          text: 'first line\nsecond line',
        }],
      }],
    })
  })
  expect(textLayoutProbe['two-line-text']).toEqual({
    overflow: false,
    lines: 2,
    contentHeight: 48,
  })

  const importResponse = page.waitForResponse(
    (response) => response.url().endsWith('/api/template/import-file') && response.status() === 200,
  )
  await page.locator('input[accept^=".pptx"]').setInputFiles(templatePath)
  const importedProject = await (await importResponse).json()
  await expect(page.getByRole('status')).toHaveText(/Template imported/)
  await expect(page.getByRole('complementary', { name: 'Slides' }).locator('strong')).toHaveText('14')
  await expect(page.locator('.canvas-frame')).toHaveAttribute('data-preview-ready', 'true')
  expect(importedProject.slides.flatMap((slide: { elements: { type: string }[] }) => slide.elements)
    .filter((element: { type: string }) => element.type === 'image')).toHaveLength(14)

  const slide2Button = page.getByTitle('Go to slide 2', { exact: true })
  await slide2Button.click()
  await expect(page.locator('.canvas-frame')).toHaveAttribute('data-preview-ready', 'true')
  const editorSlide2 = await page.locator('.konvajs-content').screenshot()
  const directImageResponse = page.waitForResponse(
    (response) => response.url().includes('/api/source-decks/') &&
      response.url().endsWith('/images/13/13') &&
      response.status() === 200,
  )
  await page.getByTitle('Go to slide 13', { exact: true }).click()
  await directImageResponse
  await expect(page.locator('.canvas-frame')).toHaveAttribute('data-preview-ready', 'true')
  const editorTableSlide = await page.locator('.konvajs-content').screenshot()

  await page.getByTitle('Go to slide 1', { exact: true }).click()
  const title = importedProject.slides[0].elements.find(
    (element: { type: string; text?: string }) => element.type === 'text' && element.text?.includes('DOAU'),
  )
  expect(title).toBeTruthy()
  const stage = page.locator('.konvajs-content')
  const stageBounds = await stage.boundingBox()
  if (!stageBounds) throw new Error('Editor canvas is not visible.')
  await page.mouse.click(stageBounds.x + title.x + 8, stageBounds.y + title.y + 8)
  await page.getByRole('textbox', { name: 'Text', exact: true }).fill('Edited DOAU title')

  await page.getByRole('button', { name: 'Add text box' }).click()
  await expect(page.getByRole('button', { name: 'Cancel text box' })).toHaveAttribute('aria-pressed', 'true')
  const textBoxStageBounds = await stage.boundingBox()
  if (!textBoxStageBounds) throw new Error('Editor canvas is not visible for text-box placement.')
  const textBoxScale = textBoxStageBounds.width / importedProject.slideWidth
  await page.mouse.move(textBoxStageBounds.x + 820 * textBoxScale, textBoxStageBounds.y + 610 * textBoxScale)
  await page.mouse.down()
  await page.mouse.move(textBoxStageBounds.x + 1120 * textBoxScale, textBoxStageBounds.y + 670 * textBoxScale)
  await page.mouse.up()
  await page.getByRole('textbox', { name: 'Text', exact: true }).fill('Studio-created text box')

  await page.getByTitle('Go to slide 13', { exact: true }).click()
  const table = importedProject.slides[12].elements.find(
    (element: { type: string }) => element.type === 'table',
  )
  expect(table).toBeTruthy()
  const tableStageBounds = await stage.boundingBox()
  if (!tableStageBounds) throw new Error('Editor canvas is not visible.')
  await page.mouse.click(tableStageBounds.x + table.x + 8, tableStageBounds.y + table.y + 8)
  await page.getByRole('textbox', { name: 'Row 1, column 1' }).fill('Edited table cell')

  await page.getByRole('button', { name: 'Save project' }).click()
  await expect(page.getByRole('status')).toHaveText(/Saved/)
  const savedResponse = await request.get(`${backendUrl}/api/projects/${importedProject.id}`)
  expect(savedResponse.ok()).toBeTruthy()
  const savedProject = await savedResponse.json()
  expect(savedProject.slides[0].elements.find((element: { id: string }) => element.id === title.id).text)
    .toBe('Edited DOAU title')
  const createdTextBox = savedProject.slides[0].elements.find(
    (element: { name?: string; type: string; text?: string }) =>
      element.name === 'Text box' && element.type === 'text' && element.text === 'Studio-created text box',
  )
  expect(createdTextBox).toBeTruthy()
  expect(createdTextBox.nativeEditable).toBe(true)
  expect(createdTextBox.sourceRef).toBeUndefined()
  expect(savedProject.slides[12].elements.find((element: { id: string }) => element.id === table.id).rows[0][0])
    .toBe('Edited table cell')

  await page.getByRole('button', { name: 'Export PPTX' }).click()
  const preflightResponse = page.waitForResponse(
    (response) => response.url().endsWith(`/api/projects/${importedProject.id}/preflight`),
  )
  await page.getByRole('button', { name: 'Kiểm tra trước xuất' }).click()
  const preflight = await (await preflightResponse).json()
  expect(preflight.valid).toBe(true)
  expect(preflight.issues.filter((issue: { code: string }) => issue.code === 'out_of_bounds')).toHaveLength(0)
  expect(preflight.issues.filter((issue: { code: string }) => issue.code === 'source_slide_clip')).toHaveLength(3)
  expect(preflight.issues.filter((issue: { code: string }) => issue.code === 'image_fallback')).toHaveLength(14)
  expect(preflight.issues.filter((issue: { code: string }) => issue.code === 'missing_image_source')).toHaveLength(0)
  for (const issue of preflight.issues) {
    expect(issue).toHaveProperty('slideIndex')
    expect(issue).toHaveProperty('elementName')
    expect(issue).toHaveProperty('bounds')
  }
  await expect(page.getByText('Sẵn sàng xuất', { exact: true })).toBeVisible()

  const fullExportPromise = page.waitForEvent('download')
  await page.getByRole('button', { name: 'Xuất', exact: true }).click()
  const fullExport = await fullExportPromise
  const fullExportBytes = await readFile(await fullExport.path() as string)

  const renderer = await context.newPage()
  await renderer.goto('/tests/pptx-renderer.html')
  await renderer.locator('#pptx-file').setInputFiles(templatePath)
  await expect(renderer.locator('#render-status')).toHaveAttribute('data-ready', 'true')
  const sourceSlide2 = await renderer.locator('#slide-canvas').screenshot()
  const editorSlideDifference = await pixelDifference(renderer, sourceSlide2, editorSlide2)
  console.log('source/editor slide 2 pixel diff', editorSlideDifference)
  expect(editorSlideDifference.changedPixelRatio).toBeLessThan(0.15)
  await renderer.locator('#slide-index').selectOption('1')
  await expect(renderer.locator('#render-status')).toHaveAttribute('data-slide-index', '1')
  const originalCover = await renderer.locator('#slide-canvas').screenshot()
  await renderer.locator('#slide-index').selectOption('13')
  await expect(renderer.locator('#render-status')).toHaveAttribute('data-slide-index', '13')
  const sourceTableSlide = await renderer.locator('#slide-canvas').screenshot()
  const editorTableDifference = await pixelDifference(renderer, sourceTableSlide, editorTableSlide)
  console.log('source/editor slide 13 pixel diff', editorTableDifference)
  expect(editorTableDifference.changedPixelRatio).toBeLessThan(0.2)

  await renderer.locator('#pptx-file').setInputFiles({
    name: 'exported-full.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: fullExportBytes,
  })
  await expect(renderer.locator('#render-status')).toHaveAttribute('data-ready', 'true')
  await renderer.locator('#slide-index').selectOption('2')
  await expect(renderer.locator('#render-status')).toHaveAttribute('data-slide-index', '2')
  const exportedSlide2 = await renderer.locator('#slide-canvas').screenshot()
  const unchangedSlideDifference = await pixelDifference(renderer, sourceSlide2, exportedSlide2)
  expect(unchangedSlideDifference.meanChannelDifference).toBeLessThan(0.5)

  await renderer.locator('#slide-index').selectOption('1')
  await expect(renderer.locator('#render-status')).toHaveAttribute('data-slide-index', '1')
  const exportedCover = await renderer.locator('#slide-canvas').screenshot()
  const editedCoverDifference = await pixelDifference(renderer, originalCover, exportedCover)
  expect(editedCoverDifference.changedPixelRatio).toBeGreaterThan(0)
  await renderer.locator('#slide-index').selectOption('13')
  await expect(renderer.locator('#render-status')).toHaveAttribute('data-slide-index', '13')
  const exportedTableSlide = await renderer.locator('#slide-canvas').screenshot()
  const editedTableDifference = await pixelDifference(renderer, sourceTableSlide, exportedTableSlide)
  expect(editedTableDifference.changedPixelRatio).toBeGreaterThan(0)

  await page.getByLabel('Phạm vi').selectOption('selected')
  await page.getByRole('button', { name: 'Kiểm tra trước xuất' }).click()
  await expect(page.getByText('Sẵn sàng xuất', { exact: true })).toBeVisible()
  const selectedExportPromise = page.waitForEvent('download')
  await page.getByRole('button', { name: 'Xuất', exact: true }).click()
  const selectedExport = await selectedExportPromise
  const selectedExportBytes = await readFile(await selectedExport.path() as string)

  await renderer.locator('#pptx-file').setInputFiles({
    name: 'exported-selected.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: selectedExportBytes,
  })
  await expect(renderer.locator('#render-status')).toHaveAttribute('data-ready', 'true')
  await expect(renderer.locator('#render-status')).toContainText('Rendered 1 slides')
  await renderer.locator('#slide-index').selectOption('1')
  await expect(renderer.locator('#render-status')).toHaveAttribute('data-ready', 'true')
  const selectedRendered = await renderer.locator('#slide-canvas').screenshot()
  expect(selectedRendered.byteLength).toBeGreaterThan(1000)
  expect(editorSlide2.byteLength).toBeGreaterThan(1000)
  expect(editorTableSlide.byteLength).toBeGreaterThan(1000)

  await page.getByTitle('Đóng hộp thoại').click()
  await page.setViewportSize({ width: 1328, height: 760 })
  const canvasArea = page.locator('.canvas-area')
  await page.getByTitle('Go to slide 1', { exact: true }).click()
  await expect.poll(async () => {
    const stageBounds = await page.locator('.konvajs-content').boundingBox()
    const areaBounds = await canvasArea.boundingBox()
    return Boolean(stageBounds && areaBounds &&
      stageBounds.x >= areaBounds.x &&
      stageBounds.y >= areaBounds.y &&
      stageBounds.x + stageBounds.width <= areaBounds.x + areaBounds.width + 1 &&
      stageBounds.y + stageBounds.height <= areaBounds.y + areaBounds.height + 1)
  }).toBe(true)
  const narrowStageBounds = await page.locator('.konvajs-content').boundingBox()
  if (!narrowStageBounds) throw new Error('Responsive editor canvas is not visible.')
  const narrowScale = narrowStageBounds.width / importedProject.slideWidth
  await page.mouse.click(
    narrowStageBounds.x + (title.x + 8) * narrowScale,
    narrowStageBounds.y + (title.y + 8) * narrowScale,
  )
  await expect(page.getByRole('textbox', { name: 'Text', exact: true })).toBeVisible()

  const e2eStoragePath = process.env.STUDIO_E2E_STORAGE
  if (!e2eStoragePath) throw new Error('E2E storage path is not configured.')
  const chartAssetsDirectory = path.join(e2eStoragePath, 'reports', '2026-11', 'chart_assets')
  await mkdir(chartAssetsDirectory, { recursive: true })
  await writeFile(
    path.join(chartAssetsDirectory, 'e2e-chart.svg'),
    '<svg xmlns="http://www.w3.org/2000/svg" width="100" height="60" viewBox="0 0 100 60"><metadata id="doau-chart-data">{"type":"column","categories":["Jan","Feb"],"series":[{"name":"Revenue","values":[12.5,15]}],"legend":true,"title":"Editable revenue chart"}</metadata><rect width="100" height="60" fill="#2563eb"/></svg>',
    'utf8',
  )
  try {
    await page.getByTitle('Open rendered pages and chart SVG assets').click()
    const assetsPanel = page.getByRole('complementary', { name: 'Asset library' })
    await expect(assetsPanel).toBeVisible()
    const chartCard = assetsPanel.locator('.chart-asset').filter({ hasText: 'e2e-chart.svg' })
    await expect(chartCard).toHaveClass(/is-editable/)
    await expect(chartCard.getByText('Native chart · drag to slide')).toBeVisible()
    const chartDownload = chartCard.getByRole('link', { name: 'Download SVG' })
    await expect(chartDownload).toHaveAttribute('download', 'e2e-chart.svg')
    const chartPreview = chartCard.locator('img')
    await expect.poll(() => chartPreview.evaluate((image) =>
      image instanceof HTMLImageElement ? image.naturalWidth : 0,
    )).toBe(100)
    const assetsBounds = await assetsPanel.boundingBox()
    const stageBoundsWithAssets = await page.locator('.konvajs-content').boundingBox()
    if (!assetsBounds || !stageBoundsWithAssets) throw new Error('Assets panel or editor canvas is not visible.')
    expect(stageBoundsWithAssets.x + stageBoundsWithAssets.width).toBeLessThanOrEqual(assetsBounds.x + 1)

    const stageDropTarget = page.locator('.canvas-stage-viewport')
    const stageDropBounds = await stageDropTarget.boundingBox()
    if (!stageDropBounds) throw new Error('Editor canvas drop target is not visible.')
    await chartCard.dragTo(stageDropTarget, {
      targetPosition: { x: stageDropBounds.width / 2, y: stageDropBounds.height / 2 },
    })
    await expect(page.getByRole('status')).toHaveText('Chart inserted')
    await expect(page.locator('.chart-editor')).toBeVisible()
    await page.getByRole('spinbutton', { name: 'Revenue, Feb' }).fill('18')
    await page.getByRole('button', { name: 'Save project' }).click()
    await expect(page.getByRole('status')).toHaveText(/Saved/)

    const chartProjectResponse = await request.get(`${backendUrl}/api/projects/${importedProject.id}`)
    expect(chartProjectResponse.ok()).toBeTruthy()
    const chartProject = await chartProjectResponse.json()
    const insertedChart = chartProject.slides.flatMap(
      (currentSlide: { elements: { type: string }[] }) => currentSlide.elements,
    ).find((element: { type: string; name?: string }) =>
      element.type === 'chart' && element.name === 'e2e-chart',
    )
    expect(insertedChart.nativeEditable).toBe(true)
    expect(insertedChart.chart.series[0].values).toEqual([12.5, 18])

    const nativeChartExport = await request.post(
      `${backendUrl}/api/projects/${importedProject.id}/export?scope=all&slide_index=0`,
    )
    expect(nativeChartExport.ok()).toBeTruthy()
    expect((await nativeChartExport.body()).byteLength).toBeGreaterThan(1000)
  } finally {
    await rm(path.join(e2eStoragePath, 'reports'), { recursive: true, force: true })
  }

  const legacyProject = structuredClone(savedProject)
  delete legacyProject.sourceDeckId
  for (const slide of legacyProject.slides) {
    for (const element of slide.elements) {
      if (element.type === 'image') delete element.sourceRef
    }
  }
  const legacySaveResponse = await request.put(`${backendUrl}/api/projects/${importedProject.id}`, {
    data: legacyProject,
  })
  expect(legacySaveResponse.ok()).toBeTruthy()
  const legacyExportResponse = await request.post(
    `${backendUrl}/api/projects/${importedProject.id}/export?scope=all&slide_index=0`,
  )
  expect(legacyExportResponse.status()).toBe(422)
  const legacyExportError = await legacyExportResponse.json()
  expect(legacyExportError.detail.issues.some(
    (issue: { code: string }) => issue.code === 'missing_image_source',
  )).toBeTruthy()

  await page.getByRole('button', { name: 'Close assets' }).click()
  await page.getByRole('button', { name: 'Export PPTX' }).click()
  const legacyPreflightResponse = page.waitForResponse(
    (response) => response.url().endsWith(`/api/projects/${importedProject.id}/preflight`),
  )
  await page.getByRole('button', { name: 'Kiểm tra trước xuất' }).click()
  const legacyPreflight = await (await legacyPreflightResponse).json()
  expect(legacyPreflight.valid).toBe(false)
  await expect(page.getByText(/Còn \d+ lỗi chặn xuất/)).toBeVisible()
  const firstSourceError = page.locator('.preflight-issue.error')
    .filter({ hasText: 'Ảnh không còn liên kết' })
    .first()
  await expect(firstSourceError).toContainText('import lại file gốc')
  await firstSourceError.click()
  await expect(page.locator('.selection-summary strong')).toHaveText('Freeform 3')
})
