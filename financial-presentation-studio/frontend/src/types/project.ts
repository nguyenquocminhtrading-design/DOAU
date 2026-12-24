export type ElementType = 'text' | 'rect' | 'shape' | 'image' | 'table' | 'kpi' | 'chart' | 'component'

export type ElementStyle = {
  fill?: string
  backgroundFill?: string
  stroke?: string
  strokeWidth?: number
  opacity?: number
  fontFamily?: string
  fontSize?: number
  fontWeight?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  color?: string
  textAlign?: 'left' | 'center' | 'right' | 'justify'
  verticalAlign?: 'top' | 'middle' | 'bottom'
  marginLeft?: number
  marginRight?: number
  marginTop?: number
  marginBottom?: number
}

export type RichTextRun = {
  text: string
  style: ElementStyle
}

export type RichTextParagraph = {
  text: string
  alignment: string
  level: number
  runs: RichTextRun[]
}

export type TableCellStyle = ElementStyle & {
  alignment?: string
  verticalAlign?: string
}

export type TableLayout = {
  columnWidths: number[]
  rowHeights: number[]
  cells: TableCellStyle[][]
}

export type SourceReference = {
  slideIndex: number
  shapeId: number
  groupPath: number[]
  transformMatrix: number[]
  nativeBounds: number[]
  originalBounds: number[]
  originalText?: string
  originalRows?: string[][]
  originalStyle?: ElementStyle
  imageCrop?: { left: number; top: number; right: number; bottom: number }
  assetUrl?: string
  imageInBackground?: boolean
  clippedBySlide?: boolean
}

export type DataBinding = {
  sourceId?: string
  sheet?: string
  cell?: string
  field?: string
  format?: {
    unit?: 'VND' | 'THOUSAND' | 'MILLION' | 'BILLION'
    decimals?: number
    percent?: boolean
    negativeFormat?: 'MINUS' | 'PARENTHESIS'
  }
}

export type KpiData = {
  value: string
  unit?: string
  comparison?: string
  trend?: 'UP' | 'DOWN' | 'NEUTRAL'
}

export type ChartSeries = {
  name: string
  values: number[]
}

export type ChartData = {
  type: 'column' | 'bar' | 'line' | 'pie' | 'combo' | 'waterfall'
  categories: string[]
  series: ChartSeries[]
  legend?: boolean
  title?: string
}

export type ElementData = {
  id: string
  type: ElementType
  name?: string
  x: number
  y: number
  width: number
  height: number
  rotation: number
  zIndex: number
  groupId: string | null
  locked: boolean
  style: ElementStyle
  dataBinding: DataBinding | null
  manualText?: boolean
  text?: string
  rows?: string[][]
  richText?: RichTextParagraph[]
  tableLayout?: TableLayout
  sourceRef?: SourceReference
  nativeEditable?: boolean
  fallback?: { kind: 'image'; source?: string }
  kpi?: KpiData
  chart?: ChartData
}

export type SlideData = {
  id: string
  index: number
  hidden?: boolean
  layout?: string | null
  elements: ElementData[]
}

export type ProjectData = {
  id: string
  name: string
  period?: string
  sourceDeckId?: string
  slideWidth: number
  slideHeight: number
  slides: SlideData[]
}
