import type { ReactNode } from 'react'
import { Arc, Circle, Group, Line, Rect, Text } from 'react-konva'
import type Konva from 'konva'
import type { ChartData } from '../types/project'

const SERIES_COLORS = ['#2B5B84', '#D32F2F', '#0F766E', '#D97706', '#475569', '#7C3AED']

type Props = {
  id: string
  x: number
  y: number
  width: number
  height: number
  rotation: number
  draggable: boolean
  chart?: ChartData
  onClick: () => void
  onTap: () => void
  onDragEnd: (event: Konva.KonvaEventObject<DragEvent>) => void
  onTransformEnd: (event: Konva.KonvaEventObject<Event>) => void
  onNode: (node: Konva.Group | null) => void
}

function EditableChart({
  id,
  x,
  y,
  width,
  height,
  rotation,
  draggable,
  chart,
  onClick,
  onTap,
  onDragEnd,
  onTransformEnd,
  onNode,
}: Props) {
  const categories = chart?.categories || []
  const series = chart?.series || []
  const flatValues = series.flatMap((item) => item.values).filter((value) => Number.isFinite(value))
  const minValue = Math.min(0, ...flatValues)
  const maxValue = Math.max(0, ...flatValues)
  const range = maxValue - minValue || 1
  const titleOffset = chart?.title ? 30 : 14
  const left = chart?.type === 'bar' ? Math.min(112, width * 0.32) : 34
  const right = 12
  const top = titleOffset + (chart?.legend ? 18 : 0)
  const bottom = 34
  const plotWidth = Math.max(1, width - left - right)
  const plotHeight = Math.max(1, height - top - bottom)
  const zeroY = top + (maxValue / range) * plotHeight
  const valueY = (value: number) => top + ((maxValue - value) / range) * plotHeight
  const categoryWidth = plotWidth / Math.max(1, categories.length)
  const isCombo = chart?.type === 'combo'
  const isLine = chart?.type === 'line'
  const isBar = chart?.type === 'bar'
  const isPie = chart?.type === 'pie'
  const columnSeries = isCombo ? series.slice(0, 1) : series
  const lineSeries = isCombo ? series.slice(1) : isLine ? series : []
  const nodes: ReactNode[] = []

  if (!chart || categories.length === 0 || series.length === 0) {
    nodes.push(
      <Text
        key="invalid"
        x={12}
        y={12}
        width={Math.max(1, width - 24)}
        height={Math.max(1, height - 24)}
        text="Chart data unavailable"
        fontFamily="Arial"
        fontSize={16}
        fill="#9A3412"
        align="center"
        verticalAlign="middle"
        listening={false}
      />,
    )
  } else if (isPie) {
    const values = series[0].values.map((value) => Math.max(0, value))
    const total = values.reduce((sum, value) => sum + value, 0)
    if (total <= 0) {
      nodes.push(
        <Text key="empty-pie" x={0} y={0} width={width} height={height} text="Pie chart needs positive values" align="center" verticalAlign="middle" listening={false} />,
      )
    } else {
      const radius = Math.max(1, Math.min(height - 50, plotWidth * 0.52) / 2)
      let angle = -90
      values.forEach((value, index) => {
        const sweep = value / total * 360
        nodes.push(
          <Arc
            key={`slice-${index}`}
            x={left + plotWidth / 2}
            y={top + plotHeight / 2}
            innerRadius={0}
            outerRadius={radius}
            angle={sweep}
            rotation={angle}
            clockwise
            fill={SERIES_COLORS[index % SERIES_COLORS.length]}
            stroke="#FFFFFF"
            strokeWidth={1}
            listening={false}
          />,
        )
        angle += sweep
      })
    }
  } else if (isBar) {
    const rowHeight = plotHeight / Math.max(1, categories.length)
    const barHeight = Math.max(2, Math.min(22, rowHeight * 0.72 / Math.max(1, series.length)))
    const minX = left + (0 - minValue) / range * plotWidth
    nodes.push(<Line key="zero-axis" points={[minX, top, minX, top + plotHeight]} stroke="#CBD5E1" strokeWidth={1} listening={false} />)
    categories.forEach((category, categoryIndex) => {
      const rowCenter = top + rowHeight * (categoryIndex + 0.5)
      nodes.push(
        <Text key={`category-${categoryIndex}`} x={0} y={rowCenter - 10} width={left - 6} height={20} text={category} fontFamily="Arial" fontSize={10} fill="#475569" align="right" verticalAlign="middle" ellipsis listening={false} />,
      )
      series.forEach((item, seriesIndex) => {
        const value = item.values[categoryIndex] || 0
        const valueX = left + (value - minValue) / range * plotWidth
        const startX = left + (0 - minValue) / range * plotWidth
        nodes.push(
          <Rect
            key={`bar-${categoryIndex}-${seriesIndex}`}
            x={Math.min(startX, valueX)}
            y={rowCenter - (series.length * barHeight + (series.length - 1) * 2) / 2 + seriesIndex * (barHeight + 2)}
            width={Math.max(1, Math.abs(valueX - startX))}
            height={barHeight}
            fill={SERIES_COLORS[seriesIndex % SERIES_COLORS.length]}
            listening={false}
          />,
        )
      })
    })
  } else {
    const baseline = <Line key="zero-axis" points={[left, zeroY, left + plotWidth, zeroY]} stroke="#CBD5E1" strokeWidth={1} listening={false} />
    nodes.push(baseline)
    columnSeries.forEach((item, seriesIndex) => {
      const barWidth = Math.max(2, Math.min(42, categoryWidth * 0.72 / Math.max(1, columnSeries.length)))
      categories.forEach((_, categoryIndex) => {
        const value = item.values[categoryIndex] || 0
        const valueTop = valueY(value)
        const groupWidth = barWidth * columnSeries.length
        const barX = left + categoryWidth * categoryIndex + (categoryWidth - groupWidth) / 2 + seriesIndex * barWidth
        nodes.push(
          <Rect
            key={`column-${seriesIndex}-${categoryIndex}`}
            x={barX}
            y={Math.min(valueTop, zeroY)}
            width={barWidth - 2}
            height={Math.max(1, Math.abs(zeroY - valueTop))}
            fill={SERIES_COLORS[seriesIndex % SERIES_COLORS.length]}
            listening={false}
          />,
        )
      })
    })
    lineSeries.forEach((item, seriesIndex) => {
      const points = item.values.map((value, index) => [
        left + categoryWidth * (index + 0.5),
        valueY(value),
      ]).flat()
      if (points.length >= 4) {
        nodes.push(
          <Line
            key={`line-${seriesIndex}`}
            points={points}
            stroke={SERIES_COLORS[(seriesIndex + columnSeries.length) % SERIES_COLORS.length]}
            strokeWidth={2}
            lineCap="round"
            lineJoin="round"
            listening={false}
          />,
        )
      }
      item.values.forEach((value, index) => {
        nodes.push(
          <Circle
            key={`point-${seriesIndex}-${index}`}
            x={left + categoryWidth * (index + 0.5)}
            y={valueY(value)}
            radius={3}
            fill={SERIES_COLORS[(seriesIndex + columnSeries.length) % SERIES_COLORS.length]}
            listening={false}
          />,
        )
      })
    })
    categories.forEach((category, index) => {
      nodes.push(
        <Text
          key={`category-${index}`}
          x={left + categoryWidth * index}
          y={height - bottom + 5}
          width={categoryWidth}
          height={bottom - 4}
          text={category}
          fontFamily="Arial"
          fontSize={10}
          fill="#475569"
          align="center"
          ellipsis
          listening={false}
        />,
      )
    })
  }

  if (chart?.legend) {
    let legendX = left
    series.forEach((item, index) => {
      const color = SERIES_COLORS[index % SERIES_COLORS.length]
      nodes.push(
        <Rect key={`legend-mark-${index}`} x={legendX} y={titleOffset} width={9} height={9} fill={color} listening={false} />,
        <Text key={`legend-text-${index}`} x={legendX + 13} y={titleOffset - 2} width={Math.max(32, Math.min(110, item.name.length * 7))} height={14} text={item.name} fontFamily="Arial" fontSize={10} fill="#475569" ellipsis listening={false} />,
      )
      legendX += 22 + Math.max(32, Math.min(110, item.name.length * 7))
    })
  }

  return (
    <Group
      id={id}
      x={x}
      y={y}
      width={width}
      height={height}
      rotation={rotation}
      draggable={draggable}
      onClick={onClick}
      onTap={onTap}
      onDragEnd={onDragEnd}
      onTransformEnd={onTransformEnd}
      ref={onNode}
    >
      <Rect width={width} height={height} fill="#FFFFFF" stroke="#64748B" strokeWidth={1} />
      {chart?.title && (
        <Text x={8} y={5} width={width - 16} height={22} text={chart.title} fontFamily="Arial" fontSize={14} fontStyle="bold" fill="#1E293B" listening={false} />
      )}
      {nodes}
    </Group>
  )
}

export { EditableChart }
