import Konva from 'konva'
import type { ProjectData } from '../types/project'

export type TextMeasurement = {
  overflow: boolean
  lines: number
  contentHeight: number
}

export async function measureTextLayout(project: ProjectData): Promise<Record<string, TextMeasurement>> {
  await document.fonts.ready
  const measurements: Record<string, TextMeasurement> = {}
  for (const slide of project.slides) {
    for (const element of slide.elements) {
      if (element.type !== 'text' || !element.text) continue

      const style = element.style
      const fontSize = (Number(style.fontSize) || 18) * (96 / 72)
      const padding = Math.max(
        style.marginLeft || 0,
        style.marginRight || 0,
        style.marginTop || 0,
        style.marginBottom || 0,
      )
      const textNode = new Konva.Text({
        text: element.text,
        width: element.width,
        fontFamily: style.fontFamily || 'Arial',
        fontSize,
        fontStyle: `${style.bold ? 'bold ' : ''}${style.italic ? 'italic' : ''}`.trim(),
        align: style.textAlign || 'left',
        verticalAlign: style.verticalAlign === 'bottom'
          ? 'bottom'
          : style.verticalAlign === 'top' ? 'top' : 'middle',
        padding,
        wrap: 'word',
      })
      const lines = textNode.textArr.length
      const contentHeight = textNode.height()
      const widestLine = Math.max(0, ...textNode.textArr.map((line) => line.width))
      const availableWidth = Math.max(1, element.width - padding * 2)
      measurements[element.id] = {
        overflow: widestLine > availableWidth + 1 || contentHeight > element.height + 1,
        lines,
        contentHeight,
      }
      textNode.destroy()
    }
  }
  return measurements
}
