import { beforeEach, describe, expect, it } from 'vitest'
import { useProjectStore } from './projectStore'
import type { ProjectData } from '../types/project'

const project: ProjectData = {
  id: 'p-1',
  name: 'Test',
  slideWidth: 1280,
  slideHeight: 720,
  slides: [
    {
      id: 's-1',
      index: 1,
      elements: [
        {
          id: 'e-1',
          type: 'text',
          x: 10,
          y: 20,
          width: 200,
          height: 40,
          rotation: 0,
          zIndex: 0,
          groupId: null,
          locked: false,
          style: { fill: '#111827', fontSize: 18 },
          dataBinding: null,
          text: 'Revenue',
        },
      ],
    },
  ],
}

describe('projectStore', () => {
  beforeEach(() => {
    useProjectStore.setState({
      project,
      slideIndex: 0,
      selectedId: null,
    })
  })

  it('updates canonical element dimensions without mutating the source project', () => {
    const source = useProjectStore.getState().project
    useProjectStore.getState().updateElement('e-1', { width: 320, height: 64 })

    const updated = useProjectStore.getState().project
    expect(updated?.slides[0].elements[0].width).toBe(320)
    expect(updated?.slides[0].elements[0].height).toBe(64)
    expect(source?.slides[0].elements[0].width).toBe(200)
  })

  it('adds a new element only to the active slide', () => {
    const element = {
      id: 'e-2',
      type: 'text' as const,
      x: 30,
      y: 40,
      width: 240,
      height: 72,
      rotation: 0,
      zIndex: 1,
      groupId: null,
      locked: false,
      style: { fill: '#111827', fontSize: 18 },
      dataBinding: null,
      text: 'New text',
    }

    useProjectStore.getState().addElement(element)

    expect(useProjectStore.getState().project?.slides[0].elements).toHaveLength(2)
    expect(useProjectStore.getState().project?.slides[0].elements[1]).toEqual(element)
  })
})
