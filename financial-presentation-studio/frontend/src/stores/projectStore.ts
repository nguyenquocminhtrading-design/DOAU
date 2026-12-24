import { create } from 'zustand'
import type { ElementData, ProjectData } from '../types/project'

type ProjectStore = {
  project: ProjectData | null
  slideIndex: number
  selectedId: string | null
  setProject: (project: ProjectData | null) => void
  setSlideIndex: (index: number | ((current: number) => number)) => void
  setSelectedId: (id: string | null) => void
  updateElement: (id: string, patch: Partial<ElementData>) => void
  addElement: (element: ElementData) => void
}

export const useProjectStore = create<ProjectStore>((set) => ({
  project: null,
  slideIndex: 0,
  selectedId: null,
  setProject: (project) => set({ project }),
  setSlideIndex: (slideIndex) =>
    set((state) => ({
      slideIndex: typeof slideIndex === 'function' ? slideIndex(state.slideIndex) : slideIndex,
    })),
  setSelectedId: (selectedId) => set({ selectedId }),
  updateElement: (id, patch) =>
    set((state) => {
      if (!state.project) return state
      return {
        project: {
          ...state.project,
          slides: state.project.slides.map((slide, index) =>
            index === state.slideIndex
              ? {
                  ...slide,
                  elements: slide.elements.map((element) =>
                    element.id === id ? { ...element, ...patch } : element,
                  ),
                }
              : slide,
          ),
        },
      }
    }),
  addElement: (element) =>
    set((state) => {
      if (!state.project) return state
      return {
        project: {
          ...state.project,
          slides: state.project.slides.map((slide, index) =>
            index === state.slideIndex
              ? { ...slide, elements: [...slide.elements, element] }
              : slide,
          ),
        },
      }
    }),
}))
