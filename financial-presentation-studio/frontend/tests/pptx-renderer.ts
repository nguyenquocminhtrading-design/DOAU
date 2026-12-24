import { Presentation } from 'pptx-wasm'

const fileInput = document.querySelector<HTMLInputElement>('#pptx-file')
const slideInput = document.querySelector<HTMLSelectElement>('#slide-index')
const status = document.querySelector<HTMLOutputElement>('#render-status')
const canvas = document.querySelector<HTMLCanvasElement>('#slide-canvas')
let deck: Presentation | null = null

if (!fileInput || !slideInput || !status || !canvas) {
  throw new Error('PPTX visual comparison page is missing required controls.')
}

async function renderSlide() {
  if (!deck) return
  status.dataset.ready = 'false'
  try {
    const slideNumber = Math.min(deck.slideCount, Math.max(1, Number(slideInput.value)))
    slideInput.value = String(slideNumber)
    const slideIndex = slideNumber - 1
    const result = await deck.render(slideIndex, canvas, {
      width: 1280,
      height: 720,
      dpr: 1,
      fit: 'fill',
    })
    if (result.complete) {
      status.dataset.ready = 'true'
      status.dataset.slideIndex = String(slideIndex + 1)
      status.textContent = `Rendered ${deck.slideCount} slides`
    } else {
      status.textContent = 'Waiting for images'
      const unsubscribe = deck.onAssetsReady(() => {
        unsubscribe()
        void renderSlide()
      })
    }
  } catch (caught) {
    status.dataset.error = 'true'
    status.textContent = caught instanceof Error ? caught.message : String(caught)
  }
}

fileInput.addEventListener('change', async () => {
  const file = fileInput.files?.[0]
  if (!file) return
  status.dataset.error = 'false'
  status.dataset.ready = 'false'
  status.textContent = 'Loading PPTX'
  deck?.destroy()
  deck = await Presentation.open(file, { useEmbeddedFonts: false })
  await renderSlide()
})

slideInput.addEventListener('change', () => { void renderSlide() })
