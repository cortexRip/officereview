<template>
  <div class="pdf-viewer" ref="viewerRoot">
    <!-- 顶部工具条 -->
    <div class="pdf-toolbar">
      <div class="toolbar-left">
        <button class="tb-btn" @click="$emit('back')" title="返回">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><polyline points="15 18 9 12 15 6"/></svg>
        </button>
        <span class="pdf-filename">{{ fileName }}</span>
      </div>
      <div class="toolbar-center">
        <button class="tb-btn" :disabled="currentPage <= 1" @click="goToPage(currentPage - 1)">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><polyline points="18 15 12 9 6 15"/></svg>
        </button>
        <div class="page-info">
          <input class="page-num-input" type="number" :value="currentPage" :min="1" :max="totalPages"
            @change="handlePageInput" @keydown.enter="($event.target as HTMLInputElement).blur()" />
          <span class="page-sep">/</span>
          <span class="page-total">{{ totalPages }}</span>
        </div>
        <button class="tb-btn" :disabled="currentPage >= totalPages" @click="goToPage(currentPage + 1)">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><polyline points="6 9 12 15 18 9"/></svg>
        </button>
        <div class="toolbar-divider"></div>
        <button class="tb-btn" @click="zoomOut" :disabled="scale <= 0.25" title="缩小">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="5" y1="12" x2="19" y2="12"/></svg>
        </button>
        <span class="zoom-label">{{ Math.round(scale * 100) }}%</span>
        <button class="tb-btn" @click="zoomIn" :disabled="scale >= 5" title="放大">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>
        </button>
        <button class="tb-btn" @click="fitWidth" title="适合宽度">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="9" y1="3" x2="9" y2="21"/><line x1="15" y1="3" x2="15" y2="21"/></svg>
        </button>
      </div>
      <div class="toolbar-right"></div>
    </div>

    <!-- 加载中 -->
    <div v-if="isLoading" class="pdf-loading">
      <div class="loading-spinner">
        <div class="spinner-ring"></div>
      </div>
      <p>正在加载 PDF...</p>
    </div>

    <!-- PDF 页面滚动区域 -->
    <div v-show="!isLoading" class="pdf-scroll-area" ref="scrollArea" @scroll="onScroll">
      <div class="pdf-pages">
        <div
          v-for="pg in pageInfoList"
          :key="pg.pageNum"
          class="pdf-page-wrapper"
          :ref="el => setPageRef(pg.pageNum, el as HTMLElement)"
          :data-page="pg.pageNum"
          :style="{
            width: pg.displayWidth * scale + 'px',
            height: pg.displayHeight * scale + 'px'
          }"
        >
          <canvas
            :ref="el => setCanvasRef(pg.pageNum, el as HTMLCanvasElement)"
            class="pdf-canvas"
          ></canvas>
        </div>
      </div>
    </div>
  </div>
</template>

<script setup lang="ts">
import { ref, reactive, onMounted, onUnmounted, nextTick } from 'vue'

interface PageInfo {
  pageNum: number
  // 原始尺寸（scale=1 时的像素尺寸，已计入 rotation）
  displayWidth: number
  displayHeight: number
}

const props = defineProps<{
  file: File
  fileName: string
}>()

defineEmits<{ back: [] }>()

const viewerRoot = ref<HTMLElement | null>(null)
const scrollArea = ref<HTMLElement | null>(null)

const pageRefMap: Record<number, HTMLElement> = {}
const canvasRefMap: Record<number, HTMLCanvasElement> = {}

function setPageRef(pageNum: number, el: HTMLElement | null) {
  if (el) pageRefMap[pageNum] = el
}
function setCanvasRef(pageNum: number, el: HTMLCanvasElement | null) {
  if (el) canvasRefMap[pageNum] = el
}

const totalPages = ref(0)
const currentPage = ref(1)
const scale = ref(1)
const isLoading = ref(true)
const pageInfoList = ref<PageInfo[]>([])

// 跟踪已渲染的 page+scale 组合，避免重复绘制
const renderedKeys = new Set<string>()

let pdfDoc: any = null
let pdfjsLib: any = null
// 存储每页的 PDF page 对象缓存
const pageCache: Record<number, any> = {}

onMounted(async () => {
  await loadPdf()
  window.addEventListener('keydown', handleKeydown)
})

onUnmounted(() => {
  window.removeEventListener('keydown', handleKeydown)
  pdfDoc?.destroy()
  pdfDoc = null
})

async function loadPdf() {
  isLoading.value = true

  try {
    pdfjsLib = await import('pdfjs-dist')

    // 设置 worker
    pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
      'pdfjs-dist/build/pdf.worker.min.mjs',
      import.meta.url
    ).toString()

    const arrayBuffer = await props.file.arrayBuffer()
    pdfDoc = await pdfjsLib.getDocument({ data: arrayBuffer }).promise
    totalPages.value = pdfDoc.numPages

    // 预读所有页面的尺寸信息
    const infos: PageInfo[] = []
    for (let i = 1; i <= pdfDoc.numPages; i++) {
      const page = await pdfDoc.getPage(i)
      pageCache[i] = page
      // getViewport scale=1 获取该页在不缩放时的像素尺寸（已包含页面自带 rotation）
      const vp = page.getViewport({ scale: 1 })
      infos.push({
        pageNum: i,
        displayWidth: vp.width,
        displayHeight: vp.height,
      })
    }
    pageInfoList.value = infos

    await nextTick()

    // 默认 200% 缩放
    scale.value = 2

    isLoading.value = false
    await nextTick()

    // 渲染所有可见页面
    await renderAllPages()
  } catch (e: any) {
    console.error('PDF加载失败:', e)
    isLoading.value = false
  }
}

function calcFitWidthScale() {
  if (!scrollArea.value || pageInfoList.value.length === 0) return
  // 取所有页面中最宽的
  const maxW = Math.max(...pageInfoList.value.map(p => p.displayWidth))
  const availWidth = scrollArea.value.clientWidth - 48
  if (availWidth > 0 && maxW > 0) {
    scale.value = Math.round((availWidth / maxW) * 100) / 100
  }
}

async function renderPage(pageNum: number) {
  const key = `${pageNum}-${scale.value}`
  if (renderedKeys.has(key)) return

  const canvas = canvasRefMap[pageNum]
  if (!canvas) return

  // 获取缓存的 page 或重新获取
  let page = pageCache[pageNum]
  if (!page) {
    page = await pdfDoc.getPage(pageNum)
    pageCache[pageNum] = page
  }

  const dpr = window.devicePixelRatio || 1
  // 实际渲染用高分辨率
  const renderViewport = page.getViewport({ scale: scale.value * dpr })
  // 显示尺寸
  const displayViewport = page.getViewport({ scale: scale.value })

  canvas.width = renderViewport.width
  canvas.height = renderViewport.height
  canvas.style.width = displayViewport.width + 'px'
  canvas.style.height = displayViewport.height + 'px'

  const ctx = canvas.getContext('2d')!
  ctx.clearRect(0, 0, canvas.width, canvas.height)

  try {
    await page.render({ canvasContext: ctx, viewport: renderViewport }).promise
    renderedKeys.add(key)
  } catch (e) {
    console.warn(`渲染第 ${pageNum} 页失败:`, e)
  }
}

async function renderAllPages() {
  // 对于少量页面(≤20)直接全部渲染，大文件用懒加载
  if (totalPages.value <= 20) {
    for (let p = 1; p <= totalPages.value; p++) {
      await renderPage(p)
    }
  } else {
    await renderVisiblePages()
  }
}

async function renderVisiblePages() {
  if (!scrollArea.value || totalPages.value === 0) return

  const areaRect = scrollArea.value.getBoundingClientRect()
  const buffer = areaRect.height // 上下各预渲染一屏

  for (let p = 1; p <= totalPages.value; p++) {
    const wrapper = pageRefMap[p]
    if (!wrapper) continue
    const wr = wrapper.getBoundingClientRect()
    if (wr.bottom >= areaRect.top - buffer && wr.top <= areaRect.bottom + buffer) {
      await renderPage(p)
    }
  }
}

function onScroll() {
  updateCurrentPage()
  // 大文件才需要懒加载
  if (totalPages.value > 20) {
    renderVisiblePages()
  }
}

function updateCurrentPage() {
  if (!scrollArea.value) return
  const areaRect = scrollArea.value.getBoundingClientRect()
  const midY = areaRect.top + areaRect.height * 0.35

  for (let p = 1; p <= totalPages.value; p++) {
    const wrapper = pageRefMap[p]
    if (!wrapper) continue
    const wr = wrapper.getBoundingClientRect()
    if (wr.top <= midY && wr.bottom > areaRect.top) {
      currentPage.value = p
    }
  }
}

function goToPage(page: number) {
  if (page < 1 || page > totalPages.value) return
  currentPage.value = page
  const wrapper = pageRefMap[page]
  wrapper?.scrollIntoView({ behavior: 'smooth', block: 'start' })
}

function handlePageInput(e: Event) {
  const target = e.target as HTMLInputElement
  const val = parseInt(target.value)
  if (val >= 1 && val <= totalPages.value) {
    goToPage(val)
  } else {
    target.value = String(currentPage.value)
  }
}

function zoomIn() {
  changeScale(Math.min(scale.value * 1.25, 5))
}

function zoomOut() {
  changeScale(Math.max(scale.value / 1.25, 0.25))
}

function fitWidth() {
  calcFitWidthScale()
  reRenderAll()
}

function changeScale(newScale: number) {
  scale.value = Math.round(newScale * 100) / 100
  reRenderAll()
}

function reRenderAll() {
  renderedKeys.clear()
  nextTick(() => {
    renderAllPages()
  })
}

function handleKeydown(e: KeyboardEvent) {
  if (e.ctrlKey && (e.key === '=' || e.key === '+')) { e.preventDefault(); zoomIn() }
  if (e.ctrlKey && e.key === '-') { e.preventDefault(); zoomOut() }
  if (e.ctrlKey && e.key === '0') { e.preventDefault(); fitWidth() }
}
</script>

<style scoped>
.pdf-viewer {
  display: flex;
  flex-direction: column;
  height: 100%;
  background: var(--bg-primary);
}

.pdf-toolbar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  height: 48px;
  padding: 0 16px;
  background: var(--bg-secondary);
  border-bottom: 1px solid var(--border-color);
  flex-shrink: 0;
  z-index: 10;
}

.toolbar-left, .toolbar-center, .toolbar-right {
  display: flex;
  align-items: center;
  gap: 8px;
}
.toolbar-center { gap: 6px; }

.pdf-filename {
  font-size: 13px;
  color: var(--text-secondary);
  max-width: 200px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.tb-btn {
  display: flex;
  align-items: center;
  justify-content: center;
  width: 32px;
  height: 32px;
  border: none;
  background: transparent;
  color: var(--text-secondary);
  border-radius: 6px;
  cursor: pointer;
  transition: all 0.15s;
}
.tb-btn:hover:not(:disabled) { background: var(--bg-surface); color: var(--text-primary); }
.tb-btn:disabled { opacity: 0.3; cursor: not-allowed; }

.toolbar-divider {
  width: 1px;
  height: 20px;
  background: var(--border-color);
  margin: 0 4px;
}

.page-info {
  display: flex;
  align-items: center;
  gap: 4px;
  font-size: 13px;
  color: var(--text-secondary);
}

.page-num-input {
  width: 44px;
  height: 28px;
  text-align: center;
  border: 1px solid var(--border-color);
  background: var(--bg-tertiary);
  color: var(--text-primary);
  border-radius: 4px;
  font-size: 13px;
  outline: none;
  -moz-appearance: textfield;
}
.page-num-input::-webkit-outer-spin-button,
.page-num-input::-webkit-inner-spin-button { -webkit-appearance: none; margin: 0; }
.page-num-input:focus { border-color: var(--accent); }

.page-sep { color: var(--text-muted); }
.page-total { color: var(--text-muted); }

.zoom-label {
  font-size: 12px;
  color: var(--text-muted);
  min-width: 40px;
  text-align: center;
}

.pdf-loading {
  flex: 1;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 16px;
  color: var(--text-muted);
  font-size: 14px;
}
.loading-spinner { position: relative; width: 36px; height: 36px; }
.spinner-ring {
  position: absolute; inset: 0;
  border: 3px solid transparent; border-top-color: var(--accent);
  border-radius: 50%; animation: spin 1s linear infinite;
}
@keyframes spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }

.pdf-scroll-area {
  flex: 1;
  overflow: auto;
  background: #525264;
}

.pdf-pages {
  display: flex;
  flex-direction: column;
  align-items: center;
  padding: 20px 0;
  gap: 12px;
}

.pdf-page-wrapper {
  position: relative;
  background: #fff;
  box-shadow: 0 2px 12px rgba(0,0,0,0.25);
  overflow: hidden;
}

.pdf-canvas {
  display: block;
}
</style>
