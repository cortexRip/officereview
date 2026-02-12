<template>
  <div class="word-viewer">
    <!-- 顶部工具条 -->
    <div class="word-toolbar">
      <div class="toolbar-left">
        <button class="tb-btn" @click="$emit('back')" title="返回">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><polyline points="15 18 9 12 15 6"/></svg>
        </button>
        <span class="word-filename">{{ fileName }}</span>
      </div>
      <div class="toolbar-center">
        <button class="tb-btn" :class="{ active: sidebarOpen }" @click="sidebarOpen = !sidebarOpen" title="目录导航">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round">
            <line x1="3" y1="6" x2="15" y2="6"/><line x1="3" y1="12" x2="21" y2="12"/><line x1="3" y1="18" x2="18" y2="18"/>
          </svg>
        </button>
        <div class="toolbar-divider"></div>
        <button class="tb-btn" @click="zoomOut" :disabled="zoom <= 50" title="缩小">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="5" y1="12" x2="19" y2="12"/></svg>
        </button>
        <span class="zoom-label">{{ zoom }}%</span>
        <button class="tb-btn" @click="zoomIn" :disabled="zoom >= 300" title="放大">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>
        </button>
        <button class="tb-btn" @click="resetZoom" title="重置缩放">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="9" x2="21" y2="9"/></svg>
        </button>
      </div>
      <div class="toolbar-right">
        <span class="page-label" v-if="pageCount > 0">共 {{ pageCount }} 页</span>
      </div>
    </div>

    <!-- 加载中 -->
    <div v-if="loading" class="word-loading">
      <div class="loading-spinner"><div class="spinner-ring"></div></div>
      <p>正在渲染文档...</p>
    </div>

    <!-- 主体区域 -->
    <div v-show="!loading" class="word-body">
      <!-- 目录侧边栏 -->
      <aside class="word-sidebar" :class="{ open: sidebarOpen }">
        <div class="sidebar-inner">
          <div class="sidebar-header">
            <span class="sidebar-title">文档目录</span>
            <button class="sidebar-close" @click="sidebarOpen = false">
              <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round">
                <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
              </svg>
            </button>
          </div>
          <div class="sidebar-list" v-if="headings.length > 0">
            <div
              v-for="(h, idx) in headings"
              :key="idx"
              class="outline-item"
              :class="{ active: activeHeadingIdx === idx }"
              :style="{ paddingLeft: (14 + (h.level - 1) * 18) + 'px' }"
              @click="scrollToHeading(idx)"
              :title="h.text"
            >
              <span class="outline-marker" :class="'level-' + h.level">
                <template v-if="h.level <= 2">▸</template>
                <template v-else>·</template>
              </span>
              <span class="outline-text">{{ h.text }}</span>
            </div>
          </div>
          <div class="sidebar-empty" v-else>
            <svg width="32" height="32" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5" opacity="0.3">
              <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/>
              <line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="13" y2="17"/>
            </svg>
            <span>未检测到标题</span>
          </div>
        </div>
      </aside>

      <!-- 文档渲染区域 -->
      <div class="word-scroll-area" ref="scrollArea" @scroll="onDocScroll">
        <div class="word-zoom-wrapper" :style="zoomWrapperStyle">
          <div ref="docContainer" class="word-body-container"></div>
        </div>
      </div>
    </div>

    <!-- 样式容器 -->
    <div ref="styleContainer" style="display:none;"></div>
  </div>
</template>

<script setup lang="ts">
import { ref, computed, onMounted, nextTick } from 'vue'

interface HeadingItem {
  text: string
  level: number
  element: HTMLElement
}

const props = defineProps<{
  file: File
  fileName: string
}>()

defineEmits<{ back: [] }>()

const docContainer = ref<HTMLElement | null>(null)
const styleContainer = ref<HTMLElement | null>(null)
const scrollArea = ref<HTMLElement | null>(null)
const loading = ref(true)
const zoom = ref(100)
const sidebarOpen = ref(true)
const headings = ref<HeadingItem[]>([])
const activeHeadingIdx = ref(-1)
const pageCount = ref(0)

const zoomWrapperStyle = computed(() => ({
  transform: `scale(${zoom.value / 100})`,
  transformOrigin: 'top center',
}))

onMounted(async () => {
  await renderDoc()
})

async function renderDoc() {
  loading.value = true
  try {
    const { renderAsync } = await import('docx-preview')
    const arrayBuffer = await props.file.arrayBuffer()
    if (!docContainer.value) return

    await renderAsync(arrayBuffer, docContainer.value, styleContainer.value!, {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: true,
      ignoreLastRenderedPageBreak: false,
      experimental: true,
      trimXmlDeclaration: true,
      useBase64URL: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
    })

    await nextTick()

    // 渲染完成后强制修复边距
    fixPagePadding()
    extractHeadings()
    countPages()
  } catch (e: any) {
    console.error('Word渲染失败:', e)
    if (docContainer.value) {
      docContainer.value.innerHTML = `<div style="padding:40px;color:#f87171;font-size:14px;">
        文档渲染失败: ${e.message || '未知错误'}</div>`
    }
  } finally {
    loading.value = false
  }
}

/**
 * 强制修复页面边距：docx-preview 使用 inline style 设置 padding，
 * 如果文档的页边距太小，直接通过 JS 修改 inline style 保证最小边距
 */
function fixPagePadding() {
  if (!docContainer.value) return
  const sections = docContainer.value.querySelectorAll('section.docx')
  const MIN_LR = 72  // 最小左右边距 (px) ≈ 1.9cm
  const MIN_TB = 56   // 最小上下边距 (px) ≈ 1.5cm

  sections.forEach(sec => {
    const el = sec as HTMLElement
    const pl = parseFloat(el.style.paddingLeft) || 0
    const pr = parseFloat(el.style.paddingRight) || 0
    const pt = parseFloat(el.style.paddingTop) || 0
    const pb = parseFloat(el.style.paddingBottom) || 0

    if (pl < MIN_LR) el.style.paddingLeft = MIN_LR + 'px'
    if (pr < MIN_LR) el.style.paddingRight = MIN_LR + 'px'
    if (pt < MIN_TB) el.style.paddingTop = MIN_TB + 'px'
    if (pb < MIN_TB) el.style.paddingBottom = MIN_TB + 'px'
  })
}

/**
 * 从渲染后的 DOM 中提取标题，用于生成文档目录
 */
function extractHeadings() {
  if (!docContainer.value) return
  const items: HeadingItem[] = []

  // 先收集所有段落元素及其 class 信息
  const allParagraphs = docContainer.value.querySelectorAll('p[class]')

  // 输出调试信息帮助排查
  const classSet = new Set<string>()
  allParagraphs.forEach(p => {
    p.classList.forEach(c => classSet.add(c))
  })
  console.log('[WordViewer] 所有段落class:', Array.from(classSet))

  // === 策略 1: 匹配 docx-preview 的 heading class ===
  // class 格式: docx_{escapeClassName(styleId)}
  // 常见: docx_heading1-9, docx_title, docx_subtitle, docx_toc-heading
  // 也可能: docx_1, docx_2 等 (中文Word的heading styleId有时是纯数字)
  allParagraphs.forEach(p => {
    const el = p as HTMLElement
    const text = el.textContent?.trim()
    if (!text) return

    let matchedLevel = 0
    const clsList = Array.from(el.classList)

    for (const cls of clsList) {
      const lower = cls.toLowerCase()

      // docx_heading1 ~ docx_heading9
      let m = lower.match(/^docx_heading(\d)$/)
      if (m) { matchedLevel = parseInt(m[1]); break }

      // docx_1 ~ docx_9 (some Chinese docs)
      m = lower.match(/^docx_(\d)$/)
      if (m) { matchedLevel = parseInt(m[1]); break }

      // heading1 ~ heading9 (without prefix)
      m = lower.match(/^heading(\d)$/)
      if (m) { matchedLevel = parseInt(m[1]); break }

      // docx_title
      if (lower === 'docx_title' || lower === 'title') { matchedLevel = 1; break }

      // docx_subtitle
      if (lower === 'docx_subtitle' || lower === 'subtitle') { matchedLevel = 2; break }

      // 包含 heading 关键词
      m = lower.match(/heading[_-]?(\d)/i)
      if (m) { matchedLevel = parseInt(m[1]); break }

      // 中文标题类名
      if (lower.includes('标题') || lower.includes('biāotí')) {
        m = lower.match(/(\d)/)
        matchedLevel = m ? parseInt(m[1]) : 1
        break
      }

      // TOC heading
      if (lower.includes('toc')) { matchedLevel = 1; break }
    }

    if (matchedLevel > 0 && matchedLevel <= 6) {
      items.push({ text, level: matchedLevel, element: el })
    }
  })

  // === 策略 2: 查找 h1-h6 标签 ===
  if (items.length === 0) {
    const hTags = docContainer.value.querySelectorAll('h1, h2, h3, h4, h5, h6')
    hTags.forEach(el => {
      const text = (el as HTMLElement).textContent?.trim()
      if (!text) return
      items.push({ text, level: parseInt(el.tagName[1]), element: el as HTMLElement })
    })
  }

  // === 策略 3: 视觉特征检测 — 大号加粗段落 ===
  if (items.length === 0) {
    const allP = docContainer.value.querySelectorAll('section.docx p')
    allP.forEach(p => {
      const el = p as HTMLElement
      const text = el.textContent?.trim()
      if (!text || text.length > 120 || text.length < 2) return

      // 检查段落内的 span 的样式
      const spans = el.querySelectorAll('span')
      let maxFontSize = 0
      let isBold = false

      if (spans.length > 0) {
        spans.forEach(span => {
          const s = window.getComputedStyle(span)
          const fs = parseFloat(s.fontSize) || 0
          if (fs > maxFontSize) maxFontSize = fs
          const fw = parseInt(s.fontWeight) || 400
          if (fw >= 600 || s.fontWeight === 'bold') isBold = true
        })
      } else {
        const s = window.getComputedStyle(el)
        maxFontSize = parseFloat(s.fontSize) || 0
        const fw = parseInt(s.fontWeight) || 400
        isBold = fw >= 600 || s.fontWeight === 'bold'
      }

      if (isBold && maxFontSize >= 15) {
        let level = 3
        if (maxFontSize >= 24) level = 1
        else if (maxFontSize >= 18) level = 2
        items.push({ text, level, element: el })
      }
    })
  }

  // === 策略 4: 用文本特征检测中文标题 ===
  // 匹配 "一、", "1.", "1.1", "第X章" 等格式
  if (items.length === 0) {
    const allP = docContainer.value.querySelectorAll('section.docx p')
    allP.forEach(p => {
      const el = p as HTMLElement
      const text = el.textContent?.trim()
      if (!text || text.length > 80 || text.length < 2) return

      // 检测中文编号标题
      const isChapterTitle = /^(第[一二三四五六七八九十百千\d]+[章节篇部]|[一二三四五六七八九十]+[、，,.]|附录\s*[A-Z一二三四五六七八九十])/.test(text)
      const isNumberTitle = /^\d+(\.\d+)*\s+\S/.test(text) && text.length < 50

      if (isChapterTitle || isNumberTitle) {
        // 检查是否有加粗或者字体较大
        const spans = el.querySelectorAll('span')
        let isBoldOrLarge = false
        if (spans.length > 0) {
          spans.forEach(span => {
            const s = window.getComputedStyle(span)
            const fs = parseFloat(s.fontSize) || 0
            const fw = parseInt(s.fontWeight) || 400
            if (fw >= 600 || s.fontWeight === 'bold' || fs >= 14) isBoldOrLarge = true
          })
        }
        if (!isBoldOrLarge) {
          const s = window.getComputedStyle(el)
          const fs = parseFloat(s.fontSize) || 0
          const fw = parseInt(s.fontWeight) || 400
          if (fw >= 600 || s.fontWeight === 'bold' || fs >= 14) isBoldOrLarge = true
        }

        if (isBoldOrLarge) {
          let level = 2
          if (isChapterTitle && /^(第[一二三四五六七八九十百千\d]+[章篇部]|[一二三四五六七八九十]+[、])/.test(text)) level = 1
          if (isNumberTitle) {
            const dotCount = (text.match(/\./g) || []).length
            level = Math.min(dotCount + 1, 4)
          }
          items.push({ text, level, element: el })
        }
      }
    })
  }

  console.log('[WordViewer] 提取到标题:', items.length, items.map(h => `[L${h.level}] ${h.text.substring(0, 30)}`))

  headings.value = items
  if (items.length === 0) {
    sidebarOpen.value = false
  }
}

function countPages() {
  if (!docContainer.value) return
  const pages = docContainer.value.querySelectorAll('section.docx')
  pageCount.value = pages.length
}

function scrollToHeading(idx: number) {
  const h = headings.value[idx]
  if (!h || !scrollArea.value) return
  activeHeadingIdx.value = idx

  const areaRect = scrollArea.value.getBoundingClientRect()
  const elRect = h.element.getBoundingClientRect()

  scrollArea.value.scrollTo({
    top: scrollArea.value.scrollTop + (elRect.top - areaRect.top) - 24,
    behavior: 'smooth'
  })
}

function onDocScroll() {
  if (headings.value.length === 0 || !scrollArea.value) return
  const areaRect = scrollArea.value.getBoundingClientRect()
  const threshold = areaRect.top + 80

  let activeIdx = -1
  for (let i = 0; i < headings.value.length; i++) {
    const rect = headings.value[i].element.getBoundingClientRect()
    if (rect.top <= threshold) activeIdx = i
  }
  activeHeadingIdx.value = activeIdx
}

function zoomIn() { zoom.value = Math.min(zoom.value + 10, 300) }
function zoomOut() { zoom.value = Math.max(zoom.value - 10, 50) }
function resetZoom() { zoom.value = 100 }
</script>

<style scoped>
.word-viewer {
  display: flex;
  flex-direction: column;
  height: 100%;
  background: var(--bg-primary);
}

.word-toolbar {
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
.toolbar-left, .toolbar-center, .toolbar-right { display: flex; align-items: center; gap: 8px; }
.toolbar-divider { width: 1px; height: 20px; background: var(--border-color); margin: 0 2px; }

.word-filename {
  font-size: 13px; color: var(--text-secondary);
  max-width: 300px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
}
.page-label {
  font-size: 12px; color: var(--text-muted);
  padding: 2px 10px; background: var(--bg-tertiary); border-radius: 10px;
}

.tb-btn {
  display: flex; align-items: center; justify-content: center;
  width: 32px; height: 32px; border: none;
  background: transparent; color: var(--text-secondary);
  border-radius: 6px; cursor: pointer; transition: all 0.15s;
}
.tb-btn:hover:not(:disabled) { background: var(--bg-surface); color: var(--text-primary); }
.tb-btn:disabled { opacity: 0.3; cursor: not-allowed; }
.tb-btn.active { background: var(--accent-bg); color: var(--accent); }
.zoom-label { font-size: 12px; color: var(--text-muted); min-width: 40px; text-align: center; }

/* 加载 */
.word-loading {
  flex: 1; display: flex; flex-direction: column;
  align-items: center; justify-content: center; gap: 16px;
  color: var(--text-muted); font-size: 14px;
}
.loading-spinner { position: relative; width: 36px; height: 36px; }
.spinner-ring {
  position: absolute; inset: 0; border: 3px solid transparent;
  border-top-color: var(--accent); border-radius: 50%; animation: spin 1s linear infinite;
}
@keyframes spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }

/* 主体 */
.word-body { flex: 1; display: flex; overflow: hidden; }

/* 侧边栏 */
.word-sidebar {
  width: 0; flex-shrink: 0; overflow: hidden;
  transition: width 0.28s cubic-bezier(0.4, 0, 0.2, 1);
  background: var(--bg-secondary); border-right: 1px solid var(--border-color);
}
.word-sidebar.open { width: 280px; }
.sidebar-inner { width: 280px; height: 100%; display: flex; flex-direction: column; }

.sidebar-header {
  display: flex; align-items: center; justify-content: space-between;
  padding: 14px 16px 12px; border-bottom: 1px solid var(--border-color); flex-shrink: 0;
}
.sidebar-title { font-size: 13px; font-weight: 600; color: var(--text-primary); }

.sidebar-close {
  display: flex; align-items: center; justify-content: center;
  width: 24px; height: 24px; border: none; background: transparent;
  color: var(--text-muted); border-radius: 4px; cursor: pointer; transition: all 0.15s;
}
.sidebar-close:hover { background: var(--bg-surface); color: var(--text-primary); }

.sidebar-list { flex: 1; overflow-y: auto; padding: 6px 0; }

.outline-item {
  display: flex; align-items: flex-start; gap: 6px;
  padding: 6px 14px; padding-right: 12px; cursor: pointer;
  transition: all 0.12s; border-left: 2px solid transparent; min-height: 30px;
}
.outline-item:hover { background: var(--bg-tertiary); }
.outline-item.active { background: var(--accent-bg); border-left-color: var(--accent); }

.outline-marker {
  flex-shrink: 0; font-size: 10px; line-height: 18px;
  color: var(--text-muted); width: 12px; text-align: center;
}
.outline-marker.level-1 { color: var(--accent); font-size: 12px; }
.outline-marker.level-2 { color: var(--accent-hover); }

.outline-text {
  font-size: 12.5px; color: var(--text-secondary);
  overflow: hidden; text-overflow: ellipsis; white-space: nowrap; line-height: 18px;
}
.outline-item.active .outline-text { color: var(--accent); font-weight: 500; }

.sidebar-empty {
  flex: 1; display: flex; flex-direction: column;
  align-items: center; justify-content: center; gap: 8px;
  color: var(--text-muted); font-size: 12px;
}

/* 文档滚动区域 */
.word-scroll-area { flex: 1; overflow: auto; background: #e8e8e8; }
.word-zoom-wrapper { min-height: 100%; }
.word-body-container { background: transparent; }

@media (max-width: 768px) {
  .word-sidebar.open { width: 220px; }
  .sidebar-inner { width: 220px; }
}
</style>

<!-- docx-preview 全局样式 -->
<style>
.docx-wrapper {
  background: #e8e8e8 !important;
  padding: 30px 20px !important;
  display: flex !important;
  flex-direction: column !important;
  align-items: center !important;
  min-height: 100%;
}

.docx-wrapper > section.docx {
  background: #fff !important;
  box-shadow: 0 1px 4px rgba(0,0,0,0.12), 0 4px 16px rgba(0,0,0,0.08) !important;
  margin-bottom: 20px !important;
  border-radius: 1px;
}

.docx-wrapper > section.docx table { max-width: 100%; word-break: break-word; }
.docx-wrapper > section.docx img { max-width: 100%; height: auto; }
</style>
