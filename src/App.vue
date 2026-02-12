<template>
  <div class="app" :class="{ 'has-file': !!fileType }">
    <!-- 顶部导航栏 (仅PPT模式显示) -->
    <header class="app-header" v-show="!isSlideshow && (fileType === 'pptx' || !fileType)">
      <div class="header-left">
        <div class="logo">
          <svg width="28" height="28" viewBox="0 0 32 32" fill="none">
            <rect width="32" height="32" rx="7" fill="#4f6ef7"/>
            <text x="16" y="22" text-anchor="middle" fill="white" font-size="16" font-weight="bold" font-family="Arial">D</text>
          </svg>
          <span class="logo-text">文档预览</span>
        </div>
      </div>
      <div class="header-center" v-if="presentation">
        <span class="file-name">{{ fileName }}</span>
        <span class="slide-info">{{ currentSlideIndex + 1 }} / {{ presentation.slides.length }}</span>
      </div>
      <div class="header-right">
        <button v-if="presentation" class="btn-icon" @click="startSlideshow" title="放映 (F5)">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
            <polygon points="5 3 19 12 5 21 5 3" fill="currentColor" stroke="none"/>
          </svg>
        </button>
        <button v-if="presentation" class="btn-icon" @click="resetFile" title="重新上传">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
            <path d="M3 12a9 9 0 1 1 3.5 7.1" stroke-linecap="round"/>
            <polyline points="3 3 3 12 12 12" stroke-linecap="round" stroke-linejoin="round"/>
          </svg>
        </button>
      </div>
    </header>

    <!-- 上传页面 -->
    <div v-if="!fileType && !loading" class="upload-page">
      <div class="upload-area"
        :class="{ 'drag-over': isDragOver }"
        @dragover.prevent="isDragOver = true"
        @dragleave.prevent="isDragOver = false"
        @drop.prevent="handleDrop"
        @click="triggerUpload"
      >
        <input
          ref="fileInput"
          type="file"
          accept=".pptx,.ppt,.docx,.doc,.pdf"
          @change="handleFileChange"
          hidden
        />
        <div class="upload-icon">
          <svg width="64" height="64" viewBox="0 0 80 80" fill="none">
            <rect x="8" y="12" width="64" height="56" rx="6" fill="#e8ecff" stroke="#4f6ef7" stroke-width="2"/>
            <rect x="16" y="20" width="48" height="40" rx="3" fill="#f0f3ff"/>
            <rect x="22" y="28" width="36" height="4" rx="2" fill="#4f6ef7" opacity="0.3"/>
            <rect x="22" y="36" width="28" height="4" rx="2" fill="#4f6ef7" opacity="0.2"/>
            <rect x="22" y="44" width="32" height="4" rx="2" fill="#4f6ef7" opacity="0.15"/>
            <circle cx="64" cy="56" r="14" fill="#4f6ef7"/>
            <path d="M64 48v16M56 56h16" stroke="white" stroke-width="2.5" stroke-linecap="round"/>
          </svg>
        </div>
        <h2 class="upload-title">上传文档预览</h2>
        <p class="upload-desc">
          拖放文件到此处，或 <span class="upload-link">点击选择文件</span>
        </p>
        <div class="upload-tips">
          <span class="tip-item">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
              <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14" stroke-linecap="round"/>
              <polyline points="22 4 12 14.01 9 11.01" stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
            PPT (.pptx)
          </span>
          <span class="tip-item">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
              <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14" stroke-linecap="round"/>
              <polyline points="22 4 12 14.01 9 11.01" stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
            Word (.docx)
          </span>
          <span class="tip-item">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
              <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14" stroke-linecap="round"/>
              <polyline points="22 4 12 14.01 9 11.01" stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
            PDF (.pdf)
          </span>
          <span class="tip-item">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
              <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14" stroke-linecap="round"/>
              <polyline points="22 4 12 14.01 9 11.01" stroke-linecap="round" stroke-linejoin="round"/>
            </svg>
            1:1 复刻 WPS 预览
          </span>
        </div>
      </div>
    </div>

    <!-- 加载中 -->
    <div v-if="loading" class="loading-page">
      <div class="loading-spinner">
        <div class="spinner-ring"></div>
        <div class="spinner-ring"></div>
        <div class="spinner-ring"></div>
      </div>
      <p class="loading-text">{{ loadingTitle }}</p>
      <p class="loading-sub">{{ loadingMessage }}</p>
    </div>

    <!-- 错误提示 -->
    <div v-if="error" class="error-toast" @click="error = ''">
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
        <circle cx="12" cy="12" r="10"/>
        <line x1="15" y1="9" x2="9" y2="15"/>
        <line x1="9" y1="9" x2="15" y2="15"/>
      </svg>
      {{ error }}
    </div>

    <!-- ==================== PDF 预览 ==================== -->
    <PdfViewer
      v-if="fileType === 'pdf' && uploadedFile"
      :file="uploadedFile"
      :file-name="fileName"
      @back="resetFile"
    />

    <!-- ==================== Word 预览 ==================== -->
    <WordViewer
      v-if="fileType === 'docx' && uploadedFile"
      :file="uploadedFile"
      :file-name="fileName"
      @back="resetFile"
    />

    <!-- ==================== PPT 预览页面 ==================== -->
    <div v-if="fileType === 'pptx' && presentation && !loading && !isSlideshow" class="viewer-page" ref="viewerPage"
      @wheel.prevent="handleWheel"
    >
      <!-- 侧边栏 -->
      <aside class="sidebar" :class="{ collapsed: sidebarCollapsed }">
        <div class="sidebar-toggle" @click="sidebarCollapsed = !sidebarCollapsed">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round">
            <polyline :points="sidebarCollapsed ? '9 18 15 12 9 6' : '15 18 9 12 15 6'"/>
          </svg>
        </div>
        <div class="sidebar-content" v-show="!sidebarCollapsed">
          <div class="thumbnails">
            <div
              v-for="(slide, idx) in presentation.slides"
              :key="idx"
              class="thumbnail-item"
              :class="{ active: currentSlideIndex === idx }"
              @click="goToSlide(idx)"
            >
              <div class="thumbnail-number">{{ idx + 1 }}</div>
              <div class="thumbnail-preview" :style="getThumbnailContainerStyle()">
                <SlideRenderer
                  :slide="slide"
                  :width="presentation.width"
                  :height="presentation.height"
                  :scale="thumbnailScale"
                />
              </div>
            </div>
          </div>
        </div>
      </aside>

      <!-- 主内容区 -->
      <main class="main-content" ref="mainContent">
        <div class="slide-container" ref="slideContainer"
          :style="transitionCssVars"
          @wheel.prevent="handleWheel"
        >
          <Transition :name="slideTransitionName" mode="out-in">
            <div
              class="slide-wrapper"
              :key="currentSlideIndex"
              :style="getMainSlideWrapperStyle()"
            >
              <SlideRenderer
                v-if="currentSlide"
                :slide="currentSlide"
                :width="presentation.width"
                :height="presentation.height"
                :scale="mainScale"
              />
            </div>
          </Transition>
        </div>

        <!-- 底部控制栏 -->
        <div class="slide-controls">
          <button class="nav-btn" :disabled="currentSlideIndex === 0" @click="prevSlide">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round">
              <polyline points="18 15 12 9 6 15"/>
            </svg>
          </button>
          <div class="page-indicator">
            <input
              type="number"
              class="page-input"
              :value="currentSlideIndex + 1"
              :min="1"
              :max="presentation.slides.length"
              @change="handlePageInput"
              @keydown.enter="($event.target as HTMLInputElement).blur()"
            />
            <span class="page-total">/ {{ presentation.slides.length }}</span>
          </div>
          <button class="nav-btn" :disabled="currentSlideIndex === presentation.slides.length - 1" @click="nextSlide">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round">
              <polyline points="6 9 12 15 18 9"/>
            </svg>
          </button>

          <div class="controls-divider"></div>

          <!-- 音频控制 -->
          <button
            v-if="hasAnyAudio"
            class="nav-btn audio-btn"
            :class="{ active: isAudioPlaying }"
            @click="toggleAudio"
            :title="isAudioPlaying ? '暂停音频' : '播放音频'"
          >
            <svg v-if="!isAudioPlaying" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
              <path d="M11 5L6 9H2v6h4l5 4V5z"/>
              <path d="M15.54 8.46a5 5 0 0 1 0 7.07" stroke-linecap="round"/>
            </svg>
            <svg v-else width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
              <path d="M11 5L6 9H2v6h4l5 4V5z" fill="currentColor"/>
              <path d="M15.54 8.46a5 5 0 0 1 0 7.07" stroke-linecap="round"/>
              <path d="M19.07 4.93a10 10 0 0 1 0 14.14" stroke-linecap="round"/>
            </svg>
          </button>

          <div class="controls-divider"></div>

          <!-- 放映按钮 -->
          <button class="nav-btn slideshow-btn" @click="startSlideshow" title="放映 (F5)">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
              <rect x="2" y="3" width="20" height="14" rx="2" ry="2"/>
              <line x1="8" y1="21" x2="16" y2="21"/>
              <line x1="12" y1="17" x2="12" y2="21"/>
            </svg>
          </button>
        </div>
      </main>
    </div>

    <!-- ==================== 全屏放映模式 ==================== -->
    <div
      v-if="isSlideshow && presentation"
      class="slideshow-overlay"
      ref="slideshowEl"
      :class="{ 'cursor-hidden': slideshowCursorHidden }"
      @click="handleSlideshowClick"
      @mousemove="handleSlideshowMouseMove"
      @wheel.prevent="handleWheel"
      @contextmenu.prevent="exitSlideshow"
    >
      <div class="slideshow-stage" :style="transitionCssVars">
        <Transition :name="slideTransitionName" mode="out-in">
          <div
            class="slideshow-slide"
            :key="currentSlideIndex"
            :style="getSlideshowSlideStyle()"
          >
            <SlideRenderer
              :slide="currentSlide!"
              :width="presentation.width"
              :height="presentation.height"
              :scale="slideshowScale"
            />
          </div>
        </Transition>
      </div>

      <!-- 放映底部工具条 -->
      <Transition name="toolbar-fade">
        <div v-show="slideshowToolbarVisible" class="slideshow-toolbar">
          <button class="ss-btn" @click.stop="prevSlide" :disabled="currentSlideIndex === 0">
            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round">
              <polyline points="18 15 12 9 6 15"/>
            </svg>
          </button>
          <span class="ss-page">{{ currentSlideIndex + 1 }} / {{ presentation.slides.length }}</span>
          <button class="ss-btn" @click.stop="nextSlide" :disabled="currentSlideIndex === presentation.slides.length - 1">
            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round">
              <polyline points="6 9 12 15 18 9"/>
            </svg>
          </button>

          <button
            v-if="hasAnyAudio"
            class="ss-btn"
            :class="{ active: isAudioPlaying }"
            @click.stop="toggleAudio"
          >
            <svg v-if="!isAudioPlaying" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
              <path d="M11 5L6 9H2v6h4l5 4V5z"/>
            </svg>
            <svg v-else width="16" height="16" viewBox="0 0 24 24" fill="currentColor">
              <path d="M11 5L6 9H2v6h4l5 4V5z"/>
            </svg>
          </button>

          <button class="ss-btn ss-exit" @click.stop="exitSlideshow">
            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round">
              <line x1="18" y1="6" x2="6" y2="18"/>
              <line x1="6" y1="6" x2="18" y2="18"/>
            </svg>
            <span>退出</span>
          </button>
        </div>
      </Transition>
    </div>

    <!-- 隐藏的audio元素 -->
    <audio ref="audioEl" @ended="onAudioEnded" @error="onAudioError"></audio>
  </div>
</template>

<script setup lang="ts">
import { ref, computed, onMounted, onUnmounted, nextTick, watch } from 'vue'
import { PPTXParser } from './utils/pptxParser'
import SlideRenderer from './components/SlideRenderer.vue'
import PdfViewer from './components/PdfViewer.vue'
import WordViewer from './components/WordViewer.vue'
import type { Presentation, SlideTransition } from './types/pptx'

// ==================== 文件类型 ====================
type FileType = 'pptx' | 'docx' | 'pdf' | null
const fileType = ref<FileType>(null)
const uploadedFile = ref<File | null>(null)

// ==================== 状态 ====================
const presentation = ref<Presentation | null>(null)
const currentSlideIndex = ref(0)
const loading = ref(false)
const loadingTitle = ref('正在解析文件...')
const loadingMessage = ref('')
const error = ref('')
const fileName = ref('')
const isDragOver = ref(false)
const sidebarCollapsed = ref(false)
const fileInput = ref<HTMLInputElement | null>(null)
const viewerPage = ref<HTMLElement | null>(null)
const mainContent = ref<HTMLElement | null>(null)
const slideContainer = ref<HTMLElement | null>(null)

const mainScale = ref(1)
const thumbnailScale = ref(0.12)
const THUMBNAIL_WIDTH = 180

// ==================== 放映模式 ====================
const isSlideshow = ref(false)
const slideshowEl = ref<HTMLElement | null>(null)
const slideshowScale = ref(1)
const slideshowCursorHidden = ref(false)
const slideshowToolbarVisible = ref(true)
let cursorHideTimer: number | null = null
let toolbarHideTimer: number | null = null

// ==================== 音频 ====================
const audioEl = ref<HTMLAudioElement | null>(null)
const isAudioPlaying = ref(false)
const currentAudioIndex = ref(0)

const hasAnyAudio = computed(() => {
  if (!presentation.value) return false
  return presentation.value.slides.some(s => s.audioUrls && s.audioUrls.length > 0)
    || (presentation.value.audioFiles && presentation.value.audioFiles.length > 0)
})

// 当前幻灯片的音频
const currentSlideAudios = computed(() => {
  const slide = presentation.value?.slides[currentSlideIndex.value]
  return slide?.audioUrls || []
})

// 所有音频URL列表
const allAudioUrls = computed(() => {
  if (!presentation.value) return []
  const urls: string[] = []
  for (const slide of presentation.value.slides) {
    if (slide.audioUrls) urls.push(...slide.audioUrls)
  }
  if (presentation.value.audioFiles) {
    for (const af of presentation.value.audioFiles) {
      if (!urls.includes(af.url)) urls.push(af.url)
    }
  }
  return [...new Set(urls)]
})

// ==================== 切换动画 ====================
const slideDirection = ref<'forward' | 'backward'>('forward')

const slideTransitionName = computed(() => {
  const slide = presentation.value?.slides[currentSlideIndex.value]
  const t = slide?.transition
  if (!t || t.type === 'none') return 'ppt-slide'  // 默认上下滑动
  return 'ppt-' + t.type
})

const transitionCssVars = computed(() => {
  const slide = presentation.value?.slides[currentSlideIndex.value]
  const dur = slide?.transition?.duration || 350
  const dirClass = slideDirection.value
  return {
    '--ppt-dur': dur + 'ms',
    '--slide-dir': dirClass === 'forward' ? '1' : '-1'
  }
})

// ==================== 计算属性 ====================
const currentSlide = computed(() => {
  if (!presentation.value) return null
  return presentation.value.slides[currentSlideIndex.value] || null
})

// ==================== 文件处理 ====================
function triggerUpload() {
  fileInput.value?.click()
}

function handleFileChange(e: Event) {
  const target = e.target as HTMLInputElement
  const file = target.files?.[0]
  if (file) processFile(file)
}

function handleDrop(e: DragEvent) {
  isDragOver.value = false
  const file = e.dataTransfer?.files[0]
  if (file) processFile(file)
}

async function processFile(file: File) {
  const ext = file.name.split('.').pop()?.toLowerCase()
  const supportedFormats = ['pptx', 'docx', 'pdf']
  const legacyFormats: Record<string, string> = { ppt: '.pptx', doc: '.docx' }

  if (ext && legacyFormats[ext]) {
    error.value = `暂不支持 .${ext} 格式，请先转换为 ${legacyFormats[ext]} 格式`
    setTimeout(() => { error.value = '' }, 6000)
    return
  }

  if (!ext || !supportedFormats.includes(ext)) {
    error.value = '请上传 .pptx、.docx 或 .pdf 格式的文件'
    setTimeout(() => { error.value = '' }, 4000)
    return
  }

  fileName.value = file.name
  uploadedFile.value = file

  // PDF 和 Word 直接交给子组件处理
  if (ext === 'pdf') {
    fileType.value = 'pdf'
    return
  }

  if (ext === 'docx') {
    fileType.value = 'docx'
    return
  }

  // PPTX 由主组件解析
  loading.value = true
  loadingTitle.value = '正在解析 PPT 文件...'
  loadingMessage.value = '正在读取文件...'

  try {
    const parser = new PPTXParser()
    loadingMessage.value = '正在解析幻灯片内容...'
    const result = await parser.parse(file)
    if (result.slides.length === 0) throw new Error('未找到任何幻灯片内容')

    loadingMessage.value = `成功解析 ${result.slides.length} 张幻灯片`
    presentation.value = result
    currentSlideIndex.value = 0
    fileType.value = 'pptx'

    await nextTick()
    requestAnimationFrame(() => {
      calculateScales()
      setTimeout(() => calculateScales(), 100)
    })
  } catch (e: any) {
    console.error('解析PPT失败:', e)
    error.value = `解析失败: ${e.message || '未知错误'}`
    setTimeout(() => { error.value = '' }, 6000)
  } finally {
    loading.value = false
  }
}

function resetFile() {
  stopAudio()
  presentation.value = null
  currentSlideIndex.value = 0
  fileName.value = ''
  fileType.value = null
  uploadedFile.value = null
  if (fileInput.value) fileInput.value.value = ''
}

// ==================== 导航 ====================
function goToSlide(idx: number) {
  if (idx === currentSlideIndex.value) return
  slideDirection.value = idx > currentSlideIndex.value ? 'forward' : 'backward'
  currentSlideIndex.value = idx
}

function prevSlide() {
  if (currentSlideIndex.value > 0) {
    slideDirection.value = 'backward'
    currentSlideIndex.value--
  }
}

function nextSlide() {
  if (presentation.value && currentSlideIndex.value < presentation.value.slides.length - 1) {
    slideDirection.value = 'forward'
    currentSlideIndex.value++
  } else if (isSlideshow.value) {
    // 最后一页再点击退出放映
    exitSlideshow()
  }
}

function handlePageInput(e: Event) {
  const target = e.target as HTMLInputElement
  const val = parseInt(target.value)
  if (presentation.value && val >= 1 && val <= presentation.value.slides.length) {
    slideDirection.value = val - 1 > currentSlideIndex.value ? 'forward' : 'backward'
    currentSlideIndex.value = val - 1
  } else {
    target.value = String(currentSlideIndex.value + 1)
  }
}

// ==================== 鼠标滚轮 ====================
let wheelLock = false
function handleWheel(e: WheelEvent) {
  if (!presentation.value || wheelLock) return

  // 防抖：滚轮灵敏度控制
  wheelLock = true
  setTimeout(() => { wheelLock = false }, 300)

  if (e.deltaY > 0) {
    nextSlide()
  } else if (e.deltaY < 0) {
    prevSlide()
  }
}

// ==================== 缩放 ====================
function calculateScales() {
  if (!presentation.value) return
  const pWidth = presentation.value.width
  const pHeight = presentation.value.height

  const container = slideContainer.value
  if (container) {
    const availW = container.clientWidth - 60
    const availH = container.clientHeight - 40
    if (availW > 0 && availH > 0) {
      mainScale.value = Math.min(availW / pWidth, availH / pHeight, 1.5)
    }
  }

  thumbnailScale.value = THUMBNAIL_WIDTH / pWidth

  // 放映缩放
  calculateSlideshowScale()
}

function calculateSlideshowScale() {
  if (!presentation.value) return
  const pWidth = presentation.value.width
  const pHeight = presentation.value.height
  const w = window.innerWidth
  const h = window.innerHeight
  slideshowScale.value = Math.min(w / pWidth, h / pHeight)
}

function getThumbnailContainerStyle() {
  if (!presentation.value) return {}
  return {
    width: (presentation.value.width * thumbnailScale.value) + 'px',
    height: (presentation.value.height * thumbnailScale.value) + 'px',
    overflow: 'hidden'
  }
}

function getMainSlideWrapperStyle() {
  if (!presentation.value) return {}
  const w = presentation.value.width * mainScale.value
  const h = presentation.value.height * mainScale.value
  return {
    width: w + 'px', height: h + 'px',
    minWidth: w + 'px', minHeight: h + 'px',
    boxShadow: '0 6px 32px rgba(0,0,0,0.18), 0 2px 8px rgba(0,0,0,0.1)',
    borderRadius: '6px'
  }
}

function getSlideshowSlideStyle() {
  if (!presentation.value) return {}
  const w = presentation.value.width * slideshowScale.value
  const h = presentation.value.height * slideshowScale.value
  return { width: w + 'px', height: h + 'px' }
}

// ==================== 放映模式 ====================
function startSlideshow() {
  if (!presentation.value) return
  isSlideshow.value = true
  slideshowCursorHidden.value = false
  slideshowToolbarVisible.value = true
  calculateSlideshowScale()

  nextTick(() => {
    slideshowEl.value?.requestFullscreen?.().catch(() => {})
    resetCursorHideTimer()
    resetToolbarHideTimer()
  })
}

function exitSlideshow() {
  isSlideshow.value = false
  slideshowCursorHidden.value = false
  slideshowToolbarVisible.value = true
  if (document.fullscreenElement) {
    document.exitFullscreen?.().catch(() => {})
  }
  clearTimers()
  nextTick(() => {
    calculateScales()
  })
}

function handleSlideshowClick(e: MouseEvent) {
  // 点击进入下一页
  const target = e.target as HTMLElement
  if (target.closest('.slideshow-toolbar')) return
  nextSlide()
}

function handleSlideshowMouseMove() {
  slideshowCursorHidden.value = false
  slideshowToolbarVisible.value = true
  resetCursorHideTimer()
  resetToolbarHideTimer()
}

function resetCursorHideTimer() {
  if (cursorHideTimer) clearTimeout(cursorHideTimer)
  cursorHideTimer = window.setTimeout(() => {
    if (isSlideshow.value) slideshowCursorHidden.value = true
  }, 3000)
}

function resetToolbarHideTimer() {
  if (toolbarHideTimer) clearTimeout(toolbarHideTimer)
  toolbarHideTimer = window.setTimeout(() => {
    if (isSlideshow.value) slideshowToolbarVisible.value = false
  }, 4000)
}

function clearTimers() {
  if (cursorHideTimer) { clearTimeout(cursorHideTimer); cursorHideTimer = null }
  if (toolbarHideTimer) { clearTimeout(toolbarHideTimer); toolbarHideTimer = null }
}

// ==================== 音频播放 ====================
function toggleAudio() {
  if (isAudioPlaying.value) {
    stopAudio()
  } else {
    playAudio()
  }
}

function playAudio() {
  const urls = allAudioUrls.value
  if (urls.length === 0 || !audioEl.value) return

  // 如果当前幻灯片有音频，优先播放
  const slideAudios = currentSlideAudios.value
  if (slideAudios.length > 0) {
    audioEl.value.src = slideAudios[0]
  } else if (urls.length > 0) {
    audioEl.value.src = urls[currentAudioIndex.value % urls.length]
  }

  audioEl.value.play().then(() => {
    isAudioPlaying.value = true
  }).catch(() => {
    // 自动播放被阻止
    isAudioPlaying.value = false
  })
}

function stopAudio() {
  if (audioEl.value) {
    audioEl.value.pause()
    audioEl.value.currentTime = 0
  }
  isAudioPlaying.value = false
}

function onAudioEnded() {
  // 播放下一个音频，或循环
  const urls = allAudioUrls.value
  if (urls.length === 0) {
    isAudioPlaying.value = false
    return
  }
  currentAudioIndex.value = (currentAudioIndex.value + 1) % urls.length
  if (audioEl.value) {
    audioEl.value.src = urls[currentAudioIndex.value]
    audioEl.value.play().catch(() => {
      isAudioPlaying.value = false
    })
  }
}

function onAudioError() {
  // 跳到下一个
  const urls = allAudioUrls.value
  if (urls.length > 1) {
    currentAudioIndex.value = (currentAudioIndex.value + 1) % urls.length
    if (audioEl.value) {
      audioEl.value.src = urls[currentAudioIndex.value]
      audioEl.value.play().catch(() => {
        isAudioPlaying.value = false
      })
    }
  } else {
    isAudioPlaying.value = false
  }
}

// 幻灯片切换时，如果新幻灯片有音频，自动切换
watch(currentSlideIndex, () => {
  if (isAudioPlaying.value) {
    const slideAudios = currentSlideAudios.value
    if (slideAudios.length > 0 && audioEl.value) {
      audioEl.value.src = slideAudios[0]
      audioEl.value.play().catch(() => {})
    }
  }
})

// ==================== 键盘 ====================
function handleKeydown(e: KeyboardEvent) {
  // 仅PPT模式处理键盘事件
  if (!presentation.value || fileType.value !== 'pptx') return

  // F5 开始放映
  if (e.key === 'F5') {
    e.preventDefault()
    if (!isSlideshow.value) startSlideshow()
    return
  }

  if (e.key === 'Escape') {
    if (isSlideshow.value) {
      exitSlideshow()
    }
    return
  }

  if (e.key === 'ArrowUp' || e.key === 'PageUp') {
    e.preventDefault()
    prevSlide()
  } else if (e.key === 'ArrowDown' || e.key === 'PageDown' || e.key === ' ' || e.key === 'Enter') {
    e.preventDefault()
    nextSlide()
  } else if (e.key === 'ArrowLeft') {
    e.preventDefault()
    prevSlide()
  } else if (e.key === 'ArrowRight') {
    e.preventDefault()
    nextSlide()
  } else if (e.key === 'Home') {
    e.preventDefault()
    currentSlideIndex.value = 0
  } else if (e.key === 'End') {
    e.preventDefault()
    currentSlideIndex.value = presentation.value.slides.length - 1
  }
}

// ==================== 全屏变化监听 ====================
function handleFullscreenChange() {
  if (!document.fullscreenElement && isSlideshow.value) {
    exitSlideshow()
  }
  if (document.fullscreenElement) {
    calculateSlideshowScale()
  }
}

// ==================== 生命周期 ====================
let resizeTimer: number | null = null

onMounted(() => {
  window.addEventListener('keydown', handleKeydown)
  window.addEventListener('resize', () => {
    if (resizeTimer) clearTimeout(resizeTimer)
    resizeTimer = window.setTimeout(() => {
      calculateScales()
    }, 150)
  })
  document.addEventListener('fullscreenchange', handleFullscreenChange)
})

onUnmounted(() => {
  window.removeEventListener('keydown', handleKeydown)
  document.removeEventListener('fullscreenchange', handleFullscreenChange)
  if (resizeTimer) clearTimeout(resizeTimer)
  clearTimers()
  stopAudio()
})

watch(() => presentation.value, () => {
  nextTick(() => {
    calculateScales()
    requestAnimationFrame(() => calculateScales())
  })
})

watch(sidebarCollapsed, () => {
  setTimeout(() => calculateScales(), 350)
})

watch(currentSlideIndex, () => {
  nextTick(() => {
    const active = document.querySelector('.thumbnail-item.active')
    active?.scrollIntoView({ behavior: 'smooth', block: 'nearest' })
  })
})
</script>

<style>
* { margin: 0; padding: 0; box-sizing: border-box; }

:root {
  --bg-primary: #0d0e12;
  --bg-secondary: #151620;
  --bg-tertiary: #1c1d2b;
  --bg-surface: #222336;
  --text-primary: #e8e9f0;
  --text-secondary: #9698a6;
  --text-muted: #63647a;
  --accent: #4f6ef7;
  --accent-hover: #6480ff;
  --accent-bg: rgba(79, 110, 247, 0.1);
  --border-color: #2a2b3d;
  --radius: 10px;
  --radius-sm: 6px;
  --transition: 0.2s ease;
}

html, body {
  height: 100%;
  overflow: hidden;
  background: var(--bg-primary);
  font-family: "SF Pro Display", -apple-system, "Microsoft YaHei", "PingFang SC", "Helvetica Neue", sans-serif;
  color: var(--text-primary);
  -webkit-font-smoothing: antialiased;
}

#app { height: 100%; }

::-webkit-scrollbar { width: 6px; height: 6px; }
::-webkit-scrollbar-track { background: transparent; }
::-webkit-scrollbar-thumb { background: var(--border-color); border-radius: 3px; }
::-webkit-scrollbar-thumb:hover { background: var(--text-muted); }
</style>

<style scoped>
.app {
  display: flex;
  flex-direction: column;
  height: 100vh;
  background: var(--bg-primary);
}

/* ========== 顶栏 ========== */
.app-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  height: 52px;
  padding: 0 20px;
  background: var(--bg-secondary);
  border-bottom: 1px solid var(--border-color);
  flex-shrink: 0;
  z-index: 100;
}
.header-left { display: flex; align-items: center; }
.logo { display: flex; align-items: center; gap: 10px; }
.logo-text { font-size: 15px; font-weight: 600; letter-spacing: 0.5px; }
.header-center { display: flex; align-items: center; gap: 16px; }
.file-name { font-size: 13px; color: var(--text-secondary); max-width: 300px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.slide-info { font-size: 12px; color: var(--text-muted); background: var(--bg-tertiary); padding: 3px 10px; border-radius: 12px; }
.header-right { display: flex; align-items: center; gap: 8px; }

.btn-icon {
  display: flex; align-items: center; justify-content: center;
  width: 34px; height: 34px; border: none;
  background: transparent; color: var(--text-secondary);
  border-radius: var(--radius-sm); cursor: pointer;
  transition: all var(--transition);
}
.btn-icon:hover { background: var(--bg-surface); color: var(--text-primary); }

/* ========== 上传页面 ========== */
.upload-page {
  flex: 1; display: flex; align-items: center; justify-content: center; padding: 40px;
  background: radial-gradient(ellipse at 20% 50%, rgba(79,110,247,0.06) 0%, transparent 60%),
    radial-gradient(ellipse at 80% 50%, rgba(130,80,247,0.04) 0%, transparent 60%),
    var(--bg-primary);
}
.upload-area {
  display: flex; flex-direction: column; align-items: center; justify-content: center;
  width: 520px; max-width: 100%; padding: 56px 48px;
  border: 2px dashed var(--border-color); border-radius: 16px;
  background: var(--bg-secondary); cursor: pointer;
  transition: all 0.3s ease; position: relative; overflow: hidden;
}
.upload-area::before {
  content: ''; position: absolute; inset: 0;
  background: linear-gradient(135deg, rgba(79,110,247,0.04) 0%, transparent 50%);
  opacity: 0; transition: opacity 0.3s;
}
.upload-area:hover { border-color: var(--accent); background: var(--bg-tertiary); }
.upload-area:hover::before { opacity: 1; }
.upload-area.drag-over { border-color: var(--accent); background: var(--accent-bg); transform: scale(1.01); }
.upload-icon { margin-bottom: 24px; opacity: 0.85; transition: transform 0.3s; }
.upload-area:hover .upload-icon { transform: translateY(-4px); }
.upload-title { font-size: 22px; font-weight: 600; margin-bottom: 10px; }
.upload-desc { font-size: 14px; color: var(--text-secondary); margin-bottom: 28px; }
.upload-link { color: var(--accent); font-weight: 500; }
.upload-tips { display: flex; gap: 20px; flex-wrap: wrap; justify-content: center; }
.tip-item { display: flex; align-items: center; gap: 6px; font-size: 12px; color: var(--text-muted); }
.tip-item svg { color: #3dca72; flex-shrink: 0; }

/* ========== 加载 ========== */
.loading-page { flex: 1; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 20px; }
.loading-spinner { position: relative; width: 52px; height: 52px; }
.spinner-ring { position: absolute; inset: 0; border: 3px solid transparent; border-radius: 50%; }
.spinner-ring:nth-child(1) { border-top-color: var(--accent); animation: spin 1.2s ease-in-out infinite; }
.spinner-ring:nth-child(2) { inset: 6px; border-right-color: var(--accent-hover); animation: spin 1.6s ease-in-out infinite reverse; }
.spinner-ring:nth-child(3) { inset: 12px; border-bottom-color: #8b6ef7; animation: spin 2s ease-in-out infinite; }
@keyframes spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }
.loading-text { font-size: 16px; font-weight: 500; }
.loading-sub { font-size: 13px; color: var(--text-muted); }

/* ========== 错误 ========== */
.error-toast {
  position: fixed; top: 68px; left: 50%; transform: translateX(-50%);
  display: flex; align-items: center; gap: 8px; padding: 12px 20px;
  background: #3d1520; border: 1px solid #7a2040; border-radius: var(--radius);
  color: #f87171; font-size: 13px; z-index: 1000; cursor: pointer;
  animation: toastIn 0.3s ease;
}
@keyframes toastIn {
  from { opacity: 0; transform: translateX(-50%) translateY(-16px); }
  to { opacity: 1; transform: translateX(-50%) translateY(0); }
}

/* ========== 预览页面 ========== */
.viewer-page { flex: 1; display: flex; overflow: hidden; background: var(--bg-primary); }

/* ========== 侧边栏 ========== */
.sidebar {
  position: relative; width: 220px; background: var(--bg-secondary);
  border-right: 1px solid var(--border-color); transition: width 0.3s ease;
  flex-shrink: 0; display: flex; flex-direction: column;
}
.sidebar.collapsed { width: 32px; }
.sidebar-toggle {
  position: absolute; top: 12px; right: -14px; width: 28px; height: 28px;
  display: flex; align-items: center; justify-content: center;
  background: var(--bg-surface); border: 1px solid var(--border-color);
  border-radius: 50%; color: var(--text-muted); cursor: pointer; z-index: 10;
  transition: all var(--transition);
}
.sidebar-toggle:hover { color: var(--text-primary); background: var(--accent); border-color: var(--accent); }
.sidebar-content { flex: 1; overflow-y: auto; padding: 16px 12px; }
.thumbnails { display: flex; flex-direction: column; gap: 10px; }
.thumbnail-item {
  display: flex; align-items: flex-start; gap: 8px; padding: 6px;
  border-radius: var(--radius-sm); cursor: pointer; transition: background var(--transition);
}
.thumbnail-item:hover { background: var(--bg-tertiary); }
.thumbnail-item.active { background: var(--accent-bg); }
.thumbnail-item.active .thumbnail-preview { outline: 2px solid var(--accent); }
.thumbnail-number { font-size: 11px; color: var(--text-muted); min-width: 18px; text-align: right; padding-top: 2px; }
.thumbnail-preview { border-radius: 4px; overflow: hidden; background: #fff; outline: 1px solid var(--border-color); flex-shrink: 0; }

/* ========== 主内容 ========== */
.main-content { flex: 1; display: flex; flex-direction: column; overflow: hidden; position: relative; }
.slide-container { flex: 1; display: flex; align-items: center; justify-content: center; padding: 24px; overflow: hidden; position: relative; }
.slide-wrapper { overflow: hidden; background: #fff; will-change: transform, opacity; }

/* ========== 默认上下滑动过渡 ========== */
.ppt-slide-enter-active,
.ppt-slide-leave-active {
  transition: all 0.35s cubic-bezier(0.4, 0, 0.2, 1);
}
.ppt-slide-enter-from {
  opacity: 0;
  transform: translateY(calc(var(--slide-dir, 1) * 60px));
}
.ppt-slide-leave-to {
  opacity: 0;
  transform: translateY(calc(var(--slide-dir, 1) * -60px));
}

/* ========== PPT Fade ========== */
.ppt-fade-enter-active,
.ppt-fade-leave-active { transition: opacity var(--ppt-dur, 400ms) ease; }
.ppt-fade-enter-from { opacity: 0; }
.ppt-fade-leave-to   { opacity: 0; }

/* ========== PPT Push（上下推） ========== */
.ppt-push-enter-active,
.ppt-push-leave-active { transition: all var(--ppt-dur, 400ms) cubic-bezier(0.4, 0, 0.2, 1); }
.ppt-push-enter-from { transform: translateY(calc(var(--slide-dir, 1) * 100%)); opacity: 0.6; }
.ppt-push-leave-to   { transform: translateY(calc(var(--slide-dir, 1) * -100%)); opacity: 0.6; }

/* ========== PPT Wipe ========== */
.ppt-wipe-enter-active { animation: wipeIn var(--ppt-dur, 400ms) ease forwards; }
.ppt-wipe-leave-active { transition: opacity calc(var(--ppt-dur, 400ms) * 0.3) ease; }
.ppt-wipe-leave-to { opacity: 0; }
@keyframes wipeIn {
  from { clip-path: inset(100% 0 0 0); }
  to   { clip-path: inset(0 0 0 0); }
}

/* ========== PPT Split ========== */
.ppt-split-enter-active { animation: splitIn var(--ppt-dur, 400ms) ease forwards; }
.ppt-split-leave-active { transition: opacity calc(var(--ppt-dur, 400ms) * 0.3) ease; }
.ppt-split-leave-to { opacity: 0; }
@keyframes splitIn {
  from { clip-path: inset(50% 0); }
  to   { clip-path: inset(0 0); }
}

/* ========== PPT Cover（上下覆盖） ========== */
.ppt-cover-enter-active,
.ppt-cover-leave-active { transition: all var(--ppt-dur, 400ms) cubic-bezier(0.4, 0, 0.2, 1); }
.ppt-cover-enter-from { transform: translateY(100%); }
.ppt-cover-leave-to { opacity: 0; }

/* ========== PPT Uncover ========== */
.ppt-uncover-enter-active,
.ppt-uncover-leave-active { transition: all var(--ppt-dur, 400ms) cubic-bezier(0.4, 0, 0.2, 1); }
.ppt-uncover-enter-from { opacity: 0; }
.ppt-uncover-leave-to { transform: translateY(-100%); }

/* ========== PPT Dissolve ========== */
.ppt-dissolve-enter-active { animation: dissolveIn var(--ppt-dur, 400ms) ease forwards; }
.ppt-dissolve-leave-active { transition: opacity calc(var(--ppt-dur, 400ms) * 0.5) ease; }
.ppt-dissolve-leave-to { opacity: 0; }
@keyframes dissolveIn {
  0%   { opacity: 0; filter: blur(6px); }
  100% { opacity: 1; filter: blur(0px); }
}

/* ========== PPT Blinds ========== */
.ppt-blinds-enter-active { animation: blindsIn var(--ppt-dur, 400ms) ease forwards; }
.ppt-blinds-leave-active { transition: opacity calc(var(--ppt-dur, 400ms) * 0.3) ease; }
.ppt-blinds-leave-to { opacity: 0; }
@keyframes blindsIn {
  from { clip-path: inset(0 0 100% 0); opacity: 0; }
  to   { clip-path: inset(0 0 0 0); opacity: 1; }
}

/* ========== PPT Cut ========== */
.ppt-cut-enter-active,
.ppt-cut-leave-active { transition: opacity 0.05s step-end; }
.ppt-cut-enter-from { opacity: 0; }
.ppt-cut-leave-to   { opacity: 0; }

/* ========== PPT Checker/Strips/Random (fade fallback) ========== */
.ppt-checker-enter-active, .ppt-checker-leave-active,
.ppt-strips-enter-active, .ppt-strips-leave-active,
.ppt-random-enter-active, .ppt-random-leave-active {
  transition: opacity var(--ppt-dur, 400ms) ease;
}
.ppt-checker-enter-from, .ppt-strips-enter-from, .ppt-random-enter-from { opacity: 0; }
.ppt-checker-leave-to, .ppt-strips-leave-to, .ppt-random-leave-to { opacity: 0; }

/* ========== PPT None (instant) ========== */
.ppt-none-enter-active, .ppt-none-leave-active { transition: opacity 0.06s ease; }
.ppt-none-enter-from { opacity: 0.5; }
.ppt-none-leave-to   { opacity: 0; }

/* ========== 底部控制栏 ========== */
.slide-controls {
  display: flex; align-items: center; justify-content: center;
  gap: 12px; padding: 10px 24px;
  background: var(--bg-secondary); border-top: 1px solid var(--border-color);
  flex-shrink: 0;
}
.controls-divider {
  width: 1px; height: 20px; background: var(--border-color); margin: 0 4px;
}
.nav-btn {
  display: flex; align-items: center; justify-content: center;
  width: 34px; height: 34px; border: 1px solid var(--border-color);
  background: var(--bg-tertiary); color: var(--text-secondary);
  border-radius: var(--radius-sm); cursor: pointer; transition: all var(--transition);
}
.nav-btn:hover:not(:disabled) { background: var(--accent); border-color: var(--accent); color: white; }
.nav-btn:disabled { opacity: 0.35; cursor: not-allowed; }
.nav-btn.audio-btn.active { background: var(--accent); border-color: var(--accent); color: white; }
.slideshow-btn { gap: 4px; }

.page-indicator { display: flex; align-items: center; gap: 6px; font-size: 13px; color: var(--text-secondary); }
.page-input {
  width: 44px; height: 30px; text-align: center;
  border: 1px solid var(--border-color); background: var(--bg-tertiary);
  color: var(--text-primary); border-radius: var(--radius-sm);
  font-size: 13px; outline: none; transition: border-color var(--transition);
  -moz-appearance: textfield;
}
.page-input::-webkit-outer-spin-button,
.page-input::-webkit-inner-spin-button { -webkit-appearance: none; margin: 0; }
.page-input:focus { border-color: var(--accent); }
.page-total { color: var(--text-muted); }

/* ==================== 全屏放映模式 ==================== */
.slideshow-overlay {
  position: fixed; inset: 0; z-index: 9999;
  background: #000; display: flex;
  align-items: center; justify-content: center;
  user-select: none;
}
.slideshow-overlay.cursor-hidden { cursor: none; }

.slideshow-stage {
  width: 100%; height: 100%;
  display: flex; align-items: center; justify-content: center;
}
.slideshow-slide {
  overflow: hidden; background: #fff;
  will-change: transform, opacity;
}

/* 放映底部工具条 */
.slideshow-toolbar {
  position: fixed; bottom: 20px; left: 50%; transform: translateX(-50%);
  display: flex; align-items: center; gap: 8px;
  padding: 8px 16px;
  background: rgba(30, 30, 40, 0.85);
  backdrop-filter: blur(12px);
  border-radius: 28px; border: 1px solid rgba(255,255,255,0.08);
  z-index: 10;
}
.ss-btn {
  display: flex; align-items: center; justify-content: center; gap: 4px;
  min-width: 32px; height: 32px; padding: 0 8px;
  border: none; background: transparent;
  color: rgba(255,255,255,0.7); border-radius: 16px;
  cursor: pointer; font-size: 12px; transition: all 0.2s;
}
.ss-btn:hover:not(:disabled) { background: rgba(255,255,255,0.12); color: #fff; }
.ss-btn:disabled { opacity: 0.3; cursor: not-allowed; }
.ss-btn.active { color: var(--accent); }
.ss-exit { color: rgba(255,255,255,0.5); }
.ss-exit:hover { background: rgba(255,80,80,0.2); color: #ff6b6b; }
.ss-page { font-size: 13px; color: rgba(255,255,255,0.6); padding: 0 8px; font-variant-numeric: tabular-nums; }

/* 工具条淡入淡出 */
.toolbar-fade-enter-active,
.toolbar-fade-leave-active { transition: opacity 0.3s ease, transform 0.3s ease; }
.toolbar-fade-enter-from { opacity: 0; transform: translateX(-50%) translateY(10px); }
.toolbar-fade-leave-to   { opacity: 0; transform: translateX(-50%) translateY(10px); }

/* ========== 响应式 ========== */
@media (max-width: 768px) {
  .sidebar { width: 0; border: none; }
  .sidebar.collapsed { width: 0; }
  .sidebar-toggle { display: none; }
  .upload-area { padding: 40px 24px; }
  .upload-tips { flex-direction: column; align-items: center; }
  .header-center .file-name { max-width: 150px; }
  .controls-divider { display: none; }
}
</style>
