<template>
  <div
    class="slide-renderer"
    :style="slideStyle"
  >
    <!-- 背景层 -->
    <div class="slide-bg" :style="bgStyle"></div>

    <!-- 元素层 -->
    <template v-for="(element, idx) in slide.elements" :key="idx">
      <component
        :is="'div'"
        class="slide-element"
        :class="getAnimationClass(element)"
        :style="getElementAnimStyle(element)"
      >
        <!-- 组合形状 -->
        <template v-if="element.type === 'group' && element.children">
          <div
            v-for="(child, ci) in element.children"
            :key="ci"
            class="slide-element"
            :style="getElementStyle(child)"
          >
            <div v-if="child.type === 'image' && child.imageUrl" class="element-image-wrap">
              <img :src="child.imageUrl" :style="getImageStyle(child)" />
            </div>
            <svg v-if="child.type === 'connector'" class="connector-svg" :style="{ width: '100%', height: '100%' }">
              <line x1="0" :y1="child.flipV ? '100%' : '0'" x2="100%" :y2="child.flipV ? '0' : '100%'"
                :stroke="child.border?.color || '#000'" :stroke-width="child.border?.width || 1"
                :stroke-dasharray="child.border?.style === 'dashed' ? '6,4' : child.border?.style === 'dotted' ? '2,2' : 'none'" />
            </svg>
            <div v-if="child.customPath" class="element-custom-shape">
              <svg :viewBox="`0 0 ${child.width} ${child.height}`" preserveAspectRatio="none" style="width:100%;height:100%">
                <path :d="child.customPath" :fill="getShapeFill(child)" :stroke="child.border?.color || 'none'"
                  :stroke-width="child.border?.width || 0" />
              </svg>
            </div>
            <div v-else-if="child.type === 'shape' && hasShapeBg(child)" class="element-shape-bg" :style="getShapeBgStyle(child)"></div>
            <div v-if="child.text" class="element-text" :style="getTextContainerStyle(child)">
              <div v-for="(para, pi) in child.text.paragraphs" :key="pi" :style="getParagraphStyle(para)" class="text-paragraph">
                <span v-if="para.bullet && para.bullet.type !== 'none'" class="bullet" :style="getBulletStyle(para)">
                  {{ para.bullet.type === 'char' ? para.bullet.char : (pi + (para.bullet.startAt || 1)) + '.' }}
                </span>
                <span v-for="(run, ri) in para.runs" :key="ri" :style="getRunStyle(run)" v-html="formatText(run.text)"></span>
              </div>
            </div>
          </div>
        </template>

        <!-- 图片 -->
        <div v-if="element.type === 'image' && element.imageUrl" class="element-image-wrap">
          <img :src="element.imageUrl" :style="getImageStyle(element)" />
        </div>

        <!-- 连接线 -->
        <svg v-if="element.type === 'connector'" class="connector-svg" :style="{ width: '100%', height: '100%' }">
          <line x1="0" :y1="element.flipV ? '100%' : '0'" x2="100%" :y2="element.flipV ? '0' : '100%'"
            :stroke="element.border?.color || '#000'" :stroke-width="element.border?.width || 1"
            :stroke-dasharray="element.border?.style === 'dashed' ? '6,4' : element.border?.style === 'dotted' ? '2,2' : 'none'" />
        </svg>

        <!-- 自定义路径形状 -->
        <div v-if="element.customPath" class="element-custom-shape">
          <svg :viewBox="`0 0 ${element.width} ${element.height}`" preserveAspectRatio="none" style="width:100%;height:100%">
            <path :d="element.customPath" :fill="getShapeFill(element)" :stroke="element.border?.color || 'none'"
              :stroke-width="element.border?.width || 0" />
          </svg>
        </div>
        <!-- 形状背景 -->
        <div v-else-if="element.type === 'shape' && hasShapeBg(element)" class="element-shape-bg" :style="getShapeBgStyle(element)"></div>

        <!-- 文本内容 -->
        <div v-if="element.text && element.type !== 'group'" class="element-text" :style="getTextContainerStyle(element)">
          <div
            v-for="(para, pi) in element.text.paragraphs"
            :key="pi"
            :style="getParagraphStyle(para)"
            class="text-paragraph"
          >
            <span v-if="para.bullet && para.bullet.type !== 'none'" class="bullet" :style="getBulletStyle(para)">
              {{ para.bullet.type === 'char' ? para.bullet.char : (pi + (para.bullet.startAt || 1)) + '.' }}
            </span>
            <span
              v-for="(run, ri) in para.runs"
              :key="ri"
              :style="getRunStyle(run)"
              v-html="formatText(run.text)"
            ></span>
          </div>
        </div>

        <!-- 表格 -->
        <table v-if="element.type === 'table' && element.table" class="element-table" :style="getTableStyle(element)">
          <colgroup>
            <col v-for="(w, ci) in element.table.colWidths" :key="ci" :style="{ width: w + 'px' }" />
          </colgroup>
          <tr v-for="(row, ri) in element.table.rows" :key="ri" :style="{ height: row.height ? row.height + 'px' : 'auto' }">
            <td
              v-for="(cell, ci) in row.cells"
              :key="ci"
              :colspan="cell.colspan || 1"
              :rowspan="cell.rowspan || 1"
              :style="getCellStyle(cell)"
            >
              <div v-if="cell.text" class="cell-text">
                <div v-for="(para, pi) in cell.text.paragraphs" :key="pi" :style="getParagraphStyle(para)" class="text-paragraph">
                  <span v-for="(run, ri2) in para.runs" :key="ri2" :style="getRunStyle(run)" v-html="formatText(run.text)"></span>
                </div>
              </div>
            </td>
          </tr>
        </table>
      </component>
    </template>
  </div>
</template>

<script setup lang="ts">
import { computed, type CSSProperties } from 'vue'
import type { Slide, SlideElement, Paragraph, TextRun, FillData, TableCell, BulletData } from '../types/pptx'

const props = defineProps<{
  slide: Slide
  width: number
  height: number
  scale?: number
}>()

const currentScale = computed(() => props.scale || 1)

/** 获取元素动画class */
function getAnimationClass(element: SlideElement): string[] {
  const anim = element.animation
  if (!anim) return []
  return [`ppt-anim`, `ppt-anim-${anim.effect}`]
}

/** 获取元素样式（包含动画） */
function getElementAnimStyle(element: SlideElement): CSSProperties {
  const base = getElementStyle(element)
  const anim = element.animation
  if (!anim) return base
  return {
    ...base,
    animationDuration: anim.duration + 'ms',
    animationDelay: anim.delay + 'ms',
    animationFillMode: 'both',
    // 动画方向变量
    '--anim-dir': anim.direction || 'up',
  } as CSSProperties
}

const slideStyle = computed<CSSProperties>(() => ({
  width: props.width + 'px',
  height: props.height + 'px',
  transform: `scale(${currentScale.value})`,
  transformOrigin: 'top left',
  position: 'relative',
  overflow: 'hidden',
  fontFamily: '"等线", "DengXian", "微软雅黑", "Microsoft YaHei", "黑体", "SimHei", "宋体", "SimSun", "PingFang SC", "Hiragino Sans GB", "Helvetica Neue", "Calibri", Arial, sans-serif'
}))

const bgStyle = computed<CSSProperties>(() => {
  const bg = props.slide.background
  if (!bg) return { backgroundColor: '#FFFFFF' }

  if (bg.type === 'solid') {
    return { backgroundColor: bg.color || '#FFFFFF' }
  }

  if (bg.type === 'gradient' && bg.gradient) {
    const stops = bg.gradient.stops
      .map(s => `${s.color} ${s.position}%`)
      .join(', ')
    if (bg.gradient.type === 'radial') {
      return { background: `radial-gradient(ellipse at center, ${stops})` }
    }
    const angle = (bg.gradient.angle || 0) + 90
    return { background: `linear-gradient(${angle}deg, ${stops})` }
  }

  if (bg.type === 'image' && bg.imageUrl) {
    return {
      backgroundImage: `url(${bg.imageUrl})`,
      backgroundSize: 'cover',
      backgroundPosition: 'center'
    }
  }

  return { backgroundColor: '#FFFFFF' }
})

function getElementStyle(element: SlideElement): CSSProperties {
  const style: CSSProperties = {
    position: 'absolute',
    left: element.x + 'px',
    top: element.y + 'px',
    width: element.width + 'px',
    height: element.height + 'px'
  }

  // 旋转
  const transforms: string[] = []
  if (element.rotation) {
    transforms.push(`rotate(${element.rotation}deg)`)
  }
  if (element.flipH) {
    transforms.push('scaleX(-1)')
  }
  if (element.flipV) {
    transforms.push('scaleY(-1)')
  }
  if (transforms.length) {
    style.transform = transforms.join(' ')
  }

  // 边框（非表格、非连接线）
  if (element.border && element.type !== 'table' && element.type !== 'connector') {
    style.borderStyle = element.border.style || 'solid'
    style.borderWidth = element.border.width + 'px'
    style.borderColor = element.border.color
  }

  // 圆角
  if (element.borderRadius) {
    style.borderRadius = element.borderRadius + 'px'
  }

  // 阴影
  if (element.shadow) {
    style.boxShadow = `${element.shadow.offsetX}px ${element.shadow.offsetY}px ${element.shadow.blur}px ${element.shadow.color}`
  }

  // 透明度
  if (element.opacity !== undefined) {
    style.opacity = element.opacity
  }

  // 几何图形的clip-path
  if (element.type === 'shape' && element.geometry && !element.customPath) {
    const clipPath = getGeometryClipPath(element.geometry)
    if (clipPath) {
      style.clipPath = clipPath
    }
  }

  return style
}

function hasShapeBg(element: SlideElement): boolean {
  if (!element.fill) return false
  return element.fill.type !== 'none'
}

function getShapeBgStyle(element: SlideElement): CSSProperties {
  if (!element.fill) return {}
  return getFillStyle(element.fill)
}

function getShapeFill(element: SlideElement): string {
  if (!element.fill || element.fill.type === 'none') return 'none'
  if (element.fill.type === 'solid') return element.fill.color || '#000'
  return '#ccc'
}

function getFillStyle(fill: FillData): CSSProperties {
  if (fill.type === 'solid') {
    return { backgroundColor: fill.color || 'transparent' }
  }
  if (fill.type === 'gradient' && fill.gradient) {
    const stops = fill.gradient.stops.map(s => `${s.color} ${s.position}%`).join(', ')
    if (fill.gradient.type === 'radial') {
      return { background: `radial-gradient(ellipse at center, ${stops})` }
    }
    const angle = (fill.gradient.angle || 0) + 90
    return { background: `linear-gradient(${angle}deg, ${stops})` }
  }
  if (fill.type === 'picture' && fill.imageUrl) {
    return {
      backgroundImage: `url(${fill.imageUrl})`,
      backgroundSize: 'cover',
      backgroundPosition: 'center'
    }
  }
  return {}
}

function getImageStyle(element: SlideElement): CSSProperties {
  return {
    width: '100%',
    height: '100%',
    objectFit: 'fill',
    display: 'block'
  }
}

function getTextContainerStyle(element: SlideElement): CSSProperties {
  const style: CSSProperties = {
    width: '100%',
    height: '100%',
    boxSizing: 'border-box',
    overflow: 'visible',
    wordBreak: 'break-word'
  }

  if (element.text) {
    if (element.text.padding) {
      style.paddingTop = element.text.padding.top + 'px'
      style.paddingRight = element.text.padding.right + 'px'
      style.paddingBottom = element.text.padding.bottom + 'px'
      style.paddingLeft = element.text.padding.left + 'px'
    }

    if (element.text.verticalAlign === 'middle') {
      style.display = 'flex'
      style.flexDirection = 'column'
      style.justifyContent = 'center'
    } else if (element.text.verticalAlign === 'bottom') {
      style.display = 'flex'
      style.flexDirection = 'column'
      style.justifyContent = 'flex-end'
    }

    if (element.text.wordWrap === false) {
      style.whiteSpace = 'nowrap'
    }
  }

  return style
}

function getParagraphStyle(para: Paragraph): CSSProperties {
  const style: CSSProperties = {
    margin: '0',
    minHeight: '1em'
  }

  if (para.align) {
    style.textAlign = para.align
  }

  if (para.lineSpacing) {
    if (para.lineSpacing > 5) {
      // 绝对值（磅）
      style.lineHeight = para.lineSpacing + 'pt'
    } else {
      style.lineHeight = String(para.lineSpacing)
    }
  }

  if (para.spaceBefore) {
    style.marginTop = para.spaceBefore + 'pt'
  }

  if (para.spaceAfter) {
    style.marginBottom = para.spaceAfter + 'pt'
  }

  if (para.marginLeft) {
    style.marginLeft = para.marginLeft + 'px'
  }

  if (para.indent) {
    style.textIndent = para.indent + 'px'
  }

  if (para.level && para.level > 0) {
    style.paddingLeft = (para.level * 28) + 'px'
  }

  return style
}

function getBulletStyle(para: Paragraph): CSSProperties {
  const style: CSSProperties = {
    marginRight: '6px',
    display: 'inline-block',
    flexShrink: '0'
  }

  if (para.bullet?.color) {
    style.color = para.bullet.color
  }

  if (para.bullet?.size) {
    style.fontSize = para.bullet.size + '%'
  }

  return style
}

/** 中文字体名称 <-> 英文名映射，确保两端都能被浏览器匹配 */
const fontAliasMap: Record<string, string> = {
  '等线': 'DengXian',
  '等线 Light': 'DengXian Light',
  '微软雅黑': 'Microsoft YaHei',
  '微软雅黑 Light': 'Microsoft YaHei Light',
  '宋体': 'SimSun',
  '新宋体': 'NSimSun',
  '黑体': 'SimHei',
  '楷体': 'KaiTi',
  '仿宋': 'FangSong',
  '隶书': 'LiSu',
  '幼圆': 'YouYuan',
  '华文细黑': 'STXihei',
  '华文黑体': 'STHeiti',
  '华文楷体': 'STKaiti',
  '华文宋体': 'STSong',
  '华文仿宋': 'STFangsong',
  '华文中宋': 'STZhongsong',
  '华文彩云': 'STCaiyun',
  '华文琥珀': 'STHupo',
  '华文隶书': 'STLiti',
  '华文行楷': 'STXingkai',
  '华文新魏': 'STXinwei',
  '方正舒体': 'FZShuTi',
  '方正姚体': 'FZYaoti',
  '思源黑体': 'Source Han Sans SC',
  '思源宋体': 'Source Han Serif SC',
  '苹方': 'PingFang SC',
  // 反向映射
  'DengXian': '等线',
  'DengXian Light': '等线 Light',
  'Microsoft YaHei': '微软雅黑',
  'Microsoft YaHei Light': '微软雅黑 Light',
  'SimSun': '宋体',
  'NSimSun': '新宋体',
  'SimHei': '黑体',
  'KaiTi': '楷体',
  'FangSong': '仿宋',
  'STXihei': '华文细黑',
  'STHeiti': '华文黑体',
  'STKaiti': '华文楷体',
  'STSong': '华文宋体',
  'STFangsong': '华文仿宋',
  'PingFang SC': '苹方',
}

/** 为字体名生成完整的 CSS font-family（包含别名和 fallback） */
function buildFontFamily(fontFamily: string): string {
  const inputFonts = fontFamily.split(',').map(f => f.trim().replace(/^["']|["']$/g, ''))
  const resultFonts: string[] = []
  const seen = new Set<string>()

  for (const font of inputFonts) {
    if (!font || seen.has(font.toLowerCase())) continue
    seen.add(font.toLowerCase())
    // 添加原始字体名
    resultFonts.push(quoteFont(font))
    // 添加别名
    const alias = fontAliasMap[font]
    if (alias && !seen.has(alias.toLowerCase())) {
      seen.add(alias.toLowerCase())
      resultFonts.push(quoteFont(alias))
    }
  }

  // 始终追加通用 fallback
  const fallbacks = ['"等线"', '"DengXian"', '"微软雅黑"', '"Microsoft YaHei"', '"PingFang SC"', '"Calibri"', 'Arial', 'sans-serif']
  for (const fb of fallbacks) {
    const clean = fb.replace(/["']/g, '').toLowerCase()
    if (!seen.has(clean)) {
      resultFonts.push(fb)
      seen.add(clean)
    }
  }

  return resultFonts.join(', ')
}

/** 对含空格/中文的字体名加引号 */
function quoteFont(name: string): string {
  if (/[\s\u4e00-\u9fff]/.test(name)) return `"${name}"`
  return name
}

function getRunStyle(run: TextRun): CSSProperties {
  const style: CSSProperties = {}

  if (run.fontSize) {
    style.fontSize = run.fontSize + 'pt'
  }

  if (run.fontFamily) {
    style.fontFamily = buildFontFamily(run.fontFamily)
  }

  if (run.bold) {
    style.fontWeight = 'bold'
  }

  if (run.italic) {
    style.fontStyle = 'italic'
  }

  if (run.underline) {
    style.textDecoration = 'underline'
  }

  if (run.strikethrough) {
    style.textDecoration = (style.textDecoration || '') + ' line-through'
  }

  if (run.color) {
    style.color = run.color
  }

  if (run.highlight) {
    style.backgroundColor = run.highlight
  }

  if (run.letterSpacing) {
    style.letterSpacing = run.letterSpacing + 'px'
  }

  if (run.baseline) {
    if (run.baseline > 0) {
      style.verticalAlign = 'super'
      style.fontSize = '70%'
    } else if (run.baseline < 0) {
      style.verticalAlign = 'sub'
      style.fontSize = '70%'
    }
  }

  return style
}

function formatText(text: string): string {
  if (!text) return ''
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\n/g, '<br/>')
    .replace(/ {2}/g, ' &nbsp;')
}

function getTableStyle(element: SlideElement): CSSProperties {
  return {
    width: '100%',
    height: '100%',
    borderCollapse: 'collapse',
    tableLayout: 'fixed'
  }
}

function getCellStyle(cell: TableCell): CSSProperties {
  const style: CSSProperties = {
    overflow: 'hidden',
    wordBreak: 'break-word'
  }

  if (cell.fill?.type === 'solid') {
    style.backgroundColor = cell.fill.color || 'transparent'
  }

  if (cell.verticalAlign === 'middle') {
    style.verticalAlign = 'middle'
  } else if (cell.verticalAlign === 'bottom') {
    style.verticalAlign = 'bottom'
  } else {
    style.verticalAlign = 'top'
  }

  // 边框
  if (cell.border) {
    if (cell.border.top) {
      style.borderTopWidth = cell.border.top.width + 'px'
      style.borderTopColor = cell.border.top.color
      style.borderTopStyle = cell.border.top.style || 'solid'
    }
    if (cell.border.right) {
      style.borderRightWidth = cell.border.right.width + 'px'
      style.borderRightColor = cell.border.right.color
      style.borderRightStyle = cell.border.right.style || 'solid'
    }
    if (cell.border.bottom) {
      style.borderBottomWidth = cell.border.bottom.width + 'px'
      style.borderBottomColor = cell.border.bottom.color
      style.borderBottomStyle = cell.border.bottom.style || 'solid'
    }
    if (cell.border.left) {
      style.borderLeftWidth = cell.border.left.width + 'px'
      style.borderLeftColor = cell.border.left.color
      style.borderLeftStyle = cell.border.left.style || 'solid'
    }
  }

  // 内边距
  if (cell.text?.padding) {
    style.paddingTop = cell.text.padding.top + 'px'
    style.paddingRight = cell.text.padding.right + 'px'
    style.paddingBottom = cell.text.padding.bottom + 'px'
    style.paddingLeft = cell.text.padding.left + 'px'
  } else {
    style.padding = '4px 6px'
  }

  return style
}

/** 预设几何图形 -> CSS clip-path */
function getGeometryClipPath(geometry: string): string | undefined {
  const shapes: Record<string, string> = {
    ellipse: 'ellipse(50% 50% at 50% 50%)',
    triangle: 'polygon(50% 0%, 0% 100%, 100% 100%)',
    rtTriangle: 'polygon(0% 0%, 0% 100%, 100% 100%)',
    diamond: 'polygon(50% 0%, 100% 50%, 50% 100%, 0% 50%)',
    pentagon: 'polygon(50% 0%, 100% 38%, 82% 100%, 18% 100%, 0% 38%)',
    hexagon: 'polygon(25% 0%, 75% 0%, 100% 50%, 75% 100%, 25% 100%, 0% 50%)',
    octagon: 'polygon(29% 0%, 71% 0%, 100% 29%, 100% 71%, 71% 100%, 29% 100%, 0% 71%, 0% 29%)',
    star5: 'polygon(50% 0%, 61% 35%, 98% 35%, 68% 57%, 79% 91%, 50% 70%, 21% 91%, 32% 57%, 2% 35%, 39% 35%)',
    parallelogram: 'polygon(15% 0%, 100% 0%, 85% 100%, 0% 100%)',
    trapezoid: 'polygon(20% 0%, 80% 0%, 100% 100%, 0% 100%)',
    chevron: 'polygon(0% 0%, 85% 0%, 100% 50%, 85% 100%, 0% 100%, 15% 50%)',
    rightArrow: 'polygon(0% 20%, 70% 20%, 70% 0%, 100% 50%, 70% 100%, 70% 80%, 0% 80%)',
    leftArrow: 'polygon(30% 0%, 30% 20%, 100% 20%, 100% 80%, 30% 80%, 30% 100%, 0% 50%)',
    upArrow: 'polygon(50% 0%, 100% 30%, 80% 30%, 80% 100%, 20% 100%, 20% 30%, 0% 30%)',
    downArrow: 'polygon(20% 0%, 80% 0%, 80% 70%, 100% 70%, 50% 100%, 0% 70%, 20% 70%)',
    heart: 'polygon(50% 100%, 0% 35%, 0% 15%, 15% 0%, 35% 0%, 50% 15%, 65% 0%, 85% 0%, 100% 15%, 100% 35%)',
    plus: 'polygon(35% 0%, 65% 0%, 65% 35%, 100% 35%, 100% 65%, 65% 65%, 65% 100%, 35% 100%, 35% 65%, 0% 65%, 0% 35%, 35% 35%)',
    ribbon: 'polygon(0% 15%, 15% 15%, 15% 0%, 85% 0%, 85% 15%, 100% 15%, 100% 85%, 85% 85%, 85% 100%, 15% 100%, 15% 85%, 0% 85%)',
  }
  return shapes[geometry]
}
</script>

<style scoped>
.slide-renderer {
  background: #fff;
  box-sizing: border-box;
  line-height: 1.2;
}

.slide-bg {
  position: absolute;
  top: 0;
  left: 0;
  width: 100%;
  height: 100%;
  z-index: 0;
}

.slide-element {
  z-index: 1;
  box-sizing: border-box;
  pointer-events: auto;
}

.element-image-wrap {
  width: 100%;
  height: 100%;
  overflow: hidden;
}

.element-image-wrap img {
  display: block;
  width: 100%;
  height: 100%;
  object-fit: fill;
}

.element-shape-bg {
  position: absolute;
  top: 0;
  left: 0;
  width: 100%;
  height: 100%;
  border-radius: inherit;
}

.element-custom-shape {
  position: absolute;
  top: 0;
  left: 0;
  width: 100%;
  height: 100%;
}

.element-text {
  position: relative;
  z-index: 2;
}

.text-paragraph {
  margin: 0;
  padding: 0;
  word-break: break-word;
}

.text-paragraph:empty::after {
  content: '\00a0';
}

.bullet {
  user-select: none;
}

.connector-svg {
  position: absolute;
  top: 0;
  left: 0;
}

.element-table {
  border-collapse: collapse;
  table-layout: fixed;
}

.element-table td {
  box-sizing: border-box;
}

.cell-text {
  width: 100%;
  height: 100%;
}

/* ========== 入场动画 ========== */
.ppt-anim {
  opacity: 0;
}

/* Appear */
.ppt-anim-appear {
  animation-name: pptAnimAppear;
}
@keyframes pptAnimAppear {
  0% { opacity: 0; }
  1% { opacity: 1; }
  100% { opacity: 1; }
}

/* Fade */
.ppt-anim-fade {
  animation-name: pptAnimFade;
}
@keyframes pptAnimFade {
  from { opacity: 0; }
  to { opacity: 1; }
}

/* Fly In */
.ppt-anim-flyIn {
  animation-name: pptAnimFlyInUp;
}
@keyframes pptAnimFlyInUp {
  from { opacity: 0; transform: translateY(60px); }
  to { opacity: 1; transform: translateY(0); }
}

/* Wipe */
.ppt-anim-wipe {
  animation-name: pptAnimWipe;
}
@keyframes pptAnimWipe {
  from { opacity: 1; clip-path: inset(100% 0 0 0); }
  to { opacity: 1; clip-path: inset(0 0 0 0); }
}

/* Split */
.ppt-anim-split {
  animation-name: pptAnimSplit;
}
@keyframes pptAnimSplit {
  from { opacity: 1; clip-path: inset(50% 0); }
  to { opacity: 1; clip-path: inset(0 0); }
}

/* Wheel */
.ppt-anim-wheel {
  animation-name: pptAnimWheel;
}
@keyframes pptAnimWheel {
  from { opacity: 0; transform: rotate(-360deg) scale(0.3); }
  to { opacity: 1; transform: rotate(0deg) scale(1); }
}

/* Zoom */
.ppt-anim-zoom {
  animation-name: pptAnimZoom;
}
@keyframes pptAnimZoom {
  from { opacity: 0; transform: scale(0.3); }
  to { opacity: 1; transform: scale(1); }
}

/* Bounce */
.ppt-anim-bounce {
  animation-name: pptAnimBounce;
}
@keyframes pptAnimBounce {
  0% { opacity: 0; transform: translateY(40px); }
  40% { opacity: 1; transform: translateY(-12px); }
  65% { transform: translateY(6px); }
  82% { transform: translateY(-3px); }
  100% { opacity: 1; transform: translateY(0); }
}

/* Float */
.ppt-anim-float {
  animation-name: pptAnimFloat;
}
@keyframes pptAnimFloat {
  from { opacity: 0; transform: translateY(24px); }
  to { opacity: 1; transform: translateY(0); }
}

/* Grow */
.ppt-anim-grow {
  animation-name: pptAnimGrow;
}
@keyframes pptAnimGrow {
  from { opacity: 0; transform: scale(0); }
  to { opacity: 1; transform: scale(1); }
}

/* Swivel */
.ppt-anim-swivel {
  animation-name: pptAnimSwivel;
}
@keyframes pptAnimSwivel {
  from { opacity: 0; transform: rotateY(90deg); }
  to { opacity: 1; transform: rotateY(0deg); }
}

/* Other / fallback */
.ppt-anim-other {
  animation-name: pptAnimFade;
}
</style>
