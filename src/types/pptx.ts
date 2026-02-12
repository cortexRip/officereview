/** PPT演示文稿数据结构 */
export interface Presentation {
  /** 幻灯片宽度(像素) */
  width: number
  /** 幻灯片高度(像素) */
  height: number
  /** 所有幻灯片 */
  slides: Slide[]
  /** 主题数据 */
  theme?: ThemeData
  /** 所有提取的音频文件 */
  audioFiles?: AudioFile[]
}

/** 音频文件 */
export interface AudioFile {
  name: string
  url: string
  type: string
}

export interface ThemeData {
  /** 主题颜色映射 */
  colors: Record<string, string>
  /** 主题字体 */
  fonts?: {
    majorLatin: string
    majorEA: string
    majorCS: string
    minorLatin: string
    minorEA: string
    minorCS: string
  }
}

export interface Slide {
  /** 幻灯片索引 */
  index: number
  /** 背景 */
  background?: Background
  /** 幻灯片元素 */
  elements: SlideElement[]
  /** 切换过渡效果 */
  transition?: SlideTransition
  /** 幻灯片关联的音频URL列表 */
  audioUrls?: string[]
}

/** 幻灯片切换效果 */
export interface SlideTransition {
  /** 过渡类型 */
  type: 'none' | 'fade' | 'push' | 'wipe' | 'split' | 'cover' | 'uncover'
    | 'strips' | 'blinds' | 'dissolve' | 'checker' | 'cut' | 'random'
  /** 方向 */
  dir?: 'l' | 'r' | 'u' | 'd' | 'hor' | 'vert'
  /** 持续时间(毫秒) */
  duration?: number
  /** 是否自动前进 */
  advClick?: boolean
  /** 自动前进延迟(毫秒) */
  advTm?: number
}

/** 背景类型 */
export interface Background {
  type: 'solid' | 'gradient' | 'image' | 'none'
  color?: string
  gradient?: GradientData
  imageUrl?: string
}

export interface GradientData {
  type: 'linear' | 'radial'
  angle?: number
  stops: GradientStop[]
}

export interface GradientStop {
  position: number
  color: string
}

/** 幻灯片元素基础类型 */
export interface SlideElement {
  type: 'shape' | 'image' | 'table' | 'group' | 'connector' | 'chart'
  /** 形状ID（用于动画定位） */
  shapeId?: string
  /** X坐标(像素) */
  x: number
  /** Y坐标(像素) */
  y: number
  /** 宽度(像素) */
  width: number
  /** 高度(像素) */
  height: number
  /** 旋转角度(度) */
  rotation?: number
  /** 水平翻转 */
  flipH?: boolean
  /** 垂直翻转 */
  flipV?: boolean
  /** 填充 */
  fill?: FillData
  /** 边框 */
  border?: BorderData
  /** 文本内容 */
  text?: TextBody
  /** 图片URL(base64) */
  imageUrl?: string
  /** 预设几何图形类型 */
  geometry?: string
  /** 子元素(用于组合) */
  children?: SlideElement[]
  /** 表格数据 */
  table?: TableData
  /** 阴影 */
  shadow?: ShadowData
  /** 透明度 0-1 */
  opacity?: number
  /** 自定义路径 */
  customPath?: string
  /** 圆角 */
  borderRadius?: number
  /** 入场动画 */
  animation?: ElementAnimation
}

/** 元素入场动画 */
export interface ElementAnimation {
  /** 动画效果类型 */
  effect: 'appear' | 'fade' | 'flyIn' | 'wipe' | 'split' | 'wheel' | 'zoom' | 'bounce' | 'float' | 'grow' | 'swivel' | 'other'
  /** 方向 */
  direction?: 'up' | 'down' | 'left' | 'right'
  /** 持续时间(毫秒) */
  duration: number
  /** 延迟(毫秒) */
  delay: number
  /** 序号（用于排列动画顺序） */
  order: number
}

export interface FillData {
  type: 'solid' | 'gradient' | 'pattern' | 'picture' | 'none'
  color?: string
  opacity?: number
  gradient?: GradientData
  imageUrl?: string
}

export interface BorderData {
  width: number
  color: string
  style?: 'solid' | 'dashed' | 'dotted' | 'double'
  opacity?: number
}

export interface ShadowData {
  color: string
  blur: number
  offsetX: number
  offsetY: number
  opacity?: number
}

/** 文本内容 */
export interface TextBody {
  paragraphs: Paragraph[]
  verticalAlign?: 'top' | 'middle' | 'bottom'
  padding?: BoxPadding
  wordWrap?: boolean
  autoFit?: boolean
}

export interface BoxPadding {
  top: number
  right: number
  bottom: number
  left: number
}

export interface Paragraph {
  runs: TextRun[]
  align?: 'left' | 'center' | 'right' | 'justify'
  lineSpacing?: number
  spaceBefore?: number
  spaceAfter?: number
  indent?: number
  marginLeft?: number
  bullet?: BulletData
  level?: number
}

export interface BulletData {
  type: 'char' | 'number' | 'image' | 'none'
  char?: string
  color?: string
  size?: number
  startAt?: number
}

export interface TextRun {
  text: string
  fontSize?: number
  fontFamily?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strikethrough?: boolean
  color?: string
  highlight?: string
  letterSpacing?: number
  baseline?: number
  lineThrough?: boolean
  href?: string
}

/** 表格数据 */
export interface TableData {
  rows: TableRow[]
  colWidths: number[]
  rowHeights: number[]
}

export interface TableRow {
  cells: TableCell[]
  height?: number
}

export interface TableCell {
  text?: TextBody
  fill?: FillData
  border?: {
    top?: BorderData
    right?: BorderData
    bottom?: BorderData
    left?: BorderData
  }
  colspan?: number
  rowspan?: number
  verticalAlign?: 'top' | 'middle' | 'bottom'
}
