import JSZip from 'jszip'
import type {
  Presentation, Slide, SlideElement, TextBody, Paragraph, TextRun,
  FillData, BorderData, Background, GradientData, GradientStop,
  ThemeData, TableData, TableRow, TableCell, ShadowData, BulletData,
  SlideTransition, AudioFile, ElementAnimation
} from '../types/pptx'

// ==================== 常量定义 ====================

/** EMU 到像素的转换因子 (96 DPI) */
const EMU_PER_PIXEL = 9525
/** 点到像素的转换因子 (96/72) */
const PT_PER_PIXEL = 96 / 72
/** PPTX文本大小单位: 百分之一磅 */
const FONT_SIZE_FACTOR = 100

// ==================== 工具函数 ====================

/** EMU 转像素 */
function emuToPx(emu: number): number {
  return Math.round((emu / EMU_PER_PIXEL) * 100) / 100
}

/** 百分之一磅转磅 */
function hundredthPtToPt(val: number): number {
  return val / FONT_SIZE_FACTOR
}

/** 角度转换: 60000分之一度 -> 度 */
function angleToDeg(angle: number): number {
  return angle / 60000
}

/** 获取直接子元素（忽略命名空间前缀，只搜索直接子节点） */
function getEl(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.children.length; i++) {
    if (parent.children[i].localName === localName) return parent.children[i]
  }
  return null
}

/** 获取所有匹配的直接子元素 */
function getEls(parent: Element, localName: string): Element[] {
  const result: Element[] = []
  for (let i = 0; i < parent.children.length; i++) {
    if (parent.children[i].localName === localName) result.push(parent.children[i])
  }
  return result
}

/** 在所有后代中搜索元素（深度搜索） */
function getDeepEl(parent: Element, localName: string): Element | null {
  const els = parent.getElementsByTagNameNS('*', localName)
  return els.length > 0 ? els[0] : null
}

/** 在所有后代中搜索所有元素 */
function getDeepEls(parent: Element, localName: string): Element[] {
  return Array.from(parent.getElementsByTagNameNS('*', localName))
}

/** 获取直接子元素列表 */
function getDirectChildren(parent: Element, localName: string): Element[] {
  return Array.from(parent.children).filter(el => el.localName === localName)
}

/** 获取属性值 */
function getAttr(el: Element | null, attr: string): string | null {
  if (!el) return null
  return el.getAttribute(attr)
}

/** 获取属性值(数字) */
function getNumAttr(el: Element | null, attr: string): number | undefined {
  const val = getAttr(el, attr)
  if (val === null || val === undefined) return undefined
  const num = parseInt(val, 10)
  return isNaN(num) ? undefined : num
}

/** 解析颜色值，返回 #RRGGBB 格式 */
function parseColorNode(node: Element | null, themeColors: Record<string, string> = {}): string | undefined {
  if (!node) return undefined

  // srgbClr - 直接RGB颜色
  const srgbClr = getEl(node, 'srgbClr')
  if (srgbClr) {
    const val = getAttr(srgbClr, 'val')
    if (val) {
      const alpha = getAlphaModifier(srgbClr)
      if (alpha !== undefined && alpha < 100) {
        return hexToRgba(val, alpha / 100)
      }
      return '#' + val
    }
  }

  // schemeClr - 主题颜色引用
  const schemeClr = getEl(node, 'schemeClr')
  if (schemeClr) {
    const val = getAttr(schemeClr, 'val')
    if (val && themeColors[val]) {
      let color = themeColors[val]
      // 处理颜色变换
      const lumMod = getEl(schemeClr, 'lumMod')
      const lumOff = getEl(schemeClr, 'lumOff')
      const tint = getEl(schemeClr, 'tint')
      const shade = getEl(schemeClr, 'shade')
      const alpha = getAlphaModifier(schemeClr)

      if (lumMod || lumOff || tint || shade) {
        color = applyColorTransform(color, {
          lumMod: lumMod ? parseInt(getAttr(lumMod, 'val') || '100000') / 1000 : undefined,
          lumOff: lumOff ? parseInt(getAttr(lumOff, 'val') || '0') / 1000 : undefined,
          tint: tint ? parseInt(getAttr(tint, 'val') || '100000') / 1000 : undefined,
          shade: shade ? parseInt(getAttr(shade, 'val') || '100000') / 1000 : undefined
        })
      }

      if (alpha !== undefined && alpha < 100) {
        return hexToRgba(color.replace('#', ''), alpha / 100)
      }
      return color
    }
  }

  // hslClr
  const hslClr = getEl(node, 'hslClr')
  if (hslClr) {
    const h = parseInt(getAttr(hslClr, 'hue') || '0') / 60000
    const s = parseInt(getAttr(hslClr, 'sat') || '0') / 1000
    const l = parseInt(getAttr(hslClr, 'lum') || '0') / 1000
    return hslToHex(h, s, l)
  }

  // prstClr - 预设颜色
  const prstClr = getEl(node, 'prstClr')
  if (prstClr) {
    const val = getAttr(prstClr, 'val')
    if (val) return presetColorToHex(val)
  }

  // sysClr - 系统颜色
  const sysClr = getEl(node, 'sysClr')
  if (sysClr) {
    const lastClr = getAttr(sysClr, 'lastClr')
    if (lastClr) return '#' + lastClr
  }

  return undefined
}

/** 获取alpha修饰符 */
function getAlphaModifier(el: Element): number | undefined {
  const alpha = getEl(el, 'alpha')
  if (alpha) {
    const val = getAttr(alpha, 'val')
    if (val) return parseInt(val) / 1000
  }
  return undefined
}

/** hex颜色转rgba */
function hexToRgba(hex: string, alpha: number): string {
  hex = hex.replace('#', '')
  const r = parseInt(hex.substring(0, 2), 16)
  const g = parseInt(hex.substring(2, 4), 16)
  const b = parseInt(hex.substring(4, 6), 16)
  return `rgba(${r},${g},${b},${alpha})`
}

/** 应用颜色变换 */
function applyColorTransform(hexColor: string, transform: {
  lumMod?: number, lumOff?: number, tint?: number, shade?: number
}): string {
  hexColor = hexColor.replace('#', '')
  let r = parseInt(hexColor.substring(0, 2), 16)
  let g = parseInt(hexColor.substring(2, 4), 16)
  let b = parseInt(hexColor.substring(4, 6), 16)

  if (transform.tint !== undefined) {
    const tint = transform.tint / 100
    r = Math.round(r + (255 - r) * (1 - tint))
    g = Math.round(g + (255 - g) * (1 - tint))
    b = Math.round(b + (255 - b) * (1 - tint))
  }

  if (transform.shade !== undefined) {
    const shade = transform.shade / 100
    r = Math.round(r * shade)
    g = Math.round(g * shade)
    b = Math.round(b * shade)
  }

  if (transform.lumMod !== undefined) {
    const [h, s, l] = rgbToHsl(r, g, b)
    const newL = Math.min(100, l * (transform.lumMod / 100) + (transform.lumOff || 0))
    const [nr, ng, nb] = hslToRgb(h, s, newL)
    r = nr; g = ng; b = nb
  }

  r = Math.max(0, Math.min(255, r))
  g = Math.max(0, Math.min(255, g))
  b = Math.max(0, Math.min(255, b))

  return '#' + [r, g, b].map(c => c.toString(16).padStart(2, '0')).join('')
}

/** RGB 转 HSL */
function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  r /= 255; g /= 255; b /= 255
  const max = Math.max(r, g, b), min = Math.min(r, g, b)
  let h = 0, s = 0
  const l = (max + min) / 2
  if (max !== min) {
    const d = max - min
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
    switch (max) {
      case r: h = ((g - b) / d + (g < b ? 6 : 0)) / 6; break
      case g: h = ((b - r) / d + 2) / 6; break
      case b: h = ((r - g) / d + 4) / 6; break
    }
  }
  return [h * 360, s * 100, l * 100]
}

/** HSL 转 RGB */
function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  h /= 360; s /= 100; l /= 100
  let r: number, g: number, b: number
  if (s === 0) {
    r = g = b = l
  } else {
    const hue2rgb = (p: number, q: number, t: number) => {
      if (t < 0) t += 1
      if (t > 1) t -= 1
      if (t < 1 / 6) return p + (q - p) * 6 * t
      if (t < 1 / 2) return q
      if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
      return p
    }
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s
    const p = 2 * l - q
    r = hue2rgb(p, q, h + 1 / 3)
    g = hue2rgb(p, q, h)
    b = hue2rgb(p, q, h - 1 / 3)
  }
  return [Math.round(r * 255), Math.round(g * 255), Math.round(b * 255)]
}

/** HSL 转 Hex */
function hslToHex(h: number, s: number, l: number): string {
  const [r, g, b] = hslToRgb(h, s, l)
  return '#' + [r, g, b].map(c => c.toString(16).padStart(2, '0')).join('')
}

/** 预设颜色名转hex */
function presetColorToHex(name: string): string {
  const colors: Record<string, string> = {
    black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#00FF00',
    blue: '#0000FF', yellow: '#FFFF00', cyan: '#00FFFF', magenta: '#FF00FF',
    darkBlue: '#00008B', darkCyan: '#008B8B', darkGoldenrod: '#B8860B',
    darkGray: '#A9A9A9', darkGreen: '#006400', darkKhaki: '#BDB76B',
    darkMagenta: '#8B008B', darkOliveGreen: '#556B2F', darkOrange: '#FF8C00',
    darkOrchid: '#9932CC', darkRed: '#8B0000', darkSalmon: '#E9967A',
    darkSeaGreen: '#8FBC8F', darkSlateBlue: '#483D8B', darkSlateGray: '#2F4F4F',
    darkTurquoise: '#00CED1', darkViolet: '#9400D3', deepPink: '#FF1493',
    deepSkyBlue: '#00BFFF', dimGray: '#696969', dodgerBlue: '#1E90FF',
    firebrick: '#B22222', floralWhite: '#FFFAF0', forestGreen: '#228B22',
    gainsboro: '#DCDCDC', ghostWhite: '#F8F8FF', gold: '#FFD700',
    goldenrod: '#DAA520', gray: '#808080', grey: '#808080',
    honeydew: '#F0FFF0', hotPink: '#FF69B4', indianRed: '#CD5C5C',
    indigo: '#4B0082', ivory: '#FFFFF0', khaki: '#F0E68C',
    lavender: '#E6E6FA', lawnGreen: '#7CFC00', lemonChiffon: '#FFFACD',
    lightBlue: '#ADD8E6', lightCoral: '#F08080', lightCyan: '#E0FFFF',
    lightGoldenrodYellow: '#FAFAD2', lightGray: '#D3D3D3', lightGreen: '#90EE90',
    lightPink: '#FFB6C1', lightSalmon: '#FFA07A', lightSeaGreen: '#20B2AA',
    lightSkyBlue: '#87CEFA', lightSlateGray: '#778899', lightSteelBlue: '#B0C4DE',
    lightYellow: '#FFFFE0', lime: '#00FF00', limeGreen: '#32CD32',
    linen: '#FAF0E6', maroon: '#800000', mediumAquamarine: '#66CDAA',
    mediumBlue: '#0000CD', mediumOrchid: '#BA55D3', mediumPurple: '#9370DB',
    mediumSeaGreen: '#3CB371', mediumSlateBlue: '#7B68EE',
    mediumSpringGreen: '#00FA9A', mediumTurquoise: '#48D1CC',
    mediumVioletRed: '#C71585', midnightBlue: '#191970', mintCream: '#F5FFFA',
    mistyRose: '#FFE4E1', moccasin: '#FFE4B5', navajoWhite: '#FFDEAD',
    navy: '#000080', oldLace: '#FDF5E6', olive: '#808000',
    oliveDrab: '#6B8E23', orange: '#FFA500', orangeRed: '#FF4500',
    orchid: '#DA70D6', paleGoldenrod: '#EEE8AA', paleGreen: '#98FB98',
    paleTurquoise: '#AFEEEE', paleVioletRed: '#DB7093', papayaWhip: '#FFEFD5',
    peachPuff: '#FFDAB9', peru: '#CD853F', pink: '#FFC0CB',
    plum: '#DDA0DD', powderBlue: '#B0E0E6', purple: '#800080',
    rosyBrown: '#BC8F8F', royalBlue: '#4169E1', saddleBrown: '#8B4513',
    salmon: '#FA8072', sandyBrown: '#F4A460', seaGreen: '#2E8B57',
    seaShell: '#FFF5EE', sienna: '#A0522D', silver: '#C0C0C0',
    skyBlue: '#87CEEB', slateBlue: '#6A5ACD', slateGray: '#708090',
    snow: '#FFFAFA', springGreen: '#00FF7F', steelBlue: '#4682B4',
    tan: '#D2B48C', teal: '#008080', thistle: '#D8BFD8',
    tomato: '#FF6347', turquoise: '#40E0D0', violet: '#EE82EE',
    wheat: '#F5DEB3', whiteSmoke: '#F5F5F5', yellowGreen: '#9ACD32'
  }
  return colors[name] || '#000000'
}

/** 解析线条样式 */
function parseDashStyle(val: string): string {
  const map: Record<string, string> = {
    solid: 'solid', dot: 'dotted', dash: 'dashed',
    lgDash: 'dashed', dashDot: 'dashed', lgDashDot: 'dashed',
    lgDashDotDot: 'dashed', sysDash: 'dashed', sysDot: 'dotted',
    sysDashDot: 'dashed', sysDashDotDot: 'dashed'
  }
  return map[val] || 'solid'
}

// ==================== 主解析器 ====================

export class PPTXParser {
  private zip!: JSZip
  private themeColors: Record<string, string> = {}
  /** 主题字体（分别存储拉丁、东亚、复杂脚本） */
  private themeFonts = {
    majorLatin: 'Calibri',
    majorEA: '',
    majorCS: '',
    minorLatin: 'Calibri',
    minorEA: '',
    minorCS: '',
  }
  /** 主题背景填充样式列表 (bgFillStyleLst + fillStyleLst) */
  private themeBgFills: Element[] = []
  private themeFillStyles: Element[] = []
  /** 主题XML文档（用于bgRef解析） */
  private themeDoc: Document | null = null
  private mediaCache: Map<string, string> = new Map()
  /** 音频文件缓存 */
  private audioCache: Map<string, { url: string; type: string }> = new Map()
  private slideLayoutCache: Map<string, Document> = new Map()
  private slideMasterCache: Map<string, Document> = new Map()
  private slideRels: Map<string, Map<string, string>> = new Map()

  /** 主入口：解析PPTX文件 */
  async parse(file: File): Promise<Presentation> {
    const arrayBuffer = await file.arrayBuffer()
    this.zip = await JSZip.loadAsync(arrayBuffer)

    // 1. 解析主题
    await this.parseTheme()

    // 2. 解析所有主题关系文件（用于主题图片bg引用）
    await this.parseAllThemeRels()

    // 3. 解析演示文稿信息（尺寸、幻灯片列表）
    const { width, height, slidePaths } = await this.parsePresentationInfo()

    // 4. 提取所有媒体文件
    await this.extractMedia()

    // 5. 解析所有幻灯片（使用正确的文件路径，不假设连续编号）
    const slides: Slide[] = []
    for (let i = 0; i < slidePaths.length; i++) {
      try {
        const slide = await this.parseSlideByPath(slidePaths[i])
        slide.index = i
        slides.push(slide)
      } catch (e) {
        console.warn(`解析幻灯片 ${slidePaths[i]} 失败:`, e)
        slides.push({ index: i, elements: [] })
      }
    }

    // 收集所有音频文件
    const audioFiles: AudioFile[] = []
    for (const [name, info] of this.audioCache) {
      audioFiles.push({ name, url: info.url, type: info.type })
    }

    return {
      width,
      height,
      slides,
      theme: {
        colors: { ...this.themeColors },
        fonts: { ...this.themeFonts }
      },
      audioFiles: audioFiles.length > 0 ? audioFiles : undefined
    }
  }

  /** 读取ZIP中的XML文件并解析 */
  private async readXml(path: string): Promise<Document> {
    const file = this.zip.file(path)
    if (!file) throw new Error(`文件不存在: ${path}`)
    const text = await file.async('text')
    const parser = new DOMParser()
    return parser.parseFromString(text, 'application/xml')
  }

  /** 尝试读取XML文件 */
  private async tryReadXml(path: string): Promise<Document | null> {
    try {
      const file = this.zip.file(path)
      if (!file) return null
      const text = await file.async('text')
      const parser = new DOMParser()
      return parser.parseFromString(text, 'application/xml')
    } catch {
      return null
    }
  }

  // ========== 主题解析 ==========

  private async parseTheme(): Promise<void> {
    const doc = await this.tryReadXml('ppt/theme/theme1.xml')
    if (!doc) return
    this.themeDoc = doc

    const themeElements = getEl(doc.documentElement, 'themeElements')
    if (!themeElements) return

    // 解析颜色方案
    const clrScheme = getEl(themeElements, 'clrScheme')
    if (clrScheme) {
      const colorNames = [
        'dk1', 'dk2', 'lt1', 'lt2',
        'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6',
        'hlink', 'folHlink'
      ]
      for (const name of colorNames) {
        const colorEl = getEl(clrScheme, name)
        if (colorEl) {
          const srgb = getEl(colorEl, 'srgbClr')
          const sys = getEl(colorEl, 'sysClr')
          if (srgb) {
            this.themeColors[name] = '#' + (getAttr(srgb, 'val') || '000000')
          } else if (sys) {
            this.themeColors[name] = '#' + (getAttr(sys, 'lastClr') || '000000')
          }
        }
      }
      // 设置别名
      this.themeColors['tx1'] = this.themeColors['dk1'] || '#000000'
      this.themeColors['tx2'] = this.themeColors['dk2'] || '#000000'
      this.themeColors['bg1'] = this.themeColors['lt1'] || '#FFFFFF'
      this.themeColors['bg2'] = this.themeColors['lt2'] || '#FFFFFF'
    }

    // 解析格式方案中的填充样式（用于bgRef解析）
    const fmtScheme = getEl(themeElements, 'fmtScheme')
    if (fmtScheme) {
      // fillStyleLst: idx 1-3
      const fillStyleLst = getEl(fmtScheme, 'fillStyleLst')
      if (fillStyleLst) {
        this.themeFillStyles = Array.from(fillStyleLst.children)
      }
      // bgFillStyleLst: idx 1001+
      const bgFillStyleLst = getEl(fmtScheme, 'bgFillStyleLst')
      if (bgFillStyleLst) {
        this.themeBgFills = Array.from(bgFillStyleLst.children)
      }
    }

    // 解析字体方案
    const fontScheme = getEl(themeElements, 'fontScheme')
    if (fontScheme) {
      const majorFont = getEl(fontScheme, 'majorFont')
      const minorFont = getEl(fontScheme, 'minorFont')
      if (majorFont) {
        const latin = getEl(majorFont, 'latin')
        const ea = getEl(majorFont, 'ea')
        const cs = getEl(majorFont, 'cs')
        if (latin) this.themeFonts.majorLatin = getAttr(latin, 'typeface') || 'Calibri'
        if (ea) this.themeFonts.majorEA = getAttr(ea, 'typeface') || ''
        if (cs) this.themeFonts.majorCS = getAttr(cs, 'typeface') || ''
      }
      if (minorFont) {
        const latin = getEl(minorFont, 'latin')
        const ea = getEl(minorFont, 'ea')
        const cs = getEl(minorFont, 'cs')
        if (latin) this.themeFonts.minorLatin = getAttr(latin, 'typeface') || 'Calibri'
        if (ea) this.themeFonts.minorEA = getAttr(ea, 'typeface') || ''
        if (cs) this.themeFonts.minorCS = getAttr(cs, 'typeface') || ''
      }
    }
  }

  /** 解析所有主题的关系文件 */
  private async parseAllThemeRels(): Promise<void> {
    // 扫描所有主题文件
    const themeFiles: string[] = []
    this.zip.forEach((path) => {
      if (/^ppt\/theme\/theme\d+\.xml$/.test(path)) {
        themeFiles.push(path)
      }
    })
    for (const themePath of themeFiles) {
      await this.parseRels(themePath)
    }
    // 保底：确保theme1有
    if (!this.slideRels.has('ppt/theme/theme1.xml')) {
      await this.parseRels('ppt/theme/theme1.xml')
    }
  }

  // ========== 演示文稿信息 ==========

  private async parsePresentationInfo(): Promise<{
    width: number; height: number; slidePaths: string[]
  }> {
    const doc = await this.readXml('ppt/presentation.xml')
    const root = doc.documentElement

    // 幻灯片尺寸
    const sldSz = getEl(root, 'sldSz')
    const width = sldSz ? emuToPx(parseInt(getAttr(sldSz, 'cx') || '12192000')) : 1280
    const height = sldSz ? emuToPx(parseInt(getAttr(sldSz, 'cy') || '6858000')) : 720

    // 解析演示文稿关系文件，获取 rId -> 实际slide文件路径 的映射
    const presRels = await this.parseRels('ppt/presentation.xml')

    // 从 sldIdLst 中按顺序获取 slide 的 rId，再映射到实际路径
    const slidePaths: string[] = []
    const sldIdLst = getEl(root, 'sldIdLst')
    if (sldIdLst) {
      const sldIds = getEls(sldIdLst, 'sldId')
      for (const sldId of sldIds) {
        const rId = getAttr(sldId, 'r:id')
        if (rId) {
          const target = presRels.get(rId)
          if (target) {
            // 相对于 ppt/ 目录的路径
            const fullPath = this.normalizePath('ppt/presentation.xml', target)
            slidePaths.push(fullPath)
          }
        }
      }
    }

    // 如果没找到有效路径，回退到扫描文件
    if (slidePaths.length === 0) {
      let i = 1
      while (this.zip.file(`ppt/slides/slide${i}.xml`)) {
        slidePaths.push(`ppt/slides/slide${i}.xml`)
        i++
      }
    }

    return { width, height, slidePaths }
  }

  // ========== 媒体文件提取 ==========

  private async extractMedia(): Promise<void> {
    const promises: Promise<void>[] = []

    const imageMimeMap: Record<string, string> = {
      png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
      gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml',
      tiff: 'image/tiff', tif: 'image/tiff', emf: 'image/emf',
      wmf: 'image/wmf', webp: 'image/webp'
    }
    const audioMimeMap: Record<string, string> = {
      mp3: 'audio/mpeg', wav: 'audio/wav', m4a: 'audio/mp4',
      wma: 'audio/x-ms-wma', ogg: 'audio/ogg', aac: 'audio/aac',
      flac: 'audio/flac', mid: 'audio/midi', midi: 'audio/midi'
    }

    this.zip.forEach((relativePath, file) => {
      if (relativePath.startsWith('ppt/media/') && !file.dir) {
        promises.push(
          file.async('blob').then(blob => {
            const ext = relativePath.split('.').pop()?.toLowerCase() || ''
            const fileName = relativePath.replace('ppt/media/', '')

            if (audioMimeMap[ext]) {
              // 音频文件
              const mime = audioMimeMap[ext]
              const url = URL.createObjectURL(new Blob([blob], { type: mime }))
              this.audioCache.set(fileName, { url, type: mime })
              this.audioCache.set(relativePath, { url, type: mime })
              this.audioCache.set('../media/' + fileName, { url, type: mime })
              // 同时放入 mediaCache 便于引用查找
              this.mediaCache.set(fileName, url)
              this.mediaCache.set(relativePath, url)
              this.mediaCache.set('../media/' + fileName, url)
            } else {
              // 图片文件
              const mime = imageMimeMap[ext] || 'application/octet-stream'
              const url = URL.createObjectURL(new Blob([blob], { type: mime }))
              this.mediaCache.set(fileName, url)
              this.mediaCache.set(relativePath, url)
              this.mediaCache.set('../media/' + fileName, url)
              this.mediaCache.set('media/' + fileName, url)
              // 兼容绝对路径引用
              this.mediaCache.set('/ppt/media/' + fileName, url)
            }
          })
        )
      }
    })

    await Promise.all(promises)
  }

  // ========== 关系文件解析 ==========

  private async parseRels(xmlPath: string): Promise<Map<string, string>> {
    // 缓存检查
    if (this.slideRels.has(xmlPath)) {
      return this.slideRels.get(xmlPath)!
    }

    const dir = xmlPath.substring(0, xmlPath.lastIndexOf('/'))
    const fileName = xmlPath.substring(xmlPath.lastIndexOf('/') + 1)
    const relsPath = `${dir}/_rels/${fileName}.rels`

    const rels = new Map<string, string>()
    const doc = await this.tryReadXml(relsPath)
    if (doc) {
      const relationships = getEls(doc.documentElement, 'Relationship')
      for (const rel of relationships) {
        const id = getAttr(rel, 'Id')
        const target = getAttr(rel, 'Target')
        if (id && target) {
          rels.set(id, target)
        }
      }
    }

    this.slideRels.set(xmlPath, rels)
    return rels
  }

  // ========== 辅助：规范化ZIP内路径 ==========

  private normalizePath(basePath: string, relTarget: string): string {
    // basePath: 'ppt/slides/slide1.xml'  relTarget: '../slideLayouts/slideLayout1.xml'
    const baseDir = basePath.substring(0, basePath.lastIndexOf('/'))
    const parts = (baseDir + '/' + relTarget).split('/')
    const result: string[] = []
    for (const p of parts) {
      if (p === '..') result.pop()
      else if (p !== '.') result.push(p)
    }
    return result.join('/')
  }

  // ========== 幻灯片解析 ==========

  /** 查找幻灯片引用的布局路径和文档 */
  private async resolveSlideLayout(slidePath: string, slideRels: Map<string, string>): Promise<{
    layoutPath: string; layoutDoc: Document; layoutRels: Map<string, string>
  } | null> {
    for (const [, target] of slideRels) {
      if (target.includes('slideLayout') || target.includes('SlideLayout')) {
        const layoutPath = this.normalizePath(slidePath, target)
        try {
          let layoutDoc = this.slideLayoutCache.get(layoutPath)
          if (!layoutDoc) {
            layoutDoc = await this.readXml(layoutPath)
            this.slideLayoutCache.set(layoutPath, layoutDoc)
          }
          const layoutRels = await this.parseRels(layoutPath)
          return { layoutPath, layoutDoc, layoutRels }
        } catch (e) {
          console.warn(`[PPT] 读取布局 ${layoutPath} 失败:`, e)
        }
      }
    }
    return null
  }

  /** 查找布局引用的母版路径和文档 */
  private async resolveLayoutMaster(layoutPath: string, layoutRels: Map<string, string>): Promise<{
    masterPath: string; masterDoc: Document; masterRels: Map<string, string>
  } | null> {
    for (const [, target] of layoutRels) {
      if (target.includes('slideMaster') || target.includes('SlideMaster')) {
        const masterPath = this.normalizePath(layoutPath, target)
        try {
          let masterDoc = this.slideMasterCache.get(masterPath)
          if (!masterDoc) {
            masterDoc = await this.readXml(masterPath)
            this.slideMasterCache.set(masterPath, masterDoc)
          }
          const masterRels = await this.parseRels(masterPath)
          return { masterPath, masterDoc, masterRels }
        } catch (e) {
          console.warn(`[PPT] 读取母版 ${masterPath} 失败:`, e)
        }
      }
    }
    return null
  }

  /** 从spTree中解析元素列表 */
  private parseSpTreeElements(doc: Document, rels: Map<string, string>): SlideElement[] {
    const root = doc.documentElement
    const cSld = getEl(root, 'cSld')
    const spTree = cSld ? getEl(cSld, 'spTree') : null
    const elements: SlideElement[] = []
    if (spTree) {
      for (const child of Array.from(spTree.children)) {
        const parsed = this.parseElement(child, rels)
        if (parsed) elements.push(parsed)
      }
    }
    return elements
  }

  /** 按路径解析幻灯片（核心方法） */
  private async parseSlideByPath(slidePath: string): Promise<Slide> {
    const doc = await this.readXml(slidePath)
    const rels = await this.parseRels(slidePath)
    const root = doc.documentElement

    // ======= 解析布局和母版 =======
    const layout = await this.resolveSlideLayout(slidePath, rels)
    const master = layout ? await this.resolveLayoutMaster(layout.layoutPath, layout.layoutRels) : null

    // ======= 背景继承链：幻灯片 > 布局 > 母版 =======
    let background = this.parseBackground(root, rels)
    if (!background || background.type === 'none') {
      if (layout) {
        background = this.parseBackground(layout.layoutDoc.documentElement, layout.layoutRels)
      }
    }
    if (!background || background.type === 'none') {
      if (master) {
        background = this.parseBackground(master.masterDoc.documentElement, master.masterRels)
      }
    }

    // ======= 如果仍然没有背景，尝试从母版的bgRef用所有可能的rels解析 =======
    if (!background || background.type === 'none') {
      background = this.tryResolveMasterBgWithAllRels(master?.masterDoc, master?.masterRels)
    }

    // ======= 解析幻灯片自身元素 =======
    const cSld = getEl(root, 'cSld')
    const spTree = cSld ? getEl(cSld, 'spTree') : null
    const slideElements: SlideElement[] = []

    if (spTree) {
      for (const child of Array.from(spTree.children)) {
        const parsed = this.parseElement(child, rels)
        if (parsed) slideElements.push(parsed)
      }
    }

    // ======= 从母版和布局继承视觉元素（装饰、logo、背景图等） =======
    const inheritedElements: SlideElement[] = []

    // 幻灯片自身是否允许显示母版/布局形状
    const slideShowMasterSp = getAttr(root, 'showMasterSp') !== '0'
    // 布局是否允许显示母版形状
    const layoutShowMasterSp = layout
      ? getAttr(layout.layoutDoc.documentElement, 'showMasterSp') !== '0'
      : true

    // 从母版继承非占位符形状
    if (master && slideShowMasterSp && layoutShowMasterSp) {
      try {
        const masterElements = this.parseSpTreeElements(master.masterDoc, master.masterRels)
        for (const mEl of masterElements) {
          // 只继承视觉元素：图片、有填充的无文本形状
          // 不继承占位符（有文本的shape），避免显示模板占位文字
          if (mEl.type === 'image' || (mEl.type === 'shape' && mEl.fill && mEl.fill.type !== 'none' && !mEl.text)) {
            inheritedElements.push(mEl)
          }
        }
      } catch (e) {
        console.warn('[PPT] 解析母版元素失败:', e)
      }
    }

    // 从布局继承非占位符形状
    if (layout && slideShowMasterSp) {
      try {
        const layoutElements = this.parseSpTreeElements(layout.layoutDoc, layout.layoutRels)
        for (const lEl of layoutElements) {
          if (lEl.type === 'image' || (lEl.type === 'shape' && lEl.fill && lEl.fill.type !== 'none' && !lEl.text)) {
            inheritedElements.push(lEl)
          }
        }
      } catch (e) {
        console.warn('[PPT] 解析布局元素失败:', e)
      }
    }

    // 合并：继承元素在前（先渲染、在底层），slide自身元素在上层
    const elements = [...inheritedElements, ...slideElements]

    // ======= 解析幻灯片切换效果 =======
    const transition = this.parseTransition(root)

    // ======= 解析幻灯片关联的音频 =======
    const audioUrls = this.parseSlideAudio(root, rels)

    // ======= 解析入场动画，关联到元素 =======
    this.parseSlideAnimations(root, elements)

    return {
      index: 0,
      background,
      elements,
      transition,
      audioUrls: audioUrls.length > 0 ? audioUrls : undefined
    }
  }

  /** 尝试用所有已缓存的rels解析母版背景 */
  private tryResolveMasterBgWithAllRels(masterDoc?: Document, masterRels?: Map<string, string>): Background | undefined {
    if (!masterDoc) return undefined
    const root = masterDoc.documentElement
    const cSld = getEl(root, 'cSld')
    const bg = cSld ? getEl(cSld, 'bg') : null
    if (!bg) return undefined

    const bgRef = getEl(bg, 'bgRef')
    if (!bgRef) return undefined

    const idx = parseInt(getAttr(bgRef, 'idx') || '0')
    const overrideColor = parseColorNode(bgRef, this.themeColors)

    let fillEl: Element | undefined
    if (idx >= 1001 && this.themeBgFills.length > 0) {
      fillEl = this.themeBgFills[idx - 1001]
    } else if (idx >= 1 && idx <= 999 && this.themeFillStyles.length > 0) {
      fillEl = this.themeFillStyles[idx - 1]
    }

    if (!fillEl) {
      return overrideColor ? { type: 'solid', color: overrideColor } : undefined
    }

    if (fillEl.localName === 'blipFill') {
      // 尝试所有可能的rels来解析图片
      for (const [, cachedRels] of this.slideRels) {
        const imageUrl = this.resolveBlipImage(fillEl, cachedRels)
        if (imageUrl) return { type: 'image', imageUrl }
      }
      // 也尝试用母版自己的rels
      if (masterRels) {
        const imageUrl = this.resolveBlipImage(fillEl, masterRels)
        if (imageUrl) return { type: 'image', imageUrl }
      }
    }

    if (fillEl.localName === 'solidFill') {
      const color = overrideColor || parseColorNode(fillEl, this.themeColors)
      return { type: 'solid', color: color || '#FFFFFF' }
    }

    if (fillEl.localName === 'gradFill') {
      return { type: 'gradient', gradient: this.parseGradient(fillEl) }
    }

    return overrideColor ? { type: 'solid', color: overrideColor } : undefined
  }

  // ========== 幻灯片音频解析 ==========

  private parseSlideAudio(root: Element, rels: Map<string, string>): string[] {
    const audioUrls: string[] = []

    // 查找音频关系类型：audio, video 等
    for (const [rId, target] of rels) {
      const mediaName = target.replace(/^.*\/media\//, '')
      const ext = mediaName.split('.').pop()?.toLowerCase() || ''
      const audioExts = ['mp3', 'wav', 'm4a', 'wma', 'ogg', 'aac', 'flac', 'mid', 'midi']
      if (audioExts.includes(ext)) {
        const cached = this.audioCache.get(mediaName) || this.audioCache.get(target)
        if (cached) {
          audioUrls.push(cached.url)
        }
      }
    }

    return [...new Set(audioUrls)]
  }

  // ========== 背景解析（含bgRef完整解析） ==========

  private parseBackground(root: Element, rels: Map<string, string>): Background | undefined {
    const cSld = getEl(root, 'cSld')
    const bg = cSld ? getEl(cSld, 'bg') : getEl(root, 'bg')
    if (!bg) return undefined

    const bgPr = getEl(bg, 'bgPr')
    const bgRef = getEl(bg, 'bgRef')

    if (bgPr) {
      return this.parseBgFillElement(bgPr, rels)
    }

    if (bgRef) {
      return this.resolveBgRef(bgRef, rels)
    }

    return undefined
  }

  /** 解析bgPr内的填充元素 */
  private parseBgFillElement(container: Element, rels: Map<string, string>): Background | undefined {
    // 纯色填充
    const solidFill = getEl(container, 'solidFill')
    if (solidFill) {
      const color = parseColorNode(solidFill, this.themeColors)
      return { type: 'solid', color: color || '#FFFFFF' }
    }

    // 渐变填充
    const gradFill = getEl(container, 'gradFill')
    if (gradFill) {
      return { type: 'gradient', gradient: this.parseGradient(gradFill) }
    }

    // 图片填充
    const blipFill = getEl(container, 'blipFill')
    if (blipFill) {
      const imageUrl = this.resolveBlipImage(blipFill, rels)
      if (imageUrl) {
        return { type: 'image', imageUrl }
      }
    }

    // 图案填充 (fallback to foreground color)
    const pattFill = getEl(container, 'pattFill')
    if (pattFill) {
      const fgClr = getEl(pattFill, 'fgClr')
      const bgClr = getEl(pattFill, 'bgClr')
      const fgColor = fgClr ? parseColorNode(fgClr, this.themeColors) : undefined
      const bgColor = bgClr ? parseColorNode(bgClr, this.themeColors) : undefined
      return { type: 'solid', color: fgColor || bgColor || '#FFFFFF' }
    }

    // noFill
    const noFill = getEl(container, 'noFill')
    if (noFill) return { type: 'none' }

    return undefined
  }

  /** 从blipFill中解析图片URL */
  private resolveBlipImage(blipFill: Element, rels: Map<string, string>): string | undefined {
    const blip = getEl(blipFill, 'blip')
    if (!blip) return undefined

    // 尝试多种属性名获取嵌入引用ID
    const embed = getAttr(blip, 'r:embed')
      || getAttr(blip, 'embed')
      || blip.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed')
    if (!embed) return undefined

    const target = rels.get(embed)
    if (!target) {
      // 如果在当前rels中找不到，尝试在所有缓存的rels中查找
      for (const [, cachedRels] of this.slideRels) {
        const cachedTarget = cachedRels.get(embed)
        if (cachedTarget) {
          const url = this.resolveMediaPath(cachedTarget)
          if (url) return url
        }
      }
      return undefined
    }

    return this.resolveMediaPath(target)
  }

  /** 多策略解析媒体文件路径 */
  private resolveMediaPath(target: string): string | undefined {
    // 直接查找
    let url = this.mediaCache.get(target)
    if (url) return url

    // 提取纯文件名
    const mediaName = target.replace(/^.*[/\\]media[/\\]/, '').replace(/^.*[/\\]/, '')

    // 尝试各种路径变体
    const pathVariants = [
      mediaName,
      'ppt/media/' + mediaName,
      '../media/' + mediaName,
      'media/' + mediaName,
      '/ppt/media/' + mediaName,
    ]

    for (const variant of pathVariants) {
      url = this.mediaCache.get(variant)
      if (url) return url
    }

    // 尝试 normalizePath 风格（去掉相对路径前缀）
    const normalized = target.replace(/\.\.\//g, '').replace(/^\//, '')
    url = this.mediaCache.get(normalized)
    if (url) return url

    // 添加 ppt/ 前缀尝试
    if (!target.startsWith('ppt/') && !target.startsWith('/')) {
      url = this.mediaCache.get('ppt/' + target)
      if (url) return url
    }

    // 最后尝试：遍历所有缓存，查找文件名匹配
    const lowerMediaName = mediaName.toLowerCase()
    for (const [cachedPath, cachedUrl] of this.mediaCache) {
      const cachedName = cachedPath.replace(/^.*[/\\]/, '').toLowerCase()
      if (cachedName === lowerMediaName) {
        return cachedUrl
      }
    }

    console.warn(`[PPT] 无法解析媒体路径: "${target}", 文件名: "${mediaName}", 缓存大小: ${this.mediaCache.size}`)
    return undefined
  }

  /** 解析bgRef: 通过idx查找主题中的bgFillStyleLst或fillStyleLst */
  private resolveBgRef(bgRef: Element, rels: Map<string, string>): Background | undefined {
    const idx = parseInt(getAttr(bgRef, 'idx') || '0')
    // bgRef内联的颜色覆盖（schemeClr等）
    const overrideColor = parseColorNode(bgRef, this.themeColors)

    // idx >= 1001 -> bgFillStyleLst (1001=第1个, 1002=第2个...)
    // idx 1-999 -> fillStyleLst
    let fillEl: Element | undefined

    if (idx >= 1001 && this.themeBgFills.length > 0) {
      const listIdx = idx - 1001
      if (listIdx >= 0 && listIdx < this.themeBgFills.length) {
        fillEl = this.themeBgFills[listIdx]
      }
    } else if (idx >= 1 && idx <= 999 && this.themeFillStyles.length > 0) {
      const listIdx = idx - 1
      if (listIdx >= 0 && listIdx < this.themeFillStyles.length) {
        fillEl = this.themeFillStyles[listIdx]
      }
    }

    if (fillEl) {
      const localName = fillEl.localName

      if (localName === 'solidFill') {
        // 如果bgRef有内联颜色覆盖，优先使用
        const color = overrideColor || parseColorNode(fillEl, this.themeColors)
        return { type: 'solid', color: color || '#FFFFFF' }
      }

      if (localName === 'gradFill') {
        const gradient = this.parseGradient(fillEl)
        // 如果有覆盖颜色，替换渐变起始色
        if (overrideColor && gradient.stops.length > 0) {
          gradient.stops[0].color = overrideColor
        }
        return { type: 'gradient', gradient }
      }

      if (localName === 'blipFill') {
        // 主题中的图片填充引用 - 尝试从所有可能的rels中解析
        // 优先使用主题rels
        for (const [key, cachedRels] of this.slideRels) {
          if (key.includes('theme')) {
            const imageUrl = this.resolveBlipImage(fillEl, cachedRels)
            if (imageUrl) return { type: 'image', imageUrl }
          }
        }
        // 然后尝试传入的rels
        const imageUrl = this.resolveBlipImage(fillEl, rels)
        if (imageUrl) return { type: 'image', imageUrl }
        // 最后尝试所有其他rels
        for (const [, cachedRels] of this.slideRels) {
          const url = this.resolveBlipImage(fillEl, cachedRels)
          if (url) return { type: 'image', imageUrl: url }
        }
      }

      if (localName === 'pattFill') {
        const fgClr = getEl(fillEl, 'fgClr')
        const color = overrideColor || (fgClr ? parseColorNode(fgClr, this.themeColors) : undefined)
        return { type: 'solid', color: color || '#FFFFFF' }
      }

      if (localName === 'noFill') {
        return { type: 'none' }
      }
    }

    // 如果找不到主题填充，使用内联颜色
    if (overrideColor) {
      return { type: 'solid', color: overrideColor }
    }

    return undefined
  }

  // ========== 入场动画解析 ==========

  /**
   * 解析幻灯片的 <p:timing> 节点，提取入场动画并关联到元素
   */
  private parseSlideAnimations(root: Element, elements: SlideElement[]): void {
    const timing = getEl(root, 'timing')
    if (!timing) return

    const tnLst = getEl(timing, 'tnLst')
    if (!tnLst) return

    // 构建 shapeId -> element 映射
    const shapeMap = new Map<string, SlideElement>()
    for (const el of elements) {
      if (el.shapeId) shapeMap.set(el.shapeId, el)
      if (el.children) {
        for (const child of el.children) {
          if (child.shapeId) shapeMap.set(child.shapeId, child)
        }
      }
    }

    if (shapeMap.size === 0) return

    // 递归收集所有动画节点
    let animOrder = 0
    let totalDelay = 0

    const processNode = (node: Element, inheritDelay: number) => {
      const localName = node.localName

      // 处理 par (parallel) 和 seq (sequence)
      if (localName === 'par' || localName === 'seq') {
        const cTn = getEl(node, 'cTn')
        const nodeDelay = cTn ? this.parseCTnDelay(cTn) : 0
        const childList = cTn ? getEl(cTn, 'childTnLst') : null
        if (childList) {
          let seqDelay = inheritDelay + nodeDelay
          for (const child of Array.from(childList.children)) {
            processNode(child, seqDelay)
            if (localName === 'seq') {
              // 顺序执行，后续动画的延迟累加
              seqDelay += this.getNodeDuration(child)
            }
          }
        }
        return
      }

      // 处理具体动画效果
      if (['animEffect', 'anim', 'animMotion', 'set', 'animScale', 'animRot', 'animClr'].includes(localName)) {
        const cBhvr = getEl(node, 'cBhvr')
        if (!cBhvr) return

        const cTn = getEl(cBhvr, 'cTn')
        const tgtEl = getEl(cBhvr, 'tgtEl')
        if (!tgtEl) return

        const spTgt = getEl(tgtEl, 'spTgt')
        if (!spTgt) return

        const spid = getAttr(spTgt, 'spid')
        if (!spid) return

        const element = shapeMap.get(spid)
        if (!element || element.animation) return // 已有动画则跳过

        const dur = cTn ? parseInt(getAttr(cTn, 'dur') || '500') : 500
        const duration = dur === 0 || isNaN(dur) ? 500 : Math.min(dur, 3000)

        let effect: ElementAnimation['effect'] = 'fade'
        let direction: ElementAnimation['direction'] | undefined

        if (localName === 'animEffect') {
          const transitionVal = getAttr(node, 'transition') || ''
          const filterVal = getAttr(node, 'filter') || ''

          if (filterVal.includes('fade')) effect = 'fade'
          else if (filterVal.includes('wipe')) {
            effect = 'wipe'
            if (filterVal.includes('down')) direction = 'down'
            else if (filterVal.includes('up')) direction = 'up'
            else if (filterVal.includes('left')) direction = 'left'
            else if (filterVal.includes('right')) direction = 'right'
          }
          else if (filterVal.includes('blinds') || filterVal.includes('strips')) effect = 'wipe'
          else if (filterVal.includes('wheel')) effect = 'wheel'
          else if (filterVal.includes('zoom')) effect = 'zoom'
          else if (filterVal.includes('bounce')) effect = 'bounce'
          else if (filterVal.includes('fly') || filterVal.includes('slide')) {
            effect = 'flyIn'
            if (filterVal.includes('fromBottom') || filterVal.includes('down')) direction = 'up'
            else if (filterVal.includes('fromTop') || filterVal.includes('up')) direction = 'down'
            else if (filterVal.includes('fromLeft') || filterVal.includes('left')) direction = 'right'
            else if (filterVal.includes('fromRight') || filterVal.includes('right')) direction = 'left'
            else direction = 'up'
          }
          else if (transitionVal === 'in') effect = 'fade'
          else effect = 'appear'
        } else if (localName === 'set') {
          effect = 'appear'
        } else if (localName === 'anim') {
          // 属性动画 - 检查 attrName
          const attrNameEl = getEl(cBhvr, 'attrNameLst')
          if (attrNameEl) {
            const attrName = attrNameEl.textContent?.toLowerCase() || ''
            if (attrName.includes('ppt_x') || attrName.includes('ppt_y')) {
              effect = 'flyIn'
              direction = attrName.includes('ppt_y') ? 'up' : 'left'
            }
          }
        } else if (localName === 'animScale') {
          effect = 'zoom'
        } else if (localName === 'animMotion') {
          effect = 'flyIn'
          direction = 'left'
        }

        element.animation = {
          effect,
          direction,
          duration,
          delay: inheritDelay + totalDelay,
          order: animOrder++
        }
      }
    }

    // 从根 par 节点开始处理
    const rootPar = getEl(tnLst, 'par')
    if (rootPar) {
      processNode(rootPar, 0)
    }
  }

  /** 解析cTn节点的延迟 */
  private parseCTnDelay(cTn: Element): number {
    const stCondLst = getEl(cTn, 'stCondLst')
    if (!stCondLst) return 0
    const cond = getEl(stCondLst, 'cond')
    if (!cond) return 0
    const delay = getAttr(cond, 'delay')
    if (delay && delay !== 'indefinite') {
      return parseInt(delay) || 0
    }
    return 0
  }

  /** 获取节点的总持续时间 */
  private getNodeDuration(node: Element): number {
    const cTn = getEl(node, 'cTn')
    if (cTn) {
      const dur = getAttr(cTn, 'dur')
      if (dur && dur !== 'indefinite') return parseInt(dur) || 500
    }
    const cBhvr = getEl(node, 'cBhvr')
    if (cBhvr) {
      const cTn2 = getEl(cBhvr, 'cTn')
      if (cTn2) {
        const dur = getAttr(cTn2, 'dur')
        if (dur && dur !== 'indefinite') return parseInt(dur) || 500
      }
    }
    return 500
  }

  // ========== 幻灯片切换效果解析 ==========

  private parseTransition(root: Element): SlideTransition | undefined {
    const transition = getEl(root, 'transition')
    if (!transition) return undefined

    const result: SlideTransition = {
      type: 'fade',
      duration: 400
    }

    // 持续时间 (spd: slow=1000, med=500, fast=250; 或 dur 自定义毫秒)
    const spd = getAttr(transition, 'spd')
    const dur = getAttr(transition, 'dur')
    if (dur) {
      result.duration = parseInt(dur)
    } else if (spd) {
      const speedMap: Record<string, number> = { slow: 1000, med: 500, fast: 250 }
      result.duration = speedMap[spd] || 500
    }

    // 是否点击前进
    const advClick = getAttr(transition, 'advClick')
    result.advClick = advClick !== '0'

    // 自动前进延迟
    const advTm = getAttr(transition, 'advTm')
    if (advTm) result.advTm = parseInt(advTm)

    // 检测具体过渡类型（子元素决定类型）
    const childNames = Array.from(transition.children).map(c => c.localName)

    for (const name of childNames) {
      const el = getEl(transition, name)
      const dir = el ? getAttr(el, 'dir') : undefined

      switch (name) {
        case 'fade':
          result.type = 'fade'
          break
        case 'push':
          result.type = 'push'
          result.dir = (dir as SlideTransition['dir']) || 'l'
          break
        case 'wipe':
          result.type = 'wipe'
          result.dir = (dir as SlideTransition['dir']) || 'd'
          break
        case 'split':
          result.type = 'split'
          result.dir = (dir as SlideTransition['dir']) || 'hor'
          break
        case 'cover':
          result.type = 'cover'
          result.dir = (dir as SlideTransition['dir']) || 'l'
          break
        case 'pull': // uncover
          result.type = 'uncover'
          result.dir = (dir as SlideTransition['dir']) || 'l'
          break
        case 'strips':
          result.type = 'strips'
          break
        case 'blinds':
          result.type = 'blinds'
          result.dir = (dir as SlideTransition['dir']) || 'hor'
          break
        case 'dissolve':
          result.type = 'dissolve'
          break
        case 'checker':
          result.type = 'checker'
          break
        case 'cut':
          result.type = 'cut'
          break
        case 'random':
          result.type = 'random'
          break
        case 'randomBar':
          result.type = 'dissolve' // approximate
          break
        // 其他高级过渡 fallback to fade
        case 'wheel':
        case 'circle':
        case 'diamond':
        case 'plus':
        case 'wedge':
        case 'zoom':
        case 'newsflash':
          result.type = 'fade' // CSS-friendly fallback
          break
        default:
          break
      }
    }

    // 如果没有子元素 (只有 <p:transition/> 属性)，默认 none
    if (childNames.length === 0) {
      result.type = 'none'
    }

    return result
  }

  // ========== 元素解析 ==========

  private parseElement(el: Element, rels: Map<string, string>): SlideElement | null {
    const localName = el.localName

    switch (localName) {
      case 'sp': return this.parseShape(el, rels)
      case 'pic': return this.parsePicture(el, rels)
      case 'grpSp': return this.parseGroupShape(el, rels)
      case 'graphicFrame': return this.parseGraphicFrame(el, rels)
      case 'cxnSp': return this.parseConnector(el, rels)
      default: return null
    }
  }

  // ========== 形状解析 ==========

  private parseShape(sp: Element, rels: Map<string, string>): SlideElement | null {
    const spPr = getEl(sp, 'spPr')
    if (!spPr) return null

    const transform = this.parseTransform(spPr)
    if (!transform) return null

    // 提取形状ID（用于动画关联）
    const nvSpPr = getEl(sp, 'nvSpPr')
    const cNvPr = nvSpPr ? getEl(nvSpPr, 'cNvPr') : null
    const shapeId = (cNvPr ? getAttr(cNvPr, 'id') : undefined) || undefined

    // 预设几何图形
    const prstGeom = getEl(spPr, 'prstGeom')
    const geometry = prstGeom ? getAttr(prstGeom, 'prst') || 'rect' : 'rect'

    // 自定义几何图形
    const custGeom = getEl(spPr, 'custGeom')
    let customPath: string | undefined
    if (custGeom) {
      customPath = this.parseCustomGeometry(custGeom, transform.width, transform.height)
    }

    // 填充
    const fill = this.parseFill(spPr, rels)

    // 边框/轮廓
    const border = this.parseOutline(spPr)

    // 文本
    const txBody = getEl(sp, 'txBody')
    const text = txBody ? this.parseTextBody(txBody) : undefined

    // 阴影
    const shadow = this.parseShadow(spPr)

    // 圆角
    let borderRadius: number | undefined
    if (geometry === 'roundRect') {
      const avLst = prstGeom ? getEl(prstGeom, 'avLst') : null
      const gd = avLst ? getEl(avLst, 'gd') : null
      if (gd) {
        const fmla = getAttr(gd, 'fmla')
        if (fmla) {
          const val = parseInt(fmla.replace('val ', ''))
          if (!isNaN(val)) {
            borderRadius = Math.round(Math.min(transform.width, transform.height) * val / 100000)
          }
        }
      }
      if (!borderRadius) {
        borderRadius = Math.round(Math.min(transform.width, transform.height) * 0.16667)
      }
    }

    // 判断是否有可见内容
    const hasVisibleContent = fill || border || (text && text.paragraphs.some(p => p.runs.some(r => r.text.trim())))
    if (!hasVisibleContent && !customPath && geometry === 'rect') {
      // 纯文本框，可能只有文本
      if (!text) return null
    }

    return {
      type: 'shape',
      shapeId,
      ...transform,
      geometry,
      customPath,
      fill: fill || undefined,
      border: border || undefined,
      text,
      shadow,
      borderRadius
    }
  }

  // ========== 图片解析 ==========

  private parsePicture(pic: Element, rels: Map<string, string>): SlideElement | null {
    const spPr = getEl(pic, 'spPr')
    if (!spPr) return null

    const transform = this.parseTransform(spPr)
    if (!transform) return null

    // 提取形状ID
    const nvPicPr = getEl(pic, 'nvPicPr')
    const cNvPr = nvPicPr ? getEl(nvPicPr, 'cNvPr') : null
    const shapeId = (cNvPr ? getAttr(cNvPr, 'id') : undefined) || undefined

    // 获取图片引用
    const blipFill = getEl(pic, 'blipFill')
    let imageUrl: string | undefined

    if (blipFill) {
      const blip = getEl(blipFill, 'blip')
      if (blip) {
        const embed = getAttr(blip, 'r:embed') || getAttr(blip, 'embed')
        if (embed) {
          const target = rels.get(embed)
          if (target) {
            imageUrl = this.resolveMediaPath(target)
          }
        }
      }
    }

    // 边框
    const border = this.parseOutline(spPr)

    // 阴影
    const shadow = this.parseShadow(spPr)

    return {
      type: 'image',
      shapeId,
      ...transform,
      imageUrl,
      border: border || undefined,
      shadow
    }
  }

  // ========== 组合形状解析 ==========

  private parseGroupShape(grpSp: Element, rels: Map<string, string>): SlideElement | null {
    const grpSpPr = getEl(grpSp, 'grpSpPr')
    if (!grpSpPr) return null

    const xfrm = getEl(grpSpPr, 'xfrm')
    if (!xfrm) return null

    const off = getEl(xfrm, 'off')
    const ext = getEl(xfrm, 'ext')
    const chOff = getEl(xfrm, 'chOff')
    const chExt = getEl(xfrm, 'chExt')

    if (!off || !ext) return null

    const x = emuToPx(parseInt(getAttr(off, 'x') || '0'))
    const y = emuToPx(parseInt(getAttr(off, 'y') || '0'))
    const width = emuToPx(parseInt(getAttr(ext, 'cx') || '0'))
    const height = emuToPx(parseInt(getAttr(ext, 'cy') || '0'))

    // 子元素坐标空间
    const chX = chOff ? parseInt(getAttr(chOff, 'x') || '0') : 0
    const chY = chOff ? parseInt(getAttr(chOff, 'y') || '0') : 0
    const chW = chExt ? parseInt(getAttr(chExt, 'cx') || '0') : 0
    const chH = chExt ? parseInt(getAttr(chExt, 'cy') || '0') : 0

    // 计算缩放比例
    const scaleX = chW > 0 ? (width / emuToPx(chW)) : 1
    const scaleY = chH > 0 ? (height / emuToPx(chH)) : 1

    const children: SlideElement[] = []
    for (const child of Array.from(grpSp.children)) {
      const parsed = this.parseElement(child, rels)
      if (parsed) {
        // 调整子元素位置（相对于组合）
        parsed.x = (parsed.x - emuToPx(chX)) * scaleX
        parsed.y = (parsed.y - emuToPx(chY)) * scaleY
        parsed.width = parsed.width * scaleX
        parsed.height = parsed.height * scaleY
        children.push(parsed)
      }
    }

    const rotation = getNumAttr(xfrm, 'rot')

    return {
      type: 'group',
      x, y, width, height,
      rotation: rotation ? angleToDeg(rotation) : undefined,
      children
    }
  }

  // ========== 图表框架解析（表格等） ==========

  private parseGraphicFrame(frame: Element, rels: Map<string, string>): SlideElement | null {
    const xfrm = getEl(frame, 'xfrm')
    if (!xfrm) return null

    const off = getEl(xfrm, 'off')
    const ext = getEl(xfrm, 'ext')
    if (!off || !ext) return null

    const x = emuToPx(parseInt(getAttr(off, 'x') || '0'))
    const y = emuToPx(parseInt(getAttr(off, 'y') || '0'))
    const width = emuToPx(parseInt(getAttr(ext, 'cx') || '0'))
    const height = emuToPx(parseInt(getAttr(ext, 'cy') || '0'))

    // 检查是否是表格（tbl 嵌套在 graphic > graphicData > tbl）
    const tbl = getDeepEl(frame, 'tbl')
    if (tbl) {
      const table = this.parseTable(tbl)
      return {
        type: 'table',
        x, y, width, height,
        table
      }
    }

    // 检查是否是图表（chart 嵌套在 graphic > graphicData）
    const chart = getDeepEl(frame, 'chart')
    if (chart) {
      return {
        type: 'chart',
        x, y, width, height
      }
    }

    return null
  }

  // ========== 连接线解析 ==========

  private parseConnector(cxnSp: Element, rels: Map<string, string>): SlideElement | null {
    const spPr = getEl(cxnSp, 'spPr')
    if (!spPr) return null

    const transform = this.parseTransform(spPr)
    if (!transform) return null

    const border = this.parseOutline(spPr)

    return {
      type: 'connector',
      ...transform,
      border: border || { width: 1, color: '#000000', style: 'solid' }
    }
  }

  // ========== 变换解析 ==========

  private parseTransform(spPr: Element): {
    x: number; y: number; width: number; height: number;
    rotation?: number; flipH?: boolean; flipV?: boolean
  } | null {
    const xfrm = getEl(spPr, 'xfrm')
    if (!xfrm) return null

    const off = getEl(xfrm, 'off')
    const ext = getEl(xfrm, 'ext')
    if (!off || !ext) return null

    const x = emuToPx(parseInt(getAttr(off, 'x') || '0'))
    const y = emuToPx(parseInt(getAttr(off, 'y') || '0'))
    const width = emuToPx(parseInt(getAttr(ext, 'cx') || '0'))
    const height = emuToPx(parseInt(getAttr(ext, 'cy') || '0'))
    const rotation = getNumAttr(xfrm, 'rot')
    const flipH = getAttr(xfrm, 'flipH') === '1'
    const flipV = getAttr(xfrm, 'flipV') === '1'

    return {
      x, y, width, height,
      rotation: rotation ? angleToDeg(rotation) : undefined,
      flipH: flipH || undefined,
      flipV: flipV || undefined
    }
  }

  // ========== 填充解析 ==========

  private parseFill(spPr: Element, rels: Map<string, string>): FillData | null {
    // 无填充
    const noFill = getEl(spPr, 'noFill')
    if (noFill) return { type: 'none' }

    // 纯色填充
    const solidFill = getEl(spPr, 'solidFill')
    if (solidFill) {
      const color = parseColorNode(solidFill, this.themeColors)
      return { type: 'solid', color: color || '#000000' }
    }

    // 渐变填充
    const gradFill = getEl(spPr, 'gradFill')
    if (gradFill) {
      return { type: 'gradient', gradient: this.parseGradient(gradFill) }
    }

    // 图片填充
    const blipFill = getEl(spPr, 'blipFill')
    if (blipFill) {
      const imageUrl = this.resolveBlipImage(blipFill, rels)
      if (imageUrl) return { type: 'picture', imageUrl }
    }

    // 图案填充
    const pattFill = getEl(spPr, 'pattFill')
    if (pattFill) {
      const fgClr = getEl(pattFill, 'fgClr')
      const color = fgClr ? parseColorNode(fgClr, this.themeColors) : undefined
      return { type: 'solid', color: color || '#000000' }
    }

    return null
  }

  // ========== 渐变解析 ==========

  private parseGradient(gradFill: Element): GradientData {
    const gsLst = getEl(gradFill, 'gsLst')
    const stops: GradientStop[] = []

    if (gsLst) {
      const gsList = getEls(gsLst, 'gs')
      for (const gs of gsList) {
        const pos = parseInt(getAttr(gs, 'pos') || '0') / 1000
        const color = parseColorNode(gs, this.themeColors) || '#000000'
        stops.push({ position: pos, color })
      }
    }

    // 线性渐变方向
    const lin = getEl(gradFill, 'lin')
    let angle = 0
    if (lin) {
      angle = parseInt(getAttr(lin, 'ang') || '0') / 60000
    }

    // 路径渐变
    const path = getEl(gradFill, 'path')
    const isRadial = !!path

    return {
      type: isRadial ? 'radial' : 'linear',
      angle,
      stops: stops.length > 0 ? stops : [
        { position: 0, color: '#000000' },
        { position: 100, color: '#FFFFFF' }
      ]
    }
  }

  // ========== 轮廓/边框解析 ==========

  private parseOutline(spPr: Element): BorderData | null {
    const ln = getEl(spPr, 'ln')
    if (!ln) return null

    const noFill = getEl(ln, 'noFill')
    if (noFill) return null

    const w = getNumAttr(ln, 'w')
    const width = w ? emuToPx(w) : 1

    // 颜色
    const solidFill = getEl(ln, 'solidFill')
    const color = solidFill ? (parseColorNode(solidFill, this.themeColors) || '#000000') : '#000000'

    // 线条样式
    const prstDash = getEl(ln, 'prstDash')
    const dashVal = prstDash ? getAttr(prstDash, 'val') || 'solid' : 'solid'

    return {
      width: Math.max(width, 0.5),
      color,
      style: parseDashStyle(dashVal) as BorderData['style']
    }
  }

  // ========== 阴影解析 ==========

  private parseShadow(spPr: Element): ShadowData | undefined {
    const effectLst = getEl(spPr, 'effectLst')
    if (!effectLst) return undefined

    const outerShdw = getEl(effectLst, 'outerShdw')
    if (!outerShdw) return undefined

    const blurRad = getNumAttr(outerShdw, 'blurRad')
    const dist = getNumAttr(outerShdw, 'dist')
    const dir = getNumAttr(outerShdw, 'dir')

    const blur = blurRad ? emuToPx(blurRad) : 4
    const distance = dist ? emuToPx(dist) : 3
    const direction = dir ? angleToDeg(dir) : 45

    const radians = (direction * Math.PI) / 180
    const offsetX = Math.round(Math.cos(radians) * distance * 100) / 100
    const offsetY = Math.round(Math.sin(radians) * distance * 100) / 100

    const color = parseColorNode(outerShdw, this.themeColors) || 'rgba(0,0,0,0.4)'

    return { color, blur, offsetX, offsetY }
  }

  // ========== 文本解析 ==========

  private parseTextBody(txBody: Element): TextBody {
    const bodyPr = getEl(txBody, 'bodyPr')
    const paragraphs: Paragraph[] = []

    // 从 lstStyle 提取每个 level 的默认 defRPr 字体信息
    // lstStyle > lvl1pPr > defRPr > latin/ea 就是这个文本框的默认字体
    const lstStyle = getEl(txBody, 'lstStyle')
    let defaultFont: string | undefined
    let defaultFontSize: number | undefined
    if (lstStyle) {
      // 尝试 lvl1pPr - lvl9pPr
      for (let lvl = 1; lvl <= 9; lvl++) {
        const lvlPPr = getEl(lstStyle, `lvl${lvl}pPr`)
        if (lvlPPr) {
          const defRPr = getEl(lvlPPr, 'defRPr')
          if (defRPr) {
            if (!defaultFontSize) {
              const sz = getNumAttr(defRPr, 'sz')
              if (sz) defaultFontSize = hundredthPtToPt(sz)
            }
            if (!defaultFont) {
              const fonts: string[] = []
              const ea = getEl(defRPr, 'ea')
              const latin = getEl(defRPr, 'latin')
              if (ea) {
                const tf = getAttr(ea, 'typeface')
                if (tf) {
                  const resolved = this.resolveThemeFont(tf, 'ea')
                  if (resolved) fonts.push(resolved)
                }
              }
              if (latin) {
                const tf = getAttr(latin, 'typeface')
                if (tf) {
                  const resolved = this.resolveThemeFont(tf, 'latin')
                  if (resolved) fonts.push(resolved)
                }
              }
              if (fonts.length > 0) defaultFont = [...new Set(fonts)].join(', ')
            }
          }
          break // 只需要第一个有效level
        }
      }
    }

    // 文本框属性
    let verticalAlign: 'top' | 'middle' | 'bottom' = 'top'
    let padding = { top: 5, right: 10, bottom: 5, left: 10 }
    let wordWrap = true
    let autoFit = false

    if (bodyPr) {
      const anchor = getAttr(bodyPr, 'anchor')
      if (anchor === 'ctr') verticalAlign = 'middle'
      else if (anchor === 'b') verticalAlign = 'bottom'

      const lIns = getNumAttr(bodyPr, 'lIns')
      const tIns = getNumAttr(bodyPr, 'tIns')
      const rIns = getNumAttr(bodyPr, 'rIns')
      const bIns = getNumAttr(bodyPr, 'bIns')

      if (lIns !== undefined) padding.left = emuToPx(lIns)
      if (tIns !== undefined) padding.top = emuToPx(tIns)
      if (rIns !== undefined) padding.right = emuToPx(rIns)
      if (bIns !== undefined) padding.bottom = emuToPx(bIns)

      const wrap = getAttr(bodyPr, 'wrap')
      if (wrap === 'none') wordWrap = false

      // 自动缩放
      const normAutofit = getEl(bodyPr, 'normAutofit')
      const spAutoFit = getEl(bodyPr, 'spAutoFit')
      if (normAutofit || spAutoFit) autoFit = true
    }

    // 解析段落（传入 lstStyle 的默认字体信息）
    const pEls = getDirectChildren(txBody, 'p')
    for (const pEl of pEls) {
      paragraphs.push(this.parseParagraph(pEl, defaultFont, defaultFontSize))
    }

    return { paragraphs, verticalAlign, padding, wordWrap, autoFit }
  }

  private parseParagraph(pEl: Element, lstDefaultFont?: string, lstDefaultFontSize?: number): Paragraph {
    const pPr = getEl(pEl, 'pPr')
    const runs: TextRun[] = []

    // 段落属性
    let align: 'left' | 'center' | 'right' | 'justify' | undefined
    let lineSpacing: number | undefined
    let spaceBefore: number | undefined
    let spaceAfter: number | undefined
    let indent: number | undefined
    let marginLeft: number | undefined
    let level: number | undefined
    let bullet: BulletData | undefined

    if (pPr) {
      const algn = getAttr(pPr, 'algn')
      if (algn) {
        const alignMap: Record<string, 'left' | 'center' | 'right' | 'justify'> = {
          l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify'
        }
        align = alignMap[algn]
      }

      level = getNumAttr(pPr, 'lvl')
      indent = getNumAttr(pPr, 'indent') !== undefined ? emuToPx(getNumAttr(pPr, 'indent')!) : undefined
      marginLeft = getNumAttr(pPr, 'marL') !== undefined ? emuToPx(getNumAttr(pPr, 'marL')!) : undefined

      // 行间距
      const lnSpc = getEl(pPr, 'lnSpc')
      if (lnSpc) {
        const spcPct = getEl(lnSpc, 'spcPct')
        const spcPts = getEl(lnSpc, 'spcPts')
        if (spcPct) {
          lineSpacing = parseInt(getAttr(spcPct, 'val') || '100000') / 100000
        } else if (spcPts) {
          lineSpacing = parseInt(getAttr(spcPts, 'val') || '0') / 100
        }
      }

      // 段前间距
      const spcBef = getEl(pPr, 'spcBef')
      if (spcBef) {
        const spcPts = getEl(spcBef, 'spcPts')
        if (spcPts) spaceBefore = parseInt(getAttr(spcPts, 'val') || '0') / 100
      }

      // 段后间距
      const spcAft = getEl(pPr, 'spcAft')
      if (spcAft) {
        const spcPts = getEl(spcAft, 'spcPts')
        if (spcPts) spaceAfter = parseInt(getAttr(spcPts, 'val') || '0') / 100
      }

      // 项目符号
      const buNone = getEl(pPr, 'buNone')
      if (buNone) {
        bullet = { type: 'none' }
      } else {
        const buChar = getEl(pPr, 'buChar')
        const buAutoNum = getEl(pPr, 'buAutoNum')
        const buClr = getEl(pPr, 'buClr')
        const buSzPct = getEl(pPr, 'buSzPct')

        if (buChar) {
          const char = getAttr(buChar, 'char') || '•'
          const color = buClr ? parseColorNode(buClr, this.themeColors) : undefined
          const size = buSzPct ? parseInt(getAttr(buSzPct, 'val') || '100000') / 1000 : undefined
          bullet = { type: 'char', char, color, size }
        } else if (buAutoNum) {
          const startAt = getNumAttr(buAutoNum, 'startAt') || 1
          bullet = { type: 'number', startAt }
        }
      }
    }

    // 段落级别默认字体/字号 (优先级: pPr > defRPr > lstStyle 默认)
    let defFontFamily: string | undefined = lstDefaultFont
    let defFontSize: number | undefined = lstDefaultFontSize
    let defBold: boolean | undefined
    let defItalic: boolean | undefined
    let defColor: string | undefined

    if (pPr) {
      const defRPr = getEl(pPr, 'defRPr')
      if (defRPr) {
        const defSz = getNumAttr(defRPr, 'sz')
        if (defSz) defFontSize = hundredthPtToPt(defSz)
        const defB = getAttr(defRPr, 'b')
        if (defB === '1' || defB === 'true') defBold = true
        const defI = getAttr(defRPr, 'i')
        if (defI === '1' || defI === 'true') defItalic = true
        // 默认颜色
        const defSolidFill = getEl(defRPr, 'solidFill')
        if (defSolidFill) defColor = parseColorNode(defSolidFill, this.themeColors)
        // 默认字体
        const defLatin = getEl(defRPr, 'latin')
        const defEA = getEl(defRPr, 'ea')
        const defFonts: string[] = []
        if (defEA) {
          const tf = getAttr(defEA, 'typeface')
          if (tf) {
            const resolved = this.resolveThemeFont(tf, 'ea')
            if (resolved) defFonts.push(resolved)
          }
        }
        if (defLatin) {
          const tf = getAttr(defLatin, 'typeface')
          if (tf) {
            const resolved = this.resolveThemeFont(tf, 'latin')
            if (resolved) defFonts.push(resolved)
          }
        }
        if (defFonts.length > 0) {
          defFontFamily = [...new Set(defFonts)].join(', ')
        }
      }
    }

    // 解析文本运行
    for (const child of Array.from(pEl.children)) {
      if (child.localName === 'r') {
        const run = this.parseTextRun(child)
        // 从 defRPr 继承缺失的属性
        if (!run.fontFamily && defFontFamily) run.fontFamily = defFontFamily
        if (!run.fontSize && defFontSize) run.fontSize = defFontSize
        if (run.bold === undefined && defBold) run.bold = defBold
        if (run.italic === undefined && defItalic) run.italic = defItalic
        if (!run.color && defColor) run.color = defColor
        runs.push(run)
      } else if (child.localName === 'br') {
        runs.push({ text: '\n' })
      } else if (child.localName === 'fld') {
        // 字段（如日期、页码等）
        const t = getEl(child, 't')
        if (t && t.textContent) {
          const run = this.parseTextRun(child)
          if (!run.fontFamily && defFontFamily) run.fontFamily = defFontFamily
          if (!run.fontSize && defFontSize) run.fontSize = defFontSize
          runs.push(run)
        }
      }
    }

    // 如果段落为空，添加一个空文本运行（保持段落间距）
    if (runs.length === 0) {
      const endParaRPr = getEl(pEl, 'endParaRPr')
      const fontSize = endParaRPr ? getNumAttr(endParaRPr, 'sz') : (defFontSize ? undefined : undefined)
      runs.push({
        text: '',
        fontSize: fontSize ? hundredthPtToPt(fontSize) : defFontSize,
        fontFamily: defFontFamily
      })
    }

    return {
      runs, align, lineSpacing, spaceBefore, spaceAfter,
      indent, marginLeft, bullet, level
    }
  }

  /** 解析主题字体引用，返回实际字体名 */
  private resolveThemeFont(typeface: string, script: 'latin' | 'ea' | 'cs'): string {
    // 主题字体引用: +mj-lt, +mn-lt, +mj-ea, +mn-ea, +mj-cs, +mn-cs
    if (typeface === '+mj-lt' || typeface === '+mj-ea' || typeface === '+mj-cs') {
      if (script === 'ea') return this.themeFonts.majorEA || this.themeFonts.majorLatin
      if (script === 'cs') return this.themeFonts.majorCS || this.themeFonts.majorLatin
      return this.themeFonts.majorLatin
    }
    if (typeface === '+mn-lt' || typeface === '+mn-ea' || typeface === '+mn-cs') {
      if (script === 'ea') return this.themeFonts.minorEA || this.themeFonts.minorLatin
      if (script === 'cs') return this.themeFonts.minorCS || this.themeFonts.minorLatin
      return this.themeFonts.minorLatin
    }
    // 非主题引用，原样返回
    return typeface
  }

  /** 获取默认字体族（用于未明确指定字体的文本） */
  private getDefaultFontFamily(): string {
    const fonts: string[] = []
    if (this.themeFonts.minorEA) fonts.push(this.themeFonts.minorEA)
    fonts.push(this.themeFonts.minorLatin)
    return [...new Set(fonts)].join(', ')
  }

  private parseTextRun(rEl: Element): TextRun {
    const rPr = getEl(rEl, 'rPr')
    const tEl = getEl(rEl, 't')
    const text = tEl?.textContent || ''

    const run: TextRun = { text }

    if (rPr) {
      // 字号（百分之一磅）
      const sz = getNumAttr(rPr, 'sz')
      if (sz) run.fontSize = hundredthPtToPt(sz)

      // 粗体
      const b = getAttr(rPr, 'b')
      if (b === '1' || b === 'true') run.bold = true

      // 斜体
      const i = getAttr(rPr, 'i')
      if (i === '1' || i === 'true') run.italic = true

      // 下划线
      const u = getAttr(rPr, 'u')
      if (u && u !== 'none') run.underline = true

      // 删除线
      const strike = getAttr(rPr, 'strike')
      if (strike && strike !== 'noStrike') run.strikethrough = true

      // 字间距
      const spc = getNumAttr(rPr, 'spc')
      if (spc !== undefined) run.letterSpacing = emuToPx(spc * 100)

      // 基线偏移（上标/下标）
      const baseline = getNumAttr(rPr, 'baseline')
      if (baseline) run.baseline = baseline / 1000

      // 颜色
      const solidFill = getEl(rPr, 'solidFill')
      if (solidFill) {
        run.color = parseColorNode(solidFill, this.themeColors)
      }

      // 高亮
      const highlight = getEl(rPr, 'highlight')
      if (highlight) {
        run.highlight = parseColorNode(highlight, this.themeColors)
      }

      // 字体
      const latin = getEl(rPr, 'latin')
      const ea = getEl(rPr, 'ea')
      const cs = getEl(rPr, 'cs')

      const fonts: string[] = []
      // 东亚字体优先（中文PPT）
      if (ea) {
        const tf = getAttr(ea, 'typeface')
        if (tf) {
          const resolved = this.resolveThemeFont(tf, 'ea')
          if (resolved) fonts.push(resolved)
        }
      }
      // 拉丁字体
      if (latin) {
        const tf = getAttr(latin, 'typeface')
        if (tf) {
          const resolved = this.resolveThemeFont(tf, 'latin')
          if (resolved) fonts.push(resolved)
        }
      }
      // 复杂脚本字体
      if (cs) {
        const tf = getAttr(cs, 'typeface')
        if (tf) {
          const resolved = this.resolveThemeFont(tf, 'cs')
          if (resolved) fonts.push(resolved)
        }
      }

      if (fonts.length > 0) {
        run.fontFamily = [...new Set(fonts)].join(', ')
      } else {
        // 没有明确字体声明时，使用主题默认字体
        run.fontFamily = this.getDefaultFontFamily()
      }

      // 超链接
      const hlinkClick = getEl(rPr, 'hlinkClick')
      if (hlinkClick) {
        const rId = getAttr(hlinkClick, 'r:id')
        // TODO: 解析超链接目标
      }
    }

    return run
  }

  // ========== 表格解析 ==========

  private parseTable(tbl: Element): TableData {
    const tblGrid = getEl(tbl, 'tblGrid')
    const colWidths: number[] = []
    const rowHeights: number[] = []

    if (tblGrid) {
      const gridCols = getEls(tblGrid, 'gridCol')
      for (const col of gridCols) {
        const w = getNumAttr(col, 'w')
        colWidths.push(w ? emuToPx(w) : 100)
      }
    }

    const rows: TableRow[] = []
    const trEls = getDirectChildren(tbl, 'tr')

    for (const trEl of trEls) {
      const h = getNumAttr(trEl, 'h')
      const rowHeight = h ? emuToPx(h) : 40
      rowHeights.push(rowHeight)

      const cells: TableCell[] = []
      const tcEls = getDirectChildren(trEl, 'tc')

      for (const tcEl of tcEls) {
        const cell: TableCell = {}

        // 合并单元格
        const gridSpan = getNumAttr(tcEl, 'gridSpan')
        const rowSpan = getNumAttr(tcEl, 'rowSpan')
        if (gridSpan && gridSpan > 1) cell.colspan = gridSpan
        if (rowSpan && rowSpan > 1) cell.rowspan = rowSpan

        // 跳过被合并的单元格
        const hMerge = getAttr(tcEl, 'hMerge')
        const vMerge = getAttr(tcEl, 'vMerge')
        if (hMerge === '1' || vMerge === '1') {
          cells.push({ ...cell })
          continue
        }

        // 单元格文本
        const txBody = getEl(tcEl, 'txBody')
        if (txBody) cell.text = this.parseTextBody(txBody)

        // 单元格属性
        const tcPr = getEl(tcEl, 'tcPr')
        if (tcPr) {
          // 填充
          const solidFill = getEl(tcPr, 'solidFill')
          if (solidFill) {
            cell.fill = {
              type: 'solid',
              color: parseColorNode(solidFill, this.themeColors)
            }
          }

          // 垂直对齐
          const anchor = getAttr(tcPr, 'anchor')
          if (anchor === 'ctr') cell.verticalAlign = 'middle'
          else if (anchor === 'b') cell.verticalAlign = 'bottom'
          else cell.verticalAlign = 'top'

          // 边框
          cell.border = {
            top: this.parseTcBorder(tcPr, 'lnT'),
            right: this.parseTcBorder(tcPr, 'lnR'),
            bottom: this.parseTcBorder(tcPr, 'lnB'),
            left: this.parseTcBorder(tcPr, 'lnL')
          }
        }

        cells.push(cell)
      }

      rows.push({ cells, height: rowHeight })
    }

    return { rows, colWidths, rowHeights }
  }

  private parseTcBorder(tcPr: Element, borderName: string): BorderData | undefined {
    const ln = getEl(tcPr, borderName)
    if (!ln) return undefined

    const noFill = getEl(ln, 'noFill')
    if (noFill) return undefined

    const w = getNumAttr(ln, 'w')
    const solidFill = getEl(ln, 'solidFill')
    const color = solidFill ? (parseColorNode(solidFill, this.themeColors) || '#000000') : '#000000'

    return {
      width: w ? Math.max(emuToPx(w), 0.5) : 1,
      color,
      style: 'solid'
    }
  }

  // ========== 自定义几何图形 ==========

  private parseCustomGeometry(custGeom: Element, width: number, height: number): string {
    const pathLst = getEl(custGeom, 'pathLst')
    if (!pathLst) return ''

    const pathEl = getEl(pathLst, 'path')
    if (!pathEl) return ''

    const pathW = parseInt(getAttr(pathEl, 'w') || '0') || width
    const pathH = parseInt(getAttr(pathEl, 'h') || '0') || height

    const scaleX = width / pathW
    const scaleY = height / pathH

    let svgPath = ''

    for (const child of Array.from(pathEl.children)) {
      const name = child.localName

      if (name === 'moveTo') {
        const pt = getEl(child, 'pt')
        if (pt) {
          const x = parseFloat(getAttr(pt, 'x') || '0') * scaleX
          const y = parseFloat(getAttr(pt, 'y') || '0') * scaleY
          svgPath += `M${x} ${y} `
        }
      } else if (name === 'lnTo') {
        const pt = getEl(child, 'pt')
        if (pt) {
          const x = parseFloat(getAttr(pt, 'x') || '0') * scaleX
          const y = parseFloat(getAttr(pt, 'y') || '0') * scaleY
          svgPath += `L${x} ${y} `
        }
      } else if (name === 'cubicBezTo') {
        const pts = getEls(child, 'pt')
        if (pts.length >= 3) {
          const x1 = parseFloat(getAttr(pts[0], 'x') || '0') * scaleX
          const y1 = parseFloat(getAttr(pts[0], 'y') || '0') * scaleY
          const x2 = parseFloat(getAttr(pts[1], 'x') || '0') * scaleX
          const y2 = parseFloat(getAttr(pts[1], 'y') || '0') * scaleY
          const x = parseFloat(getAttr(pts[2], 'x') || '0') * scaleX
          const y = parseFloat(getAttr(pts[2], 'y') || '0') * scaleY
          svgPath += `C${x1} ${y1} ${x2} ${y2} ${x} ${y} `
        }
      } else if (name === 'quadBezTo') {
        const pts = getEls(child, 'pt')
        if (pts.length >= 2) {
          const x1 = parseFloat(getAttr(pts[0], 'x') || '0') * scaleX
          const y1 = parseFloat(getAttr(pts[0], 'y') || '0') * scaleY
          const x = parseFloat(getAttr(pts[1], 'x') || '0') * scaleX
          const y = parseFloat(getAttr(pts[1], 'y') || '0') * scaleY
          svgPath += `Q${x1} ${y1} ${x} ${y} `
        }
      } else if (name === 'arcTo') {
        // 弧线近似处理
        const wR = parseFloat(getAttr(child, 'wR') || '0') * scaleX
        const hR = parseFloat(getAttr(child, 'hR') || '0') * scaleY
        svgPath += `A${wR} ${hR} 0 0 1 `
      } else if (name === 'close') {
        svgPath += 'Z '
      }
    }

    return svgPath.trim()
  }

  /** 释放媒体缓存 */
  dispose(): void {
    for (const url of this.mediaCache.values()) {
      URL.revokeObjectURL(url)
    }
    for (const { url } of this.audioCache.values()) {
      URL.revokeObjectURL(url)
    }
    this.mediaCache.clear()
    this.audioCache.clear()
    this.slideLayoutCache.clear()
    this.slideMasterCache.clear()
    this.slideRels.clear()
  }
}
