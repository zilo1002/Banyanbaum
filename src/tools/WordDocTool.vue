<template>
  <div class="tb-tool">
    <div class="upload-area" :class="{ dragover }" @click="fileInput?.click()"
      @drop.prevent="onDrop" @dragover.prevent="dragover = true" @dragleave.prevent="dragover = false">
      <input ref="fileInput" type="file" accept=".docx,.md,.txt,.pdf" multiple hidden @change="onSelect">
      <p class="upload-title">点击或拖拽文档到此处</p>
      <p class="upload-hint">支持 .docx / .md / .txt / .pdf，可多选批量处理；在本机浏览器内处理，不上传服务器。老版 .doc 请先另存为 .docx</p>
    </div>

    <div v-if="files.length" class="row wrap gap">
      <span v-for="f in files" :key="f.id" class="chip">
        {{ f.name }}（约 {{ f.pageCount }} 页）
        <button class="chip-x" @click="files = files.filter(x => x.id !== f.id)">✕</button>
      </span>
    </div>

    <div class="tabs">
      <button :class="{ active: mode === 'clean' }" @click="mode = 'clean'">文档清洗排版</button>
      <button :class="{ active: mode === 'page' }" @click="mode = 'page'">分节页码</button>
    </div>

    <template v-if="mode === 'clean'">
      <div class="options">
        <label class="check"><input type="checkbox" v-model="clean.removeSymbols"> 删除指定符号
          <input v-if="clean.removeSymbols" v-model="clean.customSymbols" class="short" placeholder="如 -#*">
        </label>
        <label class="check"><input type="checkbox" v-model="clean.removeEmptyLines"> 删除空行</label>
        <label class="check"><input type="checkbox" v-model="clean.colorFirstPage"> 首页标题变色</label>
        <label class="check"><input type="checkbox" v-model="clean.colorTitle"> 标题识别变色（含副标题）</label>
        <div class="theme-block">
          <span class="theme-label">主题（上下滑动选择）</span>
          <div class="theme-wheel" ref="wheelEl" @scroll="onWheelScroll" @pointerdown="wheelUser=true" @wheel="wheelUser=true" @touchstart="wheelUser=true">
            <div class="wheel-pad"></div>
            <button v-for="t in PRESET_THEMES" :key="t.key" class="wheel-item"
              :class="{ active: themeName === t.key }" @click="selectTheme(t.key, true)">
              <span class="wheel-swatch" :style="{ background: '#' + THEMES[t.key].primary }"></span>
              <span class="wheel-name">{{ t.name }}</span>
              <span class="wheel-scene">{{ t.scene }}</span>
            </button>
            <div class="wheel-pad"></div>
          </div>
          <button class="btn custom-btn" :class="{ primary: themeName === 'custom' }" @click="toggleCustom">
            🎨 自由搭配
          </button>
        </div>
        <div v-if="themeName === 'custom'" class="custom-colors">
          <label v-for="c in CUSTOM_FIELDS" :key="c.key">{{ c.label }}
            <span class="color-row">
              <input type="color" :value="'#' + customTheme[c.key]"
                @input="customTheme[c.key] = $event.target.value.slice(1).toUpperCase()">
              <input :value="'#' + customTheme[c.key]" class="hex-input"
                @change="setCustomColor(c.key, $event.target.value)">
            </span>
          </label>
          <label>标题字体
            <select v-model="customTheme.headingFont">
              <option>黑体</option><option>宋体</option><option>微软雅黑</option><option>楷体</option><option>仿宋</option>
            </select>
          </label>
          <label>正文字体
            <select v-model="customTheme.bodyFont">
              <option>宋体</option><option>黑体</option><option>微软雅黑</option><option>楷体</option><option>仿宋</option>
            </select>
          </label>
          <label>一级标题字号
            <select v-model.number="customTheme.h1Size">
              <option :value="28">14pt</option><option :value="32">16pt</option><option :value="36">18pt</option><option :value="44">22pt</option>
            </select>
          </label>
          <label>二级标题字号
            <select v-model.number="customTheme.h2Size">
              <option :value="24">12pt</option><option :value="26">13pt</option><option :value="28">14pt</option><option :value="32">16pt</option>
            </select>
          </label>
          <label>正文字号
            <select v-model.number="customTheme.bodySize">
              <option :value="21">10.5pt</option><option :value="22">11pt</option><option :value="24">12pt</option><option :value="28">14pt</option>
            </select>
          </label>
        </div>
        <div class="theme-preview" :style="{ borderColor: '#' + activeTheme.border, background: '#' + (activeTheme.background || 'FFFFFF') }">
          <div :style="{ color: '#' + activeTheme.primary, fontWeight: 700, fontFamily: fontStack(activeTheme.headingFont), fontSize: ((activeTheme.h1Size || 32) / 2) + 'pt' }">一级标题预览</div>
          <div :style="{ color: '#' + activeTheme.secondary, fontWeight: 700, fontFamily: fontStack(activeTheme.headingFont), fontSize: ((activeTheme.h2Size || 28) / 2) + 'pt' }">二级标题预览</div>
          <div :style="{ color: '#' + activeTheme.text, fontFamily: fontStack(activeTheme.bodyFont), fontSize: ((activeTheme.bodySize || 24) / 2) + 'pt', lineHeight: (activeTheme.line || 320) / 240 }">正文预览：档案资料整理与归档说明。当前字体：标题{{ activeTheme.headingFont }} / 正文{{ activeTheme.bodyFont }}。</div>
          <table class="preview-mini" :style="{ fontFamily: fontStack(activeTheme.bodyFont) }">
            <tr>
              <th :style="{ background: '#' + activeTheme.headerFill, color: '#' + activeTheme.headerText, borderColor: '#' + activeTheme.border }">表头</th>
              <th :style="{ background: '#' + activeTheme.headerFill, color: '#' + activeTheme.headerText, borderColor: '#' + activeTheme.border }">金额</th>
            </tr>
            <tr>
              <td :style="{ color: '#' + activeTheme.text, borderColor: '#' + activeTheme.border }">普通行</td>
              <td :style="{ color: '#' + activeTheme.text, borderColor: '#' + activeTheme.border }">12,000</td>
            </tr>
            <tr>
              <td :style="{ background: '#' + activeTheme.zebra, color: '#' + activeTheme.text, borderColor: '#' + activeTheme.border }">斑马行</td>
              <td :style="{ background: '#' + activeTheme.zebra, color: '#' + activeTheme.text, borderColor: '#' + activeTheme.border }">8,600</td>
            </tr>
            <tr>
              <td :style="{ color: '#' + activeTheme.text, borderColor: '#' + activeTheme.border }">普通行</td>
              <td :style="{ color: '#' + activeTheme.accent, borderColor: '#' + activeTheme.border }">强调色</td>
            </tr>
          </table>
        </div>
        <p class="theme-note">注：各主题不只是颜色不同，标题字号、字体、表头样式等格式也不一样。</p>
        <p class="muted">说明：清洗会抽取文字和表格后按主题重建新 docx，原文档的图片和复杂格式不保留。</p>
        <button class="btn primary" :disabled="!files.length || busy" @click="runClean">
          {{ busy ? '处理中…' : '开始清洗并下载' }}
        </button>
      </div>
    </template>

    <template v-else>
      <div class="options">
        <label>分节方式
          <select v-model="splitMode">
            <option value="keyword">按标题关键词定位（目录/正文/附录）</option>
            <option value="ratio">按段落平均切分</option>
          </select>
        </label>
        <div v-for="s in sections" :key="s.id" class="section-card">
          <div class="row wrap gap">
            <label class="check"><input type="checkbox" v-model="s.enabled"> {{ s.name }}</label>
            <select v-model="s.format" :disabled="!s.enabled">
              <option value="1">阿拉伯数字 1,2,3</option>
              <option value="i">小写罗马 i,ii,iii</option>
              <option value="I">大写罗马 I,II,III</option>
              <option value="A">大写字母 A,B,C</option>
              <option value="a">小写字母 a,b,c</option>
              <option value="circled">圆圈数字 ①②③</option>
              <option value="none">无页码</option>
            </select>
            <label>起始页码 <input v-model.number="s.startNumber" type="number" min="1" class="short-num"></label>
            <select v-model="s.position">
              <option value="bottom-left">页脚左</option>
              <option value="bottom-center">页脚中</option>
              <option value="bottom-right">页脚右</option>
              <option value="top-left">页眉左</option>
              <option value="top-center">页眉中</option>
              <option value="top-right">页眉右</option>
            </select>
          </div>
          <div class="row wrap gap">
            <label>前缀 <input v-model="s.prefix" class="short" placeholder="如：第"></label>
            <label>后缀 <input v-model="s.suffix" class="short" placeholder="如：页"></label>
            <label class="check"><input type="checkbox" v-model="s.showTotal"> 显示总页数</label>
            <label class="check"><input type="checkbox" v-model="s.skipFirstPage"> 本节首页不显示</label>
            <label class="check"><input type="checkbox" v-model="s.differentOddEven"> 奇偶页位置不同</label>
            <template v-if="s.differentOddEven">
              <select v-model="s.oddPosition">
                <option value="bottom-left">奇数页脚左</option><option value="bottom-center">奇数页脚中</option><option value="bottom-right">奇数页脚右</option>
              </select>
              <select v-model="s.evenPosition">
                <option value="bottom-left">偶数页脚左</option><option value="bottom-center">偶数页脚中</option><option value="bottom-right">偶数页脚右</option>
              </select>
            </template>
          </div>
        </div>
        <p class="muted">说明：页码用 Word 原生 PAGE 字段自动递增，起始页码会真正写入文档；正文按段落重建，原格式不保留。圆圈数字用 SEQ 字段，个别 Word 版本需更新域（Ctrl+A 后 F9）才显示。</p>
        <button class="btn primary" :disabled="!files.length || busy" @click="runPageNumbers">
          {{ busy ? '处理中…' : '插入分节页码并下载' }}
        </button>
      </div>
    </template>
    <p v-if="msg" class="msg">{{ msg }}</p>
  </div>
</template>

<script setup>
import { ref, reactive, computed, watch, onMounted, nextTick } from 'vue'
import mammoth from 'mammoth'
import {
  Document, Packer, Paragraph, TextRun, Footer, Header, SimpleField,
  HeadingLevel, AlignmentType, convertInchesToTwip, BorderStyle,
  ShadingType, TableRow, TableCell, Table, WidthType,
} from 'docx'
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.js?url'

const fileInput = ref(null)
const dragover = ref(false)
const files = ref([])
const mode = ref('clean')
const busy = ref(false)
const msg = ref('')
const themeName = ref(localStorage.getItem('worddoc-theme') || 'kimi')
const splitMode = ref('keyword')

const clean = reactive({
  removeSymbols: true, customSymbols: '-#*',
  removeEmptyLines: true, colorFirstPage: true, colorTitle: true,
})

const mkSection = (id, name, enabled, format, extra = {}) => ({
  id, name, enabled, format, startNumber: 1,
  position: 'bottom-center', prefix: '', suffix: '', showTotal: false,
  skipFirstPage: false, differentOddEven: false,
  oddPosition: 'bottom-center', evenPosition: 'bottom-left', ...extra,
})
const sections = ref([
  mkSection('1', '封面', false, 'none', { skipFirstPage: true }),
  mkSection('2', '目录', true, 'i'),
  mkSection('3', '正文', true, '1', { showTotal: true }),
  mkSection('4', '附录', false, 'A', { position: 'bottom-right' }),
])

// 两套真实配色，取自 Jin 提供的 ChatGPT / Kimi 导出 docx 内部样式：
// ChatGPT：标题深藏青 #17365D、二级 #2F5597、三级 #4472C4，黑体标题/宋体正文，表头浅蓝 #D9EAF7
// Kimi：标题 #365F91、二级 #4F81BD（默认模板蓝），表头 #D3DFEE、蓝色表格线 #4F81BD
const THEMES = {
  chatgpt: { primary: '17365D', secondary: '2F5597', background: 'EDF3FA', text: '000000', border: '404040', zebra: 'FFFFFF', accent: '4472C4', headerFill: 'D9EAF7', headerText: '000000', headingFont: '黑体', bodyFont: '宋体', h1Size: 32, h2Size: 26, bodySize: 22 },
  kimi: { primary: '365F91', secondary: '4F81BD', background: 'EAF1F8', text: '000000', border: '4F81BD', zebra: 'FFFFFF', accent: '4F81BD', headerFill: 'D3DFEE', headerText: '000000', headingFont: '黑体', bodyFont: '宋体', h1Size: 28, h2Size: 26, bodySize: 22 },
  deepblue: { primary: '1E40AF', secondary: '3B82F6', background: 'F3F4F6', text: '111827', border: 'E5E7EB', zebra: 'F9FAFB', accent: '2563EB', headerFill: '1E40AF', headerText: 'FFFFFF', headingFont: '黑体', bodyFont: '宋体', h1Size: 32, h2Size: 28, bodySize: 22 },
  green: { primary: '356B57', secondary: '6B8F71', background: 'EEF3EC', text: '25352A', border: 'D8E2D5', zebra: 'F4F8F2', accent: 'C1664A', headerFill: '356B57', headerText: 'FFFFFF', headingFont: '黑体', bodyFont: '宋体', h1Size: 32, h2Size: 28, bodySize: 24 },
  // 以下按「情绪/领域映射 + 阅读节奏」逻辑：政商/生态/学术/创意/医疗/财经
  navy: { primary: '0F2B46', secondary: '475569', background: 'F1F5F9', text: '1E293B', border: 'CBD5E1', zebra: 'F8FAFC', accent: '0E7490', headerFill: '0F2B46', headerText: 'FFFFFF', headingFont: '黑体', bodyFont: '宋体', h1Size: 32, h2Size: 26, bodySize: 22, line: 360, after: 120, indent: true, tableStyle: 'grid' },
  forest: { primary: '1B4332', secondary: '52796F', background: 'F7F5EE', text: '2D3A2E', border: 'D8E2D0', zebra: 'F1F5EC', accent: '74A57F', headerFill: '2D6A4F', headerText: 'FFFFFF', headingFont: '黑体', bodyFont: '宋体', h1Size: 32, h2Size: 28, bodySize: 24, line: 420, after: 200, indent: true, tableStyle: 'zebra' },
  charcoal: { primary: '1A1A1A', secondary: '3D5A80', background: 'FFFFFF', text: '000000', border: '000000', zebra: 'FFFFFF', accent: '3D5A80', headerFill: 'FFFFFF', headerText: '000000', headingFont: '黑体', bodyFont: '宋体', h1Size: 32, h2Size: 28, bodySize: 22, line: 360, after: 120, indent: true, tableStyle: 'three-line' },
  obsidian: { primary: '0A0A0A', secondary: '1D3557', background: 'FFF7ED', text: '171717', border: '0A0A0A', zebra: 'FFF7ED', accent: 'F97316', headerFill: '0A0A0A', headerText: 'FFFFFF', headingFont: '微软雅黑', bodyFont: '微软雅黑', h1Size: 40, h2Size: 30, bodySize: 24, line: 400, after: 240, indent: false, tableStyle: 'grid' },
  teal: { primary: '0F766E', secondary: '38BDF8', background: 'F0F9FF', text: '1E3A3A', border: 'BAE6FD', zebra: 'F0FDFA', accent: '0EA5E9', headerFill: 'CCFBF1', headerText: '134E4A', headingFont: '黑体', bodyFont: '微软雅黑', h1Size: 32, h2Size: 28, bodySize: 24, line: 420, after: 200, indent: false, tableStyle: 'zebra' },
  ink: { primary: '14532D', secondary: '166534', background: 'F5F5F4', text: '1C1917', border: 'D6D3D1', zebra: 'F5F5F4', accent: 'B91C1C', headerFill: 'E7E5E4', headerText: '14532D', headingFont: '黑体', bodyFont: '宋体', h1Size: 32, h2Size: 26, bodySize: 22, line: 340, after: 100, indent: false, tableStyle: 'zebra' },
}
const PRESET_THEMES = [
  { key: 'chatgpt', name: '深藏青', scene: '正式汇报' },
  { key: 'kimi', name: '灰蓝', scene: '通用办公' },
  { key: 'deepblue', name: '深蓝', scene: '方案报告' },
  { key: 'green', name: '温室绿', scene: '站内配色' },
  { key: 'navy', name: '深海蓝', scene: '政商/企业汇报' },
  { key: 'forest', name: '森林绿', scene: '生态/自然科普' },
  { key: 'charcoal', name: '炭黑', scene: '学术/科研论文' },
  { key: 'obsidian', name: '曜黑', scene: '创意/设计作品集' },
  { key: 'teal', name: '青绿', scene: '医疗/健康指南' },
  { key: 'ink', name: '墨绿', scene: '财经/消费分析' },
]
const CUSTOM_FIELDS = [
  { key: 'primary', label: '一级标题' }, { key: 'secondary', label: '二级标题/副标题' },
  { key: 'accent', label: '首页强调' }, { key: 'text', label: '正文' },
  { key: 'headerFill', label: '表头底色' }, { key: 'headerText', label: '表头文字' },
  { key: 'zebra', label: '表格斑马行' }, { key: 'background', label: '引用底色' },
  { key: 'border', label: '边框' },
]
const customTheme = reactive({
  ...THEMES.kimi,
  ...JSON.parse(localStorage.getItem('worddoc-custom-theme') || '{}'),
})
const activeTheme = computed(() => themeName.value === 'custom' ? customTheme : THEMES[themeName.value])
const FONT_STACKS = {
  '宋体': '"SimSun", "Songti SC", serif',
  '黑体': '"SimHei", "Heiti SC", sans-serif',
  '微软雅黑': '"Microsoft YaHei", "PingFang SC", sans-serif',
  '楷体': '"KaiTi", "Kaiti SC", serif',
  '仿宋': '"FangSong", "STFangsong", serif',
}
function fontStack(name) { return FONT_STACKS[name] || name }
watch(themeName, v => localStorage.setItem('worddoc-theme', v))
watch(customTheme, v => localStorage.setItem('worddoc-custom-theme', JSON.stringify(v)), { deep: true })
const wheelEl = ref(null)
const lastPreset = ref(themeName.value === 'custom' ? 'kimi' : themeName.value)
let wheelTimer = null
let wheelUser = false
let wheelProgrammatic = false
function scrollWheelTo(key, smooth = false) {
  const el = wheelEl.value
  if (!el) return
  const idx = PRESET_THEMES.findIndex(t => t.key === key)
  if (idx < 0) return
  wheelProgrammatic = true
  el.scrollTo({ top: idx * 44, behavior: smooth ? 'smooth' : 'auto' })
  setTimeout(() => { wheelProgrammatic = false }, smooth ? 450 : 60)
}
function selectTheme(key, scroll = false) {
  themeName.value = key
  lastPreset.value = key
  if (scroll) scrollWheelTo(key, true)
}
function onWheelScroll() {
  if (wheelProgrammatic || !wheelUser) return
  clearTimeout(wheelTimer)
  wheelTimer = setTimeout(() => {
    wheelUser = false
    const el = wheelEl.value
    if (!el) return
    const idx = Math.max(0, Math.min(PRESET_THEMES.length - 1, Math.round(el.scrollTop / 44)))
    selectTheme(PRESET_THEMES[idx].key)
    scrollWheelTo(PRESET_THEMES[idx].key, true)
  }, 140)
}
function toggleCustom() {
  themeName.value = themeName.value === 'custom' ? lastPreset.value : 'custom'
}
onMounted(() => nextTick(() => scrollWheelTo(themeName.value)))
function setCustomColor(key, value) {
  const hex = value.replace('#', '').trim().toUpperCase()
  if (/^[0-9A-F]{6}$/.test(hex)) customTheme[key] = hex
}

async function extractText(file) {
  const name = file.name.toLowerCase()
  if (name.endsWith('.docx')) {
    const { value } = await mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() })
    return value
  }
  if (name.endsWith('.pdf')) {
    const pdfjs = await import('pdfjs-dist')
    pdfjs.GlobalWorkerOptions.workerSrc = pdfWorkerUrl
    const pdf = await pdfjs.getDocument({ data: await file.arrayBuffer() }).promise
    let text = ''
    for (let i = 1; i <= pdf.numPages; i++) {
      const tc = await (await pdf.getPage(i)).getTextContent()
      let line = ''
      for (const item of tc.items) {
        line += item.str
        if (item.hasEOL) { text += line + '\n'; line = '' } else line += ' '
      }
      if (line.trim()) text += line + '\n'
    }
    return text
  }
  return await file.text()
}

async function addFiles(list) {
  for (const file of list) {
    if (file.name.toLowerCase().endsWith('.doc')) {
      msg.value = `${file.name} 是老版 .doc，无法解析，请另存为 .docx`
      continue
    }
    try {
      const text = await extractText(file)
      files.value.push({
        id: Math.random().toString(36).slice(2, 10),
        name: file.name, file,
        pageCount: Math.max(1, Math.ceil(text.length / 900)),
      })
    } catch (e) {
      msg.value = `${file.name} 读取失败：${e.message || e}`
    }
  }
}
const onSelect = (e) => { addFiles([...e.target.files]); e.target.value = '' }
const onDrop = (e) => { dragover.value = false; addFiles([...e.dataTransfer.files]) }

const cleanInvalid = (t) => t.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '')

function styledParagraph(text, style, theme, firstPage) {
  const t = cleanInvalid(text)
  const accent = firstPage && t ? theme.accent : null
  if (style === 'h1') return new Paragraph({
    children: [new TextRun({ text: t, bold: true, color: accent || theme.primary, size: theme.h1Size || 32, font: { eastAsia: theme.headingFont } })],
    heading: HeadingLevel.HEADING_1, spacing: { before: 320, after: 160 },
    border: { bottom: { color: accent || theme.primary, size: 8, style: BorderStyle.SINGLE, space: 4 } },
  })
  if (style === 'h2') return new Paragraph({
    children: [new TextRun({ text: t, bold: true, color: accent || theme.secondary, size: theme.h2Size || 28, font: { eastAsia: theme.headingFont } })],
    heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 120 },
  })
  if (style === 'subtitle') return new Paragraph({
    children: [new TextRun({ text: t, italics: true, color: theme.secondary, size: 24, font: { eastAsia: theme.bodyFont } })],
    spacing: { before: 80, after: 120 },
  })
  if (style === 'quote') return new Paragraph({
    children: [new TextRun({ text: t, color: theme.text, size: 21, font: { eastAsia: theme.bodyFont } })],
    border: { left: { color: theme.primary, size: 24, style: BorderStyle.SINGLE } },
    shading: { type: ShadingType.CLEAR, fill: theme.background },
    indent: { left: convertInchesToTwip(0.3), right: convertInchesToTwip(0.3) },
    spacing: { line: 320, after: 160 },
  })
  return new Paragraph({
    children: [new TextRun({ text: t, color: theme.text, size: theme.bodySize || 24, font: { eastAsia: theme.bodyFont } })],
    spacing: { line: theme.line || 320, after: theme.after ?? 160 },
    indent: { firstLine: t && theme.indent !== false ? convertInchesToTwip(0.5) : 0 },
  })
}

function detectStyle(line, tag = '', prevStyle = '', isFirst = false, afterFirstH1 = false) {
  const t = line.trim()
  if (!t) return 'normal'
  if (/^#{1,3}\s/.test(t)) return t.match(/^#+/)[0].length === 1 ? 'h1' : 'h2'
  if (tag === 'h1') return 'h1'
  if (['h2', 'h3', 'h4'].includes(tag)) return 'h2'
  if (tag === 'blockquote' || t.startsWith('>') || t.startsWith('「')) return 'quote'
  if (/^[一二三四五六七八九十百千万]+[、.．]/.test(t) || /^第[一二三四五六七八九十百千万]+[章节篇]/.test(t)) return 'h1'
  if (/^[0-9]+[.．][\s　]/.test(t) && t.length < 50 && !/^(19|20)[0-9]{2}[年-]/.test(t)) return 'h2'
  if (isFirst && t.length > 2 && t.length < 60 && !/^[0-9一二三四五六七八九十]/.test(t)) return 'h1'
  if (clean.colorTitle && prevStyle === 'h1' && afterFirstH1 && t.length < 40 &&
      !/^[0-9一二三四五六七八九十>「#]/.test(t)) return 'subtitle'
  return 'normal'
}

function themeTable(tableEl, theme) {
  const rows = [...tableEl.querySelectorAll('tr')]
  if (!rows.length) return null
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: rows.map((tr, ri) => new TableRow({
      children: [...tr.querySelectorAll('th, td')].map(cell => {
        const isHeader = cell.tagName.toLowerCase() === 'th' || ri === 0
        return new TableCell({
          children: [new Paragraph({
            children: [new TextRun({
              text: cleanInvalid(cell.textContent || ''), bold: isHeader,
              color: isHeader ? theme.headerText : theme.text, size: 22, font: { eastAsia: theme.bodyFont },
            })],
            alignment: AlignmentType.CENTER, spacing: { before: 100, after: 100 },
          })],
          shading: { type: ShadingType.CLEAR, fill: isHeader ? theme.headerFill : (ri % 2 ? theme.zebra : 'FFFFFF') },
          borders: theme.tableStyle === 'three-line'
            ? {
                top: ri === 0 ? { style: BorderStyle.SINGLE, size: 12, color: theme.border } : { style: BorderStyle.NONE, size: 0, color: theme.border },
                bottom: ri === 0 || ri === rows.length - 1 ? { style: BorderStyle.SINGLE, size: ri === 0 ? 6 : 12, color: theme.border } : { style: BorderStyle.NONE, size: 0, color: theme.border },
                left: { style: BorderStyle.NONE, size: 0, color: theme.border },
                right: { style: BorderStyle.NONE, size: 0, color: theme.border },
              }
            : Object.fromEntries(['top', 'bottom', 'left', 'right'].map(side =>
                [side, { style: BorderStyle.SINGLE, size: 4, color: theme.border }])),
        })
      }),
    })),
  })
}

function stripSymbols(text) {
  if (!clean.removeSymbols || !clean.customSymbols) return text
  let out = text
  for (const sym of clean.customSymbols.split('').filter(s => s.trim())) {
    out = out.split(sym).join('')
  }
  return out
}

async function buildCleanedDoc(item) {
  const theme = activeTheme.value
  const children = []
  let prevStyle = ''
  let seenH1 = 0
  let firstContent = true
  const pushLine = (raw, tag = '') => {
    const text = stripSymbols(raw).trim()
    if (!text) {
      if (!clean.removeEmptyLines) children.push(styledParagraph('', 'normal', theme, false))
      return
    }
    const style = detectStyle(text, tag, prevStyle, firstContent, seenH1 === 1)
    if (style === 'h1') seenH1++
    children.push(styledParagraph(text.replace(/^#{1,3}\s/, ''), style, theme, clean.colorFirstPage && firstContent))
    prevStyle = style
    firstContent = false
  }
  if (item.name.toLowerCase().endsWith('.docx')) {
    const { value: html } = await mammoth.convertToHtml({ arrayBuffer: await item.file.arrayBuffer() })
    const doc = new DOMParser().parseFromString(html, 'text/html')
    for (const el of doc.body.children) {
      const tag = el.tagName.toLowerCase()
      if (tag === 'table') {
        const table = themeTable(el, theme)
        if (table) { children.push(table); firstContent = false }
      } else if (tag === 'ul' || tag === 'ol') {
        for (const li of el.querySelectorAll('li')) pushLine(li.textContent || '')
      } else {
        pushLine(el.textContent || '', tag)
      }
    }
  } else {
    const text = await extractText(item.file)
    for (const line of text.split('\n')) pushLine(line)
  }
  if (!children.length) children.push(styledParagraph('文档内容', 'normal', theme, false))
  return new Document({ sections: [{ children }] })
}

async function downloadDoc(doc, name) {
  const blob = await Packer.toBlob(doc)
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url; a.download = name; a.click()
  setTimeout(() => URL.revokeObjectURL(url), 500)
}
const baseName = (name) => name.replace(/\.(docx|doc|pdf|md|txt)$/i, '')

async function runClean() {
  busy.value = true; msg.value = ''
  let ok = 0, fail = 0
  for (const item of files.value) {
    try {
      await downloadDoc(await buildCleanedDoc(item), `${baseName(item.name)}_清洗排版.docx`)
      ok++
    } catch (e) { fail++; msg.value = `${item.name} 失败：${e.message || e}` }
  }
  busy.value = false
  msg.value = `完成：成功 ${ok} 个${fail ? `，失败 ${fail} 个` : ''}`
}

// ---------- 分节页码 ----------
const alignOf = (pos) => pos.endsWith('left') ? AlignmentType.LEFT
  : pos.endsWith('right') ? AlignmentType.RIGHT : AlignmentType.CENTER
const FORMAT_CODE = { 1: '\\* ARABIC', i: '\\* roman', I: '\\* ROMAN', A: '\\* ALPHABETIC', a: '\\* alphabetic' }
const FORMAT_TYPE = { 1: 'decimal', i: 'lowerRoman', I: 'upperRoman', A: 'upperLetter', a: 'lowerLetter' }

function pageFieldChildren(section) {
  if (section.format === 'none') return []
  const kids = []
  if (section.format === 'circled') {
    kids.push(new SimpleField('SEQ circled \\* ARABIC \\# "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"'))
  } else {
    if (section.prefix) kids.push(new TextRun({ text: section.prefix }))
    kids.push(new SimpleField(`PAGE ${FORMAT_CODE[section.format] || '\\* ARABIC'}`))
    if (section.suffix) kids.push(new TextRun({ text: section.suffix }))
  }
  if (section.showTotal && section.format !== 'circled') {
    kids.push(new TextRun({ text: ' / ' }))
    kids.push(new SimpleField(`NUMPAGES ${FORMAT_CODE[section.format] || '\\* ARABIC'}`))
  }
  return kids
}

function sectionDef(section, paras, isLast) {
  const makeBar = (pos) => {
    const cls = pos.startsWith('top') ? Header : Footer
    return new cls({
      children: [new Paragraph({
        alignment: alignOf(pos),
        children: pageFieldChildren(section),
      })],
    })
  }
  const def = {
    properties: {
      sectionType: isLast ? undefined : 'nextPage',
      titlePage: section.skipFirstPage || undefined,
      pageNumberStart: section.format === 'none' ? undefined : (section.startNumber || 1),
      pageNumberFormatType: FORMAT_TYPE[section.format],
    },
    children: paras.length ? paras : [new Paragraph({ children: [new TextRun({ text: section.name })] })],
  }
  const isTop = section.position.startsWith('top')
  if (section.differentOddEven) {
    def[isTop ? 'headers' : 'footers'] = {
      default: makeBar(section.oddPosition),
      even: makeBar(section.evenPosition),
    }
  } else if (section.format !== 'none') {
    def[isTop ? 'headers' : 'footers'] = { default: makeBar(section.position) }
  }
  return def
}

const SECTION_KEYWORDS = {
  '封面': ['封面'],
  '目录': ['目录', '目次', 'contents'],
  '正文': ['正文', '第一章', '引言', '前言', '概述'],
  '附录': ['附录', '附件', 'appendix'],
}
function splitParagraphs(lines, enabled) {
  if (splitMode.value === 'keyword' && enabled.length > 1) {
    const starts = [0]
    let searchFrom = 1
    for (let i = 1; i < enabled.length; i++) {
      const kws = SECTION_KEYWORDS[enabled[i].name] || [enabled[i].name]
      let found = -1
      for (let j = searchFrom; j < lines.length; j++) {
        const line = lines[j].trim().toLowerCase()
        if (line.length <= 30 && kws.some(k => line.includes(k.toLowerCase()))) { found = j; break }
      }
      if (found < 0) { starts.length = 0; break }
      starts.push(found)
      searchFrom = found + 1
    }
    if (starts.length === enabled.length) {
      return enabled.map((_, i) => lines.slice(starts[i], starts[i + 1] ?? lines.length))
    }
  }
  return enabled.map((_, i) => lines.slice(
    Math.floor(lines.length * i / enabled.length),
    Math.floor(lines.length * (i + 1) / enabled.length),
  ))
}

async function runPageNumbers() {
  const enabled = sections.value.filter(s => s.enabled)
  if (!enabled.length) { msg.value = '请至少启用一个分节'; return }
  busy.value = true; msg.value = ''
  let ok = 0, fail = 0
  for (const item of files.value) {
    try {
      const text = await extractText(item.file)
      const lines = text.split(/\n+/).map(l => l.trim()).filter(Boolean)
      const groups = splitParagraphs(lines.length ? lines : ['文档内容'], enabled)
      const doc = new Document({
        evenAndOddHeaderAndFooters: true,
        sections: enabled.map((section, i) => sectionDef(
          section,
          groups[i].map(line => new Paragraph({ children: [new TextRun({ text: cleanInvalid(line) })] })),
          i === enabled.length - 1,
        )),
      })
      await downloadDoc(doc, `${baseName(item.name)}_带页码.docx`)
      ok++
    } catch (e) { fail++; msg.value = `${item.name} 失败：${e.message || e}` }
  }
  busy.value = false
  msg.value = `完成：成功 ${ok} 个${fail ? `，失败 ${fail} 个` : ''}`
}
</script>

<style scoped>
.tb-tool { display: flex; flex-direction: column; gap: 14px; padding-bottom: 90px; }
.upload-area {
  border: 2px dashed var(--border); border-radius: 12px; padding: 28px 16px;
  text-align: center; cursor: pointer; background: var(--bg-muted);
}
.upload-area.dragover { border-color: var(--accent); }
.upload-title { color: var(--text-primary); font-weight: 600; margin: 0 0 6px; }
.upload-hint { color: var(--text-tertiary); font-size: 13px; margin: 0; }
.row { display: flex; align-items: center; }
.wrap { flex-wrap: wrap; }
.gap { gap: 8px; }
.muted { color: var(--text-tertiary); font-size: 13px; margin: 0; }
.msg { color: var(--accent); font-size: 14px; margin: 0; }
.chip {
  display: inline-flex; align-items: center; gap: 6px; padding: 5px 10px;
  border: 1px solid var(--border); border-radius: 999px; background: var(--bg-raised);
  color: var(--text-primary); font-size: 13px;
}
.chip-x { border: none; background: none; color: var(--text-tertiary); cursor: pointer; }
.tabs { display: flex; gap: 8px; }
.tabs button {
  flex: 1; padding: 9px; border-radius: 10px; border: 1px solid var(--border);
  background: var(--bg-muted); color: var(--text-primary); cursor: pointer; font-size: 15px;
}
.tabs button.active { background: var(--accent); color: #fff; border-color: var(--accent); }
.options { display: flex; flex-direction: column; gap: 12px; align-items: flex-start; }
.check { display: inline-flex; align-items: center; gap: 6px; font-size: 14px; color: var(--text-primary); cursor: pointer; }
label { font-size: 14px; color: var(--text-primary); display: inline-flex; align-items: center; gap: 6px; }
select, input {
  padding: 6px 8px; border-radius: 8px; border: 1px solid var(--border);
  background: var(--bg-raised); color: var(--text-primary); font-size: 14px;
}
input.short { width: 90px; }
input.short-num { width: 64px; }
.btn {
  padding: 8px 16px; border-radius: 8px; border: 1px solid var(--border);
  background: var(--bg-raised); color: var(--text-primary); cursor: pointer; font-size: 14px;
}
.btn.primary { background: var(--accent); color: #fff; border-color: var(--accent); }
.btn:disabled { opacity: 0.5; cursor: not-allowed; }
.theme-block { display: flex; flex-direction: column; gap: 8px; width: 100%; }
.theme-label { font-size: 14px; color: var(--text-primary); }
.theme-wheel {
  height: 220px; overflow-y: auto; scroll-snap-type: y mandatory;
  border: 1px solid var(--border); border-radius: 12px; background: var(--bg-muted);
  scrollbar-width: none; position: relative; overscroll-behavior: contain;
  mask-image: linear-gradient(to bottom, transparent, black 22%, black 78%, transparent);
  -webkit-mask-image: linear-gradient(to bottom, transparent, black 22%, black 78%, transparent);
}
.theme-wheel::-webkit-scrollbar { display: none; }
.wheel-pad { height: 88px; }
.wheel-item {
  height: 44px; width: 100%; scroll-snap-align: center;
  display: flex; align-items: center; gap: 10px; padding: 0 16px;
  border: none; background: transparent; cursor: pointer;
  color: var(--text-tertiary); font-size: 15px; box-sizing: border-box;
}
.wheel-item.active { color: var(--text-primary); font-weight: 700; font-size: 17px; }
.wheel-swatch { width: 18px; height: 18px; border-radius: 50%; flex-shrink: 0; border: 1px solid var(--border); }
.wheel-scene { margin-left: auto; font-size: 12px; color: var(--text-tertiary); font-weight: 400; }
.custom-btn { align-self: flex-start; }
.custom-colors {
  display: grid; grid-template-columns: repeat(auto-fill, minmax(170px, 1fr));
  gap: 8px; width: 100%;
}
.custom-colors label { flex-direction: column; align-items: flex-start; gap: 4px; font-size: 13px; color: var(--text-tertiary); }
.color-row { display: inline-flex; align-items: center; gap: 6px; }
.color-row input[type="color"] { width: 40px; height: 30px; padding: 2px; cursor: pointer; }
.hex-input { width: 84px; }
.theme-preview {
  width: 100%; box-sizing: border-box; border: 1px solid; border-radius: 10px;
  padding: 12px; display: flex; flex-direction: column; gap: 6px; background: #fff;
}
.preview-mini { border-collapse: collapse; width: 100%; font-size: 13px; }
.preview-mini th, .preview-mini td { border: 1px solid; padding: 4px 10px; text-align: left; }
.theme-note { font-size: 12px; color: #C1664A; margin: 0; }
.preview-table span { padding: 4px 12px; border-radius: 6px; font-size: 13px; }
.section-card {
  width: 100%; box-sizing: border-box; border: 1px solid var(--border);
  border-radius: 10px; padding: 10px 12px; display: flex; flex-direction: column; gap: 8px;
}
</style>
