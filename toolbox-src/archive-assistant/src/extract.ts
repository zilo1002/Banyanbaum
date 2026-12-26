// 真实正文提取与著录分析：全部在本机浏览器内完成，不上传服务器。
// 提取不到的字段一律留空，绝不编造文号/单位/摘要。
import * as XLSX from 'xlsx'
// @ts-ignore pdfjs worker 以相对路径打包，适配子路径部署
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.js?url'
import type { ClassificationRule } from './types'

export interface ExtractResult {
  text: string
  note: string // 提取说明/失败原因，空字符串表示正常提取
  pages?: number
}

const MAX_TEXT = 200000

const extOf = (name: string) => (name.toLowerCase().split('.').pop() || '')

async function ocrImage(source: File | HTMLCanvasElement): Promise<string> {
  const Tesseract = (await import('tesseract.js')).default
  const { data } = await Tesseract.recognize(source as any, 'chi_sim+eng')
  return (data.text || '').trim()
}

async function extractPdf(file: File): Promise<ExtractResult> {
  const pdfjs: any = await import('pdfjs-dist')
  pdfjs.GlobalWorkerOptions.workerSrc = pdfWorkerUrl
  const buf = await file.arrayBuffer()
  const pdf = await pdfjs.getDocument({ data: buf }).promise
  const pages: number = pdf.numPages
  let text = ''
  for (let i = 1; i <= pages; i++) {
    const page = await pdf.getPage(i)
    const tc = await page.getTextContent()
    let line = ''
    for (const item of tc.items) {
      line += item.str
      if (item.hasEOL) { text += line + '\n'; line = '' } else line += ' '
    }
    if (line.trim()) text += line + '\n'
    if (text.length > MAX_TEXT) break
  }
  text = text.trim()
  if (text.replace(/\s/g, '').length >= 20) {
    return { text: text.slice(0, MAX_TEXT), note: '', pages }
  }
  // 无文字层：疑似扫描件，渲染页面做 OCR（最多 10 页）
  const ocrPages = Math.min(pages, 10)
  let ocrText = ''
  for (let i = 1; i <= ocrPages; i++) {
    const page = await pdf.getPage(i)
    const viewport = page.getViewport({ scale: 2 })
    const canvas = document.createElement('canvas')
    canvas.width = viewport.width
    canvas.height = viewport.height
    const ctx = canvas.getContext('2d')!
    await page.render({ canvasContext: ctx, viewport }).promise
    ocrText += (await ocrImage(canvas)) + '\n'
    if (ocrText.length > MAX_TEXT) break
  }
  ocrText = ocrText.trim()
  if (ocrText) {
    return {
      text: ocrText.slice(0, MAX_TEXT),
      note: pages > ocrPages ? `扫描件 OCR（仅前 ${ocrPages}/${pages} 页）` : '扫描件 OCR',
      pages,
    }
  }
  return { text: '', note: 'PDF 无文字层，OCR 也未识别出文字', pages }
}

export async function extractText(file: File): Promise<ExtractResult> {
  const ext = extOf(file.name)
  try {
    if (['txt', 'md', 'csv', 'json', 'log', 'xml'].includes(ext)) {
      const text = await file.text()
      return { text: text.slice(0, MAX_TEXT), note: text.trim() ? '' : '文件为空' }
    }
    if (['html', 'htm'].includes(ext)) {
      const raw = await file.text()
      const doc = new DOMParser().parseFromString(raw, 'text/html')
      return { text: (doc.body?.innerText || '').slice(0, MAX_TEXT), note: '' }
    }
    if (ext === 'docx') {
      const mammoth = (await import('mammoth')).default
      const { value } = await mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() })
      return { text: value.slice(0, MAX_TEXT), note: value.trim() ? '' : '文档无正文' }
    }
    if (ext === 'doc') {
      return { text: '', note: '老版 .doc 无法在浏览器解析，请另存为 .docx 后再上传' }
    }
    if (['xls', 'xlsx'].includes(ext)) {
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' })
      let text = ''
      for (const sheetName of wb.SheetNames) {
        text += `【工作表：${sheetName}】\n` + XLSX.utils.sheet_to_csv(wb.Sheets[sheetName]) + '\n'
        if (text.length > MAX_TEXT) break
      }
      return { text: text.slice(0, MAX_TEXT), note: text.trim() ? '' : '表格为空' }
    }
    if (ext === 'pdf') return await extractPdf(file)
    if (['jpg', 'jpeg', 'png', 'bmp', 'webp', 'gif'].includes(ext)) {
      const text = await ocrImage(file)
      return { text: text.slice(0, MAX_TEXT), note: text ? '图片 OCR' : 'OCR 未识别出文字' }
    }
    return { text: '', note: `暂不支持解析 .${ext} 的正文，仅按文件名著录` }
  } catch (e: any) {
    return { text: '', note: `正文提取失败：${e?.message || e}` }
  }
}

// ---------- 著录字段提取（只从正文/文件名里找，找不到留空） ----------

function firstMatch(text: string, patterns: RegExp[]): string {
  for (const p of patterns) {
    const m = text.match(p)
    if (m && m[1] && m[1].trim()) return m[1].trim()
  }
  return ''
}

export function extractDocNumber(text: string): string {
  return firstMatch(text, [
    /([一-龥A-Za-z]{1,12}〔\d{4}〕\d{1,6}号)/,
    /([一-龥A-Za-z]{1,12}\[\d{4}\]\d{1,6}号)/,
    /([一-龥A-Za-z]{1,12}（\d{4}）\d{1,6}号)/,
    /(?:文号|发文字号|合同编号|编号)[:：]\s*([^\s，。；,;]{3,30})/,
  ])
}

export function extractDate(text: string): string {
  const labeled = firstMatch(text, [
    /(?:发文日期|签订日期|签署日期|成文日期|日期|时间)[:：]?\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/,
  ])
  // 上面的正则有 3 个捕获组，firstMatch 只取第 1 组，单独处理
  const lm = text.match(/(?:发文日期|签订日期|签署日期|成文日期|日期|时间)[:：]?\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/)
  if (lm) return `${lm[1]}-${lm[2].padStart(2, '0')}-${lm[3].padStart(2, '0')}`
  void labeled
  const cn = text.match(/(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/)
  if (cn) return `${cn[1]}-${cn[2].padStart(2, '0')}-${cn[3].padStart(2, '0')}`
  const iso = text.match(/\b(\d{4})[-/](\d{1,2})[-/](\d{1,2})\b/)
  if (iso) return `${iso[1]}-${iso[2].padStart(2, '0')}-${iso[3].padStart(2, '0')}`
  return ''
}

export function extractDepartment(text: string): string {
  const labeled = firstMatch(text, [
    /(?:发文单位|形成单位|主办单位|编制单位|报送单位|建设单位)[:：]\s*([^\n，。；]{2,40})/,
  ])
  if (labeled) return labeled
  // 落款：正文末尾单独成行、以机构后缀结尾的行
  const lines = text.split('\n').map(s => s.trim()).filter(Boolean)
  const tail = lines.slice(-15)
  for (let i = tail.length - 1; i >= 0; i--) {
    const line = tail[i]
    if (line.length >= 4 && line.length <= 40 &&
      /(委员会|人民政府|办公室|研究院|研究所|设计院|大学|学院|公司|集团|管理局|局|厅|部|院|厂|中心)$/.test(line) &&
      !/[，。；：、]/.test(line)) {
      return line
    }
  }
  return ''
}

export function extractAuthor(text: string): string {
  return firstMatch(text, [
    /(?:责任人|拟稿人|经办人|作者|编制人|审核人)[:：]\s*([一-龥]{2,4})/,
  ])
}

export function extractTitle(fileName: string, text: string): string {
  const lines = text.split('\n').map(s => s.trim()).filter(Boolean)
  for (const line of lines.slice(0, 10)) {
    if (line.length >= 4 && line.length <= 60 &&
      !/^\d+$/.test(line) &&
      !/^\d{4}[-/年]/.test(line) &&
      !/^(文号|编号|日期|发文单位|形成单位)[:：]/.test(line) &&
      !/〔\d{4}〕/.test(line)) {
      return line
    }
  }
  return fileName.replace(/\.[^/.]+$/, '')
}

export function extractiveSummary(text: string, maxLength = 200): string {
  const sentences = text.split(/[。！？\n]+/).map(s => s.trim()).filter(s => s.length >= 8)
  if (sentences.length === 0) return ''
  if (sentences.length <= 3) return sentences.join('。').slice(0, maxLength)
  const keywords = ['项目', '工程', '合同', '验收', '完成', '施工', '设计', '财务', '决定', '通知', '要求', '结论']
  const scored = sentences.map((s, idx) => ({
    s, idx,
    score: keywords.filter(k => s.includes(k)).length + (idx < 3 ? 1 : 0),
  }))
  const picked = [...scored].sort((a, b) => b.score - a.score).slice(0, 3).sort((a, b) => a.idx - b.idx)
  return picked.map(p => p.s).join('。').slice(0, maxLength)
}

export interface ContentAnalysis {
  title: string
  docNumber: string
  date: string
  department: string
  author: string
  category: string
  keywords: string[]
  summary: string
  confidence: number
}

export function analyzeContent(
  fileName: string,
  text: string,
  rules: ClassificationRule[],
): ContentAnalysis {
  const hasText = text.replace(/\s/g, '').length >= 10
  const title = extractTitle(fileName, text)
  // 分类：标题命中权重 3，正文命中按次数计（每词最多计 5 次）
  let best: { rule: ClassificationRule; score: number; hits: string[] } | null = null
  for (const rule of rules) {
    let score = 0
    const hits: string[] = []
    for (const kw of rule.keywords) {
      if (title.includes(kw) || fileName.includes(kw)) { score += 3; hits.push(kw) }
      if (hasText) {
        const count = Math.min(text.split(kw).length - 1, 5)
        if (count > 0) { score += count; if (!hits.includes(kw)) hits.push(kw) }
      }
    }
    if (score > 0 && (!best || score > best.score)) best = { rule, score, hits }
  }
  const category = best ? best.rule.category : '/未分类'
  // 置信度只反映规则命中强度：无正文只看文件名时封顶 0.5
  let confidence = 0
  if (best) {
    confidence = Math.min(0.95, 0.45 + best.score * 0.05)
    if (!hasText) confidence = Math.min(confidence, 0.5)
  }
  return {
    title,
    docNumber: hasText ? extractDocNumber(text) : '',
    date: hasText ? extractDate(text) : '',
    department: hasText ? extractDepartment(text) : '',
    author: hasText ? extractAuthor(text) : '',
    category,
    keywords: best ? best.hits : [],
    summary: hasText ? extractiveSummary(text) : '',
    confidence,
  }
}

// ---------- 合同 / 会议纪要：从正文正则提取，找不到留空 ----------

export function extractContract(text: string) {
  const party = (label: string) => firstMatch(text, [
    new RegExp(`${label}(?:（[^）]*）)?[:：]\\s*([^\\n，。；,;]{2,50})`),
    new RegExp(`${label}\\s+([^\\n，。；,;]{2,50})`),
  ])
  const amountM = text.match(/(?:合同金额|合同总价|总价款|价款|金额)[^0-9¥￥]{0,12}[¥￥]?\s*([0-9][0-9,，.]*)\s*(万元|元)/)
  return {
    partyA: party('甲方'),
    partyB: party('乙方'),
    amount: amountM ? `${amountM[1]}${amountM[2]}` : '',
    date: extractDate(text),
    content: extractiveSummary(text, 300),
  }
}

export function parseMeeting(text: string) {
  const lines = text.split('\n').map(s => s.trim()).filter(Boolean)
  const attendeesRaw = firstMatch(text, [
    /(?:参会人员|出席人员|参加人员|与会人员|参会|出席)[:：]\s*([^\n]{2,120})/,
  ])
  const attendees = attendeesRaw
    ? attendeesRaw.split(/[、，,；;\s]+/).map(s => s.trim()).filter(s => s.length >= 2 && s.length <= 10)
    : []
  const decisions = lines.filter(l =>
    /(决定|决议|通过|同意|明确|要求)/.test(l) && l.length >= 8 && l.length <= 200 &&
    !/(参会|出席|主持|记录)/.test(l)).slice(0, 10)
  const actions: { person: string; task: string; deadline: string }[] = []
  for (const line of lines) {
    if (!/(负责|牵头|完成|落实|截止|期限|前完成)/.test(line) || line.length > 200) continue
    const personM = line.match(/([一-龥]{2,4})(?:负责|牵头)/)
    const deadlineM = line.match(/(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?|\d{1,2}月\d{1,2}日)前?/)
    actions.push({
      person: personM ? personM[1] : '',
      task: line.replace(/^\d+[.、)]\s*/, ''),
      deadline: deadlineM ? deadlineM[1] : '',
    })
    if (actions.length >= 10) break
  }
  return { attendees, date: extractDate(text), decisions, actions }
}

// ---------- 问答检索：在已提取正文里找依据，找不到就明说 ----------

export function answerFromArchives(
  files: { name: string; contentText?: string; path: string }[],
  question: string,
): string {
  const terms = [...new Set(
    question.replace(/[？?，。！!、\s]/g, ' ').split(' ')
      .flatMap(w => {
        const out: string[] = []
        const clean = w.replace(/^(请问|帮我|找一下|查找|关于|有没有|哪些|什么|怎么|如何)/, '')
        if (clean.length >= 2) out.push(clean)
        for (let i = 0; i + 2 <= clean.length; i++) out.push(clean.slice(i, i + 2))
        return out
      })
      .filter(t => t.length >= 2 && !/^(文件|档案|内容|相关|这个|那个|一下|请问)$/.test(t)),
  )]
  if (terms.length === 0) return '问题太短了，换个说法再问我，比如带上项目名或关键词。'
  const scored = files.map(f => {
    const hay = `${f.name}\n${f.contentText || ''}`
    let score = 0
    let bestSnippet = ''
    for (const t of terms) {
      const idx = hay.indexOf(t)
      if (idx >= 0) {
        score += t.length >= 3 ? 3 : 1
        if (!bestSnippet && f.contentText) {
          const ci = f.contentText.indexOf(t)
          if (ci >= 0) {
            bestSnippet = f.contentText.slice(Math.max(0, ci - 40), ci + 80).replace(/\s+/g, ' ')
          }
        }
      }
    }
    return { f, score, bestSnippet }
  }).filter(r => r.score > 0).sort((a, b) => b.score - a.score).slice(0, 3)
  if (scored.length === 0) {
    return `在已上传的 ${files.length} 个文件正文里没找到和「${question}」相关的内容。可能是文件还没上传，或正文没提取出来（看文件卡片上的提示）。`
  }
  return '在这些文件里找到相关内容：\n' + scored.map(r =>
    `《${r.f.name}》${r.f.path ? `（${r.f.path}）` : ''}${r.bestSnippet ? `\n…${r.bestSnippet}…` : ''}`,
  ).join('\n')
}
