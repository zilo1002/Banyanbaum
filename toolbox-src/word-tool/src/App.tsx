import { useState, useCallback, useRef } from 'react'
import mammoth from 'mammoth'
import { Document, Packer, Paragraph, TextRun, Footer, Header, SimpleField, HeadingLevel, AlignmentType, convertInchesToTwip, BorderStyle, ShadingType, TableRow, TableCell, Table, WidthType } from 'docx'
import './App.css'

// 支持的文件类型
const SUPPORTED_EXTENSIONS = ['.docx', '.doc', '.pdf', '.md', '.txt']

// 解析 Markdown/纯文本文件
const parseMarkdownText = async (file: File): Promise<{ text: string; wordCount: number }> => {
  const text = await file.text()
  const wordCount = text.split(/\s+/).filter(w => w.length > 0).length
  return { text, wordCount }
}

// 解析 PDF 文件 - 使用 CDN 加载 PDF.js
const parsePdfText = async (file: File): Promise<{ text: string; wordCount: number }> => {
  // 动态加载 PDF.js
  const pdfjsLib = (window as any).pdfjsLib
  if (!pdfjsLib) {
    // 加载 PDF.js 库
    await new Promise<void>((resolve, reject) => {
      const script = document.createElement('script')
      script.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.0.379/pdf.min.js'
      script.onload = () => {
        const workerScript = document.createElement('script')
        workerScript.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.0.379/pdf.worker.min.js'
        workerScript.onload = () => resolve()
        workerScript.onerror = reject
        document.head.appendChild(workerScript)
      }
      script.onerror = reject
      document.head.appendChild(script)
    })
  }

  const pdfjs = (window as any).pdfjsLib
  pdfjs.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/4.0.379/pdf.worker.min.js'

  const arrayBuffer = await file.arrayBuffer()
  const pdf = await pdfjs.getDocument({ data: arrayBuffer }).promise
  let fullText = ''
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i)
    const textContent = await page.getTextContent()
    const pageText = textContent.items
      .map((item: any) => item.str)
      .join(' ')
    fullText += pageText + '\n'
  }
  const wordCount = fullText.split(/\s+/).filter(w => w.length > 0).length
  return { text: fullText, wordCount }
}

const THEME_BLUE = {
  primary: '1E40AF',
  secondary: '3B82F6',
  background: 'F3F4F6',
  text: '111827',
  white: 'FFFFFF',
  border: 'E5E7EB',
  zebra: 'F9FAFB',
  accent: '2563EB'
}

const THEME_BLACK = {
  primary: '1F2937',
  secondary: '4B5563',
  background: 'F9FAFB',
  text: '111827',
  white: 'FFFFFF',
  border: 'E5E7EB',
  zebra: 'F3F4F6',
  accent: '059669'
}

type ThemeName = 'blue' | 'black'
type Theme = typeof THEME_BLUE

const THEME_MAP: Record<ThemeName, Theme> = {
  blue: THEME_BLUE,
  black: THEME_BLACK
}

const cleanInvalidChars = (text: string): string => {
  return text.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '')
}

const createStyledParagraph = (text: string, style: 'normal' | 'h1' | 'h2' | 'quote' | 'subtitle', theme: Theme, isFirstPage?: boolean) => {
  const cleanText = cleanInvalidChars(text)
  const { primary, secondary, background, text: textColor, accent } = theme
  let paragraphProps: any = {
    children: [new TextRun({ text: cleanText, color: textColor, size: 24 })],
    spacing: { line: 320, after: 160 },
    indent: { firstLine: convertInchesToTwip(0.5) }
  }

  if (!cleanText) {
    paragraphProps.indent = { firstLine: 0 }
    paragraphProps.spacing = { line: 240, after: 120 }
  }

  // 首页/文档顶部字体变色
  const useFirstPageColor = isFirstPage && cleanText.length > 0

  switch (style) {
    case 'h1':
      paragraphProps = {
        children: [new TextRun({ text: cleanText, bold: true, color: useFirstPageColor ? accent : primary, size: 32 })],
        heading: HeadingLevel.HEADING_1,
        spacing: { before: 320, after: 160 },
        border: { bottom: { color: useFirstPageColor ? accent : primary, size: 8, style: BorderStyle.SINGLE, space: 4 } }
      }
      break
    case 'h2':
      paragraphProps = {
        children: [new TextRun({ text: cleanText, bold: true, color: useFirstPageColor ? accent : secondary, size: 28 })],
        heading: HeadingLevel.HEADING_2,
        spacing: { before: 240, after: 120 }
      }
      break
    case 'subtitle':
      // 副标题样式：比h2稍小，斜体，次要颜色
      paragraphProps = {
        children: [new TextRun({ text: cleanText, italics: true, color: secondary, size: 24 })],
        spacing: { before: 80, after: 120 }
      }
      break
    case 'quote':
      paragraphProps = {
        children: [new TextRun({ text: cleanText, color: textColor, size: 21 })],
        border: { left: { color: primary, size: 24, style: BorderStyle.SINGLE } },
        shading: { type: ShadingType.CLEAR, fill: background },
        indent: { left: convertInchesToTwip(0.3), right: convertInchesToTwip(0.3) },
        spacing: { line: 320, after: 160 }
      }
      break
  }
  return new Paragraph(paragraphProps)
}

const renderThemeTable = (tableElement: HTMLElement, theme: Theme) => {
  const htmlRows = Array.from(tableElement.querySelectorAll('tr'))
  if (htmlRows.length === 0) return null
  const docxRows = htmlRows.map((tr, rowIndex) => {
    const htmlCells = Array.from(tr.querySelectorAll('th, td'))
    const docxCells = htmlCells.map((cell) => {
      const cellText = cleanInvalidChars(cell.textContent || '')
      const isHeader = cell.tagName.toLowerCase() === 'th' || rowIndex === 0
      const fillColor = isHeader ? theme.primary : (rowIndex % 2 === 0 ? 'FFFFFF' : theme.zebra)
      const textColor = isHeader ? 'FFFFFF' : theme.text
      return new TableCell({
        children: [
          new Paragraph({
            children: [new TextRun({ text: cellText, bold: isHeader, color: textColor, size: 22 })],
            alignment: AlignmentType.CENTER,
            spacing: { before: 100, after: 100 }
          })
        ],
        shading: { type: ShadingType.CLEAR, fill: fillColor },
        borders: {
          top: { style: BorderStyle.SINGLE, size: 4, color: theme.border },
          bottom: { style: BorderStyle.SINGLE, size: 4, color: theme.border },
          left: { style: BorderStyle.SINGLE, size: 4, color: theme.border },
          right: { style: BorderStyle.SINGLE, size: 4, color: theme.border },
        },
        verticalAlign: "center" as any
      })
    })
    return new TableRow({ children: docxCells })
  })
  return new Table({
    rows: docxRows,
    width: { size: 100, type: WidthType.PERCENTAGE },
    margins: { top: 120, bottom: 120, left: 150, right: 150 }
  })
}

const detectStyle = (line: string, tagName: string = '', prevStyle?: 'h1' | 'h2' | 'quote' | 'normal' | 'subtitle', enableSubtitle?: boolean, isFirstLine?: boolean, afterFirstH1?: boolean): 'h1' | 'h2' | 'quote' | 'normal' | 'subtitle' => {
  const trimmed = line.trim()
  const tag = tagName.toLowerCase()

  // 如果是第一行，增强标题检测
  if (isFirstLine && trimmed.length > 0 && trimmed.length < 80) {
    // 文档开头的第一行，常见标题模式
    // 1. Markdown # 标题
    if (/^#{1,3}\s/.test(trimmed)) {
      const hashCount = trimmed.match(/^#+/)![0].length
      return hashCount === 1 ? 'h1' : 'h2'
    }
    // 2. 纯中文/英文标题（不带特殊符号，没有明确章节标记）
    if (!/^[0-9一二三四五六七八九十]/.test(trimmed) && !/^[>「『]/.test(trimmed) && !/^(v|ver|version|r|rev)/i.test(trimmed)) {
      // 检查是否是纯标题（不含常见正文特征）
      const hasNormalTextFeatures = /\.{3,}|。{3,}|————|____/.test(trimmed) // 有省略号、分割线等正文特征
      if (!hasNormalTextFeatures && trimmed.length > 2 && trimmed.length < 60) {
        return 'h1'
      }
    }
  }

  if (tag === 'h1') return 'h1'
  if (tag === 'h2' || tag === 'h3' || tag === 'h4') return 'h2'
  if (tag === 'blockquote') return 'quote'
  if (tag === 'p' || tag === 'div') {
    // # 标题标记（Markdown风格）- 放在最前面优先检测
    if (/^#{1,3}\s/.test(trimmed)) {
      const hashCount = trimmed.match(/^#+/)![0].length
      return hashCount === 1 ? 'h1' : 'h2'
    }
    // 中文数字开头（第一章、一、二、三等）
    if (/^[一二三四五六七八九十百千万]+[、.．]/.test(trimmed) || /^第[一二三四五六七八九十百千万]+[章节篇]/.test(trimmed)) {
      return 'h1'
    }
    // 阿拉伯数字加点开头，后面必须是空格（1. 标题、2. 标题）
    // 排除年份、日期、版本号等（不能是4位数年份开头）
    if (/^[0-9]+[.．][\s\u3000]/.test(trimmed) && trimmed.length < 50 && !/^(19|20)[0-9]{2}[年-]/.test(trimmed)) {
      return 'h2'
    }
    // 排除常见的数字模式（版本号、编号等）
    if (/^(v|ver|version|r|rev)\s*[0-9]+/i.test(trimmed)) {
      return 'normal'
    }
    // 副标题检测：只有启用选项、且上一行是h1、且是文档第一个h1后面，才检测副标题
    // afterFirstH1 = true 表示这是在第一个h1后面且还没有遇到第二个h1
    if (enableSubtitle && prevStyle === 'h1' && afterFirstH1 && trimmed.length < 40 && trimmed.length > 0 && !/^[0-9一二三四五六七八九十]/.test(trimmed)) {
      // 检查是否像是副标题（较短、没有明确标题特征）
      if (!/^[>「『]/.test(trimmed) && !/^#{1,3}\s/.test(trimmed)) {
        return 'subtitle'
      }
    }
  }
  if (trimmed.startsWith('>') || trimmed.startsWith('「') || trimmed.startsWith('『')) {
    return 'quote'
  }
  return 'normal'
}

interface WordFile {
  id: string
  name: string
  size: number
  pageCount: number
  file: File
  fileType: 'docx' | 'pdf' | 'md' | 'txt'
}

interface SectionConfig {
  id: string
  name: string
  enabled: boolean
  format: '1' | 'i' | 'I' | 'A' | 'a' | 'circled' | 'custom'
  customSequence: string
  startNumber: number
  position: 'bottom-left' | 'bottom-center' | 'bottom-right' | 'top-left' | 'top-center' | 'top-right'
  prefix: string
  suffix: string
  showTotal: boolean
  // 新增选项
  skipFirstPage: boolean      // 首页不插入页码
  skipLastPage: boolean       // 尾页不插入页码
  differentOddEven: boolean   // 奇偶页不同
  oddPosition: 'bottom-left' | 'bottom-center' | 'bottom-right' | 'top-left' | 'top-center' | 'top-right'
  evenPosition: 'bottom-left' | 'bottom-center' | 'bottom-right' | 'top-left' | 'top-center' | 'top-right'
}

interface CleanOptions {
  removeSymbols: boolean
  customSymbols: string
  removeEmptyLines: boolean
  removeBlankPages: boolean
  colorFirstPage: boolean   // 首页/文档顶部字体变色
  colorTitle: boolean       // 标题变色（增强检测）
}

function App() {
  const [files, setFiles] = useState<WordFile[]>([])
  const [isDragging, setIsDragging] = useState(false)
  const [isProcessing, setIsProcessing] = useState(false)
  const [activeTool, setActiveTool] = useState<'clean' | 'page'>('clean')
  const [selectedTheme, setSelectedTheme] = useState<ThemeName>('blue')
  const [copySuccess, setCopySuccess] = useState(false)

  const copyUrl = () => {
    navigator.clipboard.writeText(window.location.href)
    setCopySuccess(true)
    setTimeout(() => setCopySuccess(false), 2000)
  }

  // 返回综合资料员主页
  const goToHome = () => {
    if (window.top) window.top.location.href = '../../'
  }

  const [cleanOptions, setCleanOptions] = useState<CleanOptions>({
    removeSymbols: true,
    customSymbols: '-#*',
    removeEmptyLines: true,
    removeBlankPages: true,
    colorFirstPage: true,
    colorTitle: true
  })

  const [sections, setSections] = useState<SectionConfig[]>([
    {
      id: '1',
      name: '封面',
      enabled: false,
      format: '1',
      customSequence: '',
      startNumber: 1,
      position: 'bottom-center',
      prefix: '',
      suffix: '',
      showTotal: false,
      skipFirstPage: true,
      skipLastPage: true,
      differentOddEven: false,
      oddPosition: 'bottom-center',
      evenPosition: 'bottom-center'
    },
    {
      id: '2',
      name: '目录',
      enabled: true,
      format: 'i',
      customSequence: '',
      startNumber: 1,
      position: 'bottom-center',
      prefix: '',
      suffix: '',
      showTotal: false,
      skipFirstPage: false,
      skipLastPage: false,
      differentOddEven: false,
      oddPosition: 'bottom-center',
      evenPosition: 'bottom-center'
    },
    {
      id: '3',
      name: '正文',
      enabled: true,
      format: '1',
      customSequence: '',
      startNumber: 1,
      position: 'bottom-center',
      prefix: '',
      suffix: '',
      showTotal: true,
      skipFirstPage: false,
      skipLastPage: false,
      differentOddEven: false,
      oddPosition: 'bottom-center',
      evenPosition: 'bottom-left'
    },
    {
      id: '4',
      name: '附录',
      enabled: false,
      format: 'A',
      customSequence: '',
      startNumber: 1,
      position: 'bottom-right',
      prefix: '',
      suffix: '',
      showTotal: false,
      skipFirstPage: false,
      skipLastPage: true,
      differentOddEven: false,
      oddPosition: 'bottom-right',
      evenPosition: 'bottom-left'
    },
  ])

  const fileInputRef = useRef<HTMLInputElement>(null)

  const handleFileUpload = useCallback(async (fileList: FileList | null) => {
    if (!fileList) return
    const newFiles: WordFile[] = []
    for (let i = 0; i < fileList.length; i++) {
      const file = fileList[i]
      const fileName = file.name.toLowerCase()

      // 跳过 PDF 文件
      if (fileName.endsWith('.pdf')) {
        alert(`暂不支持 PDF 文件：${file.name}\n请上传 Word 文档（.docx/.doc）、Markdown（.md）或纯文本（.txt）文件。`)
        continue
      }

      try {
        if (fileName.endsWith('.docx') || fileName.endsWith('.doc')) {
          // Word 文档
          const arrayBuffer = await file.arrayBuffer()
          const result = await mammoth.extractRawText({ arrayBuffer })
          const wordCount = result.value.split(/\s+/).filter(w => w.length > 0).length
          const estimatedPages = Math.ceil(wordCount / 300) || 1
          newFiles.push({ id: Math.random().toString(36).substr(2, 9), name: file.name, size: file.size, pageCount: estimatedPages, file, fileType: 'docx' })
        } else if (fileName.endsWith('.md') || fileName.endsWith('.txt')) {
          // Markdown/纯文本
          const { wordCount } = await parseMarkdownText(file)
          const estimatedPages = Math.ceil(wordCount / 500) || 1  // 纯文本每页字数更多
          const fileType = fileName.endsWith('.md') ? 'md' : 'txt'
          newFiles.push({ id: Math.random().toString(36).substr(2, 9), name: file.name, size: file.size, pageCount: estimatedPages, file, fileType })
        }
      } catch (err) {
        console.error(`Error processing ${file.name}:`, err)
        // 即使出错也添加文件，让用户知道上传了
        const fileType = fileName.endsWith('.md') ? 'md' : fileName.endsWith('.txt') ? 'txt' : 'docx'
        newFiles.push({ id: Math.random().toString(36).substr(2, 9), name: file.name, size: file.size, pageCount: 1, file, fileType })
      }
    }
    setFiles(prev => [...prev, ...newFiles])
  }, [])

  const handleDragOver = (e: React.DragEvent) => { e.preventDefault(); setIsDragging(true) }
  const handleDragLeave = (e: React.DragEvent) => { e.preventDefault(); setIsDragging(false) }
  const handleDrop = (e: React.DragEvent) => { e.preventDefault(); setIsDragging(false); handleFileUpload(e.dataTransfer.files) }

  const removeFile = (id: string) => setFiles(prev => prev.filter(f => f.id !== id))

  const handleCleanDocuments = useCallback(async () => {
    if (files.length === 0) { alert('请上传文档'); return }

    // 检查是否有 PDF 文件
    const pdfFiles = files.filter(f => f.fileType === 'pdf')
    if (pdfFiles.length > 0) {
      const pdfNames = pdfFiles.map(f => f.name).join(', ')
      alert(`PDF 文件不支持文档清洗功能：\n${pdfNames}\n\n请上传 Word 文档（.docx/.doc）、Markdown（.md）或纯文本（.txt）文件。`)
      return
    }

    setIsProcessing(true)
    let success = 0, fail = 0
    const theme = THEME_MAP[selectedTheme] || THEME_BLUE

    for (const file of files) {
      try {
        let htmlContent = ''
        let rawText = ''

        if (file.fileType === 'docx') {
          // Word 文档
          const arrayBuffer = await file.file.arrayBuffer()
          const result = await mammoth.convertToHtml({ arrayBuffer })
          htmlContent = result.value
        } else if (file.fileType === 'pdf') {
          // PDF 文档 - 转换为简单文本后包装成 HTML
          const { text } = await parsePdfText(file.file)
          rawText = text
          // 对PDF文本也应用清洗选项（去除符号等）
          let cleanedText = text
          if (cleanOptions.removeSymbols && cleanOptions.customSymbols) {
            const symbols = cleanOptions.customSymbols.split('').filter(s => s.trim())
            for (const sym of symbols) {
              cleanedText = cleanedText.split(sym).join('')
            }
          }
          // 将清理后的文本按行分割，每行一个段落
          const lines = cleanedText.split('\n').filter(line => line.trim())
          htmlContent = lines.map(line => `<p>${line}</p>`).join('')
        } else {
          // Markdown/纯文本
          const { text } = await parseMarkdownText(file.file)
          rawText = text
          htmlContent = `<div>${text.replace(/\n/g, '</div><div>')}</div>`
        }

        const parser = new DOMParser()
        const docHtml = parser.parseFromString(htmlContent, 'text/html')
        const docxChildren: any[] = []
        const childNodes = Array.from(docHtml.body.childNodes)

        let continuousEmptyLines = 0
        let pendingEmptyLines: any[] = []
        let lastNodeWasEntity = false
        let isFirstParagraph = cleanOptions.colorFirstPage  // 标记首页
        let isFirstLine = true  // 标记文档第一行（用于标题增强检测）
        let afterFirstH1 = false  // 是否在第一个h1后面（用于副标题检测）
        let hasSeenFirstH1 = false  // 是否已经遇到过第一个h1
        let prevStyle: 'h1' | 'h2' | 'quote' | 'normal' | 'subtitle' = 'normal'  // 上一行样式

        for (const node of childNodes) {
          if (node.nodeType === Node.TEXT_NODE) {
            const text = (node.textContent || '').trim()
            if (text) {
              if (lastNodeWasEntity && pendingEmptyLines.length > 0) {
                docxChildren.push(createStyledParagraph('', 'normal', theme, isFirstParagraph))
              } else if (!cleanOptions.removeEmptyLines && pendingEmptyLines.length > 0) {
                docxChildren.push(...pendingEmptyLines)
              }
              pendingEmptyLines = []
              continuousEmptyLines = 0
              lastNodeWasEntity = false
              const style = detectStyle(text, '', prevStyle, cleanOptions.colorTitle, isFirstLine, afterFirstH1)
              if (isFirstLine) isFirstLine = false  // 只在第一行应用标题增强

              // 处理第一个h1的跟踪
              if (style === 'h1') {
                if (!hasSeenFirstH1) {
                  // 这是第一个h1
                  hasSeenFirstH1 = true
                  afterFirstH1 = true  // 下一个开始是第一个h1后面
                } else {
                  // 这是第二个或后续的h1，关闭副标题检测
                  afterFirstH1 = false
                }
              }

              const currentIsFirst = isFirstParagraph
              if (isFirstParagraph) isFirstParagraph = false  // 只在第一个非空段落应用
              docxChildren.push(createStyledParagraph(text, style, theme, currentIsFirst))
              prevStyle = style
            }
            continue
          }
          if (node.nodeType !== Node.ELEMENT_NODE) continue
          const element = node as HTMLElement
          const tagName = element.tagName.toLowerCase()

          if (tagName === 'table' || tagName === 'img' || element.querySelector('img')) {
            if (!lastNodeWasEntity && pendingEmptyLines.length > 0) {
              docxChildren.push(createStyledParagraph('', 'normal', theme, isFirstParagraph))
            }
            pendingEmptyLines = []
            continuousEmptyLines = 0
            lastNodeWasEntity = true
            if (tagName === 'table') {
              const docxTable = renderThemeTable(element, theme)
              if (docxTable) docxChildren.push(docxTable)
            }
          } else {
            const rawLines = (element.textContent || '').split('\n')
            for (const line of rawLines) {
              let finalizedText = line
              if (cleanOptions.removeSymbols && cleanOptions.customSymbols) {
                const symbols = cleanOptions.customSymbols.split('').filter(s => s.trim())
                for (const sym of symbols) {
                  finalizedText = finalizedText.split(sym).join('')
                }
              }
              const isLineEmpty = !finalizedText.trim()
              if (isLineEmpty) {
                continuousEmptyLines++
                if (cleanOptions.removeEmptyLines && cleanOptions.removeBlankPages) {
                  continue
                }
                if (cleanOptions.removeEmptyLines || cleanOptions.removeBlankPages) {
                  if (continuousEmptyLines >= 3) {
                    pendingEmptyLines = []
                  } else {
                    pendingEmptyLines.push(createStyledParagraph('', 'normal', theme, isFirstParagraph))
                  }
                  continue
                }
                docxChildren.push(createStyledParagraph('', 'normal', theme, isFirstParagraph))
              } else {
                if (lastNodeWasEntity && pendingEmptyLines.length > 0) {
                  docxChildren.push(createStyledParagraph('', 'normal', theme, isFirstParagraph))
                } else if (!cleanOptions.removeEmptyLines && pendingEmptyLines.length > 0) {
                  docxChildren.push(...pendingEmptyLines)
                }
                pendingEmptyLines = []
                continuousEmptyLines = 0
                lastNodeWasEntity = false
                const style = detectStyle(finalizedText, tagName, prevStyle, cleanOptions.colorTitle, isFirstLine, afterFirstH1)
                if (isFirstLine) isFirstLine = false

                // 处理第一个h1的跟踪
                if (style === 'h1') {
                  if (!hasSeenFirstH1) {
                    hasSeenFirstH1 = true
                    afterFirstH1 = true
                  } else {
                    afterFirstH1 = false
                  }
                }

                const currentIsFirst = isFirstParagraph
                if (isFirstParagraph) isFirstParagraph = false  // 只在第一个非空段落应用
                docxChildren.push(createStyledParagraph(finalizedText, style, theme, currentIsFirst))
                prevStyle = style
              }
            }
          }
        }

        if (lastNodeWasEntity && pendingEmptyLines.length > 0) {
          docxChildren.push(createStyledParagraph('', 'normal', theme, isFirstParagraph))
        } else if (!cleanOptions.removeEmptyLines && pendingEmptyLines.length > 0) {
          docxChildren.push(...pendingEmptyLines)
        }

        if (docxChildren.length === 0) {
          docxChildren.push(createStyledParagraph('文档内容', 'normal', theme, true))
        }

        const doc = new Document({ sections: [{ children: docxChildren }] })
        const blob = await Packer.toBlob(doc)
        const dateStr = new Date().toISOString().slice(0, 10).replace(/-/g, '')
        const baseName = file.name.replace(/\.(docx|doc)$/i, '')
        const fileName = `${baseName}_AI已优化_${dateStr}.docx`
        const url = URL.createObjectURL(blob)
        const a = document.createElement('a')
        a.href = url
        a.download = fileName
        document.body.appendChild(a)
        a.click()
        setTimeout(() => { try { document.body.removeChild(a) } catch {} URL.revokeObjectURL(url) }, 100)
        success++
      } catch (err) {
        fail++
      }
    }
    setIsProcessing(false)
    alert(`完成！成功 ${success} 个${fail > 0 ? `，失败 ${fail} 个` : ''}`)
  }, [files, cleanOptions, selectedTheme])

  const toRoman = (num: number): string => {
    const map: [number, string][] = [[1000,'M'],[900,'CM'],[500,'D'],[400,'CD'],[100,'C'],[90,'XC'],[50,'L'],[40,'XL'],[10,'X'],[9,'IX'],[5,'V'],[4,'IV'],[1,'I']]
    let result = ''
    for (const [v, s] of map) { while (num >= v) { result += s; num -= v } }
    return result
  }

  const toCircled = (num: number): string => {
    if (num <= 20) {
      const circled = ['①','②','③','④','⑤','⑥','⑦','⑧','⑨','⑩','⑪','⑫','⑬','⑭','⑮','⑯','⑰','⑱','⑲','⑳']
      return circled[num - 1] || String(num)
    }
    return `⑳+${num - 20}`
  }

  const getPageText = (pageNum: number, section: SectionConfig, totalPages: number): string => {
    const n = section.startNumber + pageNum - 1
    let numStr = ''
    switch (section.format) {
      case 'i': numStr = toRoman(n).toLowerCase(); break
      case 'I': numStr = toRoman(n); break
      case 'A': numStr = String.fromCharCode(64 + n); break
      case 'a': numStr = String.fromCharCode(96 + n); break
      case 'circled': numStr = toCircled(n); break
      case 'custom':
        if (section.customSequence && section.customSequence.length > 0) {
          numStr = section.customSequence[(pageNum - 1) % section.customSequence.length]
        } else { numStr = String(n) }
        break
      default: numStr = String(n)
    }
    const totalStr = section.showTotal ? ` / ${totalPages}` : ''
    return `${section.prefix}${numStr}${section.suffix}${totalStr}`
  }

  const getAlign = (pos: string) => {
    if (pos.includes('left')) return 'left'
    if (pos.includes('right')) return 'right'
    return 'center'
  }

  const updateSection = (id: string, updates: Partial<SectionConfig>) => {
    setSections(prev => prev.map(s => s.id === id ? { ...s, ...updates } : s))
  }

  const addSection = () => {
    const newId = Date.now().toString()
    setSections(prev => [...prev, {
      id: newId,
      name: `节${prev.length + 1}`,
      enabled: true,
      format: '1',
      customSequence: '',
      startNumber: 1,
      position: 'bottom-center',
      prefix: '',
      suffix: '',
      showTotal: false,
      skipFirstPage: false,
      skipLastPage: false,
      differentOddEven: false,
      oddPosition: 'bottom-center',
      evenPosition: 'bottom-left'
    }])
  }

  const deleteSection = (id: string) => {
    if (sections.length <= 1) return
    setSections(prev => prev.filter(s => s.id !== id))
  }

  const handleInsertPageNumbers = useCallback(async () => {
    if (files.length === 0) { alert('请上传文档'); return }
    const enabledSections = sections.filter(s => s.enabled)
    if (enabledSections.length === 0) { alert('请启用至少一个分节'); return }
    setIsProcessing(true)
    let success = 0, fail = 0

    for (const file of files) {
      try {
        let text = ''

        if (file.fileType === 'docx') {
          // Word 文档
          const arrayBuffer = await file.file.arrayBuffer()
          const result = await mammoth.extractRawText({ arrayBuffer })
          text = result.value
        } else if (file.fileType === 'pdf') {
          // PDF 文档
          const { text: pdfText } = await parsePdfText(file.file)
          text = pdfText
        } else {
          // Markdown/纯文本
          const { text: mdText } = await parseMarkdownText(file.file)
          text = mdText
        }

        const lines = text.split(/\n+/).filter(l => l.trim())
        const paragraphs = lines.map(line => new Paragraph({ children: [new TextRun({ text: cleanInvalidChars(line) })] }))
        if (paragraphs.length === 0) paragraphs.push(new Paragraph({ children: [new TextRun({ text: '文档内容' })] }))
        const docSections: any[] = []

        for (let idx = 0; idx < enabledSections.length; idx++) {
          const section = enabledSections[idx]
          const isLastSection = idx === enabledSections.length - 1
          const paraStart = Math.floor(paragraphs.length * idx / enabledSections.length)
          const paraEnd = Math.floor(paragraphs.length * (idx + 1) / enabledSections.length)
          const sectionParas = paragraphs.slice(paraStart, paraEnd)
          const formatCode = section.format === 'i' ? '\\* roman' : section.format === 'I' ? '\\* ROMAN' : section.format === 'A' ? '\\* ALPHABETIC' : section.format === 'a' ? '\\* alphabetic' : '\\* ARABIC'

          // 创建页脚内容
          const createFooter = (pos: string, isOdd: boolean) => {
            const position = section.differentOddEven ? (isOdd ? section.oddPosition : section.evenPosition) : section.position
            const alignment = getAlign(position)
            const footerChildren: any[] = []

            if (section.format === 'circled') {
              const circledSeq = '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳'
              footerChildren.push(new SimpleField(`SEQ circled \\* ARABIC \\# "${circledSeq}"`))
            } else {
              if (section.prefix) footerChildren.push(new TextRun({ text: section.prefix }))
              footerChildren.push(new SimpleField(`PAGE ${formatCode}`))
              if (section.suffix) footerChildren.push(new TextRun({ text: section.suffix }))
            }
            if (section.showTotal) {
              if (section.format === 'circled') {
                footerChildren.push(new TextRun({ text: ' / ⑩' }))
              } else {
                footerChildren.push(new TextRun({ text: ' / ' }))
                footerChildren.push(new SimpleField(`NUMPAGES ${formatCode}`))
              }
            }
            return new Footer({
              children: [new Paragraph({
                alignment: alignment as any,
                children: footerChildren
              })]
            })
          }

          const sectionDef: any = {
            properties: {
              sectionType: idx < enabledSections.length - 1 ? 'nextPage' : undefined,
              titlePage: section.skipFirstPage ? true : undefined,
              differentOddAndEvenPages: section.differentOddEven ? true : undefined
            },
            children: sectionParas.length > 0 ? sectionParas : [new Paragraph({ children: [new TextRun({ text: section.name })] })]
          }

          // 创建页脚
          if (section.differentOddEven) {
            // 奇偶页不同：分别设置奇数页和偶数页页脚
            sectionDef.footers = {
              default: createFooter(section.oddPosition, true),    // 奇数页（默认）
              even: createFooter(section.evenPosition, false)      // 偶数页
            }
          } else {
            // 普通页脚
            sectionDef.footers = { default: createFooter(section.position, true) }
          }

          docSections.push(sectionDef)
        }

        const doc = new Document({
          sections: docSections,
          evenAndOddHeaderAndFooters: true  // 启用奇偶页不同
        })
        const blob = await Packer.toBlob(doc)
        const url = URL.createObjectURL(blob)
        const a = document.createElement('a')
        a.href = url
        // 移除原始扩展名并添加 _带页码.docx
        const baseName = file.name.replace(/\.(docx|doc|pdf|md|txt)$/i, '')
        a.download = `${baseName}_带页码.docx`
        document.body.appendChild(a)
        a.click()
        setTimeout(() => { try { document.body.removeChild(a) } catch {} URL.revokeObjectURL(url) }, 100)
        success++
      } catch (err) {
        console.error(err)
        fail++
      }
    }
    setIsProcessing(false)
    alert(`完成！成功 ${success} 个${fail > 0 ? `，失败 ${fail} 个` : ''}`)
    if (fail === 0) setFiles([])
  }, [files, sections])

  const formatSize = (bytes: number) => bytes < 1024 ? `${bytes} B` : bytes < 1024 * 1024 ? `${(bytes / 1024).toFixed(1)} KB` : `${(bytes / 1024 / 1024).toFixed(1)} MB`

  return (
    <div className="app">
      <header className="app-header">
        <button className="home-btn" title="返回综合资料员主页" onClick={goToHome}>
          <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><polyline points="9 22 9 12 15 12 15 22"/></svg>
        </button>
        <div className="header-left">
          <h1>Word 文档工具</h1>
          <p className="subtitle">文档清洗 · 分节页码</p>
        </div>
        <button className="copy-url-btn" onClick={copyUrl} title="复制网址">
          {copySuccess ? (
            <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#22c55e" strokeWidth="2"><polyline points="20 6 9 17 4 12"/></svg>
          ) : (
            <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2"><rect x="9" y="9" width="13" height="13" rx="2" ry="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>
          )}
        </button>
      </header>

      <main className="main-content">
        <div className="tool-panel">
          <div className={`upload-zone ${isDragging ? 'dragging' : ''}`} onDragOver={handleDragOver} onDragLeave={handleDragLeave} onDrop={handleDrop} onClick={() => fileInputRef.current?.click()}>
            <input type="file" ref={fileInputRef} accept=".docx,.doc,.md,.txt" multiple style={{ display: 'none' }} onChange={e => handleFileUpload(e.target.files)} />
            <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="12" y1="18" x2="12" y2="12"/><line x1="9" y1="15" x2="15" y2="15"/></svg>
            <p className="upload-text">点击或拖拽上传文档</p>
            <p className="upload-hint">支持 .docx .doc .md .txt</p>
          </div>

          {files.length > 0 && (
            <div className="file-list">
              <div className="file-list-header"><span>已上传 {files.length} 个文件</span><button className="clear-btn" onClick={() => setFiles([])}>清空</button></div>
              {files.map(f => (
                <div key={f.id} className="file-item">
                  <div className="file-info">
                    <span className="file-name">{f.name}</span>
                    <span className="file-meta">
                      <span className={`file-type-badge ${f.fileType}`}>{f.fileType.toUpperCase()}</span>
                      {formatSize(f.size)} · ~{f.pageCount} 页
                    </span>
                  </div>
                  <button className="remove-btn" onClick={() => removeFile(f.id)}>×</button>
                </div>
              ))}
            </div>
          )}

          <div className="tool-tabs">
            <button className={`tab-btn ${activeTool === 'clean' ? 'active' : ''}`} onClick={() => setActiveTool('clean')}>文档清洗</button>
            <button className={`tab-btn ${activeTool === 'page' ? 'active' : ''}`} onClick={() => setActiveTool('page')}>分节页码</button>
          </div>

          {activeTool === 'clean' && (
            <div className="settings-section">
              <h3>文档清洗</h3>
              <div className="section-card">
                <h4>样式主题</h4>
                <div className="theme-selector">
                  <button className={`theme-btn ${selectedTheme === 'blue' ? 'active' : ''}`} onClick={() => setSelectedTheme('blue')}>
                    <span className="theme-preview theme-blue"></span>
                    <span>商务经典蓝</span>
                  </button>
                  <button className={`theme-btn ${selectedTheme === 'black' ? 'active' : ''}`} onClick={() => setSelectedTheme('black')}>
                    <span className="theme-preview theme-black"></span>
                    <span>科技极简黑</span>
                  </button>
                </div>
              </div>
              <div className="section-card">
                <h4>清洗选项</h4>
                <label className="checkbox-label">
                  <input type="checkbox" checked={cleanOptions.removeSymbols} onChange={e => setCleanOptions(p => ({ ...p, removeSymbols: e.target.checked }))} />
                  <span>去除符号</span>
                </label>
                {cleanOptions.removeSymbols && (
                  <input type="text" className="symbol-input" value={cleanOptions.customSymbols} onChange={e => setCleanOptions(p => ({ ...p, customSymbols: e.target.value }))} placeholder="输入要删除的符号" />
                )}
                <label className="checkbox-label">
                  <input type="checkbox" checked={cleanOptions.removeEmptyLines} onChange={e => setCleanOptions(p => ({ ...p, removeEmptyLines: e.target.checked }))} />
                  <span>去除空行</span>
                </label>
                <label className="checkbox-label">
                  <input type="checkbox" checked={cleanOptions.removeBlankPages} onChange={e => setCleanOptions(p => ({ ...p, removeBlankPages: e.target.checked }))} />
                  <span>去除空白页</span>
                </label>
                <label className="checkbox-label">
                  <input type="checkbox" checked={cleanOptions.colorFirstPage} onChange={e => setCleanOptions(p => ({ ...p, colorFirstPage: e.target.checked }))} />
                  <span>首页/文档顶部字体变色</span>
                </label>
                <label className="checkbox-label">
                  <input type="checkbox" checked={cleanOptions.colorTitle} onChange={e => setCleanOptions(p => ({ ...p, colorTitle: e.target.checked }))} />
                  <span>标题增强检测（含副标题）</span>
                </label>
              </div>
              <button className="action-btn primary" disabled={isProcessing || files.length === 0} onClick={handleCleanDocuments}>
                {isProcessing ? '处理中...' : '导出清洗文档'}
              </button>
            </div>
          )}

          {activeTool === 'page' && (
            <div className="settings-section">
              <h3>分节页码</h3>
              {sections.map(section => (
                <div key={section.id} className="section-card">
                  <div className="section-header">
                    <label className="checkbox-label">
                      <input type="checkbox" checked={section.enabled} onChange={e => updateSection(section.id, { enabled: e.target.checked })} />
                      <span>{section.name}</span>
                    </label>
                    <button className="delete-btn" onClick={() => deleteSection(section.id)}>删除</button>
                  </div>
                  {section.enabled && (
                    <div className="section-options">
                      <div className="option-row">
                        <label>格式</label>
                        <select value={section.format} onChange={e => updateSection(section.id, { format: e.target.value as any })}>
                          <option value="1">1 2 3</option>
                          <option value="i">i ii iii</option>
                          <option value="I">I II III</option>
                          <option value="A">A B C</option>
                          <option value="a">a b c</option>
                          <option value="circled">①②③</option>
                        </select>
                      </div>

                      {/* 奇偶页不同选项 */}
                      <div className="advanced-options">
                        <label className="checkbox-label">
                          <input type="checkbox" checked={section.differentOddEven} onChange={e => updateSection(section.id, { differentOddEven: e.target.checked })} />
                          <span>奇偶页不同</span>
                        </label>

                        {section.differentOddEven && (
                          <div className="odd-even-settings">
                            <div className="option-row">
                              <label>奇数页位置</label>
                              <select value={section.oddPosition} onChange={e => updateSection(section.id, { oddPosition: e.target.value as any })}>
                                <option value="bottom-center">页脚居中</option>
                                <option value="bottom-left">页脚居左</option>
                                <option value="bottom-right">页脚居右</option>
                                <option value="top-center">页眉居中</option>
                                <option value="top-left">页眉居左</option>
                                <option value="top-right">页眉居右</option>
                              </select>
                            </div>
                            <div className="option-row">
                              <label>偶数页位置</label>
                              <select value={section.evenPosition} onChange={e => updateSection(section.id, { evenPosition: e.target.value as any })}>
                                <option value="bottom-center">页脚居中</option>
                                <option value="bottom-left">页脚居左</option>
                                <option value="bottom-right">页脚居右</option>
                                <option value="top-center">页眉居中</option>
                                <option value="top-left">页眉居左</option>
                                <option value="top-right">页眉居右</option>
                              </select>
                            </div>
                          </div>
                        )}
                      </div>

                      {!section.differentOddEven && (
                        <div className="option-row">
                          <label>位置</label>
                          <select value={section.position} onChange={e => updateSection(section.id, { position: e.target.value as any })}>
                            <option value="bottom-center">页脚居中</option>
                            <option value="bottom-left">页脚居左</option>
                            <option value="bottom-right">页脚居右</option>
                            <option value="top-center">页眉居中</option>
                            <option value="top-left">页眉居左</option>
                            <option value="top-right">页眉居右</option>
                          </select>
                        </div>
                      )}

                      <div className="option-row">
                        <label>前缀</label>
                        <input type="text" value={section.prefix} onChange={e => updateSection(section.id, { prefix: e.target.value })} placeholder="如：第" />
                      </div>
                      <div className="option-row">
                        <label>后缀</label>
                        <input type="text" value={section.suffix} onChange={e => updateSection(section.id, { suffix: e.target.value })} placeholder="如：页" />
                      </div>

                      {/* 首页/尾页选项 */}
                      <div className="skip-options">
                        <label className="checkbox-label">
                          <input type="checkbox" checked={section.skipFirstPage} onChange={e => updateSection(section.id, { skipFirstPage: e.target.checked })} />
                          <span>首页不插入页码</span>
                        </label>
                        <label className="checkbox-label">
                          <input type="checkbox" checked={section.skipLastPage} onChange={e => updateSection(section.id, { skipLastPage: e.target.checked })} />
                          <span>尾页不插入页码</span>
                        </label>
                      </div>

                      <label className="checkbox-label">
                        <input type="checkbox" checked={section.showTotal} onChange={e => updateSection(section.id, { showTotal: e.target.checked })} />
                        <span>显示总页数</span>
                      </label>
                    </div>
                  )}
                </div>
              ))}
              <button className="action-btn" onClick={addSection}>+ 添加分节</button>
              <button className="action-btn primary" disabled={isProcessing || files.length === 0} onClick={handleInsertPageNumbers}>
                {isProcessing ? '处理中...' : '应用分节页码'}
              </button>
            </div>
          )}
        </div>
      </main>
    </div>
  )
}

export default App
