// @ts-nocheck
import { useState, useCallback, useMemo, useEffect, useRef } from 'react'
import * as XLSX from 'xlsx'
import { Document, Packer, Paragraph, TextRun, HeadingLevel } from 'docx'
import localforage from 'localforage'
import './App.css'
import { extractText, analyzeContent, extractContract, parseMeeting, answerFromArchives } from './extract'
import { ArchiveFile, ArchiveDirectory, NumberingRule, TransferListConfig, CoverTemplate, IntegrityCheckResult, MissingItem, AIAnalysis, SearchResult, ClassificationRule, DynamicCoverTemplate, DraftConfig, FileRelation } from './types'
import {
  initEmbeddingModel,
  getModelStatus,
  generateFileEmbedding,
  semanticSearch,
  generateSmartSummary,
  getEmbeddingsStats,
  getGeminiUsageStats,
  setGeminiApiKey,
  hasGeminiApiKey,
  clearAllEmbeddings,
  setProgressCallback,
  type SemanticSearchResult,
  type ProgressCallback
} from './ai/localAI'

// 生成唯一ID
const generateId = () => Math.random().toString(36).substr(2, 9) + Date.now().toString(36)

// 初始化本地存储
localforage.config({
  name: 'archive-assistant',
  storeName: 'projects'
})

// 获取文件类型
const getFileType = (fileName: string): 'pdf' | 'word' | 'excel' | 'image' | 'other' => {
  const ext = fileName.toLowerCase().split('.').pop() || ''
  if (['pdf'].includes(ext)) return 'pdf'
  if (['doc', 'docx'].includes(ext)) return 'word'
  if (['xls', 'xlsx'].includes(ext)) return 'excel'
  if (['jpg', 'jpeg', 'png', 'gif', 'bmp'].includes(ext)) return 'image'
  return 'other'
}

// 默认编号规则
const defaultNumberingRule: NumberingRule = {
  id: 'default',
  name: '标准案卷号规则',
  prefix: 'DA',
  yearFormat: 'YYYY',
  separator: '-',
  categoryCode: '01',
  startNumber: 1,
  numberPadding: 4
}

// 默认移交清单配置
const defaultTransferConfig: TransferListConfig = {
  title: '档案移交清单',
  projectName: '',
  projectCode: '',
  archiveUnit: '',
  receiveUnit: '',
  includeMetadata: true,
  includePageCount: true,
  transferDate: new Date().toISOString().split('T')[0]
}

// 默认封面模板
const defaultCoverTemplate: CoverTemplate = {
  id: 'default',
  name: '标准案卷封面',
  archiveNumber: '',
  projectName: '',
  archiveDate: '',
  pageCount: 0,
  secretLevel: '普通',
  storagePeriod: '永久'
}

// 动态封面模板列表
const dynamicCoverTemplates: DynamicCoverTemplate[] = [
  {
    id: 'template-1',
    name: '工程基建项目封面',
    fields: [
      { key: 'projectName', label: '项目名称', required: true, type: 'text' },
      { key: 'projectCode', label: '项目编号', required: true, type: 'text' },
      { key: 'constructionUnit', label: '建设单位', required: true, type: 'text' },
      { key: 'designUnit', label: '设计单位', required: false, type: 'text' },
      { key: 'constructionUnit', label: '施工单位', required: false, type: 'text' },
      { key: 'startDate', label: '开工日期', required: false, type: 'date' },
      { key: 'endDate', label: '竣工日期', required: false, type: 'date' },
      { key: 'archiveDate', label: '归档日期', required: true, type: 'date' },
      { key: 'secretLevel', label: '密级', required: true, type: 'select', options: ['普通', '秘密', '机密', '绝密'] },
      { key: 'storagePeriod', label: '保管期限', required: true, type: 'select', options: ['永久', '长期(30年)', '短期(10年)'] }
    ]
  },
  {
    id: 'template-2',
    name: '行政办公文件封面',
    fields: [
      { key: 'docTitle', label: '文件标题', required: true, type: 'text' },
      { key: 'docNumber', label: '文号', required: true, type: 'text' },
      { key: 'department', label: '主办部门', required: true, type: 'text' },
      { key: 'issueDate', label: '发文日期', required: true, type: 'date' },
      { key: 'archiveDate', label: '归档日期', required: true, type: 'date' },
      { key: 'secretLevel', label: '密级', required: true, type: 'select', options: ['普通', '秘密', '机密', '绝密'] },
      { key: 'storagePeriod', label: '保管期限', required: true, type: 'select', options: ['永久', '长期(30年)', '短期(10年)'] }
    ]
  },
  {
    id: 'template-3',
    name: '合同协议封面',
    fields: [
      { key: 'contractName', label: '合同名称', required: true, type: 'text' },
      { key: 'contractNumber', label: '合同编号', required: true, type: 'text' },
      { key: 'partyA', label: '甲方', required: true, type: 'text' },
      { key: 'partyB', label: '乙方', required: true, type: 'text' },
      { key: 'signDate', label: '签订日期', required: true, type: 'date' },
      { key: 'amount', label: '合同金额', required: false, type: 'text' },
      { key: 'archiveDate', label: '归档日期', required: true, type: 'date' },
      { key: 'storagePeriod', label: '保管期限', required: true, type: 'select', options: ['永久', '长期(30年)', '短期(10年)'] }
    ]
  }
]

// 预定义归档目录模板
const defaultDirectories: ArchiveDirectory[] = [
  { id: '1', name: '项目立项文件', path: '/立项文件', parentId: null, children: [], files: [], order: 1, required: true, description: '项目可行性研究报告、批复等', icon: 'folder', color: '#667eea' },
  { id: '2', name: '设计文件', path: '/设计文件', parentId: null, children: [], files: [], order: 2, required: true, description: '设计方案、施工图等', icon: 'folder', color: '#06b6d4' },
  { id: '3', name: '施工文件', path: '/施工文件', parentId: null, children: [], files: [], order: 3, required: true, description: '施工日志、监理记录等', icon: 'folder', color: '#22c55e' },
  { id: '4', name: '竣工文件', path: '/竣工文件', parentId: null, children: [], files: [], order: 4, required: true, description: '竣工验收报告、结算书等', icon: 'folder', color: '#f59e0b' },
  { id: '5', name: '财务文件', path: '/财务文件', parentId: null, children: [], files: [], order: 5, required: false, description: '财务报表、审计报告等', icon: 'folder', color: '#ec4899' },
  { id: '6', name: '照片声像', path: '/照片声像', parentId: null, children: [], files: [], order: 6, required: false, description: '工程照片、录像等', icon: 'folder', color: '#8b5cf6' }
]

// 智能分类规则
const defaultClassificationRules: ClassificationRule[] = [
  { id: '1', name: '立项文件', keywords: ['立项', '可研', '批复', '申请', '核准', '报告', '方案'], category: '/立项文件', priority: 1 },
  { id: '2', name: '设计文件', keywords: ['设计', '图纸', '概算', '方案', '变更'], category: '/设计文件', priority: 2 },
  { id: '3', name: '施工文件', keywords: ['施工', '监理', '日志', '进度', '质量', '安全'], category: '/施工文件', priority: 3 },
  { id: '4', name: '竣工文件', keywords: ['竣工', '验收', '结算', '决算', '备案', '移交'], category: '/竣工文件', priority: 4 },
  { id: '5', name: '财务文件', keywords: ['财务', '会计', '票据', '审计', '成本', '投资'], category: '/财务文件', priority: 5 },
  { id: '6', name: '照片声像', keywords: ['照片', '录像', '影像', '图片', '视频'], category: '/照片声像', priority: 6 }
]

// AI处理阶段标签
const processingStages = ['uploading', 'ocr', 'nlp', 'validation', 'filling', 'completed'] as const
const stageLabels = {
  uploading: '上传文件',
  ocr: 'OCR识别',
  nlp: 'NLP分析',
  validation: '规则校验',
  filling: '智能填充',
  completed: '完成'
}

// 真实处理：读取文件正文（docx/xlsx/pdf文字层/扫描件与图片OCR/txt等），
// 再从正文提取题名/文号/日期/单位并按规则分类。提取不到的字段留空，不编造。
const analyzeArchiveFile = async (file: ArchiveFile, raw: File): Promise<{
  analysis: AIAnalysis; text: string; note: string; pages?: number
}> => {
  const { text, note, pages } = await extractText(raw)
  const a = analyzeContent(file.name, text, defaultClassificationRules)
  return {
    text,
    note,
    pages,
    analysis: {
      ocrText: text.slice(0, 5000),
      extractedFields: {
        title: a.title,
        docNumber: a.docNumber,
        date: a.date,
        department: a.department,
        author: a.author,
      },
      confidence: a.confidence,
      suggestedCategory: a.category,
      keywords: a.keywords,
      summary: a.summary,
    },
  }
}

// 全文搜索函数
const searchFiles = (files: ArchiveFile[], query: string): SearchResult[] => {
  if (!query.trim()) return []

  const results: SearchResult[] = []
  const lowerQuery = query.toLowerCase()

  files.forEach(file => {
    // 搜索文件名
    if (file.name.toLowerCase().includes(lowerQuery)) {
      results.push({
        fileId: file.id,
        fileName: file.name,
        matchedField: '文件名',
        matchedContent: file.name,
        highlight: file.name,
        score: 100
      })
    }

    // 搜索元数据
    const metadataFields = ['title', 'docNumber', 'date', 'department', 'author', 'category']
    metadataFields.forEach(field => {
      const value = file.metadata[field as keyof typeof file.metadata]
      if (value && value.toString().toLowerCase().includes(lowerQuery)) {
        results.push({
          fileId: file.id,
          fileName: file.name,
          matchedField: field,
          matchedContent: value.toString(),
          highlight: value.toString(),
          score: 80
        })
      }
    })

    // 搜索AI分析结果
    if (file.aiAnalysis) {
      if (file.aiAnalysis.extractedFields.title.toLowerCase().includes(lowerQuery)) {
        results.push({
          fileId: file.id,
          fileName: file.name,
          matchedField: 'AI题名',
          matchedContent: file.aiAnalysis.extractedFields.title,
          highlight: file.aiAnalysis.extractedFields.title,
          score: 90
        })
      }
      if (file.aiAnalysis.summary.toLowerCase().includes(lowerQuery)) {
        results.push({
          fileId: file.id,
          fileName: file.name,
          matchedField: 'AI摘要',
          matchedContent: file.aiAnalysis.summary.slice(0, 100),
          highlight: file.aiAnalysis.summary.slice(0, 100),
          score: 70
        })
      }
      if (file.aiAnalysis.keywords.some(kw => kw.toLowerCase().includes(lowerQuery))) {
        results.push({
          fileId: file.id,
          fileName: file.name,
          matchedField: '关键词',
          matchedContent: file.aiAnalysis.keywords.join(', '),
          highlight: file.aiAnalysis.keywords.join(', '),
          score: 85
        })
      }
    }

    // 搜索真实正文
    if (file.contentText && file.contentText.toLowerCase().includes(lowerQuery)) {
      const idx = file.contentText.toLowerCase().indexOf(lowerQuery)
      results.push({
        fileId: file.id,
        fileName: file.name,
        matchedField: '正文',
        matchedContent: file.contentText.slice(Math.max(0, idx - 30), idx + query.length + 50).replace(/\s+/g, ' '),
        highlight: query,
        score: 60
      })
    }
  })

  return results.sort((a, b) => b.score - a.score)
}

// 上传区域组件
function UploadZone({ onFilesSelected }: { onFilesSelected: (files: File[]) => void }) {
  const [isDragging, setIsDragging] = useState(false)

  const handleDragOver = useCallback((e: React.DragEvent) => {
    e.preventDefault()
    setIsDragging(true)
  }, [])

  const handleDragLeave = useCallback((e: React.DragEvent) => {
    e.preventDefault()
    setIsDragging(false)
  }, [])

  const handleDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault()
    setIsDragging(false)
    const files = Array.from(e.dataTransfer.files)
    if (files.length > 0) {
      onFilesSelected(files)
    }
  }, [onFilesSelected])

  const triggerFileInput = useCallback(() => {
    const input = document.createElement('input')
    input.type = 'file'
    input.multiple = true
    input.onchange = (e) => {
      const files = (e.target as HTMLInputElement).files
      if (files && files.length > 0) {
        onFilesSelected(Array.from(files))
      }
    }
    input.click()
  }, [onFilesSelected])

  const triggerFolderInput = useCallback(() => {
    const input = document.createElement('input')
    input.type = 'file'
    input.multiple = true
    input.webkitdirectory = true
    input.onchange = (e) => {
      const files = (e.target as HTMLInputElement).files
      if (files && files.length > 0) {
        onFilesSelected(Array.from(files))
      }
    }
    input.click()
  }, [onFilesSelected])

  return (
    <div
      className={`upload-zone ${isDragging ? 'dragging' : ''}`}
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
      onClick={triggerFileInput}
    >
      <div className="upload-icon">
        <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
          <polyline points="17 8 12 3 7 8" />
          <line x1="12" y1="3" x2="12" y2="15" />
        </svg>
      </div>
      <p className="upload-text">点击选择档案文件或文件夹</p>
      <p className="upload-hint">支持从手机存储、电脑文件夹选择</p>
      <div className="upload-btn">
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
          <polyline points="17 8 12 3 7 8" />
          <line x1="12" y1="3" x2="12" y2="15" />
        </svg>
        选择文件
      </div>
      <p className="upload-sub-hint">或拖拽文件/文件夹到此处</p>
    </div>
  )
}

// 文件卡片组件
function FileCard({ file, onRemove, onUpdate, relatedFiles }: {
  file: ArchiveFile
  onRemove: (id: string) => void
  onUpdate: (id: string, updates: Partial<ArchiveFile>) => void
  relatedFiles?: ArchiveFile[]
}) {
  const formatSize = (bytes: number) => {
    if (bytes < 1024) return bytes + ' B'
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB'
    return (bytes / (1024 * 1024)).toFixed(1) + ' MB'
  }

  const getTypeIcon = () => {
    switch (file.type) {
      case 'pdf':
        return <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#e74c3c" strokeWidth="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" /><polyline points="14 2 14 8 20 8" /></svg>
      case 'word':
        return <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#2c5aa0" strokeWidth="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" /><polyline points="14 2 14 8 20 8" /></svg>
      case 'excel':
        return <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#217346" strokeWidth="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" /><polyline points="14 2 14 8 20 8" /></svg>
      case 'image':
        return <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#9b59b6" strokeWidth="2"><rect x="3" y="3" width="18" height="18" rx="2" ry="2" /><circle cx="8.5" cy="8.5" r="1.5" /><polyline points="21 15 16 10 5 21" /></svg>
      default:
        return <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#7f8c8d" strokeWidth="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" /><polyline points="14 2 14 8 20 8" /></svg>
    }
  }

  return (
    <div className={`file-card ${file.status} ${file.isProcessed ? 'ai-processed' : ''}`}>
      <div className="file-info">
        <div className="file-icon">{getTypeIcon()}</div>
        <div className="file-details">
          <div className="file-name">{file.name}</div>
          <div className="file-meta">
            <span>{formatSize(file.size)}</span>
            <span>|</span>
            <span>{file.path || '未分类'}</span>
            {file.archiveNumber && <span>|</span>}
            {file.archiveNumber && <span className="archive-number">{file.archiveNumber}</span>}
            {file.isProcessed && file.aiAnalysis && (
              <span className="ai-badge">{file.contentText ? '已提取正文' : '未提取到正文'} · 分类置信度 {Math.round(file.aiAnalysis.confidence * 100)}%</span>
            )}
          </div>
        </div>
      </div>

      {/* AI分析结果编辑区域 */}
      {file.isProcessed && file.aiAnalysis && (
        <div className="ai-edit-section">
          <div className="ai-field">
            <label>题名:</label>
            <input
              type="text"
              value={file.metadata.title || ''}
              onChange={(e) => onUpdate(file.id, {
                metadata: { ...file.metadata, title: e.target.value }
              })}
              placeholder="从正文提取的题名（可改）"
            />
          </div>
          <div className="ai-field">
            <label>文号:</label>
            <input
              type="text"
              value={file.metadata.docNumber || ''}
              onChange={(e) => onUpdate(file.id, {
                metadata: { ...file.metadata, docNumber: e.target.value }
              })}
              placeholder="从正文提取的文号（提取不到留空）"
            />
          </div>
          <div className="ai-field">
            <label>形成单位:</label>
            <input
              type="text"
              value={file.metadata.department || ''}
              onChange={(e) => onUpdate(file.id, {
                metadata: { ...file.metadata, department: e.target.value }
              })}
              placeholder="从正文提取的单位（提取不到留空）"
            />
          </div>
          <div className="ai-field">
            <label>摘要:</label>
            <textarea
              value={file.aiAnalysis.summary}
              onChange={(e) => onUpdate(file.id, {
                aiAnalysis: file.aiAnalysis ? { ...file.aiAnalysis, summary: e.target.value } : undefined
              })}
              placeholder="从正文摘录的摘要（可改）"
              rows={2}
            />
          </div>
          {file.aiAnalysis.keywords.length > 0 && (
            <div className="ai-keywords">
              <label>关键词:</label>
              <div className="keyword-tags">
                {file.aiAnalysis.keywords.map(kw => (
                  <span key={kw} className="keyword-tag">{kw}</span>
                ))}
              </div>
            </div>
          )}

          {/* 自动关联：同目录文件 */}
          {relatedFiles && relatedFiles.length > 0 && (
            <div className="auto-relation-section">
              <label>自动关联文件 ({relatedFiles.length}):</label>
              <div className="relation-files">
                {relatedFiles.slice(0, 5).map(rel => (
                  <span key={rel.id} className="relation-tag" title={rel.name}>
                    {rel.name.length > 20 ? rel.name.substring(0, 20) + '...' : rel.name}
                  </span>
                ))}
                {relatedFiles.length > 5 && <span className="relation-more">+{relatedFiles.length - 5} 更多</span>}
              </div>
            </div>
          )}
        </div>
      )}

      <div className="file-actions">
        <input
          type="text"
          placeholder="输入路径 (如: /立项文件)"
          value={file.path}
          onChange={(e) => onUpdate(file.id, { path: e.target.value })}
          className="path-input"
        />
        <button className="remove-btn" onClick={() => onRemove(file.id)}>
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <polyline points="3 6 5 6 21 6" />
            <path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2" />
          </svg>
        </button>
      </div>
      {file.warnings.length > 0 && (
        <div className="file-warnings">
          {file.warnings.map((warning, i) => (
            <span key={i} className="warning-badge">{warning}</span>
          ))}
        </div>
      )}
    </div>
  )
}

// 编号规则配置组件
function NumberingConfig({ rule, onChange }: {
  rule: NumberingRule
  onChange: (rule: NumberingRule) => void
}) {
  return (
    <div className="config-section">
      <h3>自动编号配置</h3>
      <div className="config-grid">
        <div className="config-item">
          <label>前缀</label>
          <input
            type="text"
            value={rule.prefix}
            onChange={(e) => onChange({ ...rule, prefix: e.target.value })}
            placeholder="如: DA"
          />
        </div>
        <div className="config-item">
          <label>年度格式</label>
          <select
            value={rule.yearFormat}
            onChange={(e) => onChange({ ...rule, yearFormat: e.target.value as 'YYYY' | 'YYYYMM' })}
          >
            <option value="YYYY">4位年份 (2024)</option>
            <option value="YYYYMM">6位年月 (202401)</option>
          </select>
        </div>
        <div className="config-item">
          <label>分隔符</label>
          <input
            type="text"
            value={rule.separator}
            onChange={(e) => onChange({ ...rule, separator: e.target.value })}
            placeholder="如: -"
          />
        </div>
        <div className="config-item">
          <label>类别代码</label>
          <input
            type="text"
            value={rule.categoryCode}
            onChange={(e) => onChange({ ...rule, categoryCode: e.target.value })}
            placeholder="如: 01"
          />
        </div>
        <div className="config-item">
          <label>起始序号</label>
          <input
            type="number"
            value={rule.startNumber}
            onChange={(e) => onChange({ ...rule, startNumber: parseInt(e.target.value) || 1 })}
          />
        </div>
        <div className="config-item">
          <label>序号位数</label>
          <input
            type="number"
            value={rule.numberPadding}
            onChange={(e) => onChange({ ...rule, numberPadding: parseInt(e.target.value) || 4 })}
            min={1}
            max={6}
          />
        </div>
      </div>
      <div className="preview">
        预览: {rule.prefix}{rule.separator}{new Date().getFullYear()}{rule.separator}{rule.categoryCode}{rule.separator}{String(rule.startNumber).padStart(rule.numberPadding, '0')}
      </div>
    </div>
  )
}

// 生成案卷号
function generateArchiveNumber(rule: NumberingRule, index: number): string {
  const year = rule.yearFormat === 'YYYY'
    ? new Date().getFullYear().toString()
    : `${new Date().getFullYear()}${String(new Date().getMonth() + 1).padStart(2, '0')}`
  const num = String(index).padStart(rule.numberPadding, '0')
  return `${rule.prefix}${rule.separator}${year}${rule.separator}${rule.categoryCode}${rule.separator}${num}`
}

// 移交清单配置组件
function TransferConfig({ config, onChange }: {
  config: TransferListConfig
  onChange: (config: TransferListConfig) => void
}) {
  return (
    <div className="config-section">
      <h3>移交清单配置</h3>
      <div className="config-grid">
        <div className="config-item full">
          <label>项目名称</label>
          <input
            type="text"
            value={config.projectName}
            onChange={(e) => onChange({ ...config, projectName: e.target.value })}
            placeholder="请输入项目名称"
          />
        </div>
        <div className="config-item">
          <label>项目编号</label>
          <input
            type="text"
            value={config.projectCode}
            onChange={(e) => onChange({ ...config, projectCode: e.target.value })}
            placeholder="请输入项目编号"
          />
        </div>
        <div className="config-item">
          <label>移交日期</label>
          <input
            type="date"
            value={config.transferDate}
            onChange={(e) => onChange({ ...config, transferDate: e.target.value })}
          />
        </div>
        <div className="config-item">
          <label>归档单位</label>
          <input
            type="text"
            value={config.archiveUnit}
            onChange={(e) => onChange({ ...config, archiveUnit: e.target.value })}
            placeholder="归档单位名称"
          />
        </div>
        <div className="config-item">
          <label>接收单位</label>
          <input
            type="text"
            value={config.receiveUnit}
            onChange={(e) => onChange({ ...config, receiveUnit: e.target.value })}
            placeholder="接收单位名称"
          />
        </div>
      </div>
    </div>
  )
}

// 封面配置组件
function CoverConfig({ cover, onChange }: {
  cover: CoverTemplate
  onChange: (cover: CoverTemplate) => void
}) {
  return (
    <div className="config-section">
      <h3>案卷封面配置</h3>
      <div className="config-grid">
        <div className="config-item full">
          <label>案卷题名</label>
          <input
            type="text"
            value={cover.name}
            onChange={(e) => onChange({ ...cover, name: e.target.value })}
            placeholder="请输入案卷题名"
          />
        </div>
        <div className="config-item">
          <label>案卷号</label>
          <input
            type="text"
            value={cover.archiveNumber}
            onChange={(e) => onChange({ ...cover, archiveNumber: e.target.value })}
            placeholder="自动生成或手动输入"
          />
        </div>
        <div className="config-item">
          <label>归档日期</label>
          <input
            type="date"
            value={cover.archiveDate}
            onChange={(e) => onChange({ ...cover, archiveDate: e.target.value })}
          />
        </div>
        <div className="config-item">
          <label>密级</label>
          <select
            value={cover.secretLevel}
            onChange={(e) => onChange({ ...cover, secretLevel: e.target.value })}
          >
            <option value="普通">普通</option>
            <option value="机密">机密</option>
            <option value="绝密">绝密</option>
          </select>
        </div>
        <div className="config-item">
          <label>保管期限</label>
          <select
            value={cover.storagePeriod}
            onChange={(e) => onChange({ ...cover, storagePeriod: e.target.value })}
          >
            <option value="永久">永久</option>
            <option value="长期">长期(30年)</option>
            <option value="短期">短期(10年)</option>
          </select>
        </div>
      </div>
    </div>
  )
}

// 主应用组件
function App() {
  const [files, setFiles] = useState<ArchiveFile[]>([])
  const [directories, setDirectories] = useState<ArchiveDirectory[]>(defaultDirectories)
  const [numberingRule, setNumberingRule] = useState<NumberingRule>(defaultNumberingRule)
  const [transferConfig, setTransferConfig] = useState<TransferListConfig>(defaultTransferConfig)
  const [coverTemplate, setCoverTemplate] = useState<CoverTemplate>(defaultCoverTemplate)
  const [activeTab, setActiveTab] = useState<'files' | 'directories' | 'config' | 'export' | 'ai'>('files')
  const [integrityResult, setIntegrityResult] = useState<IntegrityCheckResult | null>(null)
  const [missingItems, setMissingItems] = useState<MissingItem[]>([])
  const [isProcessing, setIsProcessing] = useState(false)
  const [processingProgress, setProcessingProgress] = useState(0)
  const [processingStage, setProcessingStage] = useState<string>('')
  const [searchQuery, setSearchQuery] = useState('')
  const [searchResults, setSearchResults] = useState<SearchResult[]>([])
  const [selectedAIDetails, setSelectedAIDetails] = useState<ArchiveFile | null>(null)
  const [selectedCoverTemplate, setSelectedCoverTemplate] = useState<DynamicCoverTemplate | null>(null)
  const [draftConfig, setDraftConfig] = useState<DraftConfig>({
    projectName: '',
    projectCode: '',
    startDate: '',
    endDate: '',
    mainContent: '',
    conclusion: ''
  })
  const [fileRelations, setFileRelations] = useState<FileRelation[]>([])
  const [showDraftModal, setShowDraftModal] = useState(false)
  const [sensitiveScanResults, setSensitiveScanResults] = useState<{fileId: string, fileName: string, type: string, content: string}[]>([])
  const [fourCharResults, setFourCharResults] = useState<{type: string, passed: boolean, details: string}[]>([])
  const [knowledgeGraphData, setKnowledgeGraphData] = useState<{nodes: {id: string, label: string, count: number}[], edges: {source: string, target: string}[]}>({nodes: [], edges: []})
  const [qualityReport, setQualityReport] = useState<{score: number, metrics: {name: string, value: string, percent: number}[], suggestions: string[]} | null>(null)
  const [isAIProcessing, setIsAIProcessing] = useState(false)

  // 新增功能状态
  const [contractInfo, setContractInfo] = useState<{partyA: string, partyB: string, amount: string, date: string, content: string} | null>(null)
  const [meetingNotes, setMeetingNotes] = useState<{attendees: string[], date: string, decisions: string[], actions: {person: string, task: string, deadline: string}[]} | null>(null)
  const [workReport, setWorkReport] = useState<{title: string, period: string, summary: string, highlights: string[]} | null>(null)
  const [anomalyData, setAnomalyData] = useState<{field: string, value: string, expected: string, severity: string}[]>([])
  const [summaryNote, setSummaryNote] = useState<string>('')

  // 语义搜索新状态
  const [modelStatus, setModelStatus] = useState<{loading: boolean; error: string | null; ready: boolean}>({ loading: false, error: null, ready: false })
  const [semanticResults, setSemanticResults] = useState<SemanticSearchResult[]>([])
  const [isSemanticSearching, setIsSemanticSearching] = useState(false)
  const [embeddingsReady, setEmbeddingsReady] = useState(false)
  const [geminiApiKey, setGeminiApiKeyLocal] = useState<string>('')
  const [showApiKeyInput, setShowApiKeyInput] = useState(false)
  const [modelDownloadProgress, setModelDownloadProgress] = useState<{status: string; progress: number}>({ status: '', progress: 0 })

  // 一键修复状态
  const [showFixTooltip, setShowFixTooltip] = useState(false)
  const [qaMessages, setQaMessages] = useState<{role: 'bot' | 'user', text: string}[]>([
    { role: 'bot', text: '您好！我会在已上传文件的正文里帮您找内容，找不到会直说。' },
  ])
  const [qaInput, setQaInput] = useState('')
  const askQuestion = useCallback(() => {
    const msg = qaInput.trim()
    if (!msg) return
    setQaInput('')
    setQaMessages(prev => [...prev,
      { role: 'user', text: msg },
      { role: 'bot', text: answerFromArchives(files, msg) },
    ])
  }, [qaInput, files])

  // 本地持久化：档案列表/目录/配置存 IndexedDB，刷新不丢（原文件本体不存）
  const [hydrated, setHydrated] = useState(false)
  useEffect(() => {
    localforage.getItem<any>('archive-state-v1').then(saved => {
      if (saved) {
        if (Array.isArray(saved.files)) {
          setFiles(saved.files.map((f: any) => ({ ...f, uploadTime: new Date(f.uploadTime) })))
        }
        if (Array.isArray(saved.directories)) setDirectories(saved.directories)
        if (saved.numberingRule) setNumberingRule(saved.numberingRule)
        if (saved.transferConfig) setTransferConfig(saved.transferConfig)
        if (saved.coverTemplate) setCoverTemplate(saved.coverTemplate)
      }
    }).catch(() => {}).finally(() => setHydrated(true))
  }, [])
  useEffect(() => {
    if (!hydrated) return
    const timer = setTimeout(() => {
      localforage.setItem('archive-state-v1', {
        files: files.map(f => ({ ...f, contentText: f.contentText?.slice(0, 50000), ocrContent: undefined })),
        directories, numberingRule, transferConfig, coverTemplate,
      }).catch(() => {})
    }, 500)
    return () => clearTimeout(timer)
  }, [hydrated, files, directories, numberingRule, transferConfig, coverTemplate])

  // 一键修复功能
  const handleQuickFix = useCallback(() => {
    if (confirm('确定要执行一键修复吗？这将重新加载页面并恢复默认状态。')) {
      localStorage.clear()
      localforage.clear().finally(() => window.location.reload())
    }
  }, [])

  // 提取合同关键信息（从正文正则提取，找不到留空）
  const extractContractInfo = useCallback(() => {
    const contractFiles = files.filter(f =>
      f.name.includes('合同') || (f.contentText || '').includes('甲方'))
    if (contractFiles.length === 0) { setContractInfo(null); return }
    const file = contractFiles.find(f => f.contentText) || contractFiles[0]
    if (!file.contentText) { setContractInfo(null); return }
    const c = extractContract(file.contentText)
    setContractInfo({
      partyA: c.partyA || '未从正文提取到',
      partyB: c.partyB || '未从正文提取到',
      amount: c.amount || '未从正文提取到',
      date: c.date || '未从正文提取到',
      content: c.content || '正文太短，未生成摘要',
    })
  }, [files])

  // 整理会议纪要（从正文解析参会/决议/待办，找不到留空）
  const organizeMeetingNotes = useCallback(() => {
    const meetingFiles = files.filter(f =>
      f.name.includes('会议') || (f.contentText || '').includes('会议纪要'))
    const file = meetingFiles.find(f => f.contentText)
    if (!file) { setMeetingNotes(null); return }
    setMeetingNotes(parseMeeting(file.contentText!))
  }, [files])

  // 生成工作报告（只汇总真实计数，不编效率/准确率）
  const generateWorkReport = useCallback(() => {
    const withText = files.filter(f => f.contentText).length
    const categorized = files.filter(f => f.path && f.path !== '/未分类').length
    const numbered = files.filter(f => f.archiveNumber).length
    const byCat = new Map<string, number>()
    files.forEach(f => byCat.set(f.path || '/未分类', (byCat.get(f.path || '/未分类') || 0) + 1))
    setWorkReport({
      title: '档案整理工作报告',
      period: new Date().toLocaleDateString('zh-CN'),
      summary: `当前共 ${files.length} 个文件，其中 ${withText} 个已提取正文，${categorized} 个已分类，${numbered} 个已编号，${files.length - categorized} 个待分类。`,
      highlights: [...byCat.entries()].map(([cat, n]) => `${cat}：${n} 个文件`),
    })
  }, [files])

  // 识别异常数据（真实检查：重复/空文件/无正文/缺字段/日期异常）
  const detectAnomalies = useCallback(() => {
    const anomalies: {field: string, value: string, expected: string, severity: string}[] = []
    const seen = new Map<string, number>()
    files.forEach(file => {
      const key = `${file.name}|${file.size}`
      seen.set(key, (seen.get(key) || 0) + 1)
      if (file.size === 0) anomalies.push({ field: file.name, value: '空文件（0 字节）', expected: '有内容', severity: '高' })
      if (!file.contentText) anomalies.push({ field: file.name, value: file.extractNote || '未提取到正文', expected: '可提取正文', severity: '中' })
      if (!file.path || file.path === '/未分类') anomalies.push({ field: file.name, value: '未分类', expected: '已分配目录', severity: '中' })
      if (!file.metadata.docNumber) anomalies.push({ field: file.name, value: '缺少文号', expected: '正文中有文号或人工补录', severity: '低' })
      if (!file.metadata.date) anomalies.push({ field: file.name, value: '缺少日期', expected: '正文中有日期或人工补录', severity: '低' })
      if (file.metadata.date && file.metadata.date > new Date().toISOString().split('T')[0]) {
        anomalies.push({ field: file.name, value: `日期 ${file.metadata.date} 在未来`, expected: '不晚于今天', severity: '中' })
      }
    })
    seen.forEach((n, key) => {
      if (n > 1) anomalies.push({ field: key.split('|')[0], value: `同名同大小出现 ${n} 次`, expected: '不重复', severity: '中' })
    })
    setAnomalyData(anomalies)
  }, [files])

  // 生成汇总说明（按真实分类分布生成）
  const generateSummaryNote = useCallback(() => {
    const total = files.length
    const withText = files.filter(f => f.contentText).length
    const complete = files.filter(f => f.archiveNumber && f.path && f.path !== '/未分类').length
    const byCat = new Map<string, number>()
    files.forEach(f => byCat.set(f.path || '/未分类', (byCat.get(f.path || '/未分类') || 0) + 1))
    const dist = [...byCat.entries()].map(([cat, n]) => `${cat}：${n} 个`).join('\n')
    setSummaryNote(`档案汇总说明\n\n一、总体情况\n共 ${total} 个文件，${withText} 个已提取正文，${complete} 个已编号并分类，${total - withText} 个未提取到正文（原因见文件卡片提示）。\n\n二、文件分布\n${dist || '暂无文件'}\n\n三、待处理\n未分类 ${byCat.get('/未分类') || 0} 个；缺文号 ${files.filter(f => !f.metadata.docNumber).length} 个；缺日期 ${files.filter(f => !f.metadata.date).length} 个。\n\n四、说明\n题名/文号/日期/单位由程序从正文提取，分类按关键词规则匹配，均需人工核对后再移交。`)
  }, [files])

  // 四性检测（基于正文提取结果与敏感信息扫描，不再只看文件名）
  const performFourCharCheck = useCallback((checkType: string) => {
    const results: {type: string, passed: boolean, details: string}[] = []
    if (checkType === 'authenticity') {
      const withText = files.filter(f => f.contentText)
      results.push({
        type: '真实性检测',
        passed: files.length > 0 && withText.length === files.length,
        details: `${withText.length}/${files.length} 个文件已提取正文并著录来源字段（题名/文号/日期/单位以正文为准），${files.length - withText.length} 个未提取到正文，需人工核对来源`,
      })
    } else if (checkType === 'integrity') {
      const requiredCategories = ['/立项文件', '/设计文件', '/施工文件', '/竣工文件']
      const missing = requiredCategories.filter(cat => !files.some(f => f.path === cat))
      const uncategorized = files.filter(f => !f.path || f.path === '/未分类').length
      results.push({
        type: '完整性检测',
        passed: missing.length === 0 && uncategorized === 0,
        details: [
          missing.length === 0 ? '必备分类目录均有文件' : `缺少分类: ${missing.join(', ')}`,
          uncategorized > 0 ? `${uncategorized} 个文件未分类` : '全部文件已分类',
        ].join('；'),
      })
    } else if (checkType === 'usability') {
      const bad = files.filter(f => !f.contentText)
      results.push({
        type: '可用性检测',
        passed: bad.length === 0,
        details: bad.length === 0
          ? '全部文件正文可正常读取'
          : `${bad.length} 个文件正文不可读：${bad.slice(0, 5).map(f => `${f.name}（${f.extractNote || '未知原因'}）`).join('；')}`,
      })
    } else if (checkType === 'security') {
      const hits = performSensitiveScan(files, { personal: true, commercial: true, state: true, ip: true })
      results.push({
        type: '安全性检测',
        passed: hits.length === 0,
        details: hits.length === 0
          ? '正文与文件名中未检出身份证/手机号/涉密标识等敏感信息'
          : `检出 ${hits.length} 处敏感信息（详见敏感信息筛查），移交前需人工复核处理`,
      })
    }
    return results
  }, [files])

  // 初始化语义模型
  const handleInitSemanticModel = useCallback(async () => {
    setModelStatus(prev => ({ ...prev, loading: true }))

    // 注册进度回调
    setProgressCallback((progress) => {
      setModelDownloadProgress({
        status: progress.status,
        progress: progress.progress
      })
    })

    const success = await initEmbeddingModel()
    setModelDownloadProgress({ status: '', progress: 0 }) // 清除进度
    setModelStatus({
      loading: false,
      error: success ? null : '模型加载失败',
      ready: success
    })
    if (success) {
      setEmbeddingsReady(true)
      // 为现有文件生成embedding
      for (const file of files) {
        const content = [file.name, file.metadata.title || '', (file.contentText || '').slice(0, 3000)].join(' ')
        await generateFileEmbedding(file.id, file.name, content)
      }
    }
  }, [files])

  // 语义搜索
  const handleSemanticSearch = useCallback(async (query: string) => {
    if (!query.trim()) return
    setIsSemanticSearching(true)
    try {
      const results = await semanticSearch(query, 10)
      setSemanticResults(results)
    } catch (error) {
      console.error('语义搜索失败:', error)
    }
    setIsSemanticSearching(false)
  }, [])

  // 智能摘要生成
  const handleGenerateSmartSummary = useCallback(async (fileId: string) => {
    const file = files.find(f => f.id === fileId)
    if (!file) return

    const text = file.contentText || file.aiAnalysis?.summary || ''

    const summary = await generateSmartSummary(text, 200)
    if (summary) {
      handleUpdateFile(fileId, {
        aiAnalysis: file.aiAnalysis ? { ...file.aiAnalysis, summary } : undefined
      })
    }
  }, [files])

  // 处理Gemini API Key设置
  const handleSetGeminiApiKey = useCallback(() => {
    if (geminiApiKey.trim()) {
      setGeminiApiKey(geminiApiKey.trim())
      setShowApiKeyInput(false)
    }
  }, [geminiApiKey])

  // 生成知识图谱（节点=分类，边=两个分类的文件共享关键词）
  const generateKnowledgeGraph = useCallback(() => {
    const categoryGroups: {[key: string]: string[]} = {}
    const categoryKeywords: {[key: string]: Set<string>} = {}
    files.forEach(file => {
      const category = file.path || '/未分类'
      if (!categoryGroups[category]) { categoryGroups[category] = []; categoryKeywords[category] = new Set() }
      categoryGroups[category].push(file.id)
      ;(file.aiAnalysis?.keywords || []).forEach(kw => categoryKeywords[category].add(kw))
    })
    const nodes = Object.entries(categoryGroups).map(([cat, fileIds]) => ({
      id: cat, label: cat.replace('/', ''), count: fileIds.length,
    }))
    const edges: {source: string, target: string}[] = []
    const categories = Object.keys(categoryGroups)
    for (let i = 0; i < categories.length; i++) {
      for (let j = i + 1; j < categories.length; j++) {
        const shared = [...categoryKeywords[categories[i]]].filter(kw => categoryKeywords[categories[j]].has(kw))
        if (shared.length > 0) edges.push({ source: categories[i], target: categories[j] })
      }
    }
    setKnowledgeGraphData({ nodes, edges })
  }, [files])

  // 生成质量审查报告（指标均为真实完成率，不冒充准确率）
  const generateQualityReport = useCallback(() => {
    const total = Math.max(files.length, 1)
    const withText = files.filter(f => f.contentText).length
    const hasMeta = files.filter(f => f.metadata.title && f.metadata.date).length
    const hasCategory = files.filter(f => f.path && f.path !== '/未分类').length
    const score = files.length > 0
      ? Math.round(((withText / total) * 0.4 + (hasMeta / total) * 0.3 + (hasCategory / total) * 0.3) * 100) : 0
    const metrics = [
      { name: '正文提取完成率', value: `${withText}/${files.length}`, percent: (withText / total) * 100 },
      { name: '著录完整度（题名+日期）', value: `${hasMeta}/${files.length}`, percent: (hasMeta / total) * 100 },
      { name: '分类完成率', value: `${hasCategory}/${files.length}`, percent: (hasCategory / total) * 100 },
    ]
    const suggestions: string[] = []
    if (withText < files.length) suggestions.push(`${files.length - withText} 个文件未提取到正文，看文件卡片上的原因提示处理`)
    if (hasMeta < files.length) suggestions.push(`${files.length - hasMeta} 个文件缺题名或日期，需人工补录`)
    if (hasCategory < files.length) suggestions.push(`${files.length - hasCategory} 个文件未分类`)
    if (score >= 80) suggestions.push('完成度较高，移交前仍建议人工抽查著录字段')
    setQualityReport({ score, metrics, suggestions })
  }, [files])

  // 敏感信息检测模式
  const sensitivePatterns = {
    '身份证号': /\b\d{17}[\dXx]\b/g,
    '手机号': /\b1[3-9]\d{9}\b/g,
    '银行卡号': /\b\d{16,19}\b/g,
    '邮箱地址': /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g,
    '社保号': /\b\d{18}\b/g,
    '护照号': /\b[A-Z]{1,2}\d{6,9}\b/gi,
  }

  // 敏感信息扫描函数
  const performSensitiveScan = useCallback((files: ArchiveFile[], options: {personal: boolean, commercial: boolean, state: boolean, ip: boolean}) => {
    const results: {fileId: string, fileName: string, type: string, content: string}[] = []

    files.forEach(file => {
      // 检查文件名中的敏感词（无需AI分析）
      const nameLower = file.name.toLowerCase()

      // 个人隐私检测
      if (options.personal) {
        // 检查文件名中的个人隐私关键词
        if (nameLower.includes('身份证') || nameLower.includes('户口') || nameLower.includes('个人信息') || nameLower.includes('证件')) {
          results.push({ fileId: file.id, fileName: file.name, type: '个人隐私', content: '文件名可能包含个人信息' })
        }
        // 检查文件名中的手机号模式
        if (/\d{11}/.test(file.name)) {
          results.push({ fileId: file.id, fileName: file.name, type: '个人隐私-手机', content: '文件名中检测到疑似手机号码' })
        }
      }

      // 商业机密检测
      if (options.commercial) {
        if (nameLower.includes('合同') || nameLower.includes('报价') || nameLower.includes('商业') || nameLower.includes('报价单') || nameLower.includes('预算')) {
          results.push({ fileId: file.id, fileName: file.name, type: '商业机密', content: '文件名可能涉及商业信息' })
        }
      }

      // 国家秘密检测
      if (options.state) {
        if (nameLower.includes('机密') || nameLower.includes('秘密') || nameLower.includes('涉密') || nameLower.includes('绝密')) {
          results.push({ fileId: file.id, fileName: file.name, type: '国家机密', content: '文件名可能涉及国家秘密' })
        }
      }

      // 检查真实正文与著录字段
      {
        const searchableText = [
          file.name,
          file.metadata.title || '',
          file.contentText || '',
        ].join(' ')

        // 检查身份证号
        if (options.personal) {
          const idMatches = searchableText.match(sensitivePatterns['身份证号'])
          if (idMatches) {
            results.push({ fileId: file.id, fileName: file.name, type: '个人隐私-身份证', content: `检测到 ${idMatches.length} 个身份证号码` })
          }
          const phoneMatches = searchableText.match(sensitivePatterns['手机号'])
          if (phoneMatches) {
            results.push({ fileId: file.id, fileName: file.name, type: '个人隐私-手机', content: `检测到 ${phoneMatches.length} 个手机号码` })
          }
          const bankMatches = searchableText.match(sensitivePatterns['银行卡号'])
          if (bankMatches) {
            results.push({ fileId: file.id, fileName: file.name, type: '个人隐私-银行', content: `检测到 ${bankMatches.length} 个银行卡号` })
          }
        }

        // 检查商业敏感词
        if (options.commercial) {
          const commercialKeywords = ['机密', '保密', '内部', '不对外', '商业秘密', '核心技术', '专利', '报价', '成本']
          commercialKeywords.forEach(kw => {
            if (searchableText.includes(kw)) {
              results.push({ fileId: file.id, fileName: file.name, type: '商业机密', content: `检测到敏感词: "${kw}"` })
            }
          })
        }

        // 知识产权检测
        if (options.ip) {
          const ipKeywords = ['专利', '著作权', '商标', '知识产权', '实用新型']
          ipKeywords.forEach(kw => {
            if (searchableText.includes(kw)) {
              results.push({ fileId: file.id, fileName: file.name, type: '知识产权', content: `检测到关键词: "${kw}"` })
            }
          })
        }

        // 检查国家秘密标识
        if (options.state) {
          const stateKeywords = ['机密', '秘密', '绝密', '保密期限', '解密时间']
          stateKeywords.forEach(kw => {
            if (searchableText.includes(kw)) {
              results.push({ fileId: file.id, fileName: file.name, type: '国家秘密', content: `检测到涉密标识: "${kw}"` })
            }
          })
        }
      }
    })

    return results
  }, [])

  // 处理文件上传：逐个真实提取正文并著录，进度按已处理文件数算
  const handleFilesSelected = useCallback(async (selectedFiles: File[]) => {
    setIsProcessing(true)
    setProcessingStage('ocr')
    setProcessingProgress(0)
    const processed: ArchiveFile[] = []
    for (let i = 0; i < selectedFiles.length; i++) {
      const raw = selectedFiles[i]
      const base: ArchiveFile = {
        id: generateId(),
        name: raw.name,
        originalName: raw.name,
        size: raw.size,
        type: getFileType(raw.name),
        uploadTime: new Date(),
        path: '',
        sortOrder: files.length + i,
        metadata: {},
        tags: [],
        relatedFiles: [],
        status: 'uploaded',
        warnings: [],
        isProcessed: false,
      }
      const { analysis, text, note, pages } = await analyzeArchiveFile(base, raw)
      processed.push({
        ...base,
        isProcessed: true,
        aiAnalysis: analysis,
        contentText: text || undefined,
        extractNote: note || undefined,
        ocrContent: text || undefined,
        path: analysis.suggestedCategory,
        warnings: note ? [note] : [],
        metadata: {
          title: analysis.extractedFields.title,
          docNumber: analysis.extractedFields.docNumber,
          date: analysis.extractedFields.date,
          department: analysis.extractedFields.department,
          author: analysis.extractedFields.author,
          category: analysis.suggestedCategory,
          description: analysis.summary,
          pages,
        },
      })
      setProcessingProgress(Math.round(((i + 1) / selectedFiles.length) * 100))
    }
    setProcessingStage('completed')
    setFiles(prev => [...prev, ...processed])
    if (modelStatus.ready) {
      for (const file of processed) {
        const content = [file.name, file.metadata.title || '', (file.contentText || '').slice(0, 3000)].join(' ')
        await generateFileEmbedding(file.id, file.name, content)
      }
      setEmbeddingsReady(true)
    }
    setTimeout(() => { setIsProcessing(false); setProcessingStage('') }, 600)
  }, [files.length, modelStatus.ready])

  // 移除文件
  const handleRemoveFile = useCallback((id: string) => {
    setFiles(prev => prev.filter(f => f.id !== id))
  }, [])

  // 更新文件
  const handleUpdateFile = useCallback((id: string, updates: Partial<ArchiveFile>) => {
    setFiles(prev => prev.map(f => f.id === id ? { ...f, ...updates } : f))
  }, [])

  // 自动生成归档目录
  const handleGenerateDirectories = useCallback(() => {
    // 根据文件类型和名称自动归类
    const fileCategories: { [key: string]: string[] } = {
      '/立项文件': ['立项', '可研', '批复', '申请', '核准'],
      '/设计文件': ['设计', '方案', '图纸', '概算'],
      '/施工文件': ['施工', '监理', '日志', '报告'],
      '/竣工文件': ['竣工', '验收', '结算', '决算'],
      '/财务文件': ['财务', '会计', '票据', '审计'],
      '/照片声像': ['照片', '录像', '影像', '图片']
    }

    setFiles(prev => prev.map(file => {
      let assignedPath = ''
      for (const [path, keywords] of Object.entries(fileCategories)) {
        if (keywords.some(kw => file.name.includes(kw))) {
          assignedPath = path
          break
        }
      }
      return { ...file, path: assignedPath }
    }))
  }, [])

  // 自动编号
  const handleAutoNumbering = useCallback(() => {
    // 按目录分组，然后每组内编号
    const groupedFiles: { [key: string]: ArchiveFile[] } = {}
    files.forEach(file => {
      const path = file.path || '/未分类'
      if (!groupedFiles[path]) groupedFiles[path] = []
      groupedFiles[path].push(file)
    })

    let globalIndex = numberingRule.startNumber
    const updatedFiles = files.map(file => {
      const path = file.path || '/未分类'
      const pathIndex = Object.keys(groupedFiles).sort().indexOf(path)
      const fileIndex = groupedFiles[path].indexOf(file)
      const archiveNumber = generateArchiveNumber({
        ...numberingRule,
        categoryCode: String(pathIndex + 1).padStart(2, '0')
      }, globalIndex + fileIndex)

      return { ...file, archiveNumber }
    })

    setFiles(updatedFiles)
  }, [files, numberingRule])

  // 自动排序
  const handleAutoSort = useCallback(() => {
    setFiles(prev => {
      const sorted = [...prev].sort((a, b) => {
        // 先按路径排序
        if (a.path !== b.path) {
          return (a.path || '/未分类').localeCompare(b.path || '/未分类')
        }
        // 再按文件名排序
        return a.name.localeCompare(b.name)
      })
      return sorted.map((f, i) => ({ ...f, sortOrder: i }))
    })
  }, [])

  // 资料完整性检查
  const handleIntegrityCheck = useCallback(() => {
    const result: IntegrityCheckResult = {
      total: files.length,
      complete: 0,
      missing: 0,
      incomplete: [],
      suggestions: []
    }

    files.forEach(file => {
      const hasNumber = !!file.archiveNumber
      const hasPath = !!file.path

      if (hasNumber && hasPath) {
        result.complete++
      } else {
        result.incomplete.push(file.name)
        if (!hasNumber) result.suggestions.push(`${file.name} 缺少案卷号`)
        if (!hasPath) result.suggestions.push(`${file.name} 缺少归档路径`)
      }
    })

    result.missing = result.total - result.complete
    setIntegrityResult(result)
  }, [files])

  // 检查缺项
  const handleCheckMissing = useCallback(() => {
    const missing: MissingItem[] = []
    const pathFiles: { [key: string]: ArchiveFile[] } = {}

    files.forEach(file => {
      const path = file.path || '/未分类'
      if (!pathFiles[path]) pathFiles[path] = []
      pathFiles[path].push(file)
    })

    directories.filter(d => d.required).forEach(dir => {
      const dirFiles = pathFiles[dir.path] || []
      if (dirFiles.length === 0) {
        missing.push({
          directoryName: dir.name,
          expectedFiles: ['请添加相关文件'],
          actualFiles: [],
          severity: 'error'
        })
      } else if (dirFiles.length < 2) {
        missing.push({
          directoryName: dir.name,
          expectedFiles: ['建议至少2份文件'],
          actualFiles: dirFiles.map(f => f.name),
          severity: 'warning'
        })
      }
    })

    setMissingItems(missing)
  }, [files, directories])

  // 生成移交清单Excel
  const handleExportTransferList = useCallback(() => {
    const data = [
      ['档案移交清单'],
      [],
      [`项目名称: ${transferConfig.projectName}`],
      [`项目编号: ${transferConfig.projectCode}`],
      [`归档单位: ${transferConfig.archiveUnit}`],
      [`接收单位: ${transferConfig.receiveUnit}`],
      [`移交日期: ${transferConfig.transferDate}`],
      [],
      ['序号', '案卷号', '文件名称', '归档路径', '密级', '保管期限', '页数']
    ]

    files.forEach((file, index) => {
      data.push([
        String(index + 1),
        file.archiveNumber || '',
        file.name,
        file.path || '',
        coverTemplate.secretLevel,
        coverTemplate.storagePeriod,
        String(file.metadata.pages || '—')
      ])
    })

    data.push([])
    data.push(['合计', '', String(files.length), '', '', '', ''])
    data.push([])
    data.push(['归档人签字:', '________________', '接收人签字:', '________________', '日期:', '________________'])

    const ws = XLSX.utils.aoa_to_sheet(data)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, '移交清单')

    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' })
    const blob = new Blob([wbout], { type: 'application/octet-stream' })
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = `移交清单_${transferConfig.projectName || '未命名'}_${transferConfig.transferDate}.xlsx`
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    URL.revokeObjectURL(url)
  }, [files, transferConfig, coverTemplate])

  // 生成封面
  const handleGenerateCover = useCallback(() => {
    const data = [
      [''],
      [''],
      [''],
      [''],
      ['                    案 卷 封 面'],
      [''],
      [`  案卷号: ${coverTemplate.archiveNumber || numberingRule.prefix + '-' + new Date().getFullYear() + '-' + numberingRule.categoryCode + '-' + String(numberingRule.startNumber).padStart(numberingRule.numberPadding, '0')}`],
      [''],
      [`  案卷题名: ${coverTemplate.name}`],
      [''],
      [`  项目名称: ${transferConfig.projectName}`],
      [''],
      [`  归档日期: ${coverTemplate.archiveDate || transferConfig.transferDate}`],
      [''],
      [`  密级: ${coverTemplate.secretLevel}`],
      [''],
      [`  保管期限: ${coverTemplate.storagePeriod}`],
      [''],
      [`  卷内文件: ${files.length} 份`],
      [''],
      [`  起止日期:          至          `],
      [''],
      ['                                         归档单位: ' + transferConfig.archiveUnit],
      ['                                         接收单位: ' + transferConfig.receiveUnit]
    ]

    const ws = XLSX.utils.aoa_to_sheet(data)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, '案卷封面')

    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' })
    const blob = new Blob([wbout], { type: 'application/octet-stream' })
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = `案卷封面_${coverTemplate.name || '未命名'}.xlsx`
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    URL.revokeObjectURL(url)
  }, [files, coverTemplate, transferConfig, numberingRule])

  // 导出全部档案
  const handleExportAll = useCallback(() => {
    // 生成完整的归档目录（含AI信息）
    const dirData: any[] = [
      ['归档目录'],
      [],
      ['序号', '案卷号', '文件名称', '归档路径', '题名', '文号', '形成单位', 'AI摘要', '文件大小', '文件类型']
    ]

    files.forEach((file, index) => {
      const title = file.metadata.title || file.aiAnalysis?.extractedFields.title || ''
      const docNumber = file.metadata.docNumber || file.aiAnalysis?.extractedFields.docNumber || ''
      const department = file.metadata.department || file.aiAnalysis?.extractedFields.department || ''
      const summary = file.aiAnalysis?.summary || ''
      dirData.push([
        String(index + 1),
        file.archiveNumber || '',
        file.name,
        file.path || '',
        title,
        docNumber,
        department,
        summary,
        `${(file.size / 1024).toFixed(1)} KB`,
        file.type.toUpperCase()
      ])
    })

    const wsDir = XLSX.utils.aoa_to_sheet(dirData)

    // 封面
    const coverData = [
      ['                    案 卷 封 面'],
      [],
      [`  案卷号: ${coverTemplate.archiveNumber}`],
      [`  案卷题名: ${coverTemplate.name}`],
      [`  项目名称: ${transferConfig.projectName}`],
      [`  归档日期: ${coverTemplate.archiveDate}`],
      [`  密级: ${coverTemplate.secretLevel}`],
      [`  保管期限: ${coverTemplate.storagePeriod}`],
      [`  卷内文件: ${files.length} 份`],
      [],
      ['                                         归档单位: ' + transferConfig.archiveUnit],
      ['                                         接收单位: ' + transferConfig.receiveUnit]
    ]
    const wsCover = XLSX.utils.aoa_to_sheet(coverData)

    // 移交清单
    const transferData: any[] = [
      ['档案移交清单'],
      [`项目名称: ${transferConfig.projectName}`],
      [`项目编号: ${transferConfig.projectCode}`],
      [`归档单位: ${transferConfig.archiveUnit}`],
      [`接收单位: ${transferConfig.receiveUnit}`],
      [`移交日期: ${transferConfig.transferDate}`],
      [],
      ['序号', '案卷号', '文件名称', '归档路径']
    ]
    files.forEach((file, index) => {
      transferData.push([String(index + 1), file.archiveNumber || '', file.name, file.path || ''])
    })
    const wsTransfer = XLSX.utils.aoa_to_sheet(transferData)

    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, wsDir, '归档目录')
    XLSX.utils.book_append_sheet(wb, wsCover, '案卷封面')
    XLSX.utils.book_append_sheet(wb, wsTransfer, '移交清单')

    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' })
    const blob = new Blob([wbout], { type: 'application/octet-stream' })
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = `档案包_${transferConfig.projectName || '未命名'}_${transferConfig.transferDate}.xlsx`
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    URL.revokeObjectURL(url)
  }, [files, coverTemplate, transferConfig])

  // 一键成稿：生成说明文档
  const handleGenerateDraft = useCallback(() => {
    // 基于档案内容自动生成主要内容
    const processedFiles = files.filter(f => f.isProcessed)
    const fileCategories = new Map<string, string[]>()

    processedFiles.forEach(file => {
      const category = file.path || '/未分类'
      if (!fileCategories.has(category)) {
        fileCategories.set(category, [])
      }
      fileCategories.get(category)!.push(file.name)
    })

    // 自动生成主要内容
    if (!draftConfig.mainContent) {
      let content = `${draftConfig.projectName || '本项目'}归档文件主要包括：\n\n`
      fileCategories.forEach((filesList, category) => {
        content += `【${category}】\n`
        filesList.forEach(fileName => content += `- ${fileName}\n`)
        content += '\n'
      })
      content += `共归档 ${files.length} 份文件。`
      setDraftConfig(prev => ({ ...prev, mainContent: content }))
    }

    // 自动生成结论
    if (!draftConfig.conclusion) {
      const conclusion = `${draftConfig.projectName || '本项目'}档案已整理完成，所有文件已按要求分类归档。
归档时间：${draftConfig.startDate || '未填写'} 至 ${draftConfig.endDate || '未填写'}。
档案已按正文提取结果著录分类，著录字段经人工核对。
建议归档后妥善保管，定期检查档案完整性和可读性。`
      setDraftConfig(prev => ({ ...prev, conclusion }))
    }
  }, [files, draftConfig])

  // 全文搜索
  const handleSearch = useCallback((query: string) => {
    setSearchQuery(query)
    if (query.trim()) {
      const results = searchFiles(files, query)
      setSearchResults(results)
    } else {
      setSearchResults([])
    }
  }, [files])

  // 显示AI详情
  const handleShowAIDetails = useCallback((file: ArchiveFile) => {
    setSelectedAIDetails(file)
  }, [])

  return (
    <div className="app">
      <header className="app-header">
        <div className="header-left">
          <h1>智能档案归档工具</h1>
          <p className="subtitle">正文在本机浏览器内提取著录，不上传服务器</p>
        </div>
        <div className="header-right">
          <button className="share-btn" onClick={() => {
            const url = window.location.href
            navigator.clipboard.writeText(url).then(() => {
              alert('链接已复制到剪贴板！')
            }).catch(() => {
              prompt('复制以下链接:', url)
            })
          }}>
            <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
              <circle cx="18" cy="5" r="3"/>
              <circle cx="6" cy="12" r="3"/>
              <circle cx="18" cy="19" r="3"/>
              <line x1="8.59" y1="13.51" x2="15.42" y2="17.49"/>
              <line x1="15.41" y1="6.51" x2="8.59" y2="10.49"/>
            </svg>
            分享
          </button>
        </div>
      </header>

      <div className="tab-bar">
        <button
          className={`tab-btn ${activeTab === 'files' ? 'active' : ''}`}
          onClick={() => setActiveTab('files')}
        >
          <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z" />
          </svg>
          文件管理
        </button>
        <button
          className={`tab-btn ${activeTab === 'directories' ? 'active' : ''}`}
          onClick={() => setActiveTab('directories')}
        >
          <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z" />
            <line x1="12" y1="11" x2="12" y2="17" />
            <line x1="9" y1="14" x2="15" y2="14" />
          </svg>
          归档目录
        </button>
        <button
          className={`tab-btn ${activeTab === 'config' ? 'active' : ''}`}
          onClick={() => setActiveTab('config')}
        >
          <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <circle cx="12" cy="12" r="3" />
            <path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 0 1 0 2.83 2 2 0 0 1-2.83 0l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 0 1-2 2 2 2 0 0 1-2-2v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 0 1-2.83 0 2 2 0 0 1 0-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 0 1-2-2 2 2 0 0 1 2-2h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 0 1 0-2.83 2 2 0 0 1 2.83 0l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 0 1 2-2 2 2 0 0 1 2 2v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 0 1 2.83 0 2 2 0 0 1 0 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9a1.65 1.65 0 0 0 1.51 1H21a2 2 0 0 1 2 2 2 2 0 0 1-2 2h-.09a1.65 1.65 0 0 0-1.51 1z" />
          </svg>
          配置
        </button>
        <button
          className={`tab-btn ${activeTab === 'ai' ? 'active' : ''}`}
          onClick={() => setActiveTab('ai')}
        >
          <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <path d="M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2zm0 18a8 8 0 1 1 8-8 8 8 0 0 1-8 8z"/>
            <path d="M12 6v6l4 2"/>
          </svg>
          分析检测
        </button>
        <button
          className={`tab-btn ${activeTab === 'export' ? 'active' : ''}`}
          onClick={() => setActiveTab('export')}
        >
          <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
            <polyline points="7 10 12 15 17 10" />
            <line x1="12" y1="15" x2="12" y2="3" />
          </svg>
          导出
        </button>
      </div>

      <main className="main-content">
        {activeTab === 'files' && (
          <div className="panel">
            {/* AI处理进度显示 */}
            {isProcessing && (
              <div className="ai-processing-card">
                <div className="processing-header">
                  <svg className="spinner" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <circle cx="12" cy="12" r="10" strokeDasharray="60" strokeDashoffset="20" />
                  </svg>
                  <span>正在提取正文并著录...</span>
                </div>
                <div className="processing-stages">
                  {processingStages.map(stage => (
                    <div key={stage} className={`stage ${processingStage === stage ? 'active' : ''} ${processingStages.indexOf(stage) < processingStages.indexOf(processingStage as typeof processingStages[number]) ? 'completed' : ''}`}>
                      <span>{stageLabels[stage]}</span>
                    </div>
                  ))}
                </div>
                <div className="progress-bar">
                  <div className="progress-fill" style={{ width: `${processingProgress}%` }} />
                </div>
                <span className="progress-text">{processingProgress}%</span>
              </div>
            )}

            <UploadZone onFilesSelected={handleFilesSelected} />

            <div className="file-list">
              {files.length === 0 ? (
                <div className="empty-state">
                  <svg width="64" height="64" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1">
                    <path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z" />
                  </svg>
                  <p>暂无文件，请上传档案文件</p>
                </div>
              ) : (
                files.map(file => {
                  const relatedFiles = files.filter(f =>
                    f.id !== file.id &&
                    (f.path === file.path ||
                     (f.aiAnalysis?.keywords.some(kw => file.aiAnalysis?.keywords.includes(kw))))
                  )
                  return (
                    <FileCard
                      key={file.id}
                      file={file}
                      onRemove={handleRemoveFile}
                      onUpdate={handleUpdateFile}
                      relatedFiles={relatedFiles}
                    />
                  )
                })
              )}
            </div>

            {files.length > 0 && (
              <div className="action-buttons">
                <button className="action-btn primary" onClick={handleGenerateDirectories}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z" />
                  </svg>
                  自动生成归档目录
                </button>
                <button className="action-btn primary" onClick={handleAutoNumbering}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <line x1="8" y1="6" x2="21" y2="6" />
                    <line x1="8" y1="12" x2="21" y2="12" />
                    <line x1="8" y1="18" x2="21" y2="18" />
                    <line x1="3" y1="6" x2="3.01" y2="6" />
                    <line x1="3" y1="12" x2="3.01" y2="12" />
                    <line x1="3" y1="18" x2="3.01" y2="18" />
                  </svg>
                  自动编号
                </button>
                <button className="action-btn" onClick={handleAutoSort}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <line x1="12" y1="5" x2="12" y2="19" />
                    <polyline points="19 12 12 19 5 12" />
                  </svg>
                  自动排序
                </button>
                <button className="action-btn" onClick={handleIntegrityCheck}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14" />
                    <polyline points="22 4 12 14.01 9 11.01" />
                  </svg>
                  完整性检查
                </button>
                <button className="action-btn" onClick={handleCheckMissing}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <circle cx="12" cy="12" r="10" />
                    <line x1="12" y1="8" x2="12" y2="12" />
                    <line x1="12" y1="16" x2="12.01" y2="16" />
                  </svg>
                  缺项检查
                </button>
              </div>
            )}

            {integrityResult && (
              <div className="result-card">
                <h4>完整性检查结果</h4>
                <div className="result-stats">
                  <div className="stat-item">
                    <span className="stat-value">{integrityResult.total}</span>
                    <span className="stat-label">总计</span>
                  </div>
                  <div className="stat-item success">
                    <span className="stat-value">{integrityResult.complete}</span>
                    <span className="stat-label">完整</span>
                  </div>
                  <div className="stat-item error">
                    <span className="stat-value">{integrityResult.missing}</span>
                    <span className="stat-label">缺失</span>
                  </div>
                </div>
                {integrityResult.suggestions.length > 0 && (
                  <div className="suggestions">
                    <h5>建议:</h5>
                    <ul>
                      {integrityResult.suggestions.map((s, i) => <li key={i}>{s}</li>)}
                    </ul>
                  </div>
                )}
              </div>
            )}

            {missingItems.length > 0 && (
              <div className="result-card warning">
                <h4>缺项提示</h4>
                {missingItems.map((item, i) => (
                  <div key={i} className={`missing-item ${item.severity}`}>
                    <strong>{item.directoryName}</strong>
                    <p>{item.expectedFiles.join(', ')}</p>
                    {item.actualFiles.length > 0 && (
                      <p className="actual">已有: {item.actualFiles.join(', ')}</p>
                    )}
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        
        
        {activeTab === 'directories' && (
          <div className="panel">
            <h3>归档目录模板</h3>
            <div className="directory-list">
              {directories.map(dir => (
                <div key={dir.id} className={`directory-item ${dir.required ? 'required' : ''}`}>
                  <div className="dir-info">
                    <span className="dir-name">{dir.name}</span>
                    <span className="dir-path">{dir.path}</span>
                    {dir.required && <span className="required-badge">必填</span>}
                  </div>
                  <p className="dir-desc">{dir.description}</p>
                  <div className="dir-files">
                    {files.filter(f => f.path === dir.path).map(f => (
                      <span key={f.id} className="file-tag">{f.name}</span>
                    ))}
                    {files.filter(f => f.path === dir.path).length === 0 && (
                      <span className="empty-tag">暂无文件</span>
                    )}
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {activeTab === 'config' && (
          <div className="panel">
            <NumberingConfig rule={numberingRule} onChange={setNumberingRule} />
            <TransferConfig config={transferConfig} onChange={setTransferConfig} />
            <CoverConfig cover={coverTemplate} onChange={setCoverTemplate} />
          </div>
        )}

        {activeTab === 'ai' && (
          <div className="ai-analysis-panel">
            <div className="ai-header">
              <h2>分析检测</h2>
              <p>基于已提取正文的检索、筛查与检测</p>
            </div>

            {/* 全文搜索区域 */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon search-icon">🔍</div>
                <div className="card-title">
                  <h3>全文任意搜索</h3>
                  <span>检索文件名、元数据、AI提取内容</span>
                </div>
              </div>
              <div className="ai-card-body">
                <div className="search-box-large">
                  <input
                    type="text"
                    placeholder="输入关键词搜索档案内容..."
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    onKeyDown={(e) => e.key === 'Enter' && handleSearch()}
                  />
                  <button className="search-btn-large" onClick={handleSearch}>
                    <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <circle cx="11" cy="11" r="8"/><path d="m21 21-4.35-4.35"/>
                    </svg>
                    搜索
                  </button>
                </div>
                {searchResults.length > 0 && (
                  <div className="search-results-modern">
                    <div className="results-header">
                      <span className="results-count">找到 <strong>{searchResults.length}</strong> 条结果</span>
                    </div>
                    {searchResults.map((result, index) => (
                      <div key={index} className="search-result-card">
                        <div className="result-icon">📄</div>
                        <div className="result-info">
                          <div className="result-name">{result.fileName}</div>
                          <div className="result-meta">
                            <span className="result-field">{result.matchedField}</span>
                            <span className="result-text">{result.matchedContent}</span>
                          </div>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>

            {/* 语义搜索区域 */}
            <div className="ai-card semantic-search-card">
              <div className="ai-card-header">
                <div className="card-icon brain-icon">🧠</div>
                <div className="card-title">
                  <h3>语义搜索 <span className="new-badge">NEW</span></h3>
                  <span>基于Embedding的智能语义检索，理解查询意图</span>
                </div>
              </div>
              <div className="ai-card-body">
                {/* 模型状态 */}
                <div className="model-status-bar">
                  {!modelStatus.ready && !modelStatus.loading && (
                    <button className="init-model-btn" onClick={handleInitSemanticModel}>
                      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                        <circle cx="12" cy="12" r="10"/>
                        <polygon points="10 8 16 12 10 16 10 8"/>
                      </svg>
                      启动本地AI模型（首次需下载~100MB）
                    </button>
                  )}
                  {modelStatus.loading && (
                    <div className="model-loading">
                      <div className="model-download-progress">
                        <div className="progress-bar">
                          <div className="progress-fill" style={{ width: `${modelDownloadProgress.progress || 5}%` }}></div>
                        </div>
                        <div className="progress-info">
                          <span className="progress-status">{modelDownloadProgress.status || '正在连接...'}</span>
                          <span className="progress-percent">{modelDownloadProgress.progress || 0}%</span>
                        </div>
                      </div>
                    </div>
                  )}
                  {modelStatus.ready && (
                    <div className="model-ready">
                      <span className="status-dot green"></span>
                      <span>本地模型已就绪 (gte-small)</span>
                      <span className="usage-info">
                        已索引: {getEmbeddingsStats().count} 个文件
                      </span>
                      {hasGeminiApiKey() && (
                        <span className="gemini-status">
                          Gemini: {getGeminiUsageStats().daily}/{getGeminiUsageStats().dailyLimit}
                        </span>
                      )}
                    </div>
                  )}
                  {modelStatus.error && (
                    <div className="model-error">
                      <span className="error-text">{modelStatus.error}</span>
                      <button className="retry-btn" onClick={handleInitSemanticModel}>重试</button>
                    </div>
                  )}
                </div>

                {/* Gemini API Key设置 */}
                {!hasGeminiApiKey() && modelStatus.ready && (
                  <div className="api-key-hint">
                    <span>💡 想提升搜索效果？</span>
                    <button onClick={() => setShowApiKeyInput(!showApiKeyInput)}>
                      配置 Gemini API Key（可选）
                    </button>
                  </div>
                )}
                {showApiKeyInput && (
                  <div className="api-key-input">
                    <input
                      type="password"
                      placeholder="输入 Gemini API Key..."
                      value={geminiApiKey}
                      onChange={(e) => setGeminiApiKeyLocal(e.target.value)}
                    />
                    <button onClick={handleSetGeminiApiKey}>保存</button>
                    <button className="cancel-btn" onClick={() => setShowApiKeyInput(false)}>取消</button>
                  </div>
                )}

                {/* 语义搜索输入 */}
                <div className="semantic-search-box">
                  <input
                    type="text"
                    placeholder="用自然语言描述你想找什么... 如：'找所有关于项目验收的文件'"
                    disabled={!modelStatus.ready && !hasGeminiApiKey()}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' && !isSemanticSearching) {
                        const input = e.target as HTMLInputElement
                        handleSemanticSearch(input.value)
                      }
                    }}
                  />
                  <button
                    className="semantic-search-btn"
                    disabled={isSemanticSearching || (!modelStatus.ready && !hasGeminiApiKey())}
                    onClick={(e) => {
                      const input = (e.target as HTMLElement).parentElement?.querySelector('input') as HTMLInputElement
                      handleSemanticSearch(input.value)
                    }}
                  >
                    {isSemanticSearching ? (
                      <div className="spinner small"></div>
                    ) : (
                      <>
                        <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                          <path d="M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2zm0 18a8 8 0 1 1 8-8 8 8 0 0 1-8 8z"/>
                          <path d="M12 6v6l4 2"/>
                        </svg>
                        语义搜索
                      </>
                    )}
                  </button>
                </div>

                {/* 语义搜索结果 */}
                {semanticResults.length > 0 && (
                  <div className="semantic-results">
                    <div className="semantic-results-header">
                      <span className="semantic-badge">🧠 语义理解结果</span>
                      <span className="semantic-count">找到 <strong>{semanticResults.length}</strong> 个相关文件</span>
                    </div>
                    {semanticResults.map((result, index) => (
                      <div key={index} className="semantic-result-item">
                        <div className="semantic-rank">#{index + 1}</div>
                        <div className="semantic-content">
                          <div className="semantic-filename">{result.fileName}</div>
                          <div className="semantic-meta">
                            <span className="semantic-score">
                              相似度: {(result.score * 100).toFixed(1)}%
                            </span>
                            <span className="semantic-field">{result.matchedField}</span>
                          </div>
                          <div className="semantic-snippet">{result.snippet}</div>
                        </div>
                      </div>
                    ))}
                  </div>
                )}

                {semanticResults.length === 0 && embeddingsReady && (
                  <div className="semantic-empty">
                    <span>💡 试试用自然语言搜索，如："找所有施工相关的文件"</span>
                  </div>
                )}
              </div>
            </div>

            {/* 档案问答（正文检索） */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon chat-icon">💬</div>
                <div className="card-title">
                  <h3>档案问答</h3>
                  <span>在已上传文件正文里检索，找不到会直说</span>
                </div>
              </div>
              <div className="ai-card-body">
                <div className="qa-container">
                  <div className="qa-messages">
                    {qaMessages.map((m, i) => (
                      <div key={i} className={`qa-message ${m.role}`}>
                        {m.role === 'bot' && <span className="bot-avatar">🤖</span>}
                        <span style={{ whiteSpace: 'pre-wrap' }}>{m.text}</span>
                      </div>
                    ))}
                  </div>
                  <div className="qa-input-container">
                    <input
                      type="text"
                      placeholder="输入关键词或问题，如：验收报告在哪"
                      value={qaInput}
                      onChange={(e) => setQaInput(e.target.value)}
                      onKeyDown={(e) => { if (e.key === 'Enter') askQuestion() }}
                    />
                    <button onClick={askQuestion}>发送</button>
                  </div>
                </div>
              </div>
            </div>

            {/* 敏感信息筛查 */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon shield-icon">🛡️</div>
                <div className="card-title">
                  <h3>敏感信息筛查</h3>
                  <span>自动检测档案中的敏感信息</span>
                </div>
              </div>
              <div className="ai-card-body">
                <div className="sensitive-options">
                  <label className="sensitive-option">
                    <input type="checkbox" defaultChecked />
                    <span className="option-icon">👤</span>
                    <span className="option-text">个人隐私信息</span>
                    <span className="option-desc">身份证、手机、银行卡</span>
                  </label>
                  <label className="sensitive-option">
                    <input type="checkbox" defaultChecked />
                    <span className="option-icon">💼</span>
                    <span className="option-text">商业机密</span>
                    <span className="option-desc">合同、报价、核心技术</span>
                  </label>
                  <label className="sensitive-option">
                    <input type="checkbox" defaultChecked />
                    <span className="option-icon">🔒</span>
                    <span className="option-text">国家秘密</span>
                    <span className="option-desc">机密、秘密、绝密标识</span>
                  </label>
                  <label className="sensitive-option">
                    <input type="checkbox" />
                    <span className="option-icon">📚</span>
                    <span className="option-text">知识产权</span>
                    <span className="option-desc">专利、商标、著作权</span>
                  </label>
                </div>
                <button className="scan-btn" onClick={() => {
                  const results = performSensitiveScan(files, { personal: true, commercial: true, state: true, ip: false })
                  setSensitiveScanResults(results)
                }}>
                  <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/>
                    <polyline points="22 4 12 14.01 9 11.01"/>
                  </svg>
                  开始筛查
                </button>

                {sensitiveScanResults.length > 0 && (
                  <div className="scan-results">
                    <div className="scan-header">
                      <div className="scan-status">
                        <span className="scan-icon">⚠️</span>
                        <span>检测到 <strong>{sensitiveScanResults.length}</strong> 处敏感信息</span>
                      </div>
                      <button className="clear-scan-btn" onClick={() => setSensitiveScanResults([])}>清除</button>
                    </div>
                    <div className="scan-summary">
                      <div className="scan-stat personal">
                        <span className="stat-count">{sensitiveScanResults.filter(r => r.type.includes('个人隐私')).length}</span>
                        <span className="stat-label">个人隐私</span>
                      </div>
                      <div className="scan-stat commercial">
                        <span className="stat-count">{sensitiveScanResults.filter(r => r.type.includes('商业机密')).length}</span>
                        <span className="stat-label">商业机密</span>
                      </div>
                      <div className="scan-stat state">
                        <span className="stat-count">{sensitiveScanResults.filter(r => r.type.includes('国家')).length}</span>
                        <span className="stat-label">国家秘密</span>
                      </div>
                    </div>
                    <div className="scan-list">
                      {sensitiveScanResults.map((result, index) => (
                        <div key={index} className={`scan-item ${result.type.includes('国家') ? 'high' : result.type.includes('商业') ? 'medium' : 'low'}`}>
                          <div className="scan-item-header">
                            <span className={`severity-badge ${result.type.includes('国家') ? 'high' : result.type.includes('商业') ? 'medium' : 'low'}`}>{result.type}</span>
                            <span className="scan-file">{result.fileName}</span>
                          </div>
                          <div className="scan-item-content">{result.content}</div>
                        </div>
                      ))}
                    </div>
                  </div>
                )}

                {sensitiveScanResults.length === 0 && files.length > 0 && (
                  <div className="scan-empty" style={{background: '#f0fdf4', border: '1px solid #86efac', color: '#166534'}}>
                    <div className="scan-empty-icon">✅</div>
                    <p>未检测到敏感信息，档案安全</p>
                  </div>
                )}

                {sensitiveScanResults.length === 0 && files.length === 0 && (
                  <div className="scan-empty">
                    <div className="scan-empty-icon">🔍</div>
                    <p>上传文件后点击"开始筛查"进行敏感信息检测</p>
                  </div>
                )}
              </div>
            </div>

            {/* 四性检测 */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon check-icon">✅</div>
                <div className="card-title">
                  <h3>四性检测</h3>
                  <span>真实性、完整性、可用性、安全性</span>
                </div>
              </div>
              <div className="ai-card-body">
                <div className="four-char-grid">
                  <div className="four-char-item">
                    <div className="char-icon">📋</div>
                    <div className="char-info">
                      <h4>真实性检测</h4>
                      <p>检查文件来源和内容真实性</p>
                    </div>
                    <button className="char-btn" onClick={() => {
                      const results = performFourCharCheck('authenticity')
                      setFourCharResults(results)
                    }}>检测</button>
                  </div>
                  <div className="four-char-item">
                    <div className="char-icon">📦</div>
                    <div className="char-info">
                      <h4>完整性检测</h4>
                      <p>检查必备要件是否齐全</p>
                    </div>
                    <button className="char-btn" onClick={() => {
                      const results = performFourCharCheck('integrity')
                      setFourCharResults(results)
                    }}>检测</button>
                  </div>
                  <div className="four-char-item">
                    <div className="char-icon">🔍</div>
                    <div className="char-info">
                      <h4>可用性检测</h4>
                      <p>检查文件可正常读取利用</p>
                    </div>
                    <button className="char-btn" onClick={() => {
                      const results = performFourCharCheck('usability')
                      setFourCharResults(results)
                    }}>检测</button>
                  </div>
                  <div className="four-char-item">
                    <div className="char-icon">🔐</div>
                    <div className="char-info">
                      <h4>安全性检测</h4>
                      <p>检查敏感信息和权限</p>
                    </div>
                    <button className="char-btn" onClick={() => {
                      const results = performFourCharCheck('security')
                      setFourCharResults(results)
                    }}>检测</button>
                  </div>
                </div>
                {fourCharResults.length > 0 && (
                  <div className="four-char-results">
                    {fourCharResults.map((result, index) => (
                      <div key={index} className={`four-char-result ${result.passed ? 'passed' : 'failed'}`}>
                        <div className="result-status">
                          <span className="status-icon">{result.passed ? '✓' : '✗'}</span>
                          <span className="result-title">{result.type}</span>
                          <span className={`status-badge ${result.passed ? 'pass' : 'fail'}`}>{result.passed ? '通过' : '未通过'}</span>
                        </div>
                        <div className="result-detail">{result.details}</div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>

            {/* 自动聚类 */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon cluster-icon">🗂️</div>
                <div className="card-title">
                  <h3>自动聚类与知识图谱</h3>
                  <span>基于内容和关键词自动聚类</span>
                </div>
              </div>
              <div className="ai-card-body">
                <div className="cluster-visual">
                  <div className="cluster-group">
                    <div className="cluster-node" style={{background: 'linear-gradient(135deg, #667eea, #764ba2)'}}>
                      <span className="node-icon">📁</span>
                      <span className="node-name">立项文件</span>
                      <span className="node-count">{files.filter(f => f.path?.includes('立项')).length} 个</span>
                    </div>
                    <div className="cluster-node" style={{background: 'linear-gradient(135deg, #f59e0b, #f97316)'}}>
                      <span className="node-icon">📐</span>
                      <span className="node-name">设计文件</span>
                      <span className="node-count">{files.filter(f => f.path?.includes('设计')).length} 个</span>
                    </div>
                  </div>
                  <div className="cluster-group">
                    <div className="cluster-node" style={{background: 'linear-gradient(135deg, #10b981, #059669)'}}>
                      <span className="node-icon">🏗️</span>
                      <span className="node-name">施工文件</span>
                      <span className="node-count">{files.filter(f => f.path?.includes('施工')).length} 个</span>
                    </div>
                    <div className="cluster-node" style={{background: 'linear-gradient(135deg, #ec4899, #db2777)'}}>
                      <span className="node-icon">✅</span>
                      <span className="node-name">竣工文件</span>
                      <span className="node-count">{files.filter(f => f.path?.includes('竣工')).length} 个</span>
                    </div>
                  </div>
                </div>
                <button className="action-btn" onClick={() => {
                  generateKnowledgeGraph()
                }}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <circle cx="18" cy="5" r="3"/><circle cx="6" cy="12" r="3"/><circle cx="18" cy="19" r="3"/>
                    <line x1="8.59" y1="13.51" x2="15.42" y2="17.49"/><line x1="15.41" y1="6.51" x2="8.59" y2="10.49"/>
                  </svg>
                  生成知识图谱
                </button>
                {knowledgeGraphData.nodes.length > 0 && (
                  <div className="graph-result">
                    <div className="graph-info">
                      <span>图谱节点: {knowledgeGraphData.nodes.length} 个</span>
                      <span>关联边: {knowledgeGraphData.edges.length} 条</span>
                    </div>
                    <div className="graph-nodes">
                      {knowledgeGraphData.nodes.map(node => (
                        <div key={node.id} className="graph-node-item">
                          <span className="node-label">{node.label}</span>
                          <span className="node-files">{node.count} 个文件</span>
                        </div>
                      ))}
                    </div>
                  </div>
                )}
              </div>
            </div>

            {/* 整卷质量审查 */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon quality-icon">📊</div>
                <div className="card-title">
                  <h3>整卷质量审查</h3>
                  <span>对归档卷宗进行整体质量评估</span>
                </div>
              </div>
              <div className="ai-card-body">
                <div className="quality-dashboard">
                  <div className="quality-score-display">
                    <div className="score-ring">
                      <svg viewBox="0 0 100 100">
                        <circle cx="50" cy="50" r="45" fill="none" stroke="#e2e8f0" strokeWidth="8"/>
                        <circle cx="50" cy="50" r="45" fill="none" stroke="url(#gradient)" strokeWidth="8" strokeDasharray={`${(files.length > 0 ? (files.filter(f => f.isProcessed).length / files.length) * 283 : 0)} 283`} transform="rotate(-90 50 50)"/>
                        <defs>
                          <linearGradient id="gradient" x1="0%" y1="0%" x2="100%" y2="0%">
                            <stop offset="0%" stopColor="#667eea"/>
                            <stop offset="100%" stopColor="#764ba2"/>
                          </linearGradient>
                        </defs>
                      </svg>
                      <div className="score-text">{files.length > 0 ? Math.round((files.filter(f => f.isProcessed).length / files.length) * 100) : 0}%</div>
                    </div>
                    <span className="score-label">整体质量评分</span>
                  </div>
                  <div className="quality-metrics">
                    <div className="metric-item">
                      <span className="metric-label">AI处理完成率</span>
                      <div className="metric-bar">
                        <div className="metric-fill" style={{width: `${files.length > 0 ? (files.filter(f => f.isProcessed).length / files.length) * 100 : 0}%`}}></div>
                      </div>
                      <span className="metric-value">{files.filter(f => f.isProcessed).length}/{files.length}</span>
                    </div>
                    <div className="metric-item">
                      <span className="metric-label">元数据完整度</span>
                      <div className="metric-bar">
                        <div className="metric-fill" style={{width: `${Math.round((files.filter(f => f.metadata.title).length / Math.max(files.length, 1)) * 100)}%`}}></div>
                      </div>
                      <span className="metric-value">{Math.round((files.filter(f => f.metadata.title).length / Math.max(files.length, 1)) * 100)}%</span>
                    </div>
                    <div className="metric-item">
                      <span className="metric-label">分类完成率</span>
                      <div className="metric-bar">
                        <div className="metric-fill" style={{width: `${Math.round((files.filter(f => f.path && f.path !== '').length / Math.max(files.length, 1)) * 100)}%`}}></div>
                      </div>
                      <span className="metric-value">{Math.round((files.filter(f => f.path && f.path !== '').length / Math.max(files.length, 1)) * 100)}%</span>
                    </div>
                  </div>
                </div>
                {qualityReport && (
                  <div className="analysis-result">
                    <div className="result-header">
                      <span className="result-title">审查报告</span>
                      <span className="result-score" style={{color: qualityReport.score >= 80 ? '#22c55e' : qualityReport.score >= 60 ? '#eab308' : '#ef4444'}}>
                        {qualityReport.score}分
                      </span>
                    </div>
                    <div className="result-content">
                      {qualityReport.metrics.map((metric, idx) => (
                        <div key={idx} className="result-metric">
                          <span>{metric.name}</span>
                          <span style={{color: metric.percent >= 80 ? '#22c55e' : metric.percent >= 60 ? '#eab308' : '#ef4444'}}>
                            {metric.value} ({metric.percent}%)
                          </span>
                        </div>
                      ))}
                      {qualityReport.suggestions.length > 0 && (
                        <div className="result-suggestions">
                          <div className="suggestions-title">改进建议</div>
                          {qualityReport.suggestions.map((s, idx) => (
                            <div key={idx} className="suggestion-item">• {s}</div>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>
                )}
                <button className="action-btn primary" onClick={generateQualityReport}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
                    <polyline points="14 2 14 8 20 8"/>
                    <line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/>
                  </svg>
                  生成审查报告
                </button>
              </div>
            </div>

            {/* 合同关键信息提取 */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon" style={{background: 'rgba(34,197,94,0.2)'}}>📝</div>
                <div className="card-title">
                  <h3>合同关键信息提取</h3>
                  <span>自动识别并提取合同中的关键要素</span>
                </div>
              </div>
              <div className="ai-card-body">
                {contractInfo ? (
                  <div className="contract-info-display">
                    <div className="info-grid">
                      <div className="info-item">
                        <span className="info-label">甲方</span>
                        <span className="info-value">{contractInfo.partyA}</span>
                      </div>
                      <div className="info-item">
                        <span className="info-label">乙方</span>
                        <span className="info-value">{contractInfo.partyB}</span>
                      </div>
                      <div className="info-item">
                        <span className="info-label">合同金额</span>
                        <span className="info-value highlight">{contractInfo.amount}</span>
                      </div>
                      <div className="info-item">
                        <span className="info-label">签订日期</span>
                        <span className="info-value">{contractInfo.date}</span>
                      </div>
                    </div>
                    <div className="info-content">
                      <span className="info-label">合同摘要</span>
                      <p>{contractInfo.content}</p>
                    </div>
                  </div>
                ) : (
                  <div className="feature-empty">
                    <span>📋</span>
                    <p>{files.some(f => f.name.includes('合同')) ? '点击下方按钮提取合同信息' : '上传包含合同的档案文件后自动提取'}</p>
                  </div>
                )}
                <button className="action-btn primary" onClick={extractContractInfo}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <path d="M9 5H7a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2h-2"/>
                    <rect x="9" y="3" width="6" height="4" rx="2"/>
                    <path d="M9 12h6"/><path d="M9 16h6"/>
                  </svg>
                  提取合同信息
                </button>
              </div>
            </div>

            {/* 会议纪要自动整理 */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon" style={{background: 'rgba(59,130,246,0.2)'}}>📋</div>
                <div className="card-title">
                  <h3>会议纪要自动整理</h3>
                  <span>从会议文件中提取决议和待办事项</span>
                </div>
              </div>
              <div className="ai-card-body">
                {meetingNotes ? (
                  <div className="meeting-notes-display">
                    <div className="meeting-meta">
                      <span><strong>会议日期：</strong>{meetingNotes.date}</span>
                      <span><strong>参会人员：</strong>{meetingNotes.attendees.join('、')}</span>
                    </div>
                    <div className="meeting-section">
                      <h4>决议事项</h4>
                      <ul>
                        {meetingNotes.decisions.map((d, i) => <li key={i}>{d}</li>)}
                      </ul>
                    </div>
                    <div className="meeting-section">
                      <h4>待办任务</h4>
                      <table className="action-table">
                        <thead><tr><th>负责人</th><th>任务</th><th>截止日期</th></tr></thead>
                        <tbody>
                          {meetingNotes.actions.map((a, i) => (
                            <tr key={i}><td>{a.person}</td><td>{a.task}</td><td>{a.deadline}</td></tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                ) : (
                  <div className="feature-empty">
                    <span>📝</span>
                    <p>{files.some(f => f.name.includes('会议')) ? '点击下方按钮整理会议纪要' : '上传会议相关文件后自动整理'}</p>
                  </div>
                )}
                <button className="action-btn primary" onClick={organizeMeetingNotes}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
                    <line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/>
                    <polyline points="10 9 9 9 8 9"/>
                  </svg>
                  整理会议纪要
                </button>
              </div>
            </div>

            {/* 自动生成工作报告 */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon" style={{background: 'rgba(245,158,11,0.2)'}}>📊</div>
                <div className="card-title">
                  <h3>自动生成工作报告</h3>
                  <span>基于档案数据生成工作汇总报告</span>
                </div>
              </div>
              <div className="ai-card-body">
                {workReport ? (
                  <div className="work-report-display">
                    <div className="report-header">
                      <div>
                        <h4>{workReport.title}</h4>
                        <p className="report-period">{workReport.period}</p>
                      </div>
                      <button className="export-report-btn" onClick={async () => {
                        const doc = new Document({
                          sections: [{
                            children: [
                              new Paragraph({
                                text: workReport.title,
                                heading: HeadingLevel.HEADING_1
                              }),
                              new Paragraph({ text: workReport.period }),
                              new Paragraph({ text: "" }),
                              new Paragraph({ text: workReport.summary }),
                              new Paragraph({ text: "" }),
                              new Paragraph({
                                text: "工作亮点",
                                heading: HeadingLevel.HEADING_2
                              }),
                              ...workReport.highlights.map((h, i) =>
                                new Paragraph({ text: `${i + 1}. ${h}` })
                              )
                            ]
                          }]
                        })
                        const blob = await Packer.toBlob(doc)
                        const url = URL.createObjectURL(blob)
                        const a = document.createElement('a')
                        a.href = url
                        a.download = `工作报告_${new Date().toLocaleDateString('zh-CN').replace(/\//g, '-')}.docx`
                        a.click()
                      }}>
                        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                          <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                          <polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>
                        </svg>
                        导出报告
                      </button>
                    </div>
                    <p className="report-summary">{workReport.summary}</p>
                    <div className="report-highlights">
                      <h5>工作亮点</h5>
                      <ul>
                        {workReport.highlights.map((h, i) => <li key={i}>{h}</li>)}
                      </ul>
                    </div>
                  </div>
                ) : (
                  <div className="feature-empty">
                    <span>📑</span>
                    <p>点击按钮基于当前档案数据生成工作报告</p>
                  </div>
                )}
                <button className="action-btn primary" onClick={generateWorkReport}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
                    <polyline points="14 2 14 8 20 8"/>
                    <line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/>
                  </svg>
                  生成工作报告
                </button>
              </div>
            </div>

            {/* 自动识别异常数据 */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon" style={{background: 'rgba(239,68,68,0.2)'}}>⚠️</div>
                <div className="card-title">
                  <h3>自动识别异常数据</h3>
                  <span>检测档案中的异常数据和潜在问题</span>
                </div>
              </div>
              <div className="ai-card-body">
                {anomalyData.length > 0 ? (
                  <div className="anomaly-list">
                    {anomalyData.map((a, i) => (
                      <div key={i} className={`anomaly-item ${a.severity === '低' ? 'low' : a.severity === '中' ? 'medium' : 'high'}`}>
                        <div className="anomaly-header">
                          <span className="anomaly-file">{a.field}</span>
                          <span className={`severity-tag ${a.severity.toLowerCase()}`}>{a.severity}</span>
                        </div>
                        <div className="anomaly-detail">
                          <span>实际值: <strong>{a.value}</strong></span>
                          <span>期望: <strong>{a.expected}</strong></span>
                        </div>
                      </div>
                    ))}
                  </div>
                ) : (
                  <div className="feature-empty" style={{background: '#f0fdf4', border: '1px solid #86efac', color: '#166534'}}>
                    <span>✅</span>
                    <p>{files.length > 0 ? '未检测到异常数据' : '上传文件后自动检测'}</p>
                  </div>
                )}
                <button className="action-btn" onClick={detectAnomalies}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <circle cx="12" cy="12" r="10"/>
                    <line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/>
                  </svg>
                  检测异常数据
                </button>
              </div>
            </div>

            {/* 自动生成汇总说明 */}
            <div className="ai-card">
              <div className="ai-card-header">
                <div className="card-icon" style={{background: 'rgba(139,92,246,0.2)'}}>📝</div>
                <div className="card-title">
                  <h3>自动生成汇总说明</h3>
                  <span>生成档案整理汇总说明文档</span>
                </div>
              </div>
              <div className="ai-card-body">
                {summaryNote ? (
                  <div className="summary-note-display">
                    <pre>{summaryNote}</pre>
                    <button className="action-btn" onClick={async () => {
                      const lines = summaryNote.split('\n')
                      const doc = new Document({
                        sections: [{
                          children: lines.map(line =>
                            new Paragraph({ text: line })
                          )
                        }]
                      })
                      const blob = await Packer.toBlob(doc)
                      const url = URL.createObjectURL(blob)
                      const a = document.createElement('a')
                      a.href = url
                      a.download = `档案汇总说明_${new Date().toLocaleDateString('zh-CN').replace(/\//g, '-')}.docx`
                      a.click()
                    }}>
                      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                        <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
                        <polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>
                      </svg>
                      导出汇总说明
                    </button>
                  </div>
                ) : (
                  <div className="feature-empty">
                    <span>📄</span>
                    <p>点击按钮生成档案汇总说明</p>
                  </div>
                )}
                <button className="action-btn primary" onClick={generateSummaryNote}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
                    <polyline points="14 2 14 8 20 8"/>
                  </svg>
                  生成汇总说明
                </button>
              </div>
            </div>
          </div>
        )}

        {activeTab === 'export' && (
          <div className="panel">
            <h3>导出选项</h3>
            <div className="export-options">
              <button className="export-btn" onClick={handleExportTransferList}>
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
                  <polyline points="14 2 14 8 20 8" />
                  <line x1="16" y1="13" x2="8" y2="13" />
                  <line x1="16" y1="17" x2="8" y2="17" />
                </svg>
                <span>导出移交清单</span>
                <small>Excel格式，包含所有文件信息</small>
              </button>

              <button className="export-btn" onClick={handleGenerateCover}>
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <rect x="3" y="3" width="18" height="18" rx="2" ry="2" />
                  <line x1="3" y1="9" x2="21" y2="9" />
                  <line x1="9" y1="21" x2="9" y2="9" />
                </svg>
                <span>生成案卷封面</span>
                <small>标准案卷封面格式</small>
              </button>

              <button className="export-btn primary" onClick={handleExportAll}>
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
                  <polyline points="7 10 12 15 17 10" />
                  <line x1="12" y1="15" x2="12" y2="3" />
                </svg>
                <span>一键导出全部</span>
                <small>归档目录 + 封面 + 移交清单</small>
              </button>

              <button className="export-btn" onClick={() => setShowDraftModal(true)}>
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <path d="M12 20h9" />
                  <path d="M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z" />
                </svg>
                <span>一键成稿</span>
                <small>根据档案内容自动生成说明文档</small>
              </button>
            </div>

            <h3 style={{marginTop: 32}}>动态封面模板</h3>
            <div className="template-grid">
              {dynamicCoverTemplates.map(template => (
                <div
                  key={template.id}
                  className={`template-card ${selectedCoverTemplate?.id === template.id ? 'selected' : ''}`}
                  onClick={() => setSelectedCoverTemplate(selectedCoverTemplate?.id === template.id ? null : template)}
                >
                  <h4>{template.name}</h4>
                  <div className="template-fields">
                    {template.fields.slice(0, 4).map(field => (
                      <span key={field.key} className="field-tag">{field.label}</span>
                    ))}
                    {template.fields.length > 4 && <span className="field-tag">+{template.fields.length - 4}</span>}
                  </div>
                </div>
              ))}
            </div>

            {/* 选中模板后的编辑表单 */}
            {selectedCoverTemplate && (
              <div className="template-edit-form">
                <h4>填写 {selectedCoverTemplate.name} 信息</h4>
                <div className="template-fields-form">
                  {selectedCoverTemplate.fields.map(field => (
                    <div key={field.key} className="form-item">
                      <label>{field.label}{field.required && <span className="required-mark">*</span>}</label>
                      {field.type === 'text' && (
                        <input
                          type="text"
                          placeholder={`输入${field.label}`}
                          value={(coverTemplate as any)[field.key] || ''}
                          onChange={(e) => setCoverTemplate({...coverTemplate, [field.key]: e.target.value} as any)}
                        />
                      )}
                      {field.type === 'date' && (
                        <input
                          type="date"
                          value={(coverTemplate as any)[field.key] || ''}
                          onChange={(e) => setCoverTemplate({...coverTemplate, [field.key]: e.target.value} as any)}
                        />
                      )}
                      {field.type === 'select' && field.options && (
                        <select
                          value={(coverTemplate as any)[field.key] || ''}
                          onChange={(e) => setCoverTemplate({...coverTemplate, [field.key]: e.target.value} as any)}
                        >
                          <option value="">请选择</option>
                          {field.options.map(opt => (
                            <option key={opt} value={opt}>{opt}</option>
                          ))}
                        </select>
                      )}
                    </div>
                  ))}
                </div>
                <button className="action-btn primary" onClick={handleGenerateCover}>
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <rect x="3" y="3" width="18" height="18" rx="2" ry="2" />
                    <line x1="3" y1="9" x2="21" y2="9" />
                    <line x1="9" y1="21" x2="9" y2="9" />
                  </svg>
                  生成 {selectedCoverTemplate.name}
                </button>
              </div>
            )}
          </div>
        )}
      {/* AI详情弹窗 */}
        {selectedAIDetails && (
          <div className="modal-overlay" onClick={() => setSelectedAIDetails(null)}>
            <div className="modal-content" onClick={e => e.stopPropagation()}>
              <div className="modal-header">
                <h3>著录详情</h3>
                <button className="close-btn" onClick={() => setSelectedAIDetails(null)}>
                  <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <line x1="18" y1="6" x2="6" y2="18" />
                    <line x1="6" y1="6" x2="18" y2="18" />
                  </svg>
                </button>
              </div>
              <div className="modal-body">
                <div className="detail-section">
                  <h4>文件信息</h4>
                  <div className="detail-grid">
                    <div className="detail-item">
                      <span className="label">文件名</span>
                      <span className="value">{selectedAIDetails.name}</span>
                    </div>
                    <div className="detail-item">
                      <span className="label">文件大小</span>
                      <span className="value">{(selectedAIDetails.size / 1024).toFixed(1)} KB</span>
                    </div>
                    <div className="detail-item">
                      <span className="label">文件类型</span>
                      <span className="value">{selectedAIDetails.type.toUpperCase()}</span>
                    </div>
                    <div className="detail-item">
                      <span className="label">归档路径</span>
                      <span className="value">{selectedAIDetails.path || '未分类'}</span>
                    </div>
                  </div>
                </div>

                {selectedAIDetails.aiAnalysis && (
                  <>
                    <div className="detail-section">
                      <h4>提取的字段信息</h4>
                      <div className="detail-grid">
                        <div className="detail-item">
                          <span className="label">题名</span>
                          <span className="value">{selectedAIDetails.aiAnalysis.extractedFields.title}</span>
                        </div>
                        <div className="detail-item">
                          <span className="label">文号</span>
                          <span className="value">{selectedAIDetails.aiAnalysis.extractedFields.docNumber || '未提取'}</span>
                        </div>
                        <div className="detail-item">
                          <span className="label">日期</span>
                          <span className="value">{selectedAIDetails.aiAnalysis.extractedFields.date}</span>
                        </div>
                        <div className="detail-item">
                          <span className="label">形成单位</span>
                          <span className="value">{selectedAIDetails.aiAnalysis.extractedFields.department || '未提取'}</span>
                        </div>
                      </div>
                    </div>

                    <div className="detail-section">
                      <h4>分析结果</h4>
                      <div className="analysis-results">
                        <div className="confidence-bar">
                          <span>置信度</span>
                          <div className="bar">
                            <div className="fill" style={{ width: `${selectedAIDetails.aiAnalysis.confidence * 100}%` }} />
                          </div>
                          <span className="percent">{Math.round(selectedAIDetails.aiAnalysis.confidence * 100)}%</span>
                        </div>
                        <div className="suggested-category">
                          <span>建议分类</span>
                          <span className="category-tag">{selectedAIDetails.aiAnalysis.suggestedCategory}</span>
                        </div>
                        <div className="keywords">
                          <span>关键词</span>
                          <div className="tags">
                            {selectedAIDetails.aiAnalysis.keywords.map(kw => (
                              <span key={kw} className="keyword-tag">{kw}</span>
                            ))}
                          </div>
                        </div>
                      </div>
                    </div>

                    <div className="detail-section">
                      <h4>AI生成的摘要</h4>
                      <p className="summary-text">{selectedAIDetails.aiAnalysis.summary}</p>
                    </div>

                    {selectedAIDetails.aiAnalysis.ocrText && (
                      <div className="detail-section">
                        <h4>OCR识别文本</h4>
                        <pre className="ocr-text">{selectedAIDetails.aiAnalysis.ocrText}</pre>
                      </div>
                    )}
                  </>
                )}
              </div>
            </div>
          </div>
        )}

        {/* 一键成稿弹窗 */}
        {showDraftModal && (
          <div className="modal-overlay" onClick={() => setShowDraftModal(false)}>
            <div className="modal-content modal-large" onClick={e => e.stopPropagation()}>
              <div className="modal-header">
                <h3>一键成稿</h3>
                <button className="close-btn" onClick={() => setShowDraftModal(false)}>
                  <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                    <line x1="18" y1="6" x2="6" y2="18" />
                    <line x1="6" y1="6" x2="18" y2="18" />
                  </svg>
                </button>
              </div>
              <div className="modal-body">
                <div className="draft-form">
                  <div className="form-row">
                    <div className="form-item">
                      <label>项目名称</label>
                      <input
                        type="text"
                        value={draftConfig.projectName}
                        onChange={e => setDraftConfig({...draftConfig, projectName: e.target.value})}
                        placeholder="输入项目名称"
                      />
                    </div>
                    <div className="form-item">
                      <label>项目编号</label>
                      <input
                        type="text"
                        value={draftConfig.projectCode}
                        onChange={e => setDraftConfig({...draftConfig, projectCode: e.target.value})}
                        placeholder="输入项目编号"
                      />
                    </div>
                  </div>
                  <div className="form-row">
                    <div className="form-item">
                      <label>开始日期</label>
                      <input
                        type="date"
                        value={draftConfig.startDate}
                        onChange={e => setDraftConfig({...draftConfig, startDate: e.target.value})}
                      />
                    </div>
                    <div className="form-item">
                      <label>结束日期</label>
                      <input
                        type="date"
                        value={draftConfig.endDate}
                        onChange={e => setDraftConfig({...draftConfig, endDate: e.target.value})}
                      />
                    </div>
                  </div>
                  <div className="form-item full">
                    <label>主要内容（AI根据档案自动生成，可编辑）</label>
                    <textarea
                      value={draftConfig.mainContent}
                      onChange={e => setDraftConfig({...draftConfig, mainContent: e.target.value})}
                      placeholder="描述项目主要工作内容、涉及文件等..."
                      rows={6}
                    />
                  </div>
                  <div className="form-item full">
                    <label>结论（AI根据档案自动生成，可编辑）</label>
                    <textarea
                      value={draftConfig.conclusion}
                      onChange={e => setDraftConfig({...draftConfig, conclusion: e.target.value})}
                      placeholder="描述项目完成情况、验收结论等..."
                      rows={3}
                    />
                  </div>
                  <button className="action-btn primary" onClick={handleGenerateDraft}>
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
                      <polyline points="14 2 14 8 20 8" />
                      <line x1="16" y1="13" x2="8" y2="13" />
                      <line x1="16" y1="17" x2="8" y2="17" />
                    </svg>
                    生成说明文档
                  </button>
                </div>
              </div>
            </div>
          </div>
        )}

      </main>

      {/* 一键修复按钮 */}
      <button
        className="quick-fix-btn"
        onClick={handleQuickFix}
        onMouseEnter={() => setShowFixTooltip(true)}
        onMouseLeave={() => setShowFixTooltip(false)}
        title="一键修复"
      >
        <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z"/>
        </svg>
        {showFixTooltip && (
          <div className="fix-tooltip">
            <div className="fix-tooltip-title">🛠️ 一键修复</div>
            <div className="fix-tooltip-desc">清除缓存并重新加载页面</div>
            <div className="fix-tooltip-hint">解决页面异常、加载失败等问题</div>
          </div>
        )}
      </button>
    </div>
  )
}

export default App