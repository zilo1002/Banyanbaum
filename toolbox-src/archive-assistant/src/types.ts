// 档案归档工具 - 类型定义

// 文件类型
export type FileType = 'pdf' | 'word' | 'excel' | 'image' | 'other'

// 处理状态
export type ProcessingStatus = 'pending' | 'uploading' | 'processing' | 'completed' | 'error'

// AI分析结果
export interface AIAnalysis {
  ocrText: string           // OCR识别文本
  extractedFields: {
    title: string           // 题名
    docNumber: string       // 文号
    date: string            // 日期
    department: string      // 形成单位
    author: string          // 责任人
  }
  confidence: number         // 置信度
  suggestedCategory: string  // 建议分类
  keywords: string[]         // 关键词
  summary: string           // AI生成的摘要
}

// 档案文件
export interface ArchiveFile {
  id: string
  name: string
  originalName: string
  size: number
  type: FileType
  uploadTime: Date
  path: string
  archiveNumber?: string
  sortOrder: number
  metadata: FileMetadata
  tags: string[]
  relatedFiles: string[]
  ocrContent?: string
  contentText?: string      // 真实提取的正文（本机解析）
  extractNote?: string      // 正文提取说明/失败原因
  summary?: string
  status: 'pending' | 'uploaded' | 'completed' | 'warning' | 'error'
  warnings: string[]
  // 新增：智能著录
  aiAnalysis?: AIAnalysis
  isProcessed: boolean       // 是否已完成AI处理
  processingStage?: 'uploading' | 'ocr' | 'nlp' | 'validation' | 'filling' | 'completed'
  processingProgress?: number
}

export interface FileMetadata {
  title?: string
  date?: string
  author?: string
  category?: string
  description?: string
  pages?: number
  attachmentRef?: string
  docNumber?: string       // 文号
  department?: string     // 形成单位
  secretLevel?: string     // 密级
  storagePeriod?: string   // 保管期限
}

// 归档目录
export interface ArchiveDirectory {
  id: string
  name: string
  path: string
  parentId: string | null
  children: ArchiveDirectory[]
  files: string[]
  order: number
  required: boolean
  expectedTypes?: string[]
  description?: string
  icon: string             // 图标名称
  color: string           // 颜色
}

// 编号规则
export interface NumberingRule {
  id: string
  name: string
  prefix: string
  yearFormat: 'YYYY' | 'YYYYMM' | 'YYYY'
  separator: string
  categoryCode: string
  startNumber: number
  numberPadding: number
  suffix?: string
}

// 移交清单配置
export interface TransferListConfig {
  title: string
  projectName: string
  projectCode: string
  archiveUnit: string
  receiveUnit: string
  includeMetadata: boolean
  includePageCount: boolean
  transferDate: string
}

// 完整性检查结果
export interface IntegrityCheckResult {
  total: number
  complete: number
  missing: number
  incomplete: string[]
  suggestions: string[]
}

// 缺项提示
export interface MissingItem {
  directoryName: string
  expectedFiles: string[]
  actualFiles: string[]
  severity: 'error' | 'warning'
}

// 封面模板
export interface CoverTemplate {
  id: string
  name: string
  archiveNumber: string
  projectName: string
  archiveDate: string
  pageCount: number
  secretLevel: string
  storagePeriod: string
  customFields?: Record<string, string>
}

// 档案项目
export interface ArchiveProject {
  id: string
  name: string
  code: string
  files: ArchiveFile[]
  directories: ArchiveDirectory[]
  numberingRule: NumberingRule
  transferConfig: TransferListConfig
  coverTemplate: CoverTemplate
  createdAt: Date
  updatedAt: Date
}

// 搜索结果
export interface SearchResult {
  fileId: string
  fileName: string
  matchedField: string
  matchedContent: string
  highlight: string
  score: number
}

// 智能分类规则
export interface ClassificationRule {
  id: string
  name: string
  keywords: string[]
  category: string
  priority: number
}

// 动态封面模板
export interface DynamicCoverTemplate {
  id: string
  name: string
  fields: {
    key: string
    label: string
    required: boolean
    type: 'text' | 'date' | 'select'
    options?: string[]
  }[]
}

// 一键成稿配置
export interface DraftConfig {
  projectName: string
  projectCode: string
  startDate: string
  endDate: string
  mainContent: string
  conclusion: string
}

// 文件关联
export interface FileRelation {
  sourceId: string
  targetId: string
  relationType: 'related' | 'updated' | 'supersedes'
}