// @ts-nocheck
/**
 * 本地AI模块 - 使用Transformers.js实现语义搜索和摘要生成
 * 优先使用本地模型，备选Gemini API
 */

import { pipeline, env, FeatureExtractionPipeline } from '@xenova/transformers'

// 配置：允许在浏览器中运行
env.allowLocalModels = false
env.useBrowserCache = true

// 类型定义
export interface SemanticSearchResult {
  fileId: string
  fileName: string
  score: number
  matchedField: string
  snippet: string
}

export interface FileEmbedding {
  fileId: string
  fileName: string
  embedding: number[]
  text: string
  timestamp: number
}

// 模型加载进度回调类型
export type ProgressCallback = (progress: { status: string; progress: number; file?: string }) => void

export interface FileEmbedding {
  fileId: string
  fileName: string
  embedding: number[]
  text: string
  timestamp: number
}

// 状态
let embeddingPipeline: FeatureExtractionPipeline | null = null
let embeddings: FileEmbedding[] = []
let isModelLoading = false
let modelLoadError: string | null = null
let currentProgressCallback: ProgressCallback | null = null

// Gemini API配置
const GEMINI_API_URL = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent'
const GEMINI_DAILY_LIMIT = 1500 // 免费层级每日限制
const GEMINI_MINUTE_LIMIT = 15  // 每分钟限制

// 频率限制状态
let geminiRequestCount = 0
let geminiDailyCount = 0
let lastRequestTime = 0
let lastDailyReset = new Date().toDateString()

// 进度回调
export const setProgressCallback = (callback: ProgressCallback | null) => {
  currentProgressCallback = callback
}

// 检查频率限制
const checkRateLimit = (): { allowed: boolean; reason?: string } => {
  const now = Date.now()
  const today = new Date().toDateString()

  // 重置每日计数
  if (today !== lastDailyReset) {
    geminiDailyCount = 0
    lastDailyReset = today
  }

  // 检查每日限制
  if (geminiDailyCount >= GEMINI_DAILY_LIMIT) {
    return { allowed: false, reason: '已达到每日API调用上限 (1500次/天)' }
  }

  // 检查每分钟限制（滑动窗口）
  if (now - lastRequestTime < 60000 / GEMINI_MINUTE_LIMIT) {
    return { allowed: false, reason: '请求过于频繁，请稍后再试' }
  }

  return { allowed: true }
}

// 记录API调用
const recordApiCall = () => {
  geminiRequestCount++
  geminiDailyCount++
  lastRequestTime = Date.now()
}

// 发送进度更新
const sendProgress = (status: string, progress: number, file?: string) => {
  if (currentProgressCallback) {
    currentProgressCallback({ status, progress, file })
  }
}

// 初始化模型
export const initEmbeddingModel = async (): Promise<boolean> => {
  if (embeddingPipeline) return true
  if (isModelLoading) return false

  isModelLoading = true
  modelLoadError = null

  try {
    sendProgress('准备下载模型...', 0)

    // 使用轻量级Embedding模型：gte-small
    // 这个模型只有67M参数，在浏览器中运行良好
    embeddingPipeline = await pipeline(
      'feature-extraction',
      'Xenova/gte-small',
      {
        device: 'webgpu', // 优先使用WebGPU加速
        progress_callback: (progress: any) => {
          // 计算进度百分比
          let percent = 0
          let status = progress.status || '加载中'

          if (progress.status === 'initiate') {
            status = '开始下载模型文件...'
            percent = 5
          } else if (progress.status === 'progress') {
            const loaded = progress.loaded || 0
            const total = progress.total || 1
            percent = Math.min(5 + (loaded / total) * 85, 90)
            const file = progress.file ? ` (${progress.file})` : ''
            status = `下载中${file}`
          } else if (progress.status === 'done') {
            status = '模型加载完成，准备初始化...'
            percent = 95
          }

          sendProgress(status, Math.round(percent), progress.file)
        }
      }
    )

    sendProgress('模型就绪', 100)
    isModelLoading = false
    return true
  } catch (error: any) {
    // WebGPU不可用时降级到WASM
    try {
      console.log('WebGPU不可用，尝试WASM后端...')
      embeddingPipeline = await pipeline(
        'feature-extraction',
        'Xenova/gte-small',
        { device: 'wasm' }
      )
      isModelLoading = false
      return true
    } catch (wasmError: any) {
      console.error('WASM加载失败:', wasmError)
      modelLoadError = wasmError.message || '模型加载失败'
      isModelLoading = false
      return false
    }
  }
}

// 获取模型加载状态
export const getModelStatus = (): { loading: boolean; error: string | null; ready: boolean } => ({
  loading: isModelLoading,
  error: modelLoadError,
  ready: !!embeddingPipeline
})

// 生成文本Embedding
const generateEmbedding = async (text: string): Promise<number[] | null> => {
  if (!embeddingPipeline) {
    const loaded = await initEmbeddingModel()
    if (!loaded) return null
  }

  try {
    const result = await embeddingPipeline!(text, {
      pooling: 'mean',
      normalize: true
    })
    return Array.from(result.data)
  } catch (error) {
    console.error('生成Embedding失败:', error)
    return null
  }
}

// 计算余弦相似度
const cosineSimilarity = (a: number[], b: number[]): number => {
  if (a.length !== b.length) return 0

  let dotProduct = 0
  let normA = 0
  let normB = 0

  for (let i = 0; i < a.length; i++) {
    dotProduct += a[i] * b[i]
    normA += a[i] * a[i]
    normB += b[i] * b[i]
  }

  return dotProduct / (Math.sqrt(normA) * Math.sqrt(normB))
}

// 为文件生成Embedding并存储
export const generateFileEmbedding = async (
  fileId: string,
  fileName: string,
  content: string
): Promise<boolean> => {
  const text = `${fileName} ${content}`.substring(0, 512) // 限制长度
  const embedding = await generateEmbedding(text)

  if (!embedding) return false

  // 移除旧embedding（如果存在）
  embeddings = embeddings.filter(e => e.fileId !== fileId)

  // 添加新embedding
  embeddings.push({
    fileId,
    fileName,
    embedding,
    text,
    timestamp: Date.now()
  })

  return true
}

// 语义搜索
export const semanticSearch = async (
  query: string,
  topK: number = 10
): Promise<SemanticSearchResult[]> => {
  const queryEmbedding = await generateEmbedding(query)
  if (!queryEmbedding) {
    // 如果本地模型不可用，尝试使用Gemini API
    return await semanticSearchWithGemini(query, topK)
  }

  // 计算相似度
  const results = embeddings.map(file => ({
    ...file,
    score: cosineSimilarity(queryEmbedding, file.embedding)
  }))

  // 排序并返回TopK
  return results
    .sort((a, b) => b.score - a.score)
    .slice(0, topK)
    .map(r => ({
      fileId: r.fileId,
      fileName: r.fileName,
      score: r.score,
      matchedField: '语义相似',
      snippet: r.text.substring(0, 100) + '...'
    }))
}

// 使用Gemini API进行语义搜索（备选方案）
const semanticSearchWithGemini = async (
  query: string,
  topK: number
): Promise<SemanticSearchResult[]> => {
  const rateLimit = checkRateLimit()
  if (!rateLimit.allowed) {
    console.warn(rateLimit.reason)
    return []
  }

  try {
    // 构建上下文
    const context = embeddings.slice(0, 50).map(e =>
      `文件: ${e.fileName}\n内容摘要: ${e.text}`
    ).join('\n\n')

    const apiKey = localStorage.getItem('gemini_api_key')
    if (!apiKey) {
      console.warn('未配置Gemini API Key')
      return []
    }

    const response = await fetch(
      `${GEMINI_API_URL}?key=${apiKey}`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [{
            parts: [{
              text: `你是一个档案检索助手。用户查询: "${query}"

根据以下档案文件，找出最相关的文件，并按相关度排序返回JSON数组格式：
${context}

只返回JSON数组，格式：[{"fileId":"xxx","fileName":"xxx","score":0.95,"reason":"xxx"}]
只返回最多${topK}个结果。`
            }]
          }],
          generationConfig: {
            temperature: 0.3,
            maxOutputTokens: 2048
          }
        })
      }
    )

    recordApiCall()

    if (!response.ok) {
      throw new Error(`API错误: ${response.status}`)
    }

    const data = await response.json()
    const resultText = data.candidates?.[0]?.content?.parts?.[0]?.text || '[]'

    // 尝试解析JSON
    try {
      const parsed = JSON.parse(resultText)
      return parsed.map((item: any) => ({
        fileId: item.fileId,
        fileName: item.fileName,
        score: item.score,
        matchedField: 'Gemini语义分析',
        snippet: item.reason || ''
      }))
    } catch {
      return []
    }
  } catch (error) {
    console.error('Gemini搜索失败:', error)
    return []
  }
}

// 生成摘要（本地）
export const generateLocalSummary = async (
  text: string,
  maxLength: number = 200
): Promise<string | null> => {
  // 简单的抽取式摘要：提取关键句子
  const sentences = text.split(/[。！？\n]+/).filter(s => s.trim())

  if (sentences.length === 0) return null
  if (sentences.length <= 3) return sentences.join('。') + '。'

  // 选择包含关键词的句子
  const keywords = ['项目', '工程', '合同', '验收', '完成', '施工', '设计', '财务']
  const scored = sentences.map(s => {
    const score = keywords.filter(kw => s.includes(kw)).length
    return { text: s, score }
  })

  scored.sort((a, b) => b.score - a.score)

  // 取前3个高分句子
  const selected = scored.slice(0, 3).map(s => s.text)
  let summary = selected.join('。')

  if (summary.length > maxLength) {
    summary = summary.substring(0, maxLength - 3) + '...'
  }

  return summary + '。'
}

// 生成摘要（Gemini API备选）
export const generateSummaryWithGemini = async (
  text: string,
  maxLength: number = 200
): Promise<string | null> => {
  const rateLimit = checkRateLimit()
  if (!rateLimit.allowed) {
    return generateLocalSummary(text, maxLength) // 降级到本地摘要
  }

  try {
    const apiKey = localStorage.getItem('gemini_api_key')
    if (!apiKey) {
      return generateLocalSummary(text, maxLength)
    }

    const truncatedText = text.substring(0, 4000) // 限制输入长度

    const response = await fetch(
      `${GEMINI_API_URL}?key=${apiKey}`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [{
            parts: [{
              text: `请为以下档案内容生成简洁摘要，不超过${maxLength}个字符：

${truncatedText}

只返回摘要内容，不要其他解释。`
            }]
          }],
          generationConfig: {
            temperature: 0.3,
            maxOutputTokens: maxLength * 2
          }
        })
      }
    )

    recordApiCall()

    if (!response.ok) {
      throw new Error(`API错误: ${response.status}`)
    }

    const data = await response.json()
    return data.candidates?.[0]?.content?.parts?.[0]?.text || null
  } catch (error) {
    console.error('Gemini摘要生成失败:', error)
    return generateLocalSummary(text, maxLength) // 降级
  }
}

// 智能摘要生成（优先本地，降级到API）
export const generateSmartSummary = async (
  text: string,
  maxLength: number = 200
): Promise<string | null> => {
  // 先尝试本地生成
  const localSummary = await generateLocalSummary(text, maxLength)
  if (localSummary) return localSummary

  // 降级到API
  return generateSummaryWithGemini(text, maxLength)
}

// 提取关键词
export const extractKeywords = async (
  text: string,
  topK: number = 5
): Promise<string[]> => {
  // 简单的TF-IDF风格关键词提取
  const words = text.split(/[\s,，。、；""''（）()]+/)
    .filter(w => w.length >= 2 && w.length <= 10)

  // 停用词
  const stopWords = new Set([
    '这个', '那个', '什么', '如何', '可以', '已经', '但是', '因为', '所以',
    '如果', '或者', '而且', '就是', '不是', '没有', '我们', '你们', '他们',
    '的是', '在', '的', '了', '和', '是', '有', '我', '你', '他', '她', '它'
  ])

  const filtered = words.filter(w => !stopWords.has(w))

  // 词频统计
  const freq: { [key: string]: number } = {}
  filtered.forEach(w => {
    freq[w] = (freq[w] || 0) + 1
  })

  // 排序并返回TopK
  return Object.entries(freq)
    .sort((a, b) => b[1] - a[1])
    .slice(0, topK)
    .map(([word]) => word)
}

// 清除所有embedding
export const clearAllEmbeddings = () => {
  embeddings = []
}

// 获取统计信息
export const getEmbeddingsStats = (): { count: number; oldest: number | null; newest: number | null } => {
  if (embeddings.length === 0) {
    return { count: 0, oldest: null, newest: null }
  }

  const timestamps = embeddings.map(e => e.timestamp)
  return {
    count: embeddings.length,
    oldest: Math.min(...timestamps),
    newest: Math.max(...timestamps)
  }
}

// 获取Gemini API使用统计
export const getGeminiUsageStats = (): { daily: number; dailyLimit: number; minuteLimit: number; canUse: boolean } => {
  const today = new Date().toDateString()
  if (today !== lastDailyReset) {
    geminiDailyCount = 0
    lastDailyReset = today
  }

  return {
    daily: geminiDailyCount,
    dailyLimit: GEMINI_DAILY_LIMIT,
    minuteLimit: GEMINI_MINUTE_LIMIT,
    canUse: geminiDailyCount < GEMINI_DAILY_LIMIT
  }
}

// 设置Gemini API Key
export const setGeminiApiKey = (key: string) => {
  localStorage.setItem('gemini_api_key', key)
}

// 获取Gemini API Key状态
export const hasGeminiApiKey = (): boolean => {
  return !!localStorage.getItem('gemini_api_key')
}