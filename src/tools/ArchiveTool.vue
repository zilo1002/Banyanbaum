<template>
  <div class="tb-tool">
    <p class="muted">正文在本机浏览器内提取著录，不上传服务器。题名/文号/日期/单位从正文提取，提取不到留空，请人工核对。</p>

    <div class="tabs">
      <button :class="{ active: tab === 'files' }" @click="tab = 'files'">文件管理</button>
      <button :class="{ active: tab === 'dirs' }" @click="tab = 'dirs'">目录</button>
      <button :class="{ active: tab === 'config' }" @click="tab = 'config'">配置</button>
      <button :class="{ active: tab === 'analysis' }" @click="tab = 'analysis'">分析检测</button>
      <button :class="{ active: tab === 'export' }" @click="tab = 'export'">导出</button>
    </div>

    <!-- 文件管理 -->
    <template v-if="tab === 'files'">
      <div class="upload-area" :class="{ dragover }" @click="fileInput?.click()"
        @drop.prevent="onDrop" @dragover.prevent="dragover = true" @dragleave.prevent="dragover = false">
        <input ref="fileInput" type="file" multiple hidden @change="onSelect">
        <p class="upload-title">{{ processing ? `正在提取正文… ${progress}%` : '点击或拖拽档案文件到此处' }}</p>
        <p class="upload-hint">docx/xlsx/txt 直接读正文，PDF 读文字层，扫描件与图片走 OCR</p>
      </div>
      <div class="row wrap gap">
        <button class="btn" @click="folderInput?.click()">上传文件夹</button>
        <input ref="folderInput" type="file" webkitdirectory hidden @change="onSelect">
        <span class="muted">共 {{ files.length }} 个文件，{{ withTextCount }} 个已提取正文</span>
        <span class="spacer"></span>
        <button v-if="files.length" class="btn danger" @click="clearAll">清空全部</button>
      </div>

      <div v-if="files.length" class="row wrap gap">
        <button class="btn" @click="autoNumbering">自动编号</button>
        <button class="btn" @click="autoSort">自动排序</button>
        <button class="btn" @click="integrityCheck">完整性检查</button>
        <button class="btn" @click="checkMissing">缺项检查</button>
      </div>
      <div v-if="integrity" class="result-box">
        完整性：共 {{ integrity.total }} 个，完整 {{ integrity.complete }} 个，待完善 {{ integrity.missing }} 个
        <ul v-if="integrity.suggestions.length"><li v-for="(s, i) in integrity.suggestions" :key="i">{{ s }}</li></ul>
      </div>
      <div v-if="missingItems.length" class="result-box">
        <div v-for="(m, i) in missingItems" :key="i">
          {{ m.severity === 'error' ? '❌' : '⚠️' }} {{ m.directoryName }}：{{ m.expectedFiles.join('；') }}
          <span v-if="m.actualFiles.length">（现有：{{ m.actualFiles.join('、') }}）</span>
        </div>
      </div>

      <div v-for="f in files" :key="f.id" class="file-card">
        <div class="row wrap gap">
          <strong class="file-name">{{ f.name }}</strong>
          <span class="muted">{{ formatSize(f.size) }}</span>
          <span class="tag">{{ f.path || '/未分类' }}</span>
          <span v-if="f.archiveNumber" class="tag">{{ f.archiveNumber }}</span>
          <span class="tag" :class="{ warn: !f.contentText }">
            {{ f.contentText ? '已提取正文' : '未提取到正文' }} · 分类置信度 {{ Math.round((f.confidence || 0) * 100) }}%
          </span>
          <span class="spacer"></span>
          <button class="btn small danger" @click="removeFile(f.id)">删除</button>
        </div>
        <p v-if="f.extractNote" class="warn-text">{{ f.extractNote }}</p>
        <div class="meta-grid">
          <label>题名 <input v-model="f.metadata.title" placeholder="从正文提取（可改）"></label>
          <label>文号 <input v-model="f.metadata.docNumber" placeholder="提取不到留空"></label>
          <label>日期 <input v-model="f.metadata.date" placeholder="YYYY-MM-DD"></label>
          <label>形成单位 <input v-model="f.metadata.department" placeholder="提取不到留空"></label>
          <label>归档路径 <input v-model="f.path" placeholder="/立项文件"></label>
        </div>
        <label class="summary-label">摘要（从正文摘录，可改）
          <textarea v-model="f.summary" rows="2"></textarea>
        </label>
        <div v-if="f.keywords?.length" class="row wrap gap">
          <span class="muted">关键词：</span>
          <span v-for="kw in f.keywords" :key="kw" class="tag">{{ kw }}</span>
        </div>
        <div v-if="relatedOf(f).length" class="muted">
          自动关联：{{ relatedOf(f).slice(0, 5).map(r => r.name).join('、') }}
          <span v-if="relatedOf(f).length > 5">等 {{ relatedOf(f).length }} 个</span>
        </div>
        <details v-if="f.contentText">
          <summary class="muted">查看提取正文（前 2000 字）</summary>
          <pre class="content-preview">{{ f.contentText.slice(0, 2000) }}</pre>
        </details>
      </div>
      <p v-if="!files.length" class="muted">暂无文件，先上传档案文件。</p>
    </template>

    <!-- 目录 -->
    <template v-if="tab === 'dirs'">
      <div v-for="d in directories" :key="d.id" class="file-card">
        <div class="row wrap gap">
          <strong>{{ d.name }}</strong>
          <span class="tag">{{ d.path }}</span>
          <span v-if="d.required" class="tag warn">必备</span>
          <span class="muted">{{ files.filter(f => f.path === d.path).length }} 个文件</span>
          <span class="spacer"></span>
          <button class="btn small danger" @click="directories = directories.filter(x => x.id !== d.id)">删除目录</button>
        </div>
        <p class="muted">{{ d.description }}</p>
        <ul v-if="files.some(f => f.path === d.path)" class="plain-list">
          <li v-for="f in files.filter(f => f.path === d.path)" :key="f.id">{{ f.name }}</li>
        </ul>
      </div>
      <div class="row wrap gap">
        <input v-model="newDir.name" placeholder="新目录名称">
        <input v-model="newDir.path" placeholder="路径，如 /合同文件">
        <label class="check"><input type="checkbox" v-model="newDir.required"> 必备</label>
        <button class="btn" @click="addDirectory">添加目录</button>
      </div>
    </template>

    <!-- 配置 -->
    <template v-if="tab === 'config'">
      <fieldset>
        <legend>编号规则</legend>
        <div class="meta-grid">
          <label>前缀 <input v-model="numberingRule.prefix"></label>
          <label>分类代码 <input v-model="numberingRule.categoryCode"></label>
          <label>分隔符 <input v-model="numberingRule.separator"></label>
          <label>起始号 <input v-model.number="numberingRule.startNumber" type="number" min="1"></label>
          <label>序号位数 <input v-model.number="numberingRule.numberPadding" type="number" min="1" max="8"></label>
        </div>
        <p class="muted">示例：{{ archiveNumberExample }}</p>
      </fieldset>
      <fieldset>
        <legend>移交清单</legend>
        <div class="meta-grid">
          <label>项目名称 <input v-model="transferConfig.projectName"></label>
          <label>项目编号 <input v-model="transferConfig.projectCode"></label>
          <label>归档单位 <input v-model="transferConfig.archiveUnit"></label>
          <label>接收单位 <input v-model="transferConfig.receiveUnit"></label>
          <label>移交日期 <input v-model="transferConfig.transferDate" type="date"></label>
        </div>
      </fieldset>
      <fieldset>
        <legend>案卷封面</legend>
        <div class="meta-grid">
          <label>案卷题名 <input v-model="coverTemplate.name"></label>
          <label>案卷号 <input v-model="coverTemplate.archiveNumber" placeholder="留空按编号规则生成"></label>
          <label>归档日期 <input v-model="coverTemplate.archiveDate" type="date"></label>
          <label>密级
            <select v-model="coverTemplate.secretLevel">
              <option>普通</option><option>秘密</option><option>机密</option><option>绝密</option>
            </select>
          </label>
          <label>保管期限
            <select v-model="coverTemplate.storagePeriod">
              <option>永久</option><option>长期(30年)</option><option>短期(10年)</option>
            </select>
          </label>
        </div>
      </fieldset>
    </template>

    <!-- 分析检测 -->
    <template v-if="tab === 'analysis'">
      <fieldset>
        <legend>全文搜索（文件名/著录/正文）</legend>
        <div class="row wrap gap">
          <input v-model="searchQuery" placeholder="输入关键词" @keydown.enter="runSearch">
          <button class="btn" @click="runSearch">搜索</button>
        </div>
        <div v-for="(r, i) in searchResults" :key="i" class="result-line">
          《{{ r.fileName }}》<span class="tag">{{ r.matchedField }}</span> {{ r.matchedContent }}
        </div>
        <p v-if="searchDone && !searchResults.length" class="muted">没找到相关内容。</p>
      </fieldset>

      <fieldset>
        <legend>语义搜索（本地向量模型，可选 Gemini）</legend>
        <div class="row wrap gap">
          <button class="btn" :disabled="modelLoading" @click="initSemantic">
            {{ modelReady ? '模型已就绪，重新生成索引' : modelLoading ? `加载模型中… ${modelProgress}%` : '加载语义模型' }}
          </button>
          <span v-if="modelError" class="warn-text">{{ modelError }}</span>
        </div>
        <div class="row wrap gap">
          <input v-model="geminiKey" type="password" placeholder="Gemini API Key（可选，存本机）">
          <button class="btn" @click="saveGeminiKey">保存 Key</button>
          <span v-if="hasKey" class="muted">已配置</span>
        </div>
        <div class="row wrap gap">
          <input v-model="semanticQuery" placeholder="用自然语言描述，如：找所有关于项目验收的文件" class="grow"
            @keydown.enter="runSemantic">
          <button class="btn" :disabled="semanticBusy" @click="runSemantic">语义搜索</button>
        </div>
        <div v-for="(r, i) in semanticResults" :key="i" class="result-line">
          《{{ r.fileName }}》<span class="tag">相似度 {{ Math.round(r.score * 100) }}%</span> {{ r.snippet }}
        </div>
      </fieldset>

      <fieldset>
        <legend>档案问答（正文检索，找不到会直说）</legend>
        <div class="qa-box">
          <div v-for="(m, i) in qaMessages" :key="i" class="qa-msg" :class="m.role">{{ m.text }}</div>
        </div>
        <div class="row wrap gap">
          <input v-model="qaInput" placeholder="输入关键词或问题" class="grow" @keydown.enter="ask">
          <button class="btn" @click="ask">发送</button>
        </div>
      </fieldset>

      <fieldset>
        <legend>敏感信息筛查（扫正文与文件名）</legend>
        <div class="row wrap gap">
          <label class="check"><input type="checkbox" v-model="scanOpts.personal"> 个人隐私</label>
          <label class="check"><input type="checkbox" v-model="scanOpts.commercial"> 商业机密</label>
          <label class="check"><input type="checkbox" v-model="scanOpts.state"> 国家秘密</label>
          <label class="check"><input type="checkbox" v-model="scanOpts.ip"> 知识产权</label>
          <button class="btn" @click="runSensitiveScan">开始筛查</button>
        </div>
        <p v-if="scanDone" class="muted">{{ sensitiveResults.length ? `检出 ${sensitiveResults.length} 处` : '未检出敏感信息' }}</p>
        <div v-for="(r, i) in sensitiveResults" :key="i" class="result-line">
          《{{ r.fileName }}》<span class="tag warn">{{ r.type }}</span> {{ r.content }}
        </div>
      </fieldset>

      <fieldset>
        <legend>四性检测</legend>
        <div class="row wrap gap">
          <button class="btn" @click="fourChar('authenticity')">真实性</button>
          <button class="btn" @click="fourChar('integrity')">完整性</button>
          <button class="btn" @click="fourChar('usability')">可用性</button>
          <button class="btn" @click="fourChar('security')">安全性</button>
          <button class="btn" @click="fourCharAll">全部检测</button>
        </div>
        <div v-for="(r, i) in fourCharResults" :key="i" class="result-line">
          {{ r.passed ? '✅' : '⚠️' }} {{ r.type }}：{{ r.details }}
        </div>
      </fieldset>

      <fieldset>
        <legend>合同 / 会议 / 报告（从正文提取）</legend>
        <div class="row wrap gap">
          <button class="btn" @click="runContract">提取合同信息</button>
          <button class="btn" @click="runMeeting">整理会议纪要</button>
          <button class="btn" @click="runWorkReport">生成工作报告</button>
          <button class="btn" @click="runAnomalies">识别异常数据</button>
          <button class="btn" @click="runSummaryNote">生成汇总说明</button>
          <button class="btn" @click="runQuality">质量审查报告</button>
          <button class="btn" @click="runGraph">知识图谱</button>
        </div>
        <div v-if="contractInfo" class="result-box">
          <div>甲方：{{ contractInfo.partyA }}</div>
          <div>乙方：{{ contractInfo.partyB }}</div>
          <div>金额：{{ contractInfo.amount }}　日期：{{ contractInfo.date }}</div>
          <div>摘要：{{ contractInfo.content }}</div>
        </div>
        <p v-else-if="contractTried" class="muted">没找到带正文的合同文件，或正文里没有甲方/乙方信息。</p>
        <div v-if="meetingNotes" class="result-box">
          <div>日期：{{ meetingNotes.date || '未提取到' }}</div>
          <div>参会：{{ meetingNotes.attendees.join('、') || '未提取到' }}</div>
          <div v-if="meetingNotes.decisions.length">决议：<ul><li v-for="(d, i) in meetingNotes.decisions" :key="i">{{ d }}</li></ul></div>
          <div v-if="meetingNotes.actions.length">待办：<ul>
            <li v-for="(a, i) in meetingNotes.actions" :key="i">{{ a.task }}<span v-if="a.deadline">（{{ a.deadline }}）</span></li>
          </ul></div>
        </div>
        <p v-else-if="meetingTried" class="muted">没找到带正文的会议文件。</p>
        <div v-if="workReport" class="result-box">
          <strong>{{ workReport.title }}</strong>（{{ workReport.period }}）
          <p>{{ workReport.summary }}</p>
          <ul><li v-for="(hl, i) in workReport.highlights" :key="i">{{ hl }}</li></ul>
          <button class="btn small" @click="downloadWorkReport">下载 Word</button>
        </div>
        <div v-if="anomalies.length" class="result-box">
          <div v-for="(a, i) in anomalies" :key="i">⚠️ {{ a.field }}：{{ a.value }}（期望：{{ a.expected }}，严重程度 {{ a.severity }}）</div>
        </div>
        <p v-else-if="anomalyTried" class="muted">未发现异常。</p>
        <div v-if="summaryNote" class="result-box">
          <pre class="content-preview">{{ summaryNote }}</pre>
          <button class="btn small" @click="downloadSummaryNote">下载 Word</button>
        </div>
        <div v-if="quality" class="result-box">
          <div>综合分：{{ quality.score }}</div>
          <div v-for="m in quality.metrics" :key="m.name">{{ m.name }}：{{ m.value }}（{{ Math.round(m.percent) }}%）</div>
          <ul><li v-for="(s, i) in quality.suggestions" :key="i">{{ s }}</li></ul>
        </div>
        <div v-if="graph" class="result-box">
          <div>分类节点：{{ graph.nodes.map(n => `${n.label}(${n.count})`).join('、') || '无' }}</div>
          <div>共享关键词关联：{{ graph.edges.map(e => `${e.source.replace('/', '')}—${e.target.replace('/', '')}`).join('；') || '无' }}</div>
        </div>
      </fieldset>
    </template>

    <!-- 导出 -->
    <template v-if="tab === 'export'">
      <div class="row wrap gap">
        <button class="btn primary" :disabled="!files.length" @click="exportTransferList">导出移交清单</button>
        <button class="btn" @click="exportCover">导出案卷封面</button>
        <button class="btn" :disabled="!files.length" @click="exportAll">导出档案包（目录+封面+清单）</button>
      </div>
      <fieldset>
        <legend>一键成稿（归档说明）</legend>
        <div class="meta-grid">
          <label>项目名称 <input v-model="draft.projectName"></label>
          <label>项目编号 <input v-model="draft.projectCode"></label>
          <label>开始日期 <input v-model="draft.startDate" type="date"></label>
          <label>结束日期 <input v-model="draft.endDate" type="date"></label>
        </div>
        <label class="summary-label">主要内容（留空自动按分类生成）
          <textarea v-model="draft.mainContent" rows="5"></textarea>
        </label>
        <label class="summary-label">结论（留空自动生成）
          <textarea v-model="draft.conclusion" rows="3"></textarea>
        </label>
        <div class="row wrap gap">
          <button class="btn" @click="generateDraft">自动生成内容</button>
          <button class="btn primary" @click="downloadDraft">下载归档说明 Word</button>
        </div>
      </fieldset>
    </template>
    <p v-if="msg" class="msg">{{ msg }}</p>
  </div>
</template>

<script setup>
import { ref, reactive, computed, onMounted, watch } from 'vue'
import * as XLSX from 'xlsx'
import { Document, Packer, Paragraph, TextRun, HeadingLevel } from 'docx'
import localforage from 'localforage'
import {
  extractText, analyzeContent, extractContract, parseMeeting, answerFromArchives,
} from '../lib/archiveExtract.js'
import {
  initEmbeddingModel, generateFileEmbedding, semanticSearch,
  setGeminiApiKey, hasGeminiApiKey, setProgressCallback, clearAllEmbeddings,
} from '../lib/archiveLocalAI.js'

const tab = ref('files')
const fileInput = ref(null)
const folderInput = ref(null)
const dragover = ref(false)
const processing = ref(false)
const progress = ref(0)
const msg = ref('')
const files = ref([])
const integrity = ref(null)
const missingItems = ref([])

const defaultDirectories = () => ([
  { id: '1', name: '项目立项文件', path: '/立项文件', required: true, description: '项目可行性研究报告、批复等' },
  { id: '2', name: '设计文件', path: '/设计文件', required: true, description: '设计方案、施工图等' },
  { id: '3', name: '施工文件', path: '/施工文件', required: true, description: '施工日志、监理记录等' },
  { id: '4', name: '竣工文件', path: '/竣工文件', required: true, description: '竣工验收报告、结算书等' },
  { id: '5', name: '财务文件', path: '/财务文件', required: false, description: '财务报表、审计报告等' },
  { id: '6', name: '照片声像', path: '/照片声像', required: false, description: '工程照片、录像等' },
])
const directories = ref(defaultDirectories())
const newDir = reactive({ name: '', path: '', required: false })

const CLASS_RULES = [
  { id: '1', keywords: ['立项', '可研', '批复', '申请', '核准'], category: '/立项文件' },
  { id: '2', keywords: ['设计', '图纸', '概算', '变更'], category: '/设计文件' },
  { id: '3', keywords: ['施工', '监理', '日志', '进度', '质量', '安全'], category: '/施工文件' },
  { id: '4', keywords: ['竣工', '验收', '结算', '决算', '备案', '移交'], category: '/竣工文件' },
  { id: '5', keywords: ['财务', '会计', '票据', '审计', '成本', '投资'], category: '/财务文件' },
  { id: '6', keywords: ['照片', '录像', '影像', '图片', '视频'], category: '/照片声像' },
]

const numberingRule = reactive({
  prefix: 'DA', separator: '-', categoryCode: '01', startNumber: 1, numberPadding: 4,
})
const transferConfig = reactive({
  projectName: '', projectCode: '', archiveUnit: '', receiveUnit: '',
  transferDate: new Date().toISOString().split('T')[0],
})
const coverTemplate = reactive({
  name: '标准案卷封面', archiveNumber: '', archiveDate: '',
  secretLevel: '普通', storagePeriod: '永久',
})
const draft = reactive({ projectName: '', projectCode: '', startDate: '', endDate: '', mainContent: '', conclusion: '' })

const withTextCount = computed(() => files.value.filter(f => f.contentText).length)
const archiveNumberExample = computed(() =>
  `${numberingRule.prefix}-${new Date().getFullYear()}-${numberingRule.categoryCode}-${String(numberingRule.startNumber).padStart(numberingRule.numberPadding, '0')}`)
const formatSize = (b) => b < 1024 ? `${b} B`
  : b < 1048576 ? `${(b / 1024).toFixed(1)} KB` : `${(b / 1048576).toFixed(1)} MB`
const relatedOf = (file) => files.value.filter(f => f.id !== file.id &&
  ((f.path && f.path === file.path && f.path !== '/未分类') ||
   (f.keywords || []).some(kw => (file.keywords || []).includes(kw))))

// 本地持久化（IndexedDB）：档案列表/目录/配置，刷新不丢；原文件本体不存
localforage.config({ name: 'banyanbaum-archive-tool', storeName: 'state' })
const hydrated = ref(false)
onMounted(async () => {
  try {
    const saved = await localforage.getItem('archive-state-v1')
    if (saved) {
      if (Array.isArray(saved.files)) files.value = saved.files
      if (Array.isArray(saved.directories) && saved.directories.length) directories.value = saved.directories
      Object.assign(numberingRule, saved.numberingRule || {})
      Object.assign(transferConfig, saved.transferConfig || {})
      Object.assign(coverTemplate, saved.coverTemplate || {})
    }
  } catch { /* 读不到就用默认 */ }
  hydrated.value = true
  hasKey.value = hasGeminiApiKey()
})
let saveTimer = null
watch([files, directories, numberingRule, transferConfig, coverTemplate], () => {
  if (!hydrated.value) return
  clearTimeout(saveTimer)
  saveTimer = setTimeout(() => {
    localforage.setItem('archive-state-v1', JSON.parse(JSON.stringify({
      files: files.value.map(f => ({ ...f, contentText: f.contentText?.slice(0, 50000) })),
      directories: directories.value, numberingRule, transferConfig, coverTemplate,
    }))).catch(() => {})
  }, 500)
}, { deep: true })

async function addFiles(list) {
  const selected = [...list]
  if (!selected.length) return
  processing.value = true
  progress.value = 0
  for (let i = 0; i < selected.length; i++) {
    const raw = selected[i]
    const { text, note, pages } = await extractText(raw)
    const a = analyzeContent(raw.name, text, CLASS_RULES)
    files.value.push({
      id: Math.random().toString(36).slice(2, 11),
      name: raw.name, size: raw.size,
      path: a.category,
      archiveNumber: '',
      contentText: text || undefined,
      extractNote: note || undefined,
      summary: a.summary,
      keywords: a.keywords,
      confidence: a.confidence,
      metadata: {
        title: a.title, docNumber: a.docNumber, date: a.date,
        department: a.department, author: a.author, pages,
      },
    })
    progress.value = Math.round((i + 1) / selected.length * 100)
  }
  processing.value = false
  if (modelReady.value) await indexEmbeddings()
}
const onSelect = (e) => { addFiles(e.target.files); e.target.value = '' }
const onDrop = (e) => { dragover.value = false; addFiles(e.dataTransfer.files) }
const removeFile = (id) => { files.value = files.value.filter(f => f.id !== id) }
function clearAll() {
  if (!confirm('确定清空全部档案记录吗？本地保存的也会一起清掉。')) return
  files.value = []
  integrity.value = null
  missingItems.value = []
  clearAllEmbeddings()
}
function addDirectory() {
  if (!newDir.name.trim()) { msg.value = '先填目录名称'; return }
  const path = newDir.path.trim() || `/${newDir.name.trim()}`
  directories.value.push({
    id: Math.random().toString(36).slice(2, 10),
    name: newDir.name.trim(), path: path.startsWith('/') ? path : `/${path}`,
    required: newDir.required, description: '',
  })
  newDir.name = ''; newDir.path = ''; newDir.required = false
}

function autoNumbering() {
  const byPath = {}
  files.value.forEach(f => {
    const path = f.path || '/未分类'
    byPath[path] = byPath[path] || []
    byPath[path].push(f)
  })
  Object.entries(byPath).forEach(([path, list], pathIndex) => {
    list.forEach((f, i) => {
      f.archiveNumber = `${numberingRule.prefix}-${new Date().getFullYear()}-` +
        `${String(pathIndex + 1).padStart(2, '0')}${numberingRule.separator}` +
        `${String(numberingRule.startNumber + i).padStart(numberingRule.numberPadding, '0')}`
    })
  })
  msg.value = '已按分类自动编号'
}
function autoSort() {
  files.value = [...files.value].sort((a, b) =>
    (a.path || '/未分类').localeCompare(b.path || '/未分类', 'zh-CN') ||
    a.name.localeCompare(b.name, 'zh-CN'))
  msg.value = '已按分类和文件名排序'
}
function integrityCheck() {
  const suggestions = []
  let complete = 0
  files.value.forEach(f => {
    if (f.archiveNumber && f.path && f.path !== '/未分类') complete++
    else {
      if (!f.archiveNumber) suggestions.push(`${f.name} 缺少案卷号`)
      if (!f.path || f.path === '/未分类') suggestions.push(`${f.name} 未分类`)
    }
  })
  integrity.value = {
    total: files.value.length, complete,
    missing: files.value.length - complete, suggestions,
  }
}
function checkMissing() {
  missingItems.value = directories.value.filter(d => d.required)
    .map(d => ({ dir: d, list: files.value.filter(f => f.path === d.path) }))
    .filter(({ list }) => list.length < 2)
    .map(({ dir, list }) => ({
      directoryName: dir.name,
      expectedFiles: [list.length === 0 ? '请添加相关文件' : '建议至少 2 份文件'],
      actualFiles: list.map(f => f.name),
      severity: list.length === 0 ? 'error' : 'warning',
    }))
  if (!missingItems.value.length) msg.value = '必备目录文件齐全'
}

// ---------- 分析检测 ----------
const searchQuery = ref('')
const searchResults = ref([])
const searchDone = ref(false)
function runSearch() {
  const q = searchQuery.value.trim().toLowerCase()
  searchDone.value = true
  if (!q) { searchResults.value = []; return }
  const results = []
  files.value.forEach(f => {
    if (f.name.toLowerCase().includes(q)) {
      results.push({ fileName: f.name, matchedField: '文件名', matchedContent: f.name, score: 100 })
    }
    const meta = [['题名', f.metadata.title], ['文号', f.metadata.docNumber],
      ['形成单位', f.metadata.department], ['分类', f.path]]
    meta.forEach(([label, v]) => {
      if (v && String(v).toLowerCase().includes(q)) {
        results.push({ fileName: f.name, matchedField: label, matchedContent: v, score: 80 })
      }
    })
    if (f.contentText && f.contentText.toLowerCase().includes(q)) {
      const idx = f.contentText.toLowerCase().indexOf(q)
      results.push({
        fileName: f.name, matchedField: '正文', score: 60,
        matchedContent: f.contentText.slice(Math.max(0, idx - 30), idx + q.length + 50).replace(/\s+/g, ' '),
      })
    }
  })
  searchResults.value = results.sort((a, b) => b.score - a.score)
}

const modelReady = ref(false)
const modelLoading = ref(false)
const modelProgress = ref(0)
const modelError = ref('')
const geminiKey = ref('')
const hasKey = ref(false)
const semanticQuery = ref('')
const semanticResults = ref([])
const semanticBusy = ref(false)
async function indexEmbeddings() {
  clearAllEmbeddings()
  for (const f of files.value) {
    await generateFileEmbedding(f.id, f.name,
      [f.name, f.metadata.title || '', (f.contentText || '').slice(0, 3000)].join(' '))
  }
}
async function initSemantic() {
  modelLoading.value = true
  modelError.value = ''
  setProgressCallback((p) => { modelProgress.value = Math.round(p.progress || 0) })
  const ok = await initEmbeddingModel()
  setProgressCallback(null)
  modelLoading.value = false
  modelReady.value = ok
  if (ok) await indexEmbeddings()
  else modelError.value = '模型加载失败（需联网下载模型），可改用全文搜索或配置 Gemini Key'
}
function saveGeminiKey() {
  if (!geminiKey.value.trim()) return
  setGeminiApiKey(geminiKey.value.trim())
  geminiKey.value = ''
  hasKey.value = true
  msg.value = 'Gemini Key 已存本机'
}
async function runSemantic() {
  if (!semanticQuery.value.trim()) return
  if (!modelReady.value && !hasKey.value) {
    msg.value = '先加载语义模型，或配置 Gemini Key'
    return
  }
  semanticBusy.value = true
  try {
    semanticResults.value = await semanticSearch(semanticQuery.value, 10)
  } catch (e) {
    msg.value = `语义搜索失败：${e.message || e}`
  }
  semanticBusy.value = false
}

const qaMessages = ref([{ role: 'bot', text: '您好！我会在已上传文件的正文里帮您找内容，找不到会直说。' }])
const qaInput = ref('')
function ask() {
  const q = qaInput.value.trim()
  if (!q) return
  qaInput.value = ''
  qaMessages.value.push({ role: 'user', text: q })
  qaMessages.value.push({ role: 'bot', text: answerFromArchives(files.value, q) })
}

const scanOpts = reactive({ personal: true, commercial: true, state: true, ip: true })
const sensitiveResults = ref([])
const scanDone = ref(false)
function performSensitiveScan(list, options) {
  const results = []
  const patterns = [
    ['个人隐私-身份证', /\b\d{17}[\dXx]\b/g],
    ['个人隐私-手机', /\b1[3-9]\d{9}\b/g],
    ['个人隐私-银行卡', /\b\d{16,19}\b/g],
    ['个人隐私-邮箱', /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g],
  ]
  list.forEach(f => {
    const text = [f.name, f.metadata.title || '', f.contentText || ''].join(' ')
    if (options.personal) {
      patterns.forEach(([type, pat]) => {
        const m = text.match(pat)
        if (m) results.push({ fileName: f.name, type, content: `检测到 ${m.length} 处` })
      })
      if (/身份证|户口|个人信息|证件/.test(f.name)) {
        results.push({ fileName: f.name, type: '个人隐私', content: '文件名可能包含个人信息' })
      }
    }
    const keywordScan = (enabled, type, keywords) => {
      if (!enabled) return
      keywords.forEach(kw => {
        if (text.includes(kw)) results.push({ fileName: f.name, type, content: `检测到关键词「${kw}」` })
      })
    }
    keywordScan(options.commercial, '商业机密', ['商业秘密', '核心技术', '报价', '成本', '内部', '不对外'])
    keywordScan(options.state, '国家秘密', ['绝密', '机密', '涉密', '保密期限', '解密时间'])
    keywordScan(options.ip, '知识产权', ['专利', '著作权', '商标', '知识产权', '实用新型'])
  })
  return results
}
function runSensitiveScan() {
  sensitiveResults.value = performSensitiveScan(files.value, scanOpts)
  scanDone.value = true
}

const fourCharResults = ref([])
function fourChar(type) {
  const list = files.value
  let result
  if (type === 'authenticity') {
    const withText = list.filter(f => f.contentText).length
    result = {
      type: '真实性检测', passed: list.length > 0 && withText === list.length,
      details: `${withText}/${list.length} 个文件已提取正文并著录来源字段，${list.length - withText} 个未提取到正文，需人工核对来源`,
    }
  } else if (type === 'integrity') {
    const required = directories.value.filter(d => d.required)
    const missing = required.filter(d => !list.some(f => f.path === d.path)).map(d => d.name)
    const uncategorized = list.filter(f => !f.path || f.path === '/未分类').length
    result = {
      type: '完整性检测', passed: !missing.length && !uncategorized,
      details: [missing.length ? `缺少分类: ${missing.join('、')}` : '必备分类均有文件',
        uncategorized ? `${uncategorized} 个文件未分类` : '全部已分类'].join('；'),
    }
  } else if (type === 'usability') {
    const bad = list.filter(f => !f.contentText)
    result = {
      type: '可用性检测', passed: !bad.length,
      details: bad.length
        ? `${bad.length} 个文件正文不可读：${bad.slice(0, 5).map(f => `${f.name}（${f.extractNote || '未知原因'}）`).join('；')}`
        : '全部文件正文可正常读取',
    }
  } else {
    const hits = performSensitiveScan(list, { personal: true, commercial: true, state: true, ip: true })
    result = {
      type: '安全性检测', passed: !hits.length,
      details: hits.length
        ? `检出 ${hits.length} 处敏感信息（详见敏感信息筛查），移交前需人工复核`
        : '正文与文件名中未检出敏感信息',
    }
  }
  fourCharResults.value = [...fourCharResults.value.filter(r => r.type !== result.type), result]
}
const fourCharAll = () => ['authenticity', 'integrity', 'usability', 'security'].forEach(fourChar)

const contractInfo = ref(null)
const contractTried = ref(false)
function runContract() {
  contractTried.value = true
  const file = files.value.find(f => f.contentText &&
    (f.name.includes('合同') || f.contentText.includes('甲方')))
  if (!file) { contractInfo.value = null; return }
  const c = extractContract(file.contentText)
  contractInfo.value = {
    partyA: c.partyA || '未从正文提取到', partyB: c.partyB || '未从正文提取到',
    amount: c.amount || '未从正文提取到', date: c.date || '未从正文提取到',
    content: c.content || '正文太短，未生成摘要',
  }
}
const meetingNotes = ref(null)
const meetingTried = ref(false)
function runMeeting() {
  meetingTried.value = true
  const file = files.value.find(f => f.contentText &&
    (f.name.includes('会议') || f.contentText.includes('会议纪要')))
  meetingNotes.value = file ? parseMeeting(file.contentText) : null
}
const workReport = ref(null)
function runWorkReport() {
  const withText = files.value.filter(f => f.contentText).length
  const categorized = files.value.filter(f => f.path && f.path !== '/未分类').length
  const numbered = files.value.filter(f => f.archiveNumber).length
  const byCat = {}
  files.value.forEach(f => { byCat[f.path || '/未分类'] = (byCat[f.path || '/未分类'] || 0) + 1 })
  workReport.value = {
    title: '档案整理工作报告',
    period: new Date().toLocaleDateString('zh-CN'),
    summary: `当前共 ${files.value.length} 个文件，其中 ${withText} 个已提取正文，${categorized} 个已分类，${numbered} 个已编号，${files.value.length - categorized} 个待分类。`,
    highlights: Object.entries(byCat).map(([cat, n]) => `${cat}：${n} 个文件`),
  }
}
const anomalies = ref([])
const anomalyTried = ref(false)
function runAnomalies() {
  anomalyTried.value = true
  const list = []
  const seen = {}
  files.value.forEach(f => {
    const key = `${f.name}|${f.size}`
    seen[key] = (seen[key] || 0) + 1
    if (f.size === 0) list.push({ field: f.name, value: '空文件（0 字节）', expected: '有内容', severity: '高' })
    if (!f.contentText) list.push({ field: f.name, value: f.extractNote || '未提取到正文', expected: '可提取正文', severity: '中' })
    if (!f.path || f.path === '/未分类') list.push({ field: f.name, value: '未分类', expected: '已分配目录', severity: '中' })
    if (!f.metadata.docNumber) list.push({ field: f.name, value: '缺少文号', expected: '正文中有文号或人工补录', severity: '低' })
    if (!f.metadata.date) list.push({ field: f.name, value: '缺少日期', expected: '正文中有日期或人工补录', severity: '低' })
    if (f.metadata.date && f.metadata.date > new Date().toISOString().split('T')[0]) {
      list.push({ field: f.name, value: `日期 ${f.metadata.date} 在未来`, expected: '不晚于今天', severity: '中' })
    }
  })
  Object.entries(seen).forEach(([key, n]) => {
    if (n > 1) list.push({ field: key.split('|')[0], value: `同名同大小出现 ${n} 次`, expected: '不重复', severity: '中' })
  })
  anomalies.value = list
}
const summaryNote = ref('')
function runSummaryNote() {
  const total = files.value.length
  const withText = files.value.filter(f => f.contentText).length
  const complete = files.value.filter(f => f.archiveNumber && f.path && f.path !== '/未分类').length
  const byCat = {}
  files.value.forEach(f => { byCat[f.path || '/未分类'] = (byCat[f.path || '/未分类'] || 0) + 1 })
  summaryNote.value = `档案汇总说明\n\n一、总体情况\n共 ${total} 个文件，${withText} 个已提取正文，${complete} 个已编号并分类，${total - withText} 个未提取到正文（原因见文件卡片提示）。\n\n二、文件分布\n${Object.entries(byCat).map(([c, n]) => `${c}：${n} 个`).join('\n') || '暂无文件'}\n\n三、待处理\n未分类 ${byCat['/未分类'] || 0} 个；缺文号 ${files.value.filter(f => !f.metadata.docNumber).length} 个；缺日期 ${files.value.filter(f => !f.metadata.date).length} 个。\n\n四、说明\n题名/文号/日期/单位由程序从正文提取，分类按关键词规则匹配，均需人工核对后再移交。`
}
const quality = ref(null)
function runQuality() {
  const total = Math.max(files.value.length, 1)
  const withText = files.value.filter(f => f.contentText).length
  const hasMeta = files.value.filter(f => f.metadata.title && f.metadata.date).length
  const hasCategory = files.value.filter(f => f.path && f.path !== '/未分类').length
  const suggestions = []
  if (withText < files.value.length) suggestions.push(`${files.value.length - withText} 个文件未提取到正文，看文件卡片上的原因提示处理`)
  if (hasMeta < files.value.length) suggestions.push(`${files.value.length - hasMeta} 个文件缺题名或日期，需人工补录`)
  if (hasCategory < files.value.length) suggestions.push(`${files.value.length - hasCategory} 个文件未分类`)
  quality.value = {
    score: files.value.length
      ? Math.round(((withText / total) * 0.4 + (hasMeta / total) * 0.3 + (hasCategory / total) * 0.3) * 100) : 0,
    metrics: [
      { name: '正文提取完成率', value: `${withText}/${files.value.length}`, percent: withText / total * 100 },
      { name: '著录完整度（题名+日期）', value: `${hasMeta}/${files.value.length}`, percent: hasMeta / total * 100 },
      { name: '分类完成率', value: `${hasCategory}/${files.value.length}`, percent: hasCategory / total * 100 },
    ],
    suggestions,
  }
}
const graph = ref(null)
function runGraph() {
  const groups = {}, keywords = {}
  files.value.forEach(f => {
    const cat = f.path || '/未分类'
    groups[cat] = (groups[cat] || 0) + 1
    keywords[cat] = keywords[cat] || new Set()
    ;(f.keywords || []).forEach(kw => keywords[cat].add(kw))
  })
  const cats = Object.keys(groups)
  const edges = []
  for (let i = 0; i < cats.length; i++) {
    for (let j = i + 1; j < cats.length; j++) {
      if ([...keywords[cats[i]]].some(kw => keywords[cats[j]].has(kw))) {
        edges.push({ source: cats[i], target: cats[j] })
      }
    }
  }
  graph.value = {
    nodes: cats.map(c => ({ label: c.replace('/', ''), count: groups[c] })),
    edges,
  }
}

// ---------- 导出 ----------
function downloadWorkbook(wb, name) {
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' })
  const url = URL.createObjectURL(new Blob([out], { type: 'application/octet-stream' }))
  const a = document.createElement('a')
  a.href = url; a.download = name; a.click()
  setTimeout(() => URL.revokeObjectURL(url), 500)
}
async function downloadDocx(title, lines, name) {
  const doc = new Document({
    sections: [{
      children: [
        new Paragraph({ text: title, heading: HeadingLevel.HEADING_1 }),
        ...lines.map(line => new Paragraph({ children: [new TextRun({ text: line })] })),
      ],
    }],
  })
  const blob = await Packer.toBlob(doc)
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url; a.download = name; a.click()
  setTimeout(() => URL.revokeObjectURL(url), 500)
}
const transferAoa = () => [
  ['档案移交清单'], [],
  [`项目名称: ${transferConfig.projectName}`], [`项目编号: ${transferConfig.projectCode}`],
  [`归档单位: ${transferConfig.archiveUnit}`], [`接收单位: ${transferConfig.receiveUnit}`],
  [`移交日期: ${transferConfig.transferDate}`], [],
  ['序号', '案卷号', '文件名称', '归档路径', '密级', '保管期限', '页数'],
  ...files.value.map((f, i) => [i + 1, f.archiveNumber || '', f.name, f.path || '',
    coverTemplate.secretLevel, coverTemplate.storagePeriod, f.metadata.pages || '—']),
  [], ['合计', '', files.value.length, '', '', '', ''], [],
  ['归档人签字:', '________________', '接收人签字:', '________________', '日期:', '________________'],
]
const coverAoa = () => [
  ['案 卷 封 面'], [],
  [`案卷号: ${coverTemplate.archiveNumber || archiveNumberExample.value}`],
  [`案卷题名: ${coverTemplate.name}`],
  [`项目名称: ${transferConfig.projectName}`],
  [`归档日期: ${coverTemplate.archiveDate || transferConfig.transferDate}`],
  [`密级: ${coverTemplate.secretLevel}`],
  [`保管期限: ${coverTemplate.storagePeriod}`],
  [`卷内文件: ${files.value.length} 份`], [],
  [`归档单位: ${transferConfig.archiveUnit}`],
  [`接收单位: ${transferConfig.receiveUnit}`],
]
function exportTransferList() {
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(transferAoa()), '移交清单')
  downloadWorkbook(wb, `移交清单_${transferConfig.projectName || '未命名'}_${transferConfig.transferDate}.xlsx`)
}
function exportCover() {
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(coverAoa()), '案卷封面')
  downloadWorkbook(wb, `案卷封面_${coverTemplate.name || '未命名'}.xlsx`)
}
function exportAll() {
  const wb = XLSX.utils.book_new()
  const dirData = [
    ['归档目录'], [],
    ['序号', '案卷号', '文件名称', '归档路径', '题名', '文号', '日期', '形成单位', '摘要', '文件大小'],
    ...files.value.map((f, i) => [i + 1, f.archiveNumber || '', f.name, f.path || '',
      f.metadata.title || '', f.metadata.docNumber || '', f.metadata.date || '',
      f.metadata.department || '', f.summary || '', formatSize(f.size)]),
  ]
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(dirData), '归档目录')
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(coverAoa()), '案卷封面')
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(transferAoa()), '移交清单')
  downloadWorkbook(wb, `档案包_${transferConfig.projectName || '未命名'}_${transferConfig.transferDate}.xlsx`)
}
function generateDraft() {
  if (!draft.mainContent) {
    const byCat = {}
    files.value.forEach(f => {
      const cat = f.path || '/未分类'
      byCat[cat] = byCat[cat] || []
      byCat[cat].push(f.name)
    })
    draft.mainContent = `${draft.projectName || '本项目'}归档文件主要包括：\n\n` +
      Object.entries(byCat).map(([cat, list]) =>
        `【${cat}】\n${list.map(n => `- ${n}`).join('\n')}`).join('\n\n') +
      `\n\n共归档 ${files.value.length} 份文件。`
  }
  if (!draft.conclusion) {
    draft.conclusion = `${draft.projectName || '本项目'}档案已整理完成，文件已按正文提取结果著录分类，著录字段经人工核对。\n` +
      `归档时间：${draft.startDate || '未填写'} 至 ${draft.endDate || '未填写'}。\n建议归档后妥善保管，定期检查档案完整性和可读性。`
  }
}
function downloadDraft() {
  generateDraft()
  downloadDocx('归档说明', [
    `项目名称：${draft.projectName}`, `项目编号：${draft.projectCode}`,
    `归档时间：${draft.startDate} 至 ${draft.endDate}`, '',
    '主要内容', ...draft.mainContent.split('\n'), '',
    '结论', ...draft.conclusion.split('\n'),
  ], `归档说明_${draft.projectName || '未命名'}.docx`)
}
const downloadWorkReport = () => workReport.value && downloadDocx(
  workReport.value.title,
  [workReport.value.period, workReport.value.summary, ...workReport.value.highlights],
  '工作报告.docx')
const downloadSummaryNote = () => downloadDocx('档案汇总说明', summaryNote.value.split('\n'), '档案汇总说明.docx')
</script>

<style scoped>
.tb-tool { display: flex; flex-direction: column; gap: 14px; padding-bottom: 90px; }
.upload-area {
  border: 2px dashed var(--border); border-radius: 12px; padding: 26px 16px;
  text-align: center; cursor: pointer; background: var(--bg-muted);
}
.upload-area.dragover { border-color: var(--accent); }
.upload-title { color: var(--text-primary); font-weight: 600; margin: 0 0 6px; }
.upload-hint { color: var(--text-tertiary); font-size: 13px; margin: 0; }
.tabs { display: flex; gap: 6px; flex-wrap: wrap; }
.tabs button {
  flex: 1; min-width: 76px; padding: 8px 4px; border-radius: 10px; border: 1px solid var(--border);
  background: var(--bg-muted); color: var(--text-primary); cursor: pointer; font-size: 14px;
}
.tabs button.active { background: var(--accent); color: #fff; border-color: var(--accent); }
.row { display: flex; align-items: center; }
.wrap { flex-wrap: wrap; }
.gap { gap: 8px; }
.spacer { flex: 1; }
.grow { flex: 1; min-width: 200px; }
.muted { color: var(--text-tertiary); font-size: 13px; margin: 0; }
.msg { color: var(--accent); font-size: 14px; margin: 0; }
.warn-text { color: #c0392b; font-size: 13px; margin: 0; }
.btn {
  padding: 7px 14px; border-radius: 8px; border: 1px solid var(--border);
  background: var(--bg-raised); color: var(--text-primary); cursor: pointer; font-size: 14px;
}
.btn.primary { background: var(--accent); color: #fff; border-color: var(--accent); }
.btn.danger { color: #c0392b; }
.btn.small { padding: 4px 10px; font-size: 13px; }
.btn:disabled { opacity: 0.5; cursor: not-allowed; }
.file-card {
  border: 1px solid var(--border); border-radius: 12px; padding: 12px;
  display: flex; flex-direction: column; gap: 8px; background: var(--bg-raised);
}
.file-name { color: var(--text-primary); word-break: break-all; }
.tag {
  font-size: 12px; padding: 2px 8px; border-radius: 999px;
  background: var(--bg-muted); color: var(--accent); border: 1px solid var(--border);
}
.tag.warn { color: #c0392b; }
.meta-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(200px, 1fr)); gap: 8px; }
.meta-grid label, .summary-label {
  display: flex; flex-direction: column; gap: 4px;
  font-size: 13px; color: var(--text-tertiary);
}
input, select, textarea {
  padding: 6px 8px; border-radius: 8px; border: 1px solid var(--border);
  background: var(--bg-raised); color: var(--text-primary); font-size: 14px; font-family: inherit;
}
fieldset {
  border: 1px solid var(--border); border-radius: 10px; padding: 12px; margin: 0;
  display: flex; flex-direction: column; gap: 10px;
}
legend { padding: 0 6px; color: var(--text-primary); font-weight: 600; }
.check { display: inline-flex; align-items: center; gap: 6px; font-size: 14px; color: var(--text-primary); cursor: pointer; }
.result-box {
  border: 1px solid var(--border); border-radius: 10px; padding: 10px 12px;
  background: var(--bg-muted); color: var(--text-primary); font-size: 14px;
  display: flex; flex-direction: column; gap: 6px;
}
.result-line { font-size: 14px; color: var(--text-primary); word-break: break-all; }
.plain-list { margin: 0; padding-left: 18px; color: var(--text-secondary, var(--text-primary)); font-size: 14px; }
.content-preview {
  white-space: pre-wrap; word-break: break-all; font-size: 13px;
  color: var(--text-secondary, var(--text-primary)); max-height: 300px; overflow: auto; margin: 0;
}
.qa-box { display: flex; flex-direction: column; gap: 8px; max-height: 320px; overflow: auto; }
.qa-msg {
  padding: 8px 12px; border-radius: 10px; font-size: 14px; white-space: pre-wrap;
  word-break: break-all; max-width: 92%;
}
.qa-msg.bot { background: var(--bg-muted); color: var(--text-primary); align-self: flex-start; }
.qa-msg.user { background: var(--accent); color: #fff; align-self: flex-end; }
ul { margin: 4px 0; padding-left: 18px; }
</style>
