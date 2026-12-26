<template>
  <div class="tb-tool">
    <div class="upload-area" :class="{ dragover }" @click="fileInput?.click()"
      @drop.prevent="onDrop" @dragover.prevent="dragover = true" @dragleave.prevent="dragover = false">
      <input ref="fileInput" type="file" accept=".xlsx,.xls,.csv" multiple hidden @change="onSelect">
      <p class="upload-title">点击或拖拽 Excel 文件到此处</p>
      <p class="upload-hint">支持 .xlsx / .xls / .csv，可多选；在本机浏览器内处理，不上传服务器</p>
    </div>

    <div v-if="backups.length" class="row wrap gap">
      <span class="muted">本地备份：</span>
      <button v-for="b in backups" :key="b.key" class="chip-btn" @click="restoreBackup(b)">{{ b.name }}</button>
    </div>

    <template v-if="files.length">
      <div class="row wrap gap">
        <button v-for="f in files" :key="f.id" class="chip-btn" :class="{ active: f.id === currentId }"
          @click="currentId = f.id">
          {{ f.name }}<span v-if="f.cleaned" class="tag">已清洗</span>
        </button>
      </div>

      <div v-if="current" class="panel">
        <div class="row wrap gap">
          <label>工作表
            <select v-model="current.sheetName">
              <option v-for="s in current.wb.SheetNames" :key="s" :value="s">{{ s }}</option>
            </select>
          </label>
          <span class="muted">{{ rows.length }} 行 × {{ headers.length }} 列</span>
          <span class="spacer"></span>
          <button class="btn" @click="backupCurrent">备份到本机</button>
          <button class="btn" @click="downloadCurrent">下载当前文件</button>
          <button class="btn danger" @click="removeCurrent">移除</button>
        </div>

        <div class="table-wrap">
          <table>
            <thead><tr><th v-for="(h, i) in headers" :key="i">{{ h }}</th></tr></thead>
            <tbody>
              <tr v-for="(row, ri) in rows.slice(0, 50)" :key="ri"
                :class="{ error: highlightedRows.has(ri) }">
                <td v-for="(cell, ci) in row" :key="ci">{{ cell }}</td>
              </tr>
            </tbody>
          </table>
          <p v-if="rows.length > 50" class="muted">仅预览前 50 行，共 {{ rows.length }} 行</p>
        </div>

        <div class="tabs">
          <button :class="{ active: tab === 'clean' }" @click="tab = 'clean'">数据清洗</button>
          <button :class="{ active: tab === 'validate' }" @click="tab = 'validate'">数据校验</button>
          <button :class="{ active: tab === 'stats' }" @click="tab = 'stats'">统计分析</button>
        </div>

        <!-- 清洗 -->
        <div v-if="tab === 'clean'" class="options">
          <label class="check"><input type="checkbox" v-model="clean.removeEmptyRows"> 删除空行</label>
          <label class="check"><input type="checkbox" v-model="clean.removeEmptyCols"> 删除空列</label>
          <label class="check"><input type="checkbox" v-model="clean.trimWhitespace"> 去除多余空格</label>
          <label class="check"><input type="checkbox" v-model="clean.removeIllegalChars"> 去除非法字符</label>

          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="clean.removeDuplicates"> 按字段去重</label></legend>
            <FieldPicker v-if="clean.removeDuplicates" :headers="headers" v-model="clean.duplicateFields" />
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="clean.formatDate"> 日期格式化（统一为 YYYY-MM-DD）</label></legend>
            <FieldPicker v-if="clean.formatDate" :headers="headers" v-model="clean.dateFields" />
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="clean.formatAmount"> 金额格式化（保留两位小数）</label></legend>
            <FieldPicker v-if="clean.formatAmount" :headers="headers" v-model="clean.amountFields" />
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="clean.formatText"> 文本规范化（全角转半角）</label></legend>
            <FieldPicker v-if="clean.formatText" :headers="headers" v-model="clean.textFields" />
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="clean.replaceText"> 批量文本替换</label></legend>
            <div v-if="clean.replaceText" class="row wrap gap">
              <input v-model="clean.replaceOldValue" placeholder="被替换的内容">
              <span>→</span>
              <input v-model="clean.replaceNewValue" placeholder="替换为">
            </div>
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="clean.mergeColumns"> 合并列</label></legend>
            <template v-if="clean.mergeColumns">
              <FieldPicker :headers="headers" v-model="clean.mergeColumnFields" />
              <label>分隔符 <input v-model="clean.mergeColumnSeparator" class="short" placeholder="如：- 或空格"></label>
            </template>
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="clean.splitColumn"> 拆分列</label></legend>
            <div v-if="clean.splitColumn" class="row wrap gap">
              <select v-model="clean.splitColumnField">
                <option value="">选择列</option>
                <option v-for="h in headers" :key="h" :value="h">{{ h }}</option>
              </select>
              <label>分隔符 <input v-model="clean.splitColumnSeparator" class="short" placeholder="如：, 或 -"></label>
            </div>
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="clean.renameColumns"> 重命名列</label></legend>
            <div v-if="clean.renameColumns" class="rename-grid">
              <label v-for="h in headers" :key="h">{{ h }}
                <input :value="clean.columnRenameMap[h] || ''" placeholder="新列名"
                  @input="clean.columnRenameMap[h] = $event.target.value">
              </label>
            </div>
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="clean.sortData"> 数据排序</label></legend>
            <div v-if="clean.sortData" class="row wrap gap">
              <select v-model="clean.sortField">
                <option value="">选择列</option>
                <option v-for="h in headers" :key="h" :value="h">{{ h }}</option>
              </select>
              <select v-model="clean.sortOrder">
                <option value="asc">升序</option>
                <option value="desc">降序</option>
              </select>
            </div>
          </fieldset>
          <p v-if="cleanMsg" class="msg">{{ cleanMsg }}</p>
          <button class="btn primary" @click="applyClean">执行清洗</button>
        </div>

        <!-- 校验 -->
        <div v-if="tab === 'validate'" class="options">
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="val.enableAmountCheck"> 金额校验（负数/非数字）</label></legend>
            <FieldPicker v-if="val.enableAmountCheck" :headers="headers" v-model="val.amountFields" />
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="val.enableDuplicateCheck"> 重复性校验</label></legend>
            <select v-if="val.enableDuplicateCheck" v-model="val.contractNoField">
              <option value="">选择编号列</option>
              <option v-for="h in headers" :key="h" :value="h">{{ h }}</option>
            </select>
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="val.enableDateLogicCheck"> 日期逻辑校验（结束不早于开始）</label></legend>
            <div v-if="val.enableDateLogicCheck" class="row wrap gap">
              <select v-model="val.startDateField"><option value="">开始日期列</option><option v-for="h in headers" :key="h" :value="h">{{ h }}</option></select>
              <select v-model="val.endDateField"><option value="">结束日期列</option><option v-for="h in headers" :key="h" :value="h">{{ h }}</option></select>
            </div>
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="val.enableFormatCheck"> 格式校验（身份证/手机号）</label></legend>
            <div v-if="val.enableFormatCheck" class="row wrap gap">
              <select v-model="val.idCardField"><option value="">身份证列（可选）</option><option v-for="h in headers" :key="h" :value="h">{{ h }}</option></select>
              <select v-model="val.phoneField"><option value="">手机号列（可选）</option><option v-for="h in headers" :key="h" :value="h">{{ h }}</option></select>
            </div>
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="val.enableCrossTableCheck"> 交叉表校验（本表值须在其他工作表同名列中存在）</label></legend>
            <select v-if="val.enableCrossTableCheck" v-model="val.crossTableColumn">
              <option value="">选择列</option>
              <option v-for="h in headers" :key="h" :value="h">{{ h }}</option>
            </select>
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="val.enableMissingAttachmentCheck"> 附件缺失检查（空值）</label></legend>
            <select v-if="val.enableMissingAttachmentCheck" v-model="val.attachmentField">
              <option value="">选择附件列</option>
              <option v-for="h in headers" :key="h" :value="h">{{ h }}</option>
            </select>
          </fieldset>
          <div class="row wrap gap">
            <button class="btn primary" @click="runValidation">开始校验</button>
            <button v-if="errors.length" class="btn" @click="exportErrorReport">导出错误报告</button>
            <button v-if="errors.length" class="btn" @click="exportWithErrors">导出带错误说明的文件</button>
          </div>
          <p v-if="valMsg" class="msg">{{ valMsg }}</p>
          <div v-if="errors.length" class="table-wrap">
            <table>
              <thead><tr><th>行</th><th>列</th><th>问题</th><th>值</th></tr></thead>
              <tbody>
                <tr v-for="(e, i) in errors.slice(0, 200)" :key="i">
                  <td>{{ e.row }}</td><td>{{ e.column }}</td><td>{{ e.message }}</td><td>{{ e.value }}</td>
                </tr>
              </tbody>
            </table>
            <p v-if="errors.length > 200" class="muted">仅显示前 200 条，共 {{ errors.length }} 条，完整见导出报告</p>
          </div>
        </div>

        <!-- 统计 -->
        <div v-if="tab === 'stats'" class="options">
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="stats.enableGroupStats"> 分组统计</label></legend>
            <template v-if="stats.enableGroupStats">
              <div class="row wrap gap">
                <select v-model="stats.groupByField"><option value="">分组列</option><option v-for="h in headers" :key="h" :value="h">{{ h }}</option></select>
                <select v-model="stats.aggregationType">
                  <option v-for="a in AGGS" :key="a.value" :value="a.value">{{ a.label }}</option>
                </select>
              </div>
              <p class="muted">数值列（可多选）：</p>
              <FieldPicker :headers="headers" v-model="stats.valueFields" />
            </template>
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="stats.enablePivotTable"> 透视表</label></legend>
            <div v-if="stats.enablePivotTable" class="row wrap gap">
              <select v-model="stats.pivotRowField"><option value="">行字段</option><option v-for="h in headers" :key="h" :value="h">{{ h }}</option></select>
              <select v-model="stats.pivotColField"><option value="">列字段</option><option v-for="h in headers" :key="h" :value="h">{{ h }}</option></select>
              <select v-model="stats.pivotValueField"><option value="">值字段</option><option v-for="h in headers" :key="h" :value="h">{{ h }}</option></select>
              <select v-model="stats.pivotAggType">
                <option v-for="a in AGGS" :key="a.value" :value="a.value">{{ a.label }}</option>
              </select>
            </div>
          </fieldset>
          <fieldset>
            <legend><label class="check"><input type="checkbox" v-model="stats.enableAdvancedPivot"> 高级透视（多值字段）</label></legend>
            <template v-if="stats.enableAdvancedPivot">
              <div class="row wrap gap">
                <select v-model="stats.advancedPivotRow"><option value="">行字段</option><option v-for="h in headers" :key="h" :value="h">{{ h }}</option></select>
                <select v-model="stats.advancedPivotCol"><option value="">列字段</option><option v-for="h in headers" :key="h" :value="h">{{ h }}</option></select>
                <select v-model="stats.advancedPivotAgg">
                  <option v-for="a in AGGS" :key="a.value" :value="a.value">{{ a.label }}</option>
                </select>
              </div>
              <p class="muted">值字段（可多选）：</p>
              <FieldPicker :headers="headers" v-model="stats.advancedPivotValues" />
            </template>
          </fieldset>
          <div class="row wrap gap">
            <button class="btn primary" @click="runStats">开始分析</button>
            <button v-if="statsResults" class="btn" @click="exportStats">导出统计报告</button>
          </div>
          <p v-if="statsMsg" class="msg">{{ statsMsg }}</p>
          <template v-if="statsResults">
            <div v-for="block in statsBlocks" :key="block.title">
              <h4>{{ block.title }}</h4>
              <div class="table-wrap">
                <table>
                  <thead><tr><th v-for="(h, i) in block.headers" :key="i">{{ h }}</th></tr></thead>
                  <tbody>
                    <tr v-for="(row, ri) in block.rows.slice(0, 100)" :key="ri">
                      <td v-for="(cell, ci) in row" :key="ci">{{ cell }}</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>
          </template>
        </div>
      </div>
    </template>
  </div>
</template>

<script setup>
import { ref, reactive, computed, defineComponent, h, markRaw, onMounted } from 'vue'
import * as XLSX from 'xlsx'
import localforage from 'localforage'

const FieldPicker = defineComponent({
  props: { headers: Array, modelValue: Array },
  emits: ['update:modelValue'],
  setup(props, { emit }) {
    const toggle = (field) => {
      const next = props.modelValue.includes(field)
        ? props.modelValue.filter(f => f !== field)
        : [...props.modelValue, field]
      emit('update:modelValue', next)
    }
    return () => h('div', { class: 'row wrap gap' }, props.headers.map(field =>
      h('label', { class: 'check chip-check', key: field }, [
        h('input', {
          type: 'checkbox',
          checked: props.modelValue.includes(field),
          onChange: () => toggle(field),
        }),
        field,
      ])))
  },
})

const AGGS = [
  { value: 'sum', label: '求和' }, { value: 'average', label: '平均值' },
  { value: 'count', label: '计数' }, { value: 'count_numbers', label: '数值计数' },
  { value: 'max', label: '最大值' }, { value: 'min', label: '最小值' },
  { value: 'median', label: '中位数' },
  { value: 'var', label: '方差(Var)' }, { value: 'varp', label: '总体方差(Varp)' },
  { value: 'stddev', label: '标准差(StdDev)' }, { value: 'stddevp', label: '总体标准差(StdDevp)' },
  { value: 'distinct_count', label: '非重复计数' },
  { value: 'percent_of_total', label: '总计百分比' }, { value: 'percent_of_col', label: '列汇总百分比' },
  { value: 'percent_of_row', label: '行汇总百分比' },
  { value: 'difference_from', label: '差异（与首列比）' }, { value: 'percent_diff_from', label: '差异百分比' },
  { value: 'rank', label: '排名' }, { value: 'rank_percent', label: '百分比排名' },
]

const fileInput = ref(null)
const dragover = ref(false)
const files = ref([])
const currentId = ref(null)
const tab = ref('clean')
const cleanMsg = ref('')
const valMsg = ref('')
const statsMsg = ref('')
const errors = ref([])
const highlightedRows = ref(new Set())
const statsResults = ref(null)
const backups = ref([])

const current = computed(() => files.value.find(f => f.id === currentId.value) || null)

function sheetAoa(wb, sheetName) {
  const sheet = wb.Sheets[sheetName]
  if (!sheet) return []
  return XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false })
    .map(row => row.map(c => String(c ?? '')))
}
const aoa = computed(() => current.value ? sheetAoa(current.value.wb, current.value.sheetName) : [])
const headers = computed(() => aoa.value[0] || [])
const rows = computed(() => aoa.value.slice(1))

async function addFiles(list) {
  for (const file of list) {
    try {
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' })
      const item = {
        id: Math.random().toString(36).slice(2, 10),
        name: file.name,
        wb: markRaw(wb),
        sheetName: wb.SheetNames[0],
        cleaned: false,
        version: 0,
      }
      files.value.push(item)
      currentId.value = item.id
    } catch (e) {
      cleanMsg.value = `${file.name} 读取失败：${e.message || e}`
    }
  }
}
const onSelect = (e) => { addFiles([...e.target.files]); e.target.value = '' }
const onDrop = (e) => { dragover.value = false; addFiles([...e.dataTransfer.files]) }

function downloadWorkbook(wb, name) {
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' })
  const url = URL.createObjectURL(new Blob([out], { type: 'application/octet-stream' }))
  const a = document.createElement('a')
  a.href = url; a.download = name; a.click()
  setTimeout(() => URL.revokeObjectURL(url), 500)
}
const downloadCurrent = () => {
  if (current.value) downloadWorkbook(current.value.wb, current.value.name.replace(/\.(xls|csv)$/i, '.xlsx'))
}
const removeCurrent = () => {
  files.value = files.value.filter(f => f.id !== currentId.value)
  currentId.value = files.value[0]?.id || null
}

// 本地备份（IndexedDB，可恢复）
localforage.config({ name: 'banyanbaum-excel-tool', storeName: 'backups' })
async function refreshBackups() {
  const keys = await localforage.keys().catch(() => [])
  backups.value = []
  for (const key of keys) {
    const v = await localforage.getItem(key).catch(() => null)
    if (v?.name) backups.value.push({ key, name: v.name })
  }
}
onMounted(refreshBackups)
async function backupCurrent() {
  if (!current.value) return
  const out = XLSX.write(current.value.wb, { bookType: 'xlsx', type: 'array' })
  const key = `backup-${Date.now()}`
  await localforage.setItem(key, { name: current.value.name, data: new Uint8Array(out) })
  cleanMsg.value = `已备份 ${current.value.name} 到本机`
  refreshBackups()
}
async function restoreBackup(b) {
  const v = await localforage.getItem(b.key)
  if (!v) return
  const wb = XLSX.read(v.data, { type: 'array' })
  const item = {
    id: Math.random().toString(36).slice(2, 10), name: v.name,
    wb: markRaw(wb), sheetName: wb.SheetNames[0], cleaned: false, version: 0,
  }
  files.value.push(item)
  currentId.value = item.id
}

// ---------- 清洗 ----------
const clean = reactive({
  removeEmptyRows: true, removeEmptyCols: false, trimWhitespace: true, removeIllegalChars: false,
  removeDuplicates: false, duplicateFields: [],
  formatDate: false, dateFields: [], formatAmount: false, amountFields: [],
  formatText: false, textFields: [],
  replaceText: false, replaceOldValue: '', replaceNewValue: '',
  mergeColumns: false, mergeColumnFields: [], mergeColumnSeparator: '-',
  splitColumn: false, splitColumnField: '', splitColumnSeparator: ',',
  renameColumns: false, columnRenameMap: {},
  sortData: false, sortField: '', sortOrder: 'asc',
})

function formatDateString(s) {
  if (!s) return ''
  const m = s.match(/(\d{4})[年/-](\d{1,2})[月/-](\d{1,2})/) || s.match(/^(\d{4})(\d{2})(\d{2})$/)
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`
  const m2 = s.match(/(\d{1,2})[月/-](\d{1,2})[日/-](\d{4})/)
  if (m2) return `${m2[3]}-${m2[1].padStart(2, '0')}-${m2[2].padStart(2, '0')}`
  return s
}
const formatTextString = (s) => !s ? '' :
  s.replace(/[\uff01-\uff5e]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
   .replace(/\b[a-z]/g, c => c.toUpperCase())

function cleanData(inputRows, inputHeaders, o) {
  let result = inputRows.map(r => [...r])
  let hdrs = [...inputHeaders]
  const idx = (f) => hdrs.indexOf(f)
  if (o.removeEmptyRows) result = result.filter(row => row.some(c => c && c.trim()))
  if (o.removeEmptyCols) {
    const keep = hdrs.map((_, i) => i).filter(i => result.some(row => row[i] && row[i].trim()))
    result = result.map(row => keep.map(i => row[i]))
    hdrs = keep.map(i => hdrs[i])
  }
  if (o.trimWhitespace) result = result.map(row => row.map(c => c ? c.replace(/\s+/g, ' ').trim() : ''))
  if (o.removeIllegalChars) result = result.map(row => row.map(c => c.replace(/[\x00-\x1F\x7F]/g, '')))
  if (o.replaceText && o.replaceOldValue) {
    result = result.map(row => row.map(c => c.split(o.replaceOldValue).join(o.replaceNewValue)))
  }
  if (o.removeDuplicates && o.duplicateFields.length) {
    const seen = new Set(); const uniq = []
    for (const row of result) {
      const key = o.duplicateFields.map(f => row[idx(f)] ?? '').join('|')
      if (!seen.has(key)) { seen.add(key); uniq.push(row) }
    }
    result = uniq
  }
  const mapFields = (fields, fn) => {
    result = result.map(row => {
      const r = [...row]
      fields.forEach(f => { const i = idx(f); if (i >= 0) r[i] = fn(r[i]) })
      return r
    })
  }
  if (o.formatDate) mapFields(o.dateFields, formatDateString)
  if (o.formatAmount) mapFields(o.amountFields, v => {
    const n = parseFloat(String(v).replace(/[^\d.-]/g, ''))
    return isNaN(n) ? v : n.toFixed(2)
  })
  if (o.formatText) mapFields(o.textFields, formatTextString)
  if (o.mergeColumns && o.mergeColumnFields.length) {
    const idxs = o.mergeColumnFields.map(idx).filter(i => i >= 0)
    result = result.map(row => [...row.filter((_, i) => !idxs.includes(i)),
      idxs.map(i => row[i] || '').join(o.mergeColumnSeparator)])
    hdrs = [...hdrs.filter((_, i) => !idxs.includes(i)), '合并结果']
  }
  if (o.splitColumn && o.splitColumnField && o.splitColumnSeparator) {
    const ci = idx(o.splitColumnField)
    if (ci >= 0) {
      const maxParts = Math.max(1, ...result.map(row => (row[ci] || '').split(o.splitColumnSeparator).length))
      result = result.map(row => {
        const parts = (row[ci] || '').split(o.splitColumnSeparator)
        return [...row.filter((_, i) => i !== ci),
          ...Array.from({ length: maxParts }, (_, i) => parts[i] || '')]
      })
      hdrs = [...hdrs.filter((_, i) => i !== ci),
        ...Array.from({ length: maxParts }, (_, i) => `${o.splitColumnField}_${i + 1}`)]
    }
  }
  if (o.renameColumns) {
    hdrs = hdrs.map(h => (o.columnRenameMap[h] || '').trim() || h)
  }
  if (o.sortData && o.sortField) {
    const si = idx(o.sortField)
    if (si >= 0) {
      const dir = o.sortOrder === 'asc' ? 1 : -1
      result.sort((a, b) => {
        const va = a[si] || '', vb = b[si] || ''
        const na = parseFloat(va.replace(/[^\d.-]/g, '')), nb = parseFloat(vb.replace(/[^\d.-]/g, ''))
        if (/^[-+]?[\d,]+(\.\d+)?$/.test(va.trim()) && /^[-+]?[\d,]+(\.\d+)?$/.test(vb.trim())) {
          return (na - nb) * dir
        }
        const da = Date.parse(formatDateString(va)), db = Date.parse(formatDateString(vb))
        if (!isNaN(da) && !isNaN(db) && /\d{4}/.test(va) && /\d{4}/.test(vb)) return (da - db) * dir
        return va.localeCompare(vb, 'zh-CN') * dir
      })
    }
  }
  return { headers: hdrs, rows: result }
}

function applyClean() {
  if (!current.value) return
  const before = rows.value.length
  const { headers: hdrs, rows: cleaned } = cleanData(rows.value, headers.value, clean)
  const wb = current.value.wb
  wb.Sheets[current.value.sheetName] = XLSX.utils.aoa_to_sheet([hdrs, ...cleaned])
  current.value.cleaned = true
  current.value.version++
  // 触发预览刷新：切换 sheetName 引用
  const sn = current.value.sheetName
  current.value.sheetName = ''
  requestAnimationFrame(() => { if (current.value) current.value.sheetName = sn })
  cleanMsg.value = `清洗完成：${before} 行 → ${cleaned.length} 行，可下载当前文件`
}

// ---------- 校验 ----------
const val = reactive({
  enableAmountCheck: false, amountFields: [],
  enableDuplicateCheck: false, contractNoField: '',
  enableDateLogicCheck: false, startDateField: '', endDateField: '',
  enableFormatCheck: false, idCardField: '', phoneField: '',
  enableCrossTableCheck: false, crossTableColumn: '',
  enableMissingAttachmentCheck: false, attachmentField: '',
})

function runValidation() {
  const errs = []
  const highlighted = new Set()
  const hdrs = headers.value, data = rows.value
  const push = (ri, column, message, value) => {
    errs.push({ row: ri + 2, column, message, value })
    highlighted.add(ri)
  }
  if (val.enableAmountCheck) {
    val.amountFields.forEach(field => {
      const ci = hdrs.indexOf(field)
      if (ci < 0) return
      data.forEach((row, ri) => {
        const v = row[ci]
        if (!v || !String(v).trim()) return
        const n = parseFloat(String(v).replace(/[^\d.-]/g, ''))
        if (isNaN(n)) push(ri, field, '金额不是数字', v)
        else if (n < 0) push(ri, field, '金额不能为负数', v)
      })
    })
  }
  if (val.enableDuplicateCheck && val.contractNoField) {
    const ci = hdrs.indexOf(val.contractNoField)
    const seen = {}
    data.forEach((row, ri) => {
      const v = row[ci]
      if (!v || !v.trim()) return
      if (seen[v] !== undefined) push(ri, val.contractNoField, `重复（第 ${seen[v]} 行已存在）`, v)
      else seen[v] = ri + 2
    })
  }
  if (val.enableDateLogicCheck && val.startDateField && val.endDateField) {
    const si = hdrs.indexOf(val.startDateField), ei = hdrs.indexOf(val.endDateField)
    data.forEach((row, ri) => {
      const s = Date.parse(formatDateString(row[si] || '')), e = Date.parse(formatDateString(row[ei] || ''))
      if (!isNaN(s) && !isNaN(e) && e < s) push(ri, val.endDateField, '结束日期早于开始日期', `${row[si]} > ${row[ei]}`)
    })
  }
  if (val.enableFormatCheck) {
    if (val.idCardField) {
      const ci = hdrs.indexOf(val.idCardField)
      const pat = /^[1-9]\d{5}(18|19|20)\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\d{3}[\dXx]$/
      data.forEach((row, ri) => {
        const v = (row[ci] || '').trim()
        if (v && !pat.test(v)) push(ri, val.idCardField, '身份证号格式不正确', v)
      })
    }
    if (val.phoneField) {
      const ci = hdrs.indexOf(val.phoneField)
      data.forEach((row, ri) => {
        const v = (row[ci] || '').replace(/\s/g, '')
        if (v && !/^1[3-9]\d{9}$/.test(v)) push(ri, val.phoneField, '手机号格式不正确', row[ci])
      })
    }
  }
  if (val.enableCrossTableCheck && val.crossTableColumn) {
    const ci = hdrs.indexOf(val.crossTableColumn)
    const others = new Set()
    let foundSheet = false
    for (const sn of current.value.wb.SheetNames) {
      if (sn === current.value.sheetName) continue
      const other = sheetAoa(current.value.wb, sn)
      const oi = (other[0] || []).indexOf(val.crossTableColumn)
      if (oi < 0) continue
      foundSheet = true
      other.slice(1).forEach(r => { if (r[oi]) others.add(String(r[oi]).trim()) })
    }
    if (!foundSheet) {
      valMsg.value = `其他工作表里没有同名列「${val.crossTableColumn}」，交叉表校验未执行`
    } else if (ci >= 0) {
      data.forEach((row, ri) => {
        const v = (row[ci] || '').trim()
        if (v && !others.has(v)) push(ri, val.crossTableColumn, '在其他工作表同名列中不存在', v)
      })
    }
  }
  if (val.enableMissingAttachmentCheck && val.attachmentField) {
    const ci = hdrs.indexOf(val.attachmentField)
    data.forEach((row, ri) => {
      if (!row[ci] || !String(row[ci]).trim()) push(ri, val.attachmentField, '缺失附件', '(空)')
    })
  }
  errors.value = errs
  highlightedRows.value = highlighted
  if (!valMsg.value || errs.length) {
    valMsg.value = errs.length ? `校验完成：发现 ${errs.length} 个问题，预览中已标红对应行` : '校验完成：未发现问题'
  }
}
function exportErrorReport() {
  const wb = XLSX.utils.book_new()
  const ws = XLSX.utils.aoa_to_sheet([
    ['行号', '列名', '问题', '值'],
    ...errors.value.map(e => [e.row, e.column, e.message, e.value]),
  ])
  XLSX.utils.book_append_sheet(wb, ws, '错误报告')
  downloadWorkbook(wb, '错误报告.xlsx')
}
function exportWithErrors() {
  const byRow = {}
  errors.value.forEach(e => { (byRow[e.row] = byRow[e.row] || []).push(`${e.column}: ${e.message}`) })
  const wb = XLSX.utils.book_new()
  const ws = XLSX.utils.aoa_to_sheet([
    [...headers.value, '错误说明'],
    ...rows.value.map((row, ri) => [...row, (byRow[ri + 2] || []).join('；')]),
  ])
  XLSX.utils.book_append_sheet(wb, ws, current.value.sheetName)
  const report = XLSX.utils.aoa_to_sheet([
    ['行号', '列名', '问题', '值'],
    ...errors.value.map(e => [e.row, e.column, e.message, e.value]),
  ])
  XLSX.utils.book_append_sheet(wb, report, '错误报告')
  downloadWorkbook(wb, current.value.name.replace(/\.(xls|csv)$/i, '') + '_带错误说明.xlsx')
}

// ---------- 统计 ----------
const stats = reactive({
  enableGroupStats: true, groupByField: '', valueFields: [], aggregationType: 'sum',
  enablePivotTable: false, pivotRowField: '', pivotColField: '', pivotValueField: '', pivotAggType: 'sum',
  enableAdvancedPivot: false, advancedPivotRow: '', advancedPivotCol: '', advancedPivotValues: [], advancedPivotAgg: 'sum',
})

const num = (v) => parseFloat(String(v ?? '').replace(/[^\d.-]/g, ''))
function calcAgg(vals, type, rawVals) {
  const nums = vals.filter(v => !isNaN(v))
  switch (type) {
    case 'sum': return nums.reduce((a, b) => a + b, 0)
    case 'average': return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0
    case 'count': return rawVals ? rawVals.length : vals.length
    case 'count_numbers': return nums.length
    case 'max': return nums.length ? Math.max(...nums) : 0
    case 'min': return nums.length ? Math.min(...nums) : 0
    case 'median': {
      if (!nums.length) return 0
      const s = [...nums].sort((a, b) => a - b)
      return s.length % 2 ? s[(s.length - 1) / 2] : (s[s.length / 2 - 1] + s[s.length / 2]) / 2
    }
    case 'var': case 'varp': case 'stddev': case 'stddevp': {
      if (!nums.length) return 0
      const mean = nums.reduce((a, b) => a + b, 0) / nums.length
      const ss = nums.reduce((a, b) => a + (b - mean) ** 2, 0)
      const variance = type.endsWith('p') ? ss / nums.length : (nums.length < 2 ? 0 : ss / (nums.length - 1))
      return type.startsWith('std') ? Math.sqrt(variance) : variance
    }
    case 'distinct_count': return new Set(rawVals || vals).size
    default: return nums.reduce((a, b) => a + b, 0)
  }
}
const fmt = (v) => typeof v !== 'number' || isNaN(v) ? v : (Number.isInteger(v) ? v : parseFloat(v.toFixed(2)))

function buildPivot(rowField, colField, valueFields, aggType) {
  const hdrs = headers.value, data = rows.value
  const ri = hdrs.indexOf(rowField), ci = hdrs.indexOf(colField)
  const vis = valueFields.map(f => hdrs.indexOf(f))
  if (ri < 0 || ci < 0 || vis.some(i => i < 0)) return null
  const cells = {} // rowKey -> colKey -> [rawVals per valueField]
  const rowKeys = new Set(), colKeys = new Set()
  data.forEach(row => {
    const rk = row[ri] || '(空)', ck = row[ci] || '(空)'
    rowKeys.add(rk); colKeys.add(ck)
    cells[rk] = cells[rk] || {}
    cells[rk][ck] = cells[rk][ck] || valueFields.map(() => [])
    vis.forEach((vi, k) => cells[rk][ck][k].push(row[vi]))
  })
  const sortedRows = [...rowKeys].sort((a, b) => a.localeCompare(b, 'zh-CN'))
  const sortedCols = [...colKeys].sort((a, b) => a.localeCompare(b, 'zh-CN'))
  const percentTypes = ['percent_of_total', 'percent_of_col', 'percent_of_row', 'difference_from', 'percent_diff_from']
  const baseAgg = percentTypes.includes(aggType) ? 'sum' : aggType
  // 单值字段时支持百分比/差异/排名；多值字段每列展开
  const outHeaders = [rowField]
  if (valueFields.length === 1) outHeaders.push(...sortedCols, '合计')
  else sortedCols.forEach(ck => valueFields.forEach(vf => outHeaders.push(`${ck}_${vf}`)))
  if (valueFields.length > 1) valueFields.forEach(vf => outHeaders.push(`合计_${vf}`))

  const base = {} // rk -> ck -> [agg per vf]
  sortedRows.forEach(rk => {
    base[rk] = {}
    sortedCols.forEach(ck => {
      const raw = cells[rk]?.[ck] || valueFields.map(() => [])
      base[rk][ck] = raw.map(vals => calcAgg(vals.map(num), baseAgg, vals))
    })
  })
  const rowTotal = {}, colTotal = {}
  let grand = 0
  sortedRows.forEach(rk => {
    rowTotal[rk] = sortedCols.reduce((s, ck) => s + (base[rk][ck][0] || 0), 0)
    grand += rowTotal[rk]
  })
  sortedCols.forEach(ck => {
    colTotal[ck] = sortedRows.reduce((s, rk) => s + (base[rk][ck][0] || 0), 0)
  })
  const rankOf = {}
  ;[...sortedRows].sort((a, b) => rowTotal[b] - rowTotal[a]).forEach((rk, i) => { rankOf[rk] = i + 1 })

  const outRows = sortedRows.map(rk => {
    if (valueFields.length > 1) {
      const vals = []
      sortedCols.forEach(ck => base[rk][ck].forEach(v => vals.push(fmt(v))))
      valueFields.forEach((_, k) => {
        vals.push(fmt(sortedCols.reduce((s, ck) => s + (base[rk][ck][k] || 0), 0)))
      })
      return [rk, ...vals]
    }
    const vals = sortedCols.map(ck => {
      const has = cells[rk]?.[ck]?.[0]?.length
      if (!has) return ''
      const v = base[rk][ck][0]
      switch (aggType) {
        case 'percent_of_total': return grand ? `${(v / grand * 100).toFixed(2)}%` : '0%'
        case 'percent_of_col': return colTotal[ck] ? `${(v / colTotal[ck] * 100).toFixed(2)}%` : '0%'
        case 'percent_of_row': return rowTotal[rk] ? `${(v / rowTotal[rk] * 100).toFixed(2)}%` : '0%'
        case 'difference_from': return fmt(v - (base[rk][sortedCols[0]][0] || 0))
        case 'percent_diff_from': {
          const fv = base[rk][sortedCols[0]][0] || 0
          return fv ? `${((v - fv) / fv * 100).toFixed(2)}%` : '0%'
        }
        default: return fmt(v)
      }
    })
    let total = fmt(rowTotal[rk])
    if (aggType === 'rank') total = rankOf[rk]
    if (aggType === 'rank_percent') total = `${(rankOf[rk] / sortedRows.length * 100).toFixed(1)}%`
    if (aggType === 'percent_of_row') total = '100%'
    return [rk, ...vals, total]
  })
  if (valueFields.length === 1) {
    const totalRow = ['合计', ...sortedCols.map(ck => {
      if (aggType === 'percent_of_total') return grand ? `${(colTotal[ck] / grand * 100).toFixed(2)}%` : '0%'
      if (aggType === 'percent_of_col') return '100%'
      if (aggType === 'percent_of_row') return grand ? `${(colTotal[ck] / grand * 100).toFixed(2)}%` : '0%'
      return fmt(colTotal[ck])
    }), aggType.startsWith('percent') ? '100%' : fmt(grand)]
    outRows.push(totalRow)
  }
  return { headers: outHeaders, rows: outRows }
}

function runStats() {
  const results = {}
  const hdrs = headers.value, data = rows.value
  if (stats.enableGroupStats && stats.groupByField && stats.valueFields.length) {
    const gi = hdrs.indexOf(stats.groupByField)
    const groups = {}
    data.forEach(row => {
      const key = row[gi] || '(空)'
      groups[key] = groups[key] || stats.valueFields.map(() => [])
      stats.valueFields.forEach((f, k) => groups[key][k].push(row[hdrs.indexOf(f)]))
    })
    const aggLabel = AGGS.find(a => a.value === stats.aggregationType)?.label || stats.aggregationType
    results.groupStats = {
      headers: [stats.groupByField, ...stats.valueFields.map(f => `${f}（${aggLabel}）`), '行数'],
      rows: Object.keys(groups).sort((a, b) => a.localeCompare(b, 'zh-CN')).map(key => [
        key,
        ...groups[key].map(vals => fmt(calcAgg(vals.map(num), stats.aggregationType, vals))),
        groups[key][0].length,
      ]),
    }
  }
  if (stats.enablePivotTable && stats.pivotRowField && stats.pivotColField && stats.pivotValueField) {
    results.pivotTable = buildPivot(stats.pivotRowField, stats.pivotColField, [stats.pivotValueField], stats.pivotAggType)
  }
  if (stats.enableAdvancedPivot && stats.advancedPivotRow && stats.advancedPivotCol && stats.advancedPivotValues.length) {
    results.advancedPivot = buildPivot(stats.advancedPivotRow, stats.advancedPivotCol, stats.advancedPivotValues, stats.advancedPivotAgg)
  }
  const has = Object.values(results).some(Boolean)
  statsResults.value = has ? results : null
  statsMsg.value = has ? '分析完成' : '请至少启用一项并选好字段'
}
const statsBlocks = computed(() => {
  if (!statsResults.value) return []
  return [
    statsResults.value.groupStats && { title: '分组统计', ...statsResults.value.groupStats },
    statsResults.value.pivotTable && { title: '透视表', ...statsResults.value.pivotTable },
    statsResults.value.advancedPivot && { title: '高级透视', ...statsResults.value.advancedPivot },
  ].filter(Boolean)
})
function exportStats() {
  const wb = XLSX.utils.book_new()
  statsBlocks.value.forEach(block => {
    const ws = XLSX.utils.aoa_to_sheet([block.headers, ...block.rows])
    XLSX.utils.book_append_sheet(wb, ws, block.title.slice(0, 31))
  })
  downloadWorkbook(wb, '统计报告.xlsx')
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
.panel { display: flex; flex-direction: column; gap: 14px; }
.row { display: flex; align-items: center; }
.wrap { flex-wrap: wrap; }
.gap { gap: 8px; }
.spacer { flex: 1; }
.muted { color: var(--text-tertiary); font-size: 13px; }
.msg { color: var(--accent); font-size: 14px; margin: 0; }
.btn {
  padding: 7px 14px; border-radius: 8px; border: 1px solid var(--border);
  background: var(--bg-raised); color: var(--text-primary); cursor: pointer; font-size: 14px;
}
.btn.primary { background: var(--accent); color: #fff; border-color: var(--accent); }
.btn.danger { color: #c0392b; }
.chip-btn {
  padding: 6px 12px; border-radius: 999px; border: 1px solid var(--border);
  background: var(--bg-raised); color: var(--text-primary); cursor: pointer; font-size: 13px;
}
.chip-btn.active { border-color: var(--accent); color: var(--accent); }
.tag { margin-left: 6px; font-size: 11px; color: var(--accent); }
select, input[type="text"], input:not([type]) {
  padding: 6px 8px; border-radius: 8px; border: 1px solid var(--border);
  background: var(--bg-raised); color: var(--text-primary); font-size: 14px;
}
input.short { width: 90px; }
.table-wrap { overflow-x: auto; border: 1px solid var(--border); border-radius: 10px; }
table { border-collapse: collapse; width: 100%; font-size: 13px; }
th, td { padding: 6px 10px; border-bottom: 1px solid var(--border); text-align: left; white-space: nowrap; }
th { background: var(--bg-muted); color: var(--text-primary); }
td { color: var(--text-secondary, var(--text-primary)); }
tr.error td { background: rgba(192, 57, 43, 0.12); }
.tabs { display: flex; gap: 8px; }
.tabs button {
  flex: 1; padding: 9px; border-radius: 10px; border: 1px solid var(--border);
  background: var(--bg-muted); color: var(--text-primary); cursor: pointer; font-size: 15px;
}
.tabs button.active { background: var(--accent); color: #fff; border-color: var(--accent); }
.options { display: flex; flex-direction: column; gap: 12px; }
fieldset { border: 1px solid var(--border); border-radius: 10px; padding: 10px 12px; margin: 0; }
legend { padding: 0 6px; }
.check { display: inline-flex; align-items: center; gap: 6px; font-size: 14px; color: var(--text-primary); cursor: pointer; }
.chip-check {
  border: 1px solid var(--border); border-radius: 999px; padding: 4px 10px; background: var(--bg-raised);
}
.rename-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(180px, 1fr)); gap: 8px; }
.rename-grid label { display: flex; flex-direction: column; gap: 4px; font-size: 13px; color: var(--text-tertiary); }
h4 { margin: 4px 0; color: var(--text-primary); }
</style>
