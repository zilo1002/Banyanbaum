// @ts-nocheck
import { useState, useCallback, useMemo, useEffect } from 'react'
import * as XLSX from 'xlsx'
import localforage from 'localforage'
import { v4 as uuidv4 } from 'uuid'
import './App.css'

// 类型定义
interface FileItem {
  id: string
  name: string
  size: number
  uploadTime: Date
  backupTime: Date | null
  data: any
  sheetName: string
  status: 'pending' | 'uploading' | 'uploaded' | 'backuped' | 'error' | 'cleaned'
  error?: string
}

interface CleaningOptions {
  removeEmptyRows: boolean
  removeEmptyCols: boolean
  removeDuplicates: boolean
  duplicateFields: string[]
  formatDate: boolean
  dateFields: string[]
  formatAmount: boolean
  amountFields: string[]
  formatText: boolean
  textFields: string[]
  trimWhitespace: boolean
  removeIllegalChars: boolean
  replaceText: boolean
  replaceOldValue: string
  replaceNewValue: string
  mergeColumns: boolean
  mergeColumnFields: string[]
  mergeColumnSeparator: string
  splitColumn: boolean
  splitColumnField: string
  splitColumnSeparator: string
  renameColumns: boolean
  columnRenameMap: { [key: string]: string }
  sortData: boolean
  sortField: string
  sortOrder: 'asc' | 'desc'
}

// 验证错误类型
interface ValidationError {
  row: number
  column: string
  type: 'amount' | 'duplicate' | 'date' | 'format' | 'missing' | 'cross_table'
  message: string
  value: string
}

// 验证选项
interface ValidationOptions {
  enableAmountCheck: boolean
  amountFields: string[]
  enableDuplicateCheck: boolean
  contractNoField: string
  enableDateLogicCheck: boolean
  startDateField: string
  endDateField: string
  enableFormatCheck: boolean
  idCardField: string
  phoneField: string
  enableCrossTableCheck: boolean
  crossTableColumn: string
  enableMissingAttachmentCheck: boolean
  attachmentField: string
  enableHighlightErrors: boolean
  enableExportReport: boolean
  enableExportWithHighlight: boolean  // 导出时标红错误单元格
}

// 统计选项类型
interface StatisticsOptions {
  enableGroupStats: boolean
  groupByField: string
  valueFields: string[]
  aggregationType: 'sum' | 'average' | 'count' | 'max' | 'min' | 'variance' | 'stddev' | 'distinct_count' | 'earliest' | 'latest' | 'median'
  enablePivotTable: boolean
  pivotRowField: string
  pivotColField: string
  pivotValueField: string
  pivotAggType: string  // 支持更多聚合类型
  enableExportStats: boolean
  enableAdvancedPivot: boolean
  advancedPivotRow: string
  advancedPivotCol: string
  advancedPivotValues: string[]
  advancedPivotAggs: string[]
}

// 所有支持的聚合方式
const AGGREGATION_TYPES = [
  // 数值聚合
  { value: 'sum', label: '求和', category: '数值' },
  { value: 'average', label: '平均值', category: '数值' },
  { value: 'count', label: '计数', category: '数值' },
  { value: 'count_numbers', label: '数值计数', category: '数值' },
  { value: 'max', label: '最大值', category: '数值' },
  { value: 'min', label: '最小值', category: '数值' },
  // 统计聚合
  { value: 'var', label: '方差(Var)', category: '统计' },
  { value: 'varp', label: '总体方差(Varp)', category: '统计' },
  { value: 'stddev', label: '标准差(StdDev)', category: '统计' },
  { value: 'stddevp', label: '总体标准差(StdDevp)', category: '统计' },
  // 文本聚合
  { value: 'distinct_count', label: '非重复计数', category: '文本' },
  // 百分比聚合
  { value: 'percent_of_total', label: '总计百分比', category: '百分比' },
  { value: 'percent_of_col', label: '列汇总百分比', category: '百分比' },
  { value: 'percent_of_row', label: '行汇总百分比', category: '百分比' },
  { value: 'percent_of_parent_row', label: '父行汇总百分比', category: '百分比' },
  { value: 'percent_of_parent_col', label: '父列汇总百分比', category: '百分比' },
  // 差异聚合
  { value: 'difference_from', label: '差异', category: '差异' },
  { value: 'percent_diff_from', label: '差异百分比', category: '差异' },
  // 排名聚合
  { value: 'rank', label: '排名', category: '排名' },
  { value: 'rank_percent', label: '百分比排名', category: '排名' },
]

localforage.config({
  name: 'excel-tool',
  storeName: 'files'
})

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
    const files = Array.from(e.dataTransfer.files).filter(
      file => file.name.endsWith('.xlsx') || file.name.endsWith('.xls')
    )
    if (files.length > 0) {
      onFilesSelected(files)
    }
  }, [onFilesSelected])

  const triggerFileInput = useCallback(() => {
    const input = document.createElement('input')
    input.type = 'file'
    input.accept = '.xlsx,.xls'
    input.multiple = true
    input.click()
    input.onchange = (e) => {
      const files = (e.target as HTMLInputElement).files
      if (files && files.length > 0) {
        onFilesSelected(Array.from(files))
      }
    }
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
      <p className="upload-text">点击选择Excel文件</p>
      <p className="upload-hint">支持从手机存储、电脑文件夹选择（.xlsx, .xls）</p>
      <div className="upload-btn">
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
          <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
          <polyline points="17 8 12 3 7 8" />
          <line x1="12" y1="3" x2="12" y2="15" />
        </svg>
        选择文件
      </div>
    </div>
  )
}

// 数据预览表格组件
function DataPreview({ data, columns }: { data: any[][], columns: string[] }) {
  if (!data || data.length === 0) return null

  const previewRows = data.slice(0, 10)

  return (
    <div className="data-preview">
      <div className="preview-title">数据预览（前10行）</div>
      <div className="preview-table-wrapper">
        <table className="preview-table">
          <thead>
            <tr>
              {columns.map((col, i) => (
                <th key={i}>{col || `列${i + 1}`}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {previewRows.map((row, rowIndex) => (
              <tr key={rowIndex}>
                {columns.map((_, colIndex) => (
                  <td key={colIndex}>{String(row[colIndex] ?? '')}</td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="preview-footer">
        共 {data.length} 行 x {columns.length} 列
      </div>
    </div>
  )
}

// 数据清洗工具面板
function CleaningPanel({
  columns,
  onClean,
  isProcessing
}: {
  columns: string[]
  onClean: (options: CleaningOptions) => void
  isProcessing: boolean
}) {
  const [options, setOptions] = useState<CleaningOptions>({
    removeEmptyRows: true,
    removeEmptyCols: false,
    removeDuplicates: false,
    duplicateFields: [],
    formatDate: false,
    dateFields: [],
    formatAmount: false,
    amountFields: [],
    formatText: false,
    textFields: [],
    trimWhitespace: true,
    removeIllegalChars: false,
    replaceText: false,
    replaceOldValue: '',
    replaceNewValue: '',
    mergeColumns: false,
    mergeColumnFields: [],
    mergeColumnSeparator: ' ',
    splitColumn: false,
    splitColumnField: '',
    splitColumnSeparator: ',',
    renameColumns: false,
    columnRenameMap: {},
    sortData: false,
    sortField: '',
    sortOrder: 'asc'
  })

  const handleFieldToggle = (field: string, fieldList: string[], setFieldList: (list: string[]) => void) => {
    if (fieldList.includes(field)) {
      setFieldList(fieldList.filter(f => f !== field))
    } else {
      setFieldList([...fieldList, field])
    }
  }

  const handleClean = () => {
    onClean(options)
  }

  return (
    <div className="cleaning-panel">
      <div className="panel-title">数据清洗选项</div>

      <div className="clean-options">
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.removeEmptyRows}
            onChange={(e) => setOptions({...options, removeEmptyRows: e.target.checked})}
          />
          <span className="option-label">去除空行</span>
        </label>

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.removeEmptyCols}
            onChange={(e) => setOptions({...options, removeEmptyCols: e.target.checked})}
          />
          <span className="option-label">去除空列</span>
        </label>

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.trimWhitespace}
            onChange={(e) => setOptions({...options, trimWhitespace: e.target.checked})}
          />
          <span className="option-label">删除隐藏空格</span>
        </label>

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.removeDuplicates}
            onChange={(e) => setOptions({...options, removeDuplicates: e.target.checked})}
          />
          <span className="option-label">去重（按指定字段）</span>
        </label>

        {options.removeDuplicates && (
          <div className="field-selector">
            <div className="field-label">选择去重字段：</div>
            <div className="field-list">
              {columns.map(col => (
                <label key={col} className="field-item">
                  <input
                    type="checkbox"
                    checked={options.duplicateFields.includes(col)}
                    onChange={() => handleFieldToggle(col, options.duplicateFields, (list) => setOptions({...options, duplicateFields: list}))}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
          </div>
        )}

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.formatDate}
            onChange={(e) => setOptions({...options, formatDate: e.target.checked})}
          />
          <span className="option-label">统一日期格式（YYYY-MM-DD）</span>
        </label>

        {options.formatDate && (
          <div className="field-selector">
            <div className="field-label">选择日期字段：</div>
            <div className="field-list">
              {columns.map(col => (
                <label key={col} className="field-item">
                  <input
                    type="checkbox"
                    checked={options.dateFields.includes(col)}
                    onChange={() => handleFieldToggle(col, options.dateFields, (list) => setOptions({...options, dateFields: list}))}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
          </div>
        )}

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.formatAmount}
            onChange={(e) => setOptions({...options, formatAmount: e.target.checked})}
          />
          <span className="option-label">统一金额格式（保留2位小数）</span>
        </label>

        {options.formatAmount && (
          <div className="field-selector">
            <div className="field-label">选择金额字段：</div>
            <div className="field-list">
              {columns.map(col => (
                <label key={col} className="field-item">
                  <input
                    type="checkbox"
                    checked={options.amountFields.includes(col)}
                    onChange={() => handleFieldToggle(col, options.amountFields, (list) => setOptions({...options, amountFields: list}))}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
          </div>
        )}

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.formatText}
            onChange={(e) => setOptions({...options, formatText: e.target.checked})}
          />
          <span className="option-label">统一文本格式（全角转半角/首字母大写）</span>
        </label>

        {options.formatText && (
          <div className="field-selector">
            <div className="field-label">选择文本字段：</div>
            <div className="field-list">
              {columns.map(col => (
                <label key={col} className="field-item">
                  <input
                    type="checkbox"
                    checked={options.textFields.includes(col)}
                    onChange={() => handleFieldToggle(col, options.textFields, (list) => setOptions({...options, textFields: list}))}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
          </div>
        )}

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.removeIllegalChars}
            onChange={(e) => setOptions({...options, removeIllegalChars: e.target.checked})}
          />
          <span className="option-label">去除非法字符（特殊符号/控制字符）</span>
        </label>

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.replaceText}
            onChange={(e) => setOptions({...options, replaceText: e.target.checked})}
          />
          <span className="option-label">批量替换字段内容</span>
        </label>

        {options.replaceText && (
          <div className="field-selector replace-selector">
            <div className="replace-inputs">
              <input
                type="text"
                className="replace-input"
                placeholder="被替换的内容"
                value={options.replaceOldValue}
                onChange={(e) => setOptions({...options, replaceOldValue: e.target.value})}
              />
              <span className="replace-arrow">→</span>
              <input
                type="text"
                className="replace-input"
                placeholder="替换为"
                value={options.replaceNewValue}
                onChange={(e) => setOptions({...options, replaceNewValue: e.target.value})}
              />
            </div>
          </div>
        )}

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.mergeColumns}
            onChange={(e) => setOptions({...options, mergeColumns: e.target.checked})}
          />
          <span className="option-label">合并列（将多个列合并为一个）</span>
        </label>

        {options.mergeColumns && (
          <div className="field-selector">
            <div className="field-label">选择要合并的列：</div>
            <div className="field-list">
              {columns.map(col => (
                <label key={col} className="field-item">
                  <input
                    type="checkbox"
                    checked={options.mergeColumnFields.includes(col)}
                    onChange={() => handleFieldToggle(col, options.mergeColumnFields, (list) => setOptions({...options, mergeColumnFields: list}))}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
            <div className="merge-separator">
              <label className="separator-label">合并分隔符：</label>
              <input
                type="text"
                className="separator-input"
                placeholder="如：、-或空格"
                value={options.mergeColumnSeparator}
                onChange={(e) => setOptions({...options, mergeColumnSeparator: e.target.value})}
              />
            </div>
          </div>
        )}

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.splitColumn}
            onChange={(e) => setOptions({...options, splitColumn: e.target.checked})}
          />
          <span className="option-label">拆分列（按分隔符拆分为多列）</span>
        </label>

        {options.splitColumn && (
          <div className="field-selector">
            <div className="field-label">选择要拆分的列：</div>
            <div className="field-list">
              {columns.map(col => (
                <label key={col} className="field-item radio-item">
                  <input
                    type="radio"
                    name="splitColumnField"
                    checked={options.splitColumnField === col}
                    onChange={() => setOptions({...options, splitColumnField: col})}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
            <div className="split-separator">
              <label className="separator-label">分隔符：</label>
              <input
                type="text"
                className="separator-input"
                placeholder="如：, 或 - 或 |"
                value={options.splitColumnSeparator}
                onChange={(e) => setOptions({...options, splitColumnSeparator: e.target.value})}
              />
            </div>
          </div>
        )}

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.renameColumns}
            onChange={(e) => setOptions({...options, renameColumns: e.target.checked})}
          />
          <span className="option-label">批量重命名列</span>
        </label>

        {options.renameColumns && (
          <div className="field-selector">
            <div className="field-label">输入新列名（留空表示不修改）：</div>
            <div className="rename-list">
              {columns.map(col => (
                <div key={col} className="rename-item">
                  <span className="rename-old">{col || `列${columns.indexOf(col) + 1}`}</span>
                  <span className="rename-arrow">→</span>
                  <input
                    type="text"
                    className="rename-input"
                    placeholder="新列名"
                    value={options.columnRenameMap[col] || ''}
                    onChange={(e) => setOptions({
                      ...options,
                      columnRenameMap: {
                        ...options.columnRenameMap,
                        [col]: e.target.value
                      }
                    })}
                  />
                </div>
              ))}
            </div>
          </div>
        )}

        <label className="option-item">
          <input
            type="checkbox"
            checked={options.sortData}
            onChange={(e) => setOptions({...options, sortData: e.target.checked})}
          />
          <span className="option-label">数据排序</span>
        </label>

        {options.sortData && (
          <div className="field-selector">
            <div className="sort-controls">
              <div className="sort-field-row">
                <label className="sort-label">排序字段：</label>
                <select
                  className="sort-select"
                  value={options.sortField}
                  onChange={(e) => setOptions({...options, sortField: e.target.value})}
                >
                  <option value="">请选择字段</option>
                  {columns.map(col => (
                    <option key={col} value={col}>
                      {col || `列${columns.indexOf(col) + 1}`}
                    </option>
                  ))}
                </select>
              </div>
              <div className="sort-order-row">
                <label className="sort-label">排序方式：</label>
                <div className="sort-order-buttons">
                  <button
                    type="button"
                    className={`sort-order-btn ${options.sortOrder === 'asc' ? 'active' : ''}`}
                    onClick={() => setOptions({...options, sortOrder: 'asc'})}
                  >
                    <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <path d="M12 19V5M5 12l7-7 7 7"/>
                    </svg>
                    升序
                  </button>
                  <button
                    type="button"
                    className={`sort-order-btn ${options.sortOrder === 'desc' ? 'active' : ''}`}
                    onClick={() => setOptions({...options, sortOrder: 'desc'})}
                  >
                    <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                      <path d="M12 5v14M5 12l7 7 7-7"/>
                    </svg>
                    降序
                  </button>
                </div>
              </div>
            </div>
          </div>
        )}
      </div>

      <button
        className="clean-btn"
        onClick={handleClean}
        disabled={isProcessing}
      >
        {isProcessing ? '处理中...' : '开始清洗'}
      </button>
    </div>
  )
}

// 数据校验工具面板
function ValidationPanel({
  columns,
  onValidate,
  isProcessing
}: {
  columns: string[]
  onValidate: (options: ValidationOptions) => void
  isProcessing: boolean
}) {
  const [options, setOptions] = useState<ValidationOptions>({
    enableAmountCheck: false,
    amountFields: [],
    enableDuplicateCheck: false,
    contractNoField: '',
    enableDateLogicCheck: false,
    startDateField: '',
    endDateField: '',
    enableFormatCheck: false,
    idCardField: '',
    phoneField: '',
    enableCrossTableCheck: false,
    crossTableColumn: '',
    enableMissingAttachmentCheck: false,
    attachmentField: '',
    enableHighlightErrors: true,
    enableExportReport: false,
    enableExportWithHighlight: true  // 导出时标红错误单元格
  })

  const handleFieldToggle = (field: string, fieldList: string[], setFieldList: (list: string[]) => void) => {
    if (fieldList.includes(field)) {
      setFieldList(fieldList.filter(f => f !== field))
    } else {
      setFieldList([...fieldList, field])
    }
  }

  return (
    <div className="cleaning-panel validation-panel">
      <div className="panel-title">数据校验选项</div>

      <div className="clean-options">
        {/* 金额合计校验 */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enableAmountCheck}
            onChange={(e) => setOptions({...options, enableAmountCheck: e.target.checked})}
          />
          <span className="option-label">金额合计校验</span>
        </label>

        {options.enableAmountCheck && (
          <div className="field-selector">
            <div className="field-label">选择金额字段：</div>
            <div className="field-list">
              {columns.map(col => (
                <label key={col} className="field-item">
                  <input
                    type="checkbox"
                    checked={options.amountFields.includes(col)}
                    onChange={() => handleFieldToggle(col, options.amountFields, (list) => setOptions({...options, amountFields: list}))}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
            {options.amountFields.length > 0 && (
              <div className="validation-summary">
                选中的金额字段将进行合计校验
              </div>
            )}
          </div>
        )}

        {/* 重复合同编号检测 */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enableDuplicateCheck}
            onChange={(e) => setOptions({...options, enableDuplicateCheck: e.target.checked})}
          />
          <span className="option-label">重复合同编号检测</span>
        </label>

        {options.enableDuplicateCheck && (
          <div className="field-selector">
            <div className="field-label">选择合同编号字段：</div>
            <div className="field-list single-select">
              {columns.map(col => (
                <label key={col} className="field-item radio-item">
                  <input
                    type="radio"
                    name="contractNoField"
                    checked={options.contractNoField === col}
                    onChange={() => setOptions({...options, contractNoField: col})}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
          </div>
        )}

        {/* 日期逻辑检测 */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enableDateLogicCheck}
            onChange={(e) => setOptions({...options, enableDateLogicCheck: e.target.checked})}
          />
          <span className="option-label">日期逻辑检测（结束不能早于开始）</span>
        </label>

        {options.enableDateLogicCheck && (
          <div className="field-selector">
            <div className="date-fields-row">
              <div className="date-field-item">
                <label className="sort-label">开始日期：</label>
                <select
                  className="sort-select"
                  value={options.startDateField}
                  onChange={(e) => setOptions({...options, startDateField: e.target.value})}
                >
                  <option value="">选择字段</option>
                  {columns.map(col => (
                    <option key={col} value={col}>{col || `列${columns.indexOf(col) + 1}`}</option>
                  ))}
                </select>
              </div>
              <div className="date-field-item">
                <label className="sort-label">结束日期：</label>
                <select
                  className="sort-select"
                  value={options.endDateField}
                  onChange={(e) => setOptions({...options, endDateField: e.target.value})}
                >
                  <option value="">选择字段</option>
                  {columns.map(col => (
                    <option key={col} value={col}>{col || `列${columns.indexOf(col) + 1}`}</option>
                  ))}
                </select>
              </div>
            </div>
          </div>
        )}

        {/* 格式错误提示 */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enableFormatCheck}
            onChange={(e) => setOptions({...options, enableFormatCheck: e.target.checked})}
          />
          <span className="option-label">格式错误提示（身份证、手机号）</span>
        </label>

        {options.enableFormatCheck && (
          <div className="field-selector">
            <div className="date-fields-row">
              <div className="date-field-item">
                <label className="sort-label">身份证字段：</label>
                <select
                  className="sort-select"
                  value={options.idCardField}
                  onChange={(e) => setOptions({...options, idCardField: e.target.value})}
                >
                  <option value="">选择字段</option>
                  {columns.map(col => (
                    <option key={col} value={col}>{col || `列${columns.indexOf(col) + 1}`}</option>
                  ))}
                </select>
              </div>
              <div className="date-field-item">
                <label className="sort-label">手机号字段：</label>
                <select
                  className="sort-select"
                  value={options.phoneField}
                  onChange={(e) => setOptions({...options, phoneField: e.target.value})}
                >
                  <option value="">选择字段</option>
                  {columns.map(col => (
                    <option key={col} value={col}>{col || `列${columns.indexOf(col) + 1}`}</option>
                  ))}
                </select>
              </div>
            </div>
          </div>
        )}

        {/* 跨表数据匹配校验 */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enableCrossTableCheck}
            onChange={(e) => setOptions({...options, enableCrossTableCheck: e.target.checked})}
          />
          <span className="option-label">跨表数据匹配校验</span>
        </label>

        {options.enableCrossTableCheck && (
          <div className="field-selector">
            <div className="field-label">选择需要匹配的字段：</div>
            <div className="field-list">
              {columns.map(col => (
                <label key={col} className="field-item">
                  <input
                    type="checkbox"
                    checked={options.crossTableColumn === col}
                    onChange={() => setOptions({...options, crossTableColumn: col})}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
            <div className="validation-summary">
              将检测该字段值在其他表格中是否存在
            </div>
          </div>
        )}

        {/* 缺失附件提示 */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enableMissingAttachmentCheck}
            onChange={(e) => setOptions({...options, enableMissingAttachmentCheck: e.target.checked})}
          />
          <span className="option-label">缺失附件提示</span>
        </label>

        {options.enableMissingAttachmentCheck && (
          <div className="field-selector">
            <div className="field-label">选择附件字段：</div>
            <div className="field-list single-select">
              {columns.map(col => (
                <label key={col} className="field-item radio-item">
                  <input
                    type="radio"
                    name="attachmentField"
                    checked={options.attachmentField === col}
                    onChange={() => setOptions({...options, attachmentField: col})}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
          </div>
        )}

        {/* 输出错误报告表 */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enableExportReport}
            onChange={(e) => setOptions({...options, enableExportReport: e.target.checked})}
          />
          <span className="option-label">输出错误报告表</span>
        </label>
      </div>

      <button
        className="clean-btn validate-btn"
        onClick={() => onValidate(options)}
        disabled={isProcessing}
      >
        {isProcessing ? '校验中...' : '开始校验'}
      </button>
    </div>
  )
}

// 统计分析面板组件
function StatisticsPanel({
  columns,
  onAnalyze,
  isProcessing
}: {
  columns: string[]
  onAnalyze: (options: StatisticsOptions) => void
  isProcessing: boolean
}) {
  const [options, setOptions] = useState<StatisticsOptions>({
    enableGroupStats: false,
    groupByField: '',
    valueFields: [],
    aggregationType: 'sum',
    enablePivotTable: false,
    pivotRowField: '',
    pivotColField: '',
    pivotValueField: '',
    pivotAggType: 'sum',
    enableExportStats: true,
    enableAdvancedPivot: false,
    advancedPivotRow: '',
    advancedPivotCol: '',
    advancedPivotValues: [],
    advancedPivotAggs: []
  })

  const handleFieldToggle = (field: string, fieldList: string[], setFieldList: (list: string[]) => void) => {
    if (fieldList.includes(field)) {
      setFieldList(fieldList.filter(f => f !== field))
    } else {
      setFieldList([...fieldList, field])
    }
  }

  return (
    <div className="cleaning-panel statistics-panel">
      <div className="panel-title">统计分析选项</div>

      <div className="clean-options">
        {/* 分组统计 */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enableGroupStats}
            onChange={(e) => setOptions({...options, enableGroupStats: e.target.checked})}
          />
          <span className="option-label">分组统计（分类汇总）</span>
        </label>

        {options.enableGroupStats && (
          <div className="field-selector">
            <div className="date-fields-row">
              <div className="date-field-item">
                <label className="sort-label">分组字段：</label>
                <select
                  className="sort-select"
                  value={options.groupByField}
                  onChange={(e) => setOptions({...options, groupByField: e.target.value})}
                >
                  <option value="">选择分组字段</option>
                  {columns.map(col => (
                    <option key={col} value={col}>{col || `列${columns.indexOf(col) + 1}`}</option>
                  ))}
                </select>
              </div>
            </div>

            {/* 聚合方式选择 */}
            <div className="agg-type-section">
              <div className="field-label">选择聚合方式：</div>
              <div className="agg-type-group">
                <div className="agg-type-title">数值型字段专用</div>
                <div className="agg-type-options">
                  <label className={`agg-type-item ${options.aggregationType === 'sum' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="sum" checked={options.aggregationType === 'sum'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>求和</span>
                  </label>
                  <label className={`agg-type-item ${options.aggregationType === 'average' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="average" checked={options.aggregationType === 'average'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>平均值</span>
                  </label>
                  <label className={`agg-type-item ${options.aggregationType === 'max' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="max" checked={options.aggregationType === 'max'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>最大值</span>
                  </label>
                  <label className={`agg-type-item ${options.aggregationType === 'min' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="min" checked={options.aggregationType === 'min'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>最小值</span>
                  </label>
                  <label className={`agg-type-item ${options.aggregationType === 'variance' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="variance" checked={options.aggregationType === 'variance'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>方差</span>
                  </label>
                  <label className={`agg-type-item ${options.aggregationType === 'stddev' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="stddev" checked={options.aggregationType === 'stddev'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>标准差</span>
                  </label>
                </div>
              </div>
              <div className="agg-type-group">
                <div className="agg-type-title">通用（文本/日期/数值）</div>
                <div className="agg-type-options">
                  <label className={`agg-type-item ${options.aggregationType === 'count' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="count" checked={options.aggregationType === 'count'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>计数</span>
                  </label>
                  <label className={`agg-type-item ${options.aggregationType === 'distinct_count' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="distinct_count" checked={options.aggregationType === 'distinct_count'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>非重复计数</span>
                  </label>
                </div>
              </div>
              <div className="agg-type-group">
                <div className="agg-type-title">日期/时间字段专用</div>
                <div className="agg-type-options">
                  <label className={`agg-type-item ${options.aggregationType === 'earliest' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="earliest" checked={options.aggregationType === 'earliest'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>最早日期</span>
                  </label>
                  <label className={`agg-type-item ${options.aggregationType === 'latest' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="latest" checked={options.aggregationType === 'latest'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>最晚日期</span>
                  </label>
                  <label className={`agg-type-item ${options.aggregationType === 'median' ? 'active' : ''}`}>
                    <input type="radio" name="aggType" value="median" checked={options.aggregationType === 'median'} onChange={(e) => setOptions({...options, aggregationType: e.target.value as any})} />
                    <span>中位数</span>
                  </label>
                </div>
              </div>
            </div>

            <div className="field-label">选择统计字段：</div>
            <div className="field-list">
              {columns.map(col => (
                <label key={col} className="field-item">
                  <input
                    type="checkbox"
                    checked={options.valueFields.includes(col)}
                    onChange={() => handleFieldToggle(col, options.valueFields, (list) => setOptions({...options, valueFields: list}))}
                  />
                  <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                </label>
              ))}
            </div>
          </div>
        )}

        {/* 简易透视表 */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enablePivotTable}
            onChange={(e) => setOptions({...options, enablePivotTable: e.target.checked})}
          />
          <span className="option-label">简易透视表</span>
        </label>

        {options.enablePivotTable && (
          <div className="field-selector">
            <div className="pivot-config">
              <div className="pivot-row">
                <div className="date-field-item">
                  <label className="sort-label">行字段：</label>
                  <select
                    className="sort-select"
                    value={options.pivotRowField}
                    onChange={(e) => setOptions({...options, pivotRowField: e.target.value})}
                  >
                    <option value="">选择行字段</option>
                    {columns.map(col => (
                      <option key={col} value={col}>{col || `列${columns.indexOf(col) + 1}`}</option>
                    ))}
                  </select>
                </div>
                <div className="date-field-item">
                  <label className="sort-label">列字段：</label>
                  <select
                    className="sort-select"
                    value={options.pivotColField}
                    onChange={(e) => setOptions({...options, pivotColField: e.target.value})}
                  >
                    <option value="">选择列字段</option>
                    {columns.map(col => (
                      <option key={col} value={col}>{col || `列${columns.indexOf(col) + 1}`}</option>
                    ))}
                  </select>
                </div>
              </div>
              <div className="pivot-row">
                <div className="date-field-item">
                  <label className="sort-label">值字段：</label>
                  <select
                    className="sort-select"
                    value={options.pivotValueField}
                    onChange={(e) => setOptions({...options, pivotValueField: e.target.value})}
                  >
                    <option value="">选择值字段</option>
                    {columns.map(col => (
                      <option key={col} value={col}>{col || `列${columns.indexOf(col) + 1}`}</option>
                    ))}
                  </select>
                </div>
                <div className="date-field-item">
                  <label className="sort-label">聚合方式：</label>
                  <select
                    className="sort-select"
                    value={options.pivotAggType}
                    onChange={(e) => setOptions({...options, pivotAggType: e.target.value})}
                  >
                    <optgroup label="数值">
                      <option value="sum">求和</option>
                      <option value="average">平均值</option>
                      <option value="count">计数</option>
                      <option value="count_numbers">数值计数</option>
                      <option value="max">最大值</option>
                      <option value="min">最小值</option>
                    </optgroup>
                    <optgroup label="统计">
                      <option value="var">方差</option>
                      <option value="varp">总体方差</option>
                      <option value="stddev">标准差</option>
                      <option value="stddevp">总体标准差</option>
                    </optgroup>
                    <optgroup label="文本">
                      <option value="distinct_count">非重复计数</option>
                    </optgroup>
                    <optgroup label="百分比">
                      <option value="percent_of_total">总计百分比</option>
                      <option value="percent_of_col">列汇总百分比</option>
                      <option value="percent_of_row">行汇总百分比</option>
                      <option value="percent_of_parent_row">父行汇总百分比</option>
                      <option value="percent_of_parent_col">父列汇总百分比</option>
                    </optgroup>
                    <optgroup label="差异">
                      <option value="difference_from">差异</option>
                      <option value="percent_diff_from">差异百分比</option>
                    </optgroup>
                    <optgroup label="排名">
                      <option value="rank">排名</option>
                      <option value="rank_percent">百分比排名</option>
                    </optgroup>
                  </select>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* 自动生成统计Sheet */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enableExportStats}
            onChange={(e) => setOptions({...options, enableExportStats: e.target.checked})}
          />
          <span className="option-label">导出统计结果到新Sheet</span>
        </label>

        {/* 复杂Excel公式级透视图 */}
        <label className="option-item">
          <input
            type="checkbox"
            checked={options.enableAdvancedPivot}
            onChange={(e) => setOptions({...options, enableAdvancedPivot: e.target.checked})}
          />
          <span className="option-label">复杂Excel公式级透视（多值字段+多聚合）</span>
        </label>

        {options.enableAdvancedPivot && (
          <div className="field-selector">
            <div className="advanced-pivot-config">
              <div className="pivot-row">
                <div className="date-field-item">
                  <label className="sort-label">行字段：</label>
                  <select
                    className="sort-select"
                    value={options.advancedPivotRow}
                    onChange={(e) => setOptions({...options, advancedPivotRow: e.target.value})}
                  >
                    <option value="">选择行字段</option>
                    {columns.map(col => (
                      <option key={col} value={col}>{col || `列${columns.indexOf(col) + 1}`}</option>
                    ))}
                  </select>
                </div>
                <div className="date-field-item">
                  <label className="sort-label">列字段：</label>
                  <select
                    className="sort-select"
                    value={options.advancedPivotCol}
                    onChange={(e) => setOptions({...options, advancedPivotCol: e.target.value})}
                  >
                    <option value="">选择列字段</option>
                    {columns.map(col => (
                      <option key={col} value={col}>{col || `列${columns.indexOf(col) + 1}`}</option>
                    ))}
                  </select>
                </div>
              </div>
              <div className="field-label">选择值字段（可多选）：</div>
              <div className="field-list">
                {columns.map(col => (
                  <label key={col} className="field-item">
                    <input
                      type="checkbox"
                      checked={options.advancedPivotValues.includes(col)}
                      onChange={() => {
                        const newValues = options.advancedPivotValues.includes(col)
                          ? options.advancedPivotValues.filter(v => v !== col)
                          : [...options.advancedPivotValues, col]
                        setOptions({
                          ...options,
                          advancedPivotValues: newValues,
                          advancedPivotAggs: newValues.map((_, i) =>
                            options.advancedPivotAggs[i] || 'sum'
                          )
                        })
                      }}
                    />
                    <span>{col || `列${columns.indexOf(col) + 1}`}</span>
                  </label>
                ))}
              </div>
              {options.advancedPivotValues.length > 0 && (
                <div className="agg-config-list">
                  <div className="field-label">设置每个值字段的聚合方式：</div>
                  {options.advancedPivotValues.map((valField, index) => (
                    <div key={valField} className="agg-config-item">
                      <span className="agg-field-name">{valField}:</span>
                      <select
                        className="sort-select"
                        value={options.advancedPivotAggs[index] || 'sum'}
                        onChange={(e) => {
                          const newAggs = [...options.advancedPivotAggs]
                          newAggs[index] = e.target.value
                          setOptions({...options, advancedPivotAggs: newAggs})
                        }}
                      >
                        <optgroup label="数值">
                          <option value="sum">求和</option>
                          <option value="average">平均值</option>
                          <option value="count">计数</option>
                          <option value="count_numbers">数值计数</option>
                          <option value="max">最大值</option>
                          <option value="min">最小值</option>
                        </optgroup>
                        <optgroup label="统计">
                          <option value="var">方差(Var)</option>
                          <option value="varp">总体方差(Varp)</option>
                          <option value="stddev">标准差(StdDev)</option>
                          <option value="stddevp">总体标准差(StdDevp)</option>
                        </optgroup>
                        <optgroup label="百分比">
                          <option value="percent_of_total">总计百分比</option>
                          <option value="percent_of_col">列汇总百分比</option>
                          <option value="percent_of_row">行汇总百分比</option>
                          <option value="percent_of_parent_row">父行汇总百分比</option>
                          <option value="percent_of_parent_col">父列汇总百分比</option>
                        </optgroup>
                        <optgroup label="差异">
                          <option value="difference_from">差异</option>
                          <option value="percent_diff_from">差异百分比</option>
                        </optgroup>
                        <optgroup label="排名">
                          <option value="rank">排名</option>
                          <option value="rank_percent">百分比排名</option>
                        </optgroup>
                        <optgroup label="文本">
                          <option value="distinct_count">非重复计数</option>
                        </optgroup>
                      </select>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}
      </div>

      <button
        className="clean-btn statistics-btn"
        onClick={() => onAnalyze(options)}
        disabled={isProcessing}
      >
        {isProcessing ? '分析中...' : '开始分析并导出到源文件'}
      </button>
    </div>
  )
}

// 文件卡片组件（带数据预览）
function FileCard({
  file,
  onBackup,
  onDownload,
  onRemove,
  isProcessing
}: {
  file: FileItem
  onBackup: (id: string) => void
  onDownload: (id: string) => void
  onRemove: (id: string) => void
  isProcessing: boolean
}) {
  const formatSize = (bytes: number) => {
    if (bytes < 1024) return bytes + ' B'
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB'
    return (bytes / (1024 * 1024)).toFixed(1) + ' MB'
  }

  const formatTime = (date: Date) => {
    return new Date(date).toLocaleString('zh-CN', {
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit'
    })
  }

  const getStatusBadge = () => {
    switch (file.status) {
      case 'pending':
        return <span className="status-badge pending">待处理</span>
      case 'uploading':
        return <span className="status-badge uploading">上传中</span>
      case 'uploaded':
        return <span className="status-badge uploaded">已上传</span>
      case 'backuped':
        return <span className="status-badge backuped">已备份</span>
      case 'cleaned':
        return <span className="status-badge cleaned">已清洗</span>
      case 'error':
        return <span className="status-badge error">失败</span>
      default:
        return null
    }
  }

  return (
    <div className="file-card expanded">
      <div className="file-header">
        <div className="file-icon">
          <svg width="32" height="32" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
            <polyline points="14 2 14 8 20 8" />
            <line x1="16" y1="13" x2="8" y2="13" />
            <line x1="16" y1="17" x2="8" y2="17" />
            <polyline points="10 9 9 9 8 9" />
          </svg>
        </div>
        <div className="file-info">
          <div className="file-name">{file.name}</div>
          <div className="file-meta">
            <span>{formatSize(file.size)}</span>
            <span className="separator">|</span>
            <span>Sheet: {file.sheetName}</span>
            <span className="separator">|</span>
            <span>上传: {formatTime(file.uploadTime)}</span>
          </div>
          {getStatusBadge()}
        </div>
        <div className="file-actions">
          {(file.status === 'uploaded' || file.status === 'cleaned') && (
            <>
              <button
                className="action-btn backup-btn"
                onClick={() => onBackup(file.id)}
              >
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z" />
                  <polyline points="17 21 17 13 7 13 7 21" />
                  <polyline points="7 3 7 8 15 8" />
                </svg>
                备份
              </button>
              <button
                className="action-btn download-btn"
                onClick={() => onDownload(file.id)}
              >
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
                  <polyline points="7 10 12 15 17 10" />
                  <line x1="12" y1="15" x2="12" y2="3" />
                </svg>
                下载
              </button>
            </>
          )}
          <button
            className="action-btn remove-btn"
            onClick={() => onRemove(file.id)}
          >
            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
              <polyline points="3 6 5 6 21 6" />
              <path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2" />
            </svg>
          </button>
        </div>
      </div>

      {/* 数据预览 */}
      {file.data && file.data.Sheets && (
        <DataPreviewWithFile file={file} isProcessing={isProcessing} />
      )}
    </div>
  )
}

// 数据预览组件（带清洗、校验和统计面板）
function DataPreviewWithFile({ file, isProcessing }: { file: FileItem, isProcessing: boolean }) {
  const [showPreview, setShowPreview] = useState(false)
  const [activeTab, setActiveTab] = useState<'clean' | 'validate' | 'statistics'>('clean')
  const [validationResults, setValidationResults] = useState<{ errors: ValidationError[], highlightedRows: Set<number> } | null>(null)
  const [statisticsResults, setStatisticsResults] = useState<{
    groupStats: { headers: string[], rows: any[][] } | null
    pivotTable: { headers: string[], rows: any[][] } | null
    advancedPivot: { headers: string[], rows: any[][] } | null
  } | null>(null)
  const [dataRefreshKey, setDataRefreshKey] = useState(0) // 用于强制刷新数据

  // 监听file.data变化，刷新数据
  useEffect(() => {
    setDataRefreshKey(prev => prev + 1)
  }, [file.data])

  const sheetName = file.sheetName || Object.keys(file.data.Sheets)[0]
  const sheet = file.data.Sheets[sheetName]
  const data = useMemo(() => {
    if (!sheet) return { headers: [], rows: [] }

    // 排除统计相关的sheet名称，只使用原始数据sheet
    const excludeSheetNames = ['分组统计', '透视表', '复杂透视表', '错误报告']
    if (excludeSheetNames.includes(sheetName)) {
      // 如果当前是统计sheet，尝试获取原始数据sheet
      const originalSheetName = Object.keys(file.data.Sheets).find(name => !excludeSheetNames.includes(name))
      if (originalSheetName && file.data.Sheets[originalSheetName]) {
        const origSheet = file.data.Sheets[originalSheetName]
        const range = XLSX.utils.decode_range(origSheet['!ref'] || 'A1')
        const headers: string[] = []
        const rows: string[][] = []

        for (let C = range.s.c; C <= range.e.c; C++) {
          const cell = origSheet[XLSX.utils.encode_cell({ r: 0, c: C })]
          headers.push(cell ? String(cell.v || '') : '')
        }

        for (let R = range.s.r + 1; R <= range.e.r; R++) {
          const row: string[] = []
          for (let C = range.s.c; C <= range.e.c; C++) {
            const cell = origSheet[XLSX.utils.encode_cell({ r: R, c: C })]
            row.push(cell ? String(cell.v || '') : '')
          }
          rows.push(row)
        }

        return { headers, rows }
      }
      return { headers: [], rows: [] }
    }

    const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1')
    const headers: string[] = []
    const rows: string[][] = []

    for (let C = range.s.c; C <= range.e.c; C++) {
      const cell = sheet[XLSX.utils.encode_cell({ r: 0, c: C })]
      headers.push(cell ? String(cell.v || '') : '')
    }

    for (let R = range.s.r + 1; R <= range.e.r; R++) {
      const row: string[] = []
      for (let C = range.s.c; C <= range.e.c; C++) {
        const cell = sheet[XLSX.utils.encode_cell({ r: R, c: C })]
        row.push(cell ? String(cell.v || '') : '')
      }
      rows.push(row)
    }

    return { headers, rows }
  }, [sheet, dataRefreshKey, file.data])

  // 数据校验函数
  const runValidation = (options: ValidationOptions) => {
    const errors: ValidationError[] = []
    const highlightedRows = new Set<number>()

    // 金额合计校验
    if (options.enableAmountCheck && options.amountFields.length > 0) {
      const amountTotals: { [key: string]: number } = {}
      data.rows.forEach((row, rowIndex) => {
        options.amountFields.forEach(field => {
          const colIndex = data.headers.indexOf(field)
          if (colIndex >= 0) {
            const value = parseFloat(String(row[colIndex] || '').replace(/[^\d.-]/g, ''))
            if (!isNaN(value)) {
              amountTotals[field] = (amountTotals[field] || 0) + value
            }
          }
        })
      })
      // 检查每行的金额是否与合计匹配（这里只是示例，实际业务逻辑可能不同）
      data.rows.forEach((row, rowIndex) => {
        options.amountFields.forEach(field => {
          const colIndex = data.headers.indexOf(field)
          if (colIndex >= 0 && row[colIndex]) {
            const value = parseFloat(String(row[colIndex]).replace(/[^\d.-]/g, ''))
            if (!isNaN(value) && value < 0) {
              errors.push({
                row: rowIndex + 2,
                column: field,
                type: 'amount',
                message: `金额不能为负数`,
                value: row[colIndex]
              })
              highlightedRows.add(rowIndex)
            }
          }
        })
      })
    }

    // 重复合同编号检测
    if (options.enableDuplicateCheck && options.contractNoField) {
      const contractNoIndex = data.headers.indexOf(options.contractNoField)
      const seenContractNos: { [key: string]: number } = {}
      data.rows.forEach((row, rowIndex) => {
        const contractNo = row[contractNoIndex]
        if (contractNo && contractNo.trim()) {
          if (seenContractNos[contractNo] !== undefined) {
            errors.push({
              row: rowIndex + 2,
              column: options.contractNoField,
              type: 'duplicate',
              message: `合同编号重复（第${seenContractNos[contractNo]}行已存在）`,
              value: contractNo
            })
            highlightedRows.add(rowIndex)
          } else {
            seenContractNos[contractNo] = rowIndex + 2
          }
        }
      })
    }

    // 日期逻辑检测
    if (options.enableDateLogicCheck && options.startDateField && options.endDateField) {
      const startIndex = data.headers.indexOf(options.startDateField)
      const endIndex = data.headers.indexOf(options.endDateField)
      if (startIndex >= 0 && endIndex >= 0) {
        data.rows.forEach((row, rowIndex) => {
          const startDateStr = row[startIndex]
          const endDateStr = row[endIndex]
          if (startDateStr && endDateStr) {
            const startDate = new Date(startDateStr)
            const endDate = new Date(endDateStr)
            if (!isNaN(startDate.getTime()) && !isNaN(endDate.getTime())) {
              if (endDate < startDate) {
                errors.push({
                  row: rowIndex + 2,
                  column: options.endDateField,
                  type: 'date',
                  message: `结束日期早于开始日期`,
                  value: `${startDateStr} > ${endDateStr}`
                })
                highlightedRows.add(rowIndex)
              }
            }
          }
        })
      }
    }

    // 格式错误提示
    if (options.enableFormatCheck) {
      // 身份证验证
      if (options.idCardField) {
        const idCardIndex = data.headers.indexOf(options.idCardField)
        if (idCardIndex >= 0) {
          const idCardPattern = /^[1-9]\d{5}(18|19|20)\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\d{3}[\dXx]$/
          data.rows.forEach((row, rowIndex) => {
            const idCard = row[idCardIndex]
            if (idCard && idCard.trim() && !idCardPattern.test(idCard.trim())) {
              errors.push({
                row: rowIndex + 2,
                column: options.idCardField,
                type: 'format',
                message: `身份证号格式不正确`,
                value: idCard
              })
              highlightedRows.add(rowIndex)
            }
          })
        }
      }
      // 手机号验证
      if (options.phoneField) {
        const phoneIndex = data.headers.indexOf(options.phoneField)
        if (phoneIndex >= 0) {
          const phonePattern = /^1[3-9]\d{9}$/
          data.rows.forEach((row, rowIndex) => {
            const phone = row[phoneIndex]
            if (phone && phone.trim() && !phonePattern.test(phone.trim().replace(/\s/g, ''))) {
              errors.push({
                row: rowIndex + 2,
                column: options.phoneField,
                type: 'format',
                message: `手机号格式不正确`,
                value: phone
              })
              highlightedRows.add(rowIndex)
            }
          })
        }
      }
    }

    // 缺失附件提示
    if (options.enableMissingAttachmentCheck && options.attachmentField) {
      const attachmentIndex = data.headers.indexOf(options.attachmentField)
      if (attachmentIndex >= 0) {
        data.rows.forEach((row, rowIndex) => {
          const attachment = row[attachmentIndex]
          if (!attachment || !attachment.trim()) {
            errors.push({
              row: rowIndex + 2,
              column: options.attachmentField,
              type: 'missing',
              message: `缺失附件`,
              value: '(空)'
            })
            highlightedRows.add(rowIndex)
          }
        })
      }
    }

    setValidationResults({ errors, highlightedRows })

    // 导出错误报告
    if (options.enableExportReport && errors.length > 0) {
      exportErrorReport(errors, data.headers)
    }

    alert(`校验完成！发现 ${errors.length} 个问题`)
  }

  // 导出错误报告
  const exportErrorReport = (errors: ValidationError[], headers: string[]) => {
    const reportData = [
      ['行号', '列名', '错误类型', '错误信息', '错误值'],
      ...errors.map(e => [e.row.toString(), e.column, e.type, e.message, e.value])
    ]
    const ws = XLSX.utils.aoa_to_sheet(reportData)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, '错误报告')
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' })
    const blob = new Blob([wbout], { type: 'application/octet-stream' })
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = `错误报告_${new Date().toLocaleDateString('zh-CN').replace(/\//g, '-')}.xlsx`
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    URL.revokeObjectURL(url)
  }

  // 执行统计分析
  const runStatistics = (options: StatisticsOptions) => {
    const results: typeof statisticsResults = {
      groupStats: null,
      pivotTable: null,
      advancedPivot: null
    }

    // 分组统计
    if (options.enableGroupStats && options.groupByField && options.valueFields.length > 0) {
      const groupByIndex = data.headers.indexOf(options.groupByField)
      const valueIndices = options.valueFields.map(f => data.headers.indexOf(f))

      if (groupByIndex >= 0 && valueIndices.every(i => i >= 0)) {
        const groups: { [key: string]: { count: number, values: number[][], rawValues: any[][] } } = {}

        data.rows.forEach(row => {
          const key = row[groupByIndex] || '(空)'
          if (!groups[key]) {
            groups[key] = { count: 0, values: valueIndices.map(() => []), rawValues: valueIndices.map(() => []) }
          }
          groups[key].count++
          valueIndices.forEach((valIdx, i) => {
            const val = row[valIdx] || ''
            groups[key].rawValues[i].push(val)
            const num = parseFloat(String(val).replace(/[^\d.-]/g, ''))
            if (!isNaN(num)) {
              groups[key].values[i].push(num)
            }
          })
        })

        // 聚合类型名称映射
        const aggNames: { [key: string]: string } = {
          sum: '求和', average: '平均值', max: '最大值', min: '最小值',
          variance: '方差', stddev: '标准差', count: '计数', distinct_count: '非重复计数',
          earliest: '最早日期', latest: '最晚日期', median: '中位数'
        }

        const statHeaders = ['分组', '计数', ...options.valueFields.map(f => `${f}_${aggNames[options.aggregationType] || options.aggregationType}`)]
        const statRows: any[][] = Object.entries(groups)
          .sort((a, b) => a[0].localeCompare(b[0], 'zh-CN'))
          .map(([key, group]) => {
            const aggValues = group.values.map((vals, i) => {
              const rawVals = group.rawValues[i]
              if (vals.length === 0) {
                // 如果是文本字段，用rawValues处理
                switch (options.aggregationType) {
                  case 'count':
                    return rawVals.length
                  case 'distinct_count':
                    return new Set(rawVals).size
                  case 'earliest':
                  case 'latest':
                    return rawVals.join(', ') || '(空)'
                  default:
                    return 0
                }
              }
              switch (options.aggregationType) {
                case 'sum':
                  return vals.reduce((a, b) => a + b, 0)
                case 'average':
                  return vals.reduce((a, b) => a + b, 0) / vals.length
                case 'max':
                  return Math.max(...vals)
                case 'min':
                  return Math.min(...vals)
                case 'variance':
                  const mean = vals.reduce((a, b) => a + b, 0) / vals.length
                  return vals.reduce((a, b) => a + Math.pow(b - mean, 2), 0) / vals.length
                case 'stddev':
                  const mean2 = vals.reduce((a, b) => a + b, 0) / vals.length
                  const variance = vals.reduce((a, b) => a + Math.pow(b - mean2, 2), 0) / vals.length
                  return Math.sqrt(variance)
                case 'count':
                  return vals.length
                case 'distinct_count':
                  return new Set(vals).size
                case 'earliest':
                  const sortedEarliest = rawVals.sort((a: string, b: string) => new Date(a).getTime() - new Date(b).getTime())
                  return sortedEarliest[0]
                case 'latest':
                  const sortedLatest = rawVals.sort((a: string, b: string) => new Date(b).getTime() - new Date(a).getTime())
                  return sortedLatest[0]
                case 'median':
                  const sorted = [...vals].sort((a, b) => a - b)
                  const mid = Math.floor(sorted.length / 2)
                  return sorted.length % 2 !== 0 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2
                default:
                  return vals.length
              }
            })
            return [key, group.count, ...aggValues.map(v => typeof v === 'number' ? (Number.isInteger(v) ? v : parseFloat(v.toFixed(2))) : v)]
          })

        results.groupStats = { headers: statHeaders, rows: statRows }
      }
    }

    // 数值型聚合计算辅助函数
const calcNumericAgg = (vals: number[], aggType: string): number => {
  if (vals.length === 0) return 0
  switch (aggType) {
    case 'sum':
      return vals.reduce((a, b) => a + b, 0)
    case 'average':
      return vals.reduce((a, b) => a + b, 0) / vals.length
    case 'count':
      return vals.length
    case 'count_numbers':
      return vals.filter(v => !isNaN(v)).length
    case 'max':
      return Math.max(...vals)
    case 'min':
      return Math.min(...vals)
    case 'var':
      if (vals.length < 2) return 0
      const mean1 = vals.reduce((a, b) => a + b, 0) / vals.length
      return vals.reduce((a, b) => a + Math.pow(b - mean1, 2), 0) / (vals.length - 1)
    case 'varp':
      if (vals.length === 0) return 0
      const mean2 = vals.reduce((a, b) => a + b, 0) / vals.length
      return vals.reduce((a, b) => a + Math.pow(b - mean2, 2), 0) / vals.length
    case 'stddev':
      if (vals.length < 2) return 0
      const mean3 = vals.reduce((a, b) => a + b, 0) / vals.length
      const variance = vals.reduce((a, b) => a + Math.pow(b - mean3, 2), 0) / (vals.length - 1)
      return Math.sqrt(variance)
    case 'stddevp':
      if (vals.length === 0) return 0
      const mean4 = vals.reduce((a, b) => a + b, 0) / vals.length
      const varianceP = vals.reduce((a, b) => a + Math.pow(b - mean4, 2), 0) / vals.length
      return Math.sqrt(varianceP)
    default:
      return vals.length
  }
}

// 格式化数值显示
const formatAggValue = (val: number): number => {
  if (typeof val !== 'number' || isNaN(val)) return 0
  return Number.isInteger(val) ? val : parseFloat(val.toFixed(2))
}

    // 透视表
    if (options.enablePivotTable && options.pivotRowField && options.pivotColField && options.pivotValueField) {
      const rowIndex = data.headers.indexOf(options.pivotRowField)
      const colIndex = data.headers.indexOf(options.pivotColField)
      const valIndex = data.headers.indexOf(options.pivotValueField)

      if (rowIndex >= 0 && colIndex >= 0 && valIndex >= 0) {
        const pivotData: { [rowKey: string]: { [colKey: string]: number[] } } = {}
        const colKeys = new Set<string>()

        data.rows.forEach(row => {
          const rowKey = row[rowIndex] || '(空)'
          const colKey = row[colIndex] || '(空)'
          const val = parseFloat(String(row[valIndex] || '0').replace(/[^\d.-]/g, ''))

          colKeys.add(colKey)
          if (!pivotData[rowKey]) {
            pivotData[rowKey] = {}
          }
          if (!pivotData[rowKey][colKey]) {
            pivotData[rowKey][colKey] = []
          }
          if (!isNaN(val)) {
            pivotData[rowKey][colKey].push(val)
          }
        })

        const sortedColKeys = Array.from(colKeys).sort((a, b) => a.localeCompare(b, 'zh-CN'))
        const sortedRowKeys = Object.keys(pivotData).sort((a, b) => a.localeCompare(b, 'zh-CN'))

        // 先计算所有基础聚合值（用于百分比计算）
        const baseValues: { [rowKey: string]: { [colKey: string]: number } } = {}
        const rowTotals: { [rowKey: string]: number } = {}
        const colTotals: { [colKey: string]: number } = {}
        let grandTotal = 0

        sortedRowKeys.forEach(rowKey => {
          baseValues[rowKey] = {}
          rowTotals[rowKey] = 0
          sortedColKeys.forEach(colKey => {
            const vals = pivotData[rowKey][colKey] || []
            // 百分比和差异类型需要用sum作为基础值
            const isPercentOrDiff = ['percent_of_total', 'percent_of_col', 'percent_of_row', 'percent_of_parent_row', 'percent_of_parent_col', 'difference_from', 'percent_diff_from'].includes(options.pivotAggType)
            const baseVal = calcNumericAgg(vals, isPercentOrDiff ? 'sum' : options.pivotAggType)
            baseValues[rowKey][colKey] = baseVal
            if (typeof baseVal === 'number' && !isNaN(baseVal)) {
              rowTotals[rowKey] += baseVal
              if (!colTotals[colKey]) colTotals[colKey] = 0
              colTotals[colKey] += baseVal
              grandTotal += baseVal
            }
          })
        })

        // 应用百分比或差异计算
        const applyAggregation = (value: number, rowKey: string, colKey: string): string => {
          if (value === 0 && pivotData[rowKey]?.[colKey]?.length === 0) return ''

          switch (options.pivotAggType) {
            case 'percent_of_total':
              return grandTotal > 0 ? `${(value / grandTotal * 100).toFixed(2)}%` : '0%'
            case 'percent_of_col':
            case 'percent_of_parent_col':
              // 列汇总百分比 / 父列汇总百分比（无层级时相同）
              return colTotals[colKey] > 0 ? `${(value / colTotals[colKey] * 100).toFixed(2)}%` : '0%'
            case 'percent_of_row':
            case 'percent_of_parent_row':
              // 行汇总百分比 / 父行汇总百分比（无层级时相同）
              return rowTotals[rowKey] > 0 ? `${(value / rowTotals[rowKey] * 100).toFixed(2)}%` : '0%'
            case 'difference_from':
              // 差异：当前值 - 第一个列的值
              const firstColKey = sortedColKeys[0]
              const firstVal = baseValues[rowKey]?.[firstColKey] || 0
              return (value - firstVal).toFixed(2)
            case 'percent_diff_from':
              const fv = baseValues[rowKey]?.[sortedColKeys[0]] || 0
              return fv !== 0 ? `${((value - fv) / fv * 100).toFixed(2)}%` : '0%'
            case 'rank':
              // 按当前行所有列的总值排名
              return '0' // 稍后计算
            case 'rank_percent':
              return '0%'
            default:
              return formatAggValue(value).toString()
          }
        }

        const pivotHeaders = [options.pivotRowField, ...sortedColKeys, '合计']
        const pivotRows: any[][] = sortedRowKeys
          .map(rowKey => {
            // 计算行合计
            const rowTotal = sortedColKeys.reduce((sum, colKey) => {
              const vals = pivotData[rowKey][colKey] || []
              const agg = calcNumericAgg(vals, 'sum')
              return sum + (typeof agg === 'number' && !isNaN(agg) ? agg : 0)
            }, 0)

            const rowVals = sortedColKeys.map(colKey => {
              const vals = pivotData[rowKey][colKey] || []
              const baseVal = baseValues[rowKey][colKey] || 0
              if (vals.length === 0) return ''
              return applyAggregation(baseVal, rowKey, colKey)
            })

            // 计算行百分比（行内占比）
            if (options.pivotAggType === 'percent_of_row' || options.pivotAggType === 'rank' || options.pivotAggType === 'rank_percent') {
              // 重新计算行百分比
              return [rowKey, ...rowVals.map(v => {
                if (v === '') return ''
                // 获取原始sum值
                const colKey = sortedColKeys[rowVals.indexOf(v)]
                return v // 已经计算过了
              }), formatAggValue(rowTotal)]
            }

            return [rowKey, ...rowVals, formatAggValue(rowTotal)]
          })

        // 计算排名
        if (options.pivotAggType === 'rank' || options.pivotAggType === 'rank_percent') {
          const rowRankMap: { [key: string]: number } = {}
          sortedRowKeys.forEach((rowKey, idx) => {
            const rowTotal = sortedColKeys.reduce((sum, colKey) => {
              return sum + (baseValues[rowKey]?.[colKey] || 0)
            }, 0)
            rowRankMap[rowKey] = rowTotal
          })
          const sortedByTotal = sortedRowKeys.slice().sort((a, b) => rowRankMap[b] - rowRankMap[a])

          pivotRows.forEach(row => {
            const rowKey = row[0]
            const rank = sortedByTotal.indexOf(rowKey) + 1
            if (options.pivotAggType === 'rank') {
              row[row.length - 1] = rank
            } else {
              row[row.length - 1] = `${(rank / sortedRowKeys.length * 100).toFixed(1)}%`
            }
          })
        }

        // 添加合计行
        const totalRow = ['合计', ...sortedColKeys.map(colKey => {
          if (options.pivotAggType === 'percent_of_total') {
            return grandTotal > 0 ? `${(colTotals[colKey] / grandTotal * 100).toFixed(2)}%` : '0%'
          }
          if (options.pivotAggType === 'percent_of_col' || options.pivotAggType === 'percent_of_parent_col') {
            // 列合计在该模式下显示100%
            return '100%'
          }
          if (options.pivotAggType === 'percent_of_row' || options.pivotAggType === 'percent_of_parent_row') {
            // 行合计在该模式下显示100%
            return '100%'
          }
          const vals: number[] = []
          Object.values(pivotData).forEach(cols => {
            if (cols[colKey]) vals.push(...cols[colKey])
          })
          if (vals.length === 0) return ''
          return formatAggValue(calcNumericAgg(vals, options.pivotAggType))
        }), '']
        pivotRows.push(totalRow)

        results.pivotTable = { headers: pivotHeaders, rows: pivotRows }
      }
    }

    // 复杂Excel公式级透视表（多值字段+多聚合）
    // 透视表结构：行=行字段值，列=列字段值，单元格=对应值
    if (options.enableAdvancedPivot && options.advancedPivotRow && options.advancedPivotCol && options.advancedPivotValues.length > 0) {
      const rowIndex = data.headers.indexOf(options.advancedPivotRow)
      const colIndex = data.headers.indexOf(options.advancedPivotCol)
      const valueIndices = options.advancedPivotValues.map(f => data.headers.indexOf(f))

      if (rowIndex >= 0 && colIndex >= 0 && valueIndices.every(i => i >= 0)) {
        // 收集所有行键和列键
        const rowKeys = new Set<string>()
        const colKeys = new Set<string>()

        // 按 (rowKey, colKey) 收集每个值字段的原始数据
        const pivotData: { [rowKey: string]: { [colKey: string]: number[][] } } = {}

        data.rows.forEach(row => {
          const rowKey = row[rowIndex] || '(空)'
          const colKey = row[colIndex] || '(空)'
          rowKeys.add(rowKey)
          colKeys.add(colKey)

          if (!pivotData[rowKey]) {
            pivotData[rowKey] = {}
          }
          if (!pivotData[rowKey][colKey]) {
            pivotData[rowKey][colKey] = valueIndices.map(() => [])
          }

          valueIndices.forEach((valIdx, vi) => {
            const val = parseFloat(String(row[valIdx] || '0').replace(/[^\d.-]/g, ''))
            if (!isNaN(val)) {
              pivotData[rowKey][colKey][vi].push(val)
            }
          })
        })

        const sortedRowKeys = Array.from(rowKeys).sort((a, b) => a.localeCompare(b, 'zh-CN'))
        const sortedColKeys = Array.from(colKeys).sort((a, b) => a.localeCompare(b, 'zh-CN'))

        // 聚合类型映射
        const aggNames: { [key: string]: string } = {
          sum: '求和', average: '平均值', count: '计数', count_numbers: '数值计数',
          max: '最大值', min: '最小值', var: '方差(Var)', varp: '总体方差(Varp)',
          stddev: '标准差(StdDev)', stddevp: '总体标准差(StdDevp)', distinct_count: '非重复计数',
          percent_of_total: '总计%', percent_of_col: '列汇总%', percent_of_row: '行汇总%',
          percent_of_parent_row: '父行%', percent_of_parent_col: '父列%',
          difference_from: '差异', percent_diff_from: '差异%', rank: '排名', rank_percent: '排名%'
        }

        // 表头结构：
        // 行字段 | 列1值 | 列2值 | ... | 合计
        // 如果有多个值字段，每列显示为 "列值_值字段_聚合"
        const headers: string[] = [options.advancedPivotRow]
        sortedColKeys.forEach(colKey => {
          headers.push(colKey)
        })
        headers.push('合计')

        // 生成数据行：每个行值对应一行
        // 先计算所有基础值用于百分比计算
        const baseValues: { [rowKey: string]: { [colKey: string]: number } } = {}
        const rowTotals: { [rowKey: string]: number } = {}
        const colTotals: { [colKey: string]: number } = {}
        let grandTotal = 0

        sortedRowKeys.forEach(rowKey => {
          baseValues[rowKey] = {}
          rowTotals[rowKey] = 0
          sortedColKeys.forEach(colKey => {
            const cellVals = pivotData[rowKey]?.[colKey] || valueIndices.map(() => [])
            const aggType = options.advancedPivotAggs[0] || 'sum'
            // 百分比和差异类型需要用sum作为基础值
            const isPercentOrDiff = ['percent_of_total', 'percent_of_col', 'percent_of_row', 'percent_of_parent_row', 'percent_of_parent_col', 'difference_from', 'percent_diff_from'].includes(aggType)
            const baseVal = calcNumericAgg(cellVals[0] || [], isPercentOrDiff ? 'sum' : aggType)
            baseValues[rowKey][colKey] = baseVal
            rowTotals[rowKey] += baseVal
            colTotals[colKey] = (colTotals[colKey] || 0) + baseVal
            grandTotal += baseVal
          })
        })

        // 应用百分比或差异计算
        const applyAggValue = (value: number, rowKey: string, colKey: string, aggType: string): string => {
          switch (aggType) {
            case 'percent_of_total':
              return grandTotal > 0 ? `${(value / grandTotal * 100).toFixed(2)}%` : '0%'
            case 'percent_of_col':
            case 'percent_of_parent_col':
              return colTotals[colKey] > 0 ? `${(value / colTotals[colKey] * 100).toFixed(2)}%` : '0%'
            case 'percent_of_row':
            case 'percent_of_parent_row':
              return rowTotals[rowKey] > 0 ? `${(value / rowTotals[rowKey] * 100).toFixed(2)}%` : '0%'
            case 'difference_from':
              const firstVal = baseValues[rowKey]?.[sortedColKeys[0]] || 0
              return (value - firstVal).toFixed(2)
            case 'percent_diff_from':
              const fv = baseValues[rowKey]?.[sortedColKeys[0]] || 0
              return fv !== 0 ? `${((value - fv) / fv * 100).toFixed(2)}%` : '0%'
            default:
              return Number.isInteger(value) ? value : parseFloat(value.toFixed(2))
          }
        }

        const rows: any[][] = []
        sortedRowKeys.forEach(rowKey => {
          const rowData: any[] = [rowKey]
          let rowTotal = 0
          const aggType = options.advancedPivotAggs[0] || 'sum'

          sortedColKeys.forEach(colKey => {
            const baseVal = baseValues[rowKey]?.[colKey] || 0
            const displayVal = applyAggValue(baseVal, rowKey, colKey, aggType)
            rowData.push(displayVal)
            if (typeof baseVal === 'number') rowTotal += baseVal
          })

          // 合计列根据聚合类型显示不同值
          if (['percent_of_total', 'percent_of_col', 'percent_of_parent_col', 'percent_of_row', 'percent_of_parent_row'].includes(aggType)) {
            rowData.push('100%')
          } else if (aggType === 'difference_from' || aggType === 'percent_diff_from') {
            rowData.push('0')
          } else {
            rowData.push(Number.isInteger(rowTotal) ? rowTotal : parseFloat(rowTotal.toFixed(2)))
          }
          rows.push(rowData)
        })

        results.advancedPivot = { headers, rows }
      }
    }

    setStatisticsResults(results)

    // 导出统计结果 - 将结果添加到源文件的新sheet中
    // 注意：计算使用当前data对象（已排除统计sheet），不影响后续再次执行
    const excludeSheetNames = ['分组统计', '透视表', '复杂透视表', '错误报告']
    const existingStatsSheets = file.data?.SheetNames?.filter(name => excludeSheetNames.includes(name)) || []
    const hasExistingStats = existingStatsSheets.length > 0

    if (options.enableExportStats && (results.groupStats || results.pivotTable || results.advancedPivot)) {
      // 使用 xlsx 复制方法正确克隆 workbook 对象
      let exportData: XLSX.WorkBook
      if (file.data) {
        exportData = XLSX.utils.book_new()
        // 复制所有现有的 sheet（如果已有统计结果，只复制原始数据sheet）
        const sheetsToCopy = hasExistingStats
          ? file.data.SheetNames.filter(name => !excludeSheetNames.includes(name))
          : file.data.SheetNames
        sheetsToCopy.forEach(sheetName => {
          XLSX.utils.book_append_sheet(exportData, file.data.Sheets[sheetName], sheetName)
        })
      } else {
        exportData = XLSX.utils.book_new()
      }

      // 添加分组统计sheet
      if (results.groupStats) {
        const ws1 = XLSX.utils.aoa_to_sheet([results.groupStats.headers, ...results.groupStats.rows])
        XLSX.utils.book_append_sheet(exportData, ws1, '分组统计')
      }

      // 添加透视表sheet
      if (results.pivotTable) {
        const ws2 = XLSX.utils.aoa_to_sheet([results.pivotTable.headers, ...results.pivotTable.rows])
        XLSX.utils.book_append_sheet(exportData, ws2, '透视表')
      }

      // 添加复杂透视表sheet
      if (results.advancedPivot) {
        const ws3 = XLSX.utils.aoa_to_sheet([results.advancedPivot.headers, ...results.advancedPivot.rows])
        XLSX.utils.book_append_sheet(exportData, ws3, '复杂透视表')
      }

      // 更新文件数据（只有第一次才更新，保留原始数据用于后续计算）
      if (file.data && !hasExistingStats) {
        window.dispatchEvent(new CustomEvent('updateFileData', {
          detail: { id: file.id, data: exportData }
        }))
      }

      // 下载合并后的文件（源文件 + 统计结果）
      try {
        const wbout = XLSX.write(exportData, { bookType: 'xlsx', type: 'array' })
        const blob = new Blob([wbout], { type: 'application/octet-stream' })
        const url = URL.createObjectURL(blob)
        const link = document.createElement('a')
        link.href = url
        const originalName = file.name.replace(/\.(xlsx|xls)$/i, '')
        link.download = `${originalName}_含统计.xlsx`
        document.body.appendChild(link)
        link.click()
        document.body.removeChild(link)
        URL.revokeObjectURL(url)
      } catch (exportError) {
        console.error('导出失败:', exportError)
      }
    }

    const hasResults = results.groupStats || results.pivotTable || results.advancedPivot
    alert(hasResults ? '分析完成！统计结果已生成' : '请至少选择一个分析选项')
  }

  // 渲染统计结果
  const renderStatisticsResults = () => {
    if (!statisticsResults) return null

    return (
      <div className="statistics-results">
        {statisticsResults.groupStats && (
          <div className="stats-section">
            <h4>分组统计结果</h4>
            <div className="stats-table-wrapper">
              <table className="stats-table">
                <thead>
                  <tr>
                    {statisticsResults.groupStats.headers.map((h, i) => <th key={i}>{h}</th>)}
                  </tr>
                </thead>
                <tbody>
                  {statisticsResults.groupStats.rows.map((row, i) => (
                    <tr key={i}>
                      {row.map((cell, j) => <td key={j}>{cell}</td>)}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {statisticsResults.pivotTable && (
          <div className="stats-section">
            <h4>透视表结果</h4>
            <div className="stats-table-wrapper">
              <table className="stats-table pivot">
                <thead>
                  <tr>
                    {statisticsResults.pivotTable.headers.map((h, i) => <th key={i}>{h}</th>)}
                  </tr>
                </thead>
                <tbody>
                  {statisticsResults.pivotTable.rows.map((row, i) => (
                    <tr key={i} className={i === statisticsResults.pivotTable!.rows.length - 1 ? 'total-row' : ''}>
                      {row.map((cell, j) => <td key={j}>{cell}</td>)}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {statisticsResults.advancedPivot && (
          <div className="stats-section advanced-pivot-result">
            <h4>复杂透视表结果（多值字段+多聚合）</h4>
            <div className="stats-table-wrapper">
              <table className="stats-table pivot advanced">
                <thead>
                  <tr>
                    {statisticsResults.advancedPivot.headers.map((h, i) => <th key={i}>{h}</th>)}
                  </tr>
                </thead>
                <tbody>
                  {statisticsResults.advancedPivot.rows.map((row, i) => (
                    <tr key={i}>
                      {row.map((cell, j) => <td key={j}>{cell}</td>)}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>
    )
  }

  // 渲染带错误高亮的预览表格
  const renderPreviewWithHighlight = () => {
    const highlightedRows = validationResults?.highlightedRows || new Set()
    const errorMap = new Map<number, Map<number, ValidationError>>()

    if (validationResults?.errors) {
      validationResults.errors.forEach(err => {
        const rowIndex = err.row - 2
        if (!errorMap.has(rowIndex)) {
          errorMap.set(rowIndex, new Map())
        }
        const colIndex = data.headers.indexOf(err.column)
        if (colIndex >= 0) {
          errorMap.get(rowIndex)!.set(colIndex, err)
        }
      })
    }

    // 错误类型标签
    const errorTypeLabels: { [key: string]: string } = {
      'amount': '金额',
      'duplicate': '重复',
      'date': '日期',
      'format': '格式',
      'missing': '缺失',
      'cross_table': '匹配'
    }

    return (
      <div className="data-preview">
        <div className="preview-title">
          数据预览（前10行）
          {validationResults && validationResults.errors.length > 0 && (
            <span className="error-count">⚠️ 发现 {validationResults.errors.length} 个错误</span>
          )}
        </div>
        <div className="preview-table-wrapper">
          <table className="preview-table">
            <thead>
              <tr>
                <th>行号</th>
                {data.headers.map((col, i) => (
                  <th key={i}>{col || `列${i + 1}`}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {data.rows.slice(0, 10).map((row, rowIndex) => {
                const hasError = highlightedRows.has(rowIndex)
                const rowErrors = errorMap.get(rowIndex)
                return (
                  <tr key={rowIndex} className={hasError ? 'error-row' : ''}>
                    <td className="row-num">{rowIndex + 2}</td>
                    {data.headers.map((_, colIndex) => {
                      const cellError = rowErrors?.get(colIndex)
                      return (
                        <td
                          key={colIndex}
                          className={cellError ? 'error-cell' : ''}
                          title={cellError ? `${errorTypeLabels[cellError.type] || cellError.type}: ${cellError.message}` : ''}
                        >
                          <span>{String(row[colIndex] ?? '')}</span>
                          {cellError && (
                            <span className="error-tag">❌ {errorTypeLabels[cellError.type] || cellError.type}</span>
                          )}
                        </td>
                      )
                    })}
                  </tr>
                )
              })}
            </tbody>
          </table>
        </div>
        <div className="preview-footer">
          共 {data.rows.length} 行 x {data.headers.length} 列
          {validationResults && validationResults.errors.length > 0 && (
            <span className="error-count"> | 发现 {validationResults.errors.length} 个问题</span>
          )}
        </div>
      </div>
    )
  }

  if (showPreview) {
    return (
      <div className="preview-container">
        <div className="tab-buttons">
          <button
            className={`tab-btn ${activeTab === 'clean' ? 'active' : ''}`}
            onClick={() => setActiveTab('clean')}
          >
            数据清洗
          </button>
          <button
            className={`tab-btn ${activeTab === 'validate' ? 'active' : ''}`}
            onClick={() => setActiveTab('validate')}
          >
            数据校验
          </button>
          <button
            className={`tab-btn ${activeTab === 'statistics' ? 'active' : ''}`}
            onClick={() => setActiveTab('statistics')}
          >
            统计分析
          </button>
        </div>

        {activeTab === 'clean' ? (
          <>
            <DataPreview data={data.rows} columns={data.headers} />
            <CleaningPanel
              columns={data.headers}
              onClean={(options) => {
                const cleanedData = cleanData(data.rows, data.headers, options)
                let newHeaders = data.headers.slice()
                if (options.renameColumns) {
                  newHeaders = newHeaders.map(h => {
                    const newName = options.columnRenameMap[h]
                    return newName && newName.trim() ? newName.trim() : h
                  })
                }
                if (options.mergeColumns && options.mergeColumnFields.length > 0) {
                  newHeaders = newHeaders.filter(h => !options.mergeColumnFields.includes(h))
                  newHeaders.push('合并结果')
                }
                if (options.splitColumn && options.splitColumnField) {
                  const colIndex = newHeaders.indexOf(options.splitColumnField)
                  if (colIndex >= 0) {
                    const maxParts = Math.max(...cleanedData.map(row => {
                      const parts = (row[colIndex] || '').split(options.splitColumnSeparator)
                      return parts.length
                    }))
                    newHeaders = newHeaders.filter((_, i) => i !== colIndex)
                    for (let i = 1; i <= maxParts; i++) {
                      newHeaders.push(`${options.splitColumnField}_${i}`)
                    }
                  }
                }
                const newSheet = XLSX.utils.aoa_to_sheet([newHeaders, ...cleanedData])
                const newWorkbook = XLSX.utils.book_new()
                XLSX.utils.book_append_sheet(newWorkbook, newSheet, sheetName)
                window.dispatchEvent(new CustomEvent('updateFileData', {
                  detail: { id: file.id, data: newWorkbook }
                }))
                setShowPreview(false)
              }}
              isProcessing={isProcessing}
            />
          </>
        ) : activeTab === 'statistics' ? (
          <>
            <DataPreview data={data.rows} columns={data.headers} />
            {renderStatisticsResults()}
            <StatisticsPanel
              columns={data.headers}
              onAnalyze={runStatistics}
              isProcessing={isProcessing}
            />
          </>
        ) : (
          <>
            {renderPreviewWithHighlight()}
            <ValidationPanel
              columns={data.headers}
              onValidate={runValidation}
              isProcessing={isProcessing}
            />
          </>
        )}
        <button className="close-preview-btn" onClick={() => setShowPreview(false)}>
          收起预览
        </button>
      </div>
    )
  }

  return (
    <button className="preview-toggle-btn" onClick={() => setShowPreview(true)}>
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
        <path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z" />
        <circle cx="12" cy="12" r="3" />
      </svg>
      预览数据 | 清洗 | 校验 | 统计
    </button>
  )
}

// 数据清洗函数
function cleanData(rows: string[][], headers: string[], options: CleaningOptions): string[][] {
  let result = [...rows]
  let currentHeaders = [...headers]

  // 去除空行
  if (options.removeEmptyRows) {
    result = result.filter(row => row.some(cell => cell && cell.trim()))
  }

  // 去除空列
  if (options.removeEmptyCols) {
    const nonEmptyCols: number[] = []
    currentHeaders.forEach((_, colIndex) => {
      if (result.some(row => row[colIndex] && row[colIndex].trim())) {
        nonEmptyCols.push(colIndex)
      }
    })
    result = result.map(row => nonEmptyCols.map(i => row[i]))
    currentHeaders = nonEmptyCols.map(i => currentHeaders[i])
  }

  // 删除隐藏空格
  if (options.trimWhitespace) {
    result = result.map(row => row.map(cell => cell ? cell.replace(/\s+/g, ' ').trim() : ''))
  }

  // 去除非法字符
  if (options.removeIllegalChars) {
    const illegalPattern = /[\x00-\x1F\x7F]/g
    result = result.map(row => row.map(cell => cell.replace(illegalPattern, '')))
  }

  // 批量替换字段内容
  if (options.replaceText && options.replaceOldValue) {
    const oldValue = options.replaceOldValue
    const newValue = options.replaceNewValue
    result = result.map(row => row.map(cell =>
      cell.includes(oldValue) ? cell.replace(oldValue, newValue) : cell
    ))
  }

  // 按字段去重
  if (options.removeDuplicates && options.duplicateFields.length > 0) {
    const uniqueRows: string[][] = []
    const seen = new Set<string>()

    result.forEach(row => {
      const keyValues = options.duplicateFields.map(field => {
        const index = currentHeaders.indexOf(field)
        return index >= 0 ? row[index] : ''
      })
      const key = keyValues.join('|')

      if (!seen.has(key)) {
        seen.add(key)
        uniqueRows.push(row)
      }
    })
    result = uniqueRows
  }

  // 统一日期格式
  if (options.formatDate && options.dateFields.length > 0) {
    result = result.map(row => {
      const newRow = [...row]
      options.dateFields.forEach(field => {
        const index = currentHeaders.indexOf(field)
        if (index >= 0) {
          newRow[index] = formatDateString(newRow[index])
        }
      })
      return newRow
    })
  }

  // 统一金额格式
  if (options.formatAmount && options.amountFields.length > 0) {
    result = result.map(row => {
      const newRow = [...row]
      options.amountFields.forEach(field => {
        const index = currentHeaders.indexOf(field)
        if (index >= 0) {
          const num = parseFloat(newRow[index].replace(/[^\d.-]/g, ''))
          newRow[index] = isNaN(num) ? newRow[index] : num.toFixed(2)
        }
      })
      return newRow
    })
  }

  // 统一文本格式
  if (options.formatText && options.textFields.length > 0) {
    result = result.map(row => {
      const newRow = [...row]
      options.textFields.forEach(field => {
        const index = currentHeaders.indexOf(field)
        if (index >= 0) {
          newRow[index] = formatTextString(newRow[index])
        }
      })
      return newRow
    })
  }

  // 合并列
  if (options.mergeColumns && options.mergeColumnFields.length > 0) {
    const fieldIndices = options.mergeColumnFields
      .map(f => currentHeaders.indexOf(f))
      .filter(i => i >= 0)

    if (fieldIndices.length > 0) {
      result = result.map(row => {
        const mergedValue = fieldIndices
          .map(i => row[i] || '')
          .join(options.mergeColumnSeparator)

        const newRow = row.filter((_, i) => !fieldIndices.includes(i))
        newRow.push(mergedValue)
        return newRow
      })

      currentHeaders = currentHeaders.filter((_, i) => !fieldIndices.includes(i))
      currentHeaders.push('合并结果')
    }
  }

  // 拆分列
  if (options.splitColumn && options.splitColumnField && options.splitColumnSeparator) {
    const colIndex = currentHeaders.indexOf(options.splitColumnField)
    if (colIndex >= 0) {
      const maxParts = Math.max(...result.map(row => {
        const parts = (row[colIndex] || '').split(options.splitColumnSeparator)
        return parts.length
      }))

      const newHeaders = currentHeaders.filter((_, i) => i !== colIndex)
      for (let i = 1; i <= maxParts; i++) {
        newHeaders.push(`${options.splitColumnField}_${i}`)
      }

      result = result.map(row => {
        const parts = (row[colIndex] || '').split(options.splitColumnSeparator)
        const newRow = row.filter((_, i) => i !== colIndex)
        for (let i = 0; i < maxParts; i++) {
          newRow.push(parts[i] || '')
        }
        return newRow
      })

      currentHeaders = newHeaders
    }
  }

  // 数据排序
  if (options.sortData && options.sortField) {
    const sortIndex = currentHeaders.indexOf(options.sortField)
    if (sortIndex >= 0) {
      result.sort((a, b) => {
        const valA = a[sortIndex] || ''
        const valB = b[sortIndex] || ''

        // 检测是否为数字（包含小数点和负号）
        const isNumber = (str: string) => /^[-+]?[\d,]+(\.\d+)?$/.test(str.replace(/\s/g, ''))

        // 检测是否为日期格式（年月日）
        const isDate = (str: string) => {
          const patterns = [
            /^\d{4}[-\/年]\d{1,2}[-\/月]\d{1,2}/,
            /^\d{4}\d{2}\d{2}/,
            /^\d{1,2}[-\/]\d{1,2}[-\/]\d{2,4}/
          ]
          return patterns.some(p => p.test(str))
        }

        // 数字排序（按小数点后位数或数值大小）
        if (isNumber(valA) && isNumber(valB)) {
          const numA = parseFloat(valA.replace(/[^\d.-]/g, ''))
          const numB = parseFloat(valB.replace(/[^\d.-]/g, ''))
          return options.sortOrder === 'asc' ? numA - numB : numB - numA
        }

        // 日期排序（按年/月/日）
        if (isDate(valA) && isDate(valB)) {
          const parseDate = (str: string) => {
            const match = str.match(/(\d{4})[年\/\-]?(\d{1,2})[月\/\-]?(\d{1,2})/)
            if (match) {
              return new Date(parseInt(match[1]), parseInt(match[2]) - 1, parseInt(match[3])).getTime()
            }
            const simpleMatch = str.match(/(\d{4})(\d{2})(\d{2})/)
            if (simpleMatch) {
              return new Date(parseInt(simpleMatch[1]), parseInt(simpleMatch[2]) - 1, parseInt(simpleMatch[3])).getTime()
            }
            return new Date(str).getTime()
          }
          const dateA = parseDate(valA)
          const dateB = parseDate(valB)
          return options.sortOrder === 'asc' ? dateA - dateB : dateB - dateA
        }

        // 文本排序（按拼音首字母）
        const getPinyinKey = (str: string): string => {
          try {
            // 使用 pinyin-pro 获取拼音首字母
            const pinyinStr = pinyin(str, { pattern: 'first', toneType: 'none' })
            return pinyinStr.toLowerCase()
          } catch {
            return str.toLowerCase()
          }
        }

        // pinyin-pro 函数（带fallback）
        function pinyin(text: string, options: { pattern: string, toneType: string }): string {
          // 常用汉字拼音首字母映射表
          const pinyinMap: { [key: string]: string } = {
            '的': 'd', '是': 's', '在': 'z', '不': 'b', '了': 'l', '我': 'w', '有': 'y',
            '人': 'r', '这': 'zh', '中': 'zh', '大': 'd', '为': 'w', '上': 'sh', '个': 'g',
            '国': 'g', '到': 'd', '来': 'l', '说': 'sh', '们': 'm', '年': 'n', '和': 'h',
            '地': 'd', '出': 'ch', '方': 'f', '要': 'y', '于': 'y', '就': 'j', '下': 'x',
            '得': 'd', '时': 'sh', '道': 'd', '所': 's', '去': 'q', '里': 'l', '日': 'r',
            '好': 'h', '小': 'x', '之': 'zh', '也': 'y', '子': 'z', '样': 'y', '那': 'n',
            '想': 'x', '看': 'k', '没': 'm', '会': 'h', '开': 'k', '对': 'd', '比': 'b',
            '什': 'sh', '么': 'm', '还': 'h', '当': 'd', '把': 'b', '后': 'h', '能': 'n',
            '而': 'e', '从': 'c', '动': 'd', '但': 'd', '她': 't', '前': 'q', '面': 'm',
            '家': 'j', '天': 't', '行': 'x', '意': 'y', '经': 'j', '二': 'e', '三': 's',
            '四': 's', '五': 'w', '六': 'l', '七': 'q', '八': 'b', '九': 'j', '零': 'l',
            '一': 'y', '张': 'zh', '王': 'w', '李': 'l', '刘': 'l', '陈': 'ch', '杨': 'y',
            '黄': 'h', '赵': 'zh', '周': 'zh', '吴': 'w', '徐': 'x', '孙': 's', '马': 'm',
            '胡': 'h', '朱': 'zh', '郭': 'g', '何': 'h', '林': 'l', '罗': 'l', '高': 'g',
            '梁': 'l', '郑': 'zh', '宋': 's', '谢': 'x', '韩': 'h', '唐': 't', '冯': 'f',
            '董': 'd', '袁': 'y', '许': 'x', '邓': 'd', '卢': 'l', '蒋': 'j', '蔡': 'c',
            '贾': 'j', '丁': 'd', '魏': 'w', '薛': 'x', '叶': 'y', '阎': 'y', '余': 'y',
            '杜': 'd', '夏': 'x', '戴': 'd', '田': 't', '姜': 'j', '崔': 'c', '秦': 'q',
            '顾': 'g', '史': 'sh', '毛': 'm', '章': 'zh', '苏': 's', '吕': 'l', '任': 'r',
            '沈': 'sh', '姚': 'y', '丘': 'q', '尹': 'y', '路': 'l', '阳': 'y', '佟': 't',
            '祝': 'zh', '柴': 'ch', '寇': 'k', '段': 'd', '屈': 'q', '龙': 'l', '焦': 'j',
            '向': 'x', '汤': 't', '黎': 'l', '温': 'w', '莫': 'm', '易': 'y', '升': 'sh',
            '元': 'y', '千': 'q', '百': 'b', '万': 'w', '亿': 'y', '兆': 'zh'
          }

          // 如果是纯英文或数字，直接返回
          if (!/[\u4e00-\u9fa5]/.test(text)) {
            return text.toLowerCase()
          }

          let result = ''
          for (const char of text) {
            if (pinyinMap[char]) {
              result += pinyinMap[char]
            } else {
              result += char
            }
          }
          return result || text.toLowerCase()
        }

        const keyA = getPinyinKey(valA)
        const keyB = getPinyinKey(valB)
        return options.sortOrder === 'asc'
          ? keyA.localeCompare(keyB, 'zh-CN')
          : keyB.localeCompare(keyA, 'zh-CN')
      })
    }
  }

  return result
}

// 格式化日期字符串
function formatDateString(dateStr: string): string {
  if (!dateStr) return ''

  // 尝试解析各种日期格式
  const patterns = [
    /(\d{4})[年/-](\d{1,2})[月/-](\d{1,2})/,
    /(\d{1,2})[月/-](\d{1,2})[日/-](\d{4})/,
    /(\d{4})(\d{2})(\d{2})/
  ]

  for (const pattern of patterns) {
    const match = dateStr.match(pattern)
    if (match) {
      let year, month, day
      if (match[1].length === 4) {
        year = match[1]
        month = match[2].padStart(2, '0')
        day = match[3].padStart(2, '0')
      } else {
        year = match[3]
        month = match[1].padStart(2, '0')
        day = match[2].padStart(2, '0')
      }
      return `${year}-${month}-${day}`
    }
  }

  return dateStr
}

// 格式化文本（全角转半角，首字母大写）
function formatTextString(text: string): string {
  if (!text) return ''

  // 全角转半角
  let result = text.replace(/[\uff01-\uff5e]/g, (char) => {
    const code = char.charCodeAt(0) - 0xFEE0
    return String.fromCharCode(code >= 0 && code <= 9 ? code + 0x30 : code)
  })

  // 首字母大写
  result = result.replace(/\b[a-z]/g, (char) => char.toUpperCase())

  return result
}

// 文件列表组件
function FileList({
  files,
  onBackup,
  onDownload,
  onRemove,
  isProcessing
}: {
  files: FileItem[]
  onBackup: (id: string) => void
  onDownload: (id: string) => void
  onRemove: (id: string) => void
  isProcessing: boolean
}) {
  if (files.length === 0) {
    return null
  }

  return (
    <div className="file-list">
      <div className="file-list-header">
        <span>文件列表 ({files.length})</span>
      </div>
      <div className="file-list-content">
        {files.map(file => (
          <FileCard
            key={file.id}
            file={file}
            onBackup={onBackup}
            onDownload={onDownload}
            onRemove={onRemove}
            isProcessing={isProcessing}
          />
        ))}
      </div>
    </div>
  )
}

// 统计信息组件
function StatsBar({ files }: { files: FileItem[] }) {
  const uploaded = files.filter(f => f.status === 'uploaded' || f.status === 'backuped' || f.status === 'cleaned').length
  const cleaned = files.filter(f => f.status === 'cleaned').length

  return (
    <div className="stats-bar">
      <div className="stat-item">
        <span className="stat-label">文件总数</span>
        <span className="stat-value">{files.length}</span>
      </div>
      <div className="stat-item">
        <span className="stat-label">已上传</span>
        <span className="stat-value">{uploaded}</span>
      </div>
      <div className="stat-item">
        <span className="stat-label">已清洗</span>
        <span className="stat-value highlight">{cleaned}</span>
      </div>
    </div>
  )
}

// 主应用组件
function App() {
  const [files, setFiles] = useState<FileItem[]>([])
  const [isProcessing, setIsProcessing] = useState(false)

  // 监听文件数据更新事件
  useEffect(() => {
    const handleUpdate = (e: CustomEvent) => {
      setFiles(prev => prev.map(f =>
        f.id === e.detail.id
          ? { ...f, data: e.detail.data, status: 'cleaned' as const }
          : f
      ))
    }
    window.addEventListener('updateFileData', handleUpdate as EventListener)
    return () => window.removeEventListener('updateFileData', handleUpdate as EventListener)
  }, [])

  // 处理文件上传
  const handleFilesSelected = useCallback(async (selectedFiles: File[]) => {
    setIsProcessing(true)

    for (const file of selectedFiles) {
      const id = uuidv4()
      const fileItem: FileItem = {
        id,
        name: file.name,
        size: file.size,
        uploadTime: new Date(),
        backupTime: null,
        data: null,
        sheetName: '',
        status: 'uploading'
      }

      setFiles(prev => [...prev, fileItem])

      try {
        const arrayBuffer = await file.arrayBuffer()
        const workbook = XLSX.read(arrayBuffer, { type: 'array' })
        const firstSheetName = workbook.SheetNames[0]

        setFiles(prev => prev.map(f =>
          f.id === id
            ? { ...f, status: 'uploaded', data: workbook, sheetName: firstSheetName }
            : f
        ))
      } catch (error) {
        setFiles(prev => prev.map(f =>
          f.id === id
            ? { ...f, status: 'error', error: '文件读取失败' }
            : f
        ))
      }
    }

    setIsProcessing(false)
  }, [])

  // 备份文件
  const handleBackup = useCallback(async (id: string) => {
    const file = files.find(f => f.id === id)
    if (!file || !file.data) return

    try {
      const backupKey = `backup_${id}_${Date.now()}`
      await localforage.setItem(backupKey, {
        id: file.id,
        name: file.name,
        size: file.size,
        uploadTime: file.uploadTime,
        data: file.data,
        backupTime: new Date().toISOString()
      })

      const indexKey = 'backup_index'
      const index = (await localforage.getItem<string[]>(indexKey)) || []
      index.push(backupKey)
      await localforage.setItem(indexKey, index)

      setFiles(prev => prev.map(f =>
        f.id === id
          ? { ...f, status: 'backuped', backupTime: new Date() }
          : f
      ))
    } catch (error) {
      console.error('Backup failed:', error)
    }
  }, [files])

  // 下载文件
  const handleDownload = useCallback((id: string) => {
    const file = files.find(f => f.id === id)
    if (!file || !file.data) return

    const wbout = XLSX.write(file.data, { bookType: 'xlsx', type: 'array' })
    const blob = new Blob([wbout], { type: 'application/octet-stream' })
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = file.name
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    URL.revokeObjectURL(url)
  }, [files])

  // 删除文件
  const handleRemove = useCallback((id: string) => {
    setFiles(prev => prev.filter(f => f.id !== id))
  }, [])

  // 批量上传
  const handleBatchUpload = useCallback(async () => {
    const input = document.createElement('input')
    input.type = 'file'
    input.multiple = true
    input.accept = '.xlsx,.xls'
    input.onchange = (e) => {
      const files = (e.target as HTMLInputElement).files
      if (files && files.length > 0) {
        handleFilesSelected(Array.from(files))
      }
    }
    input.click()
  }, [handleFilesSelected])

  return (
    <div className="app">
      <header className="header">
        <h1>Excel 数据清洗工具</h1>
        <p className="subtitle">综合资料员减负利器 - 支持去重、格式统一</p>
      </header>

      <main className="main">
        <StatsBar files={files} />

        <UploadZone onFilesSelected={handleFilesSelected} />

        {files.length > 0 && (
          <>
            <FileList
              files={files}
              onBackup={handleBackup}
              onDownload={handleDownload}
              onRemove={handleRemove}
              isProcessing={isProcessing}
            />
            <div className="batch-actions">
              <button className="batch-btn" onClick={handleBatchUpload}>
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
                  <line x1="12" y1="5" x2="12" y2="19" />
                  <line x1="5" y1="12" x2="19" y2="12" />
                </svg>
                继续添加文件
              </button>
            </div>
          </>
        )}

        {isProcessing && (
          <div className="loading-overlay">
            <div className="spinner"></div>
            <p>处理中...</p>
          </div>
        )}
      </main>

      <footer className="footer">
        <p>支持电脑端和移动端使用 · 点击"预览数据"进行清洗操作</p>
      </footer>
    </div>
  )
}

export default App