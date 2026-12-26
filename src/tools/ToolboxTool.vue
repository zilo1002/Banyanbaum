<template>
  <div class="toolbox-wrap">
    <div class="toolbox-bar">
      <span class="toolbox-note">综合资料员工具箱 · 文件在本机浏览器内处理</span>
      <a class="toolbox-open" :href="src" target="_blank" rel="noopener">新窗口打开 ↗</a>
    </div>
    <iframe
      :key="view"
      class="toolbox-frame"
      :src="src"
      :title="tool?.name || '综合资料员工具箱'"
      allow="clipboard-write"
    />
  </div>
</template>

<script setup>
import { computed } from 'vue'

const props = defineProps({ tool: Object })

const view = computed(() => {
  if (props.tool?.view) return props.tool.view
  const id = props.tool?.id || ''
  if (id.startsWith('tb-')) return id.slice(3)
  return 'excel'
})

const src = computed(() => `${import.meta.env.BASE_URL}toolbox/${view.value}/index.html`)
</script>

<style scoped>
.toolbox-wrap {
  /* 工具页容器只有 640px，这三个工具是宽界面，突破容器用满可用宽度 */
  width: min(1240px, calc(100vw - 24px));
  position: relative;
  left: 50%;
  transform: translateX(-50%);
}
.toolbox-bar {
  display: flex;
  justify-content: space-between;
  align-items: center;
  gap: 12px;
  margin-bottom: 8px;
  font-size: 13px;
}
.toolbox-note { color: var(--text-tertiary); }
.toolbox-open {
  color: var(--accent);
  text-decoration: none;
  white-space: nowrap;
}
.toolbox-frame {
  width: 100%;
  height: calc(100dvh - 190px);
  min-height: 560px;
  border: 1px solid var(--border);
  border-radius: 12px;
  background: #fff;
}
</style>
