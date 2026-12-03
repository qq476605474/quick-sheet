<script setup lang="ts">
import { NButton, NTooltip } from 'naive-ui';
import { useAppStore } from '../stores/app';
import { fileNameOf } from '../lib/utils';

const store = useAppStore();
const emit = defineEmits<{
  open: [];
  'open-path': [path: string];
  forget: [path: string];
}>();

function dirOf(path: string): string {
  const i = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'));
  return i >= 0 ? path.slice(0, i) : '';
}
</script>

<template>
  <div class="start-page">
    <div class="start-card">
      <div class="start-brand">
        <div class="start-logo">表</div>
        <div>
          <h1 class="start-title">轻表 QuickSheet</h1>
          <p class="start-subtitle">看得快、改得动，需要高级功能时再打开 Excel。</p>
        </div>
      </div>

      <div class="start-actions">
        <n-button type="primary" size="large" @click="emit('open')">打开表格文件</n-button>
        <span class="start-hint">或把文件拖到窗口中</span>
      </div>

      <div class="start-formats">
        <span class="format-badge">.xlsx</span>
        <span class="format-badge">.xls</span>
        <span class="format-badge">.csv</span>
        <span class="format-badge">.tsv</span>
      </div>

      <section class="start-section">
        <h2 class="start-section__title">最近打开</h2>
        <div v-if="store.recentFiles.length" class="recent-list">
          <n-tooltip
            v-for="path in store.recentFiles"
            :key="path"
            placement="bottom-start"
            :delay="600"
          >
            <template #trigger>
              <button class="recent-item" type="button" @click="emit('open-path', path)">
                <span class="recent-item__main">
                  <div class="recent-item__name">{{ fileNameOf(path) }}</div>
                  <div class="recent-item__path">{{ dirOf(path) }}</div>
                </span>
                <span
                  class="recent-item__remove"
                  role="button"
                  title="从最近列表移除"
                  @click.stop="emit('forget', path)"
                >×</span>
              </button>
            </template>
            {{ path }}
          </n-tooltip>
        </div>
        <div v-else class="recent-empty">还没有打开过文件</div>
      </section>

      <div class="start-note">
        <strong>轻量但不敷衍：</strong>支持单元格编辑、插入/删除行列、新建/重命名/删除工作表，
        排序和筛选只影响查看、不会写回文件。保存前会自动备份上一版本。<br />
        图表、透视表、宏、图片等高级内容的查看可能受限，保存时也会明确提示风险。
      </div>
    </div>
  </div>
</template>