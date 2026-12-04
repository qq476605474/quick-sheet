<script setup lang="ts">
import { NButton, NTooltip } from 'naive-ui';
import { useAppStore } from '../stores/app';
import logoUrl from '../assets/logo.png';

const store = useAppStore();
const emit = defineEmits<{
  new: [];
  open: [];
  'open-path': [path: string];
  forget: [path: string];
}>();
</script>

<template>
  <div class="start-page">
    <div class="start-card">
      <div class="start-brand">
        <img class="start-logo" :src="logoUrl" alt="QuickSheet" />
        <div>
          <h1 class="start-title">轻表 QuickSheet</h1>
        </div>
      </div>

      <div class="start-actions">
        <n-button size="large" @click="emit('new')">新建空白表格</n-button>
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
                  <div class="recent-item__name">{{ path }}</div>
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
    </div>
  </div>
</template>