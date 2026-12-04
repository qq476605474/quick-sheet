<script setup lang="ts">
import { computed } from 'vue';
import { NAlert, NButton, NModal, NProgress, NSpace } from 'naive-ui';
import { useAppStore } from '../../stores/app';
import { useUpdater } from '../../lib/updater';
import { openExternal } from '../../lib/bridge';

const store = useAppStore();
const updater = useUpdater();

const RELEASES_URL = 'https://github.com/qq476605474/quick-sheet/releases/latest';

const available = updater.available;
const phase = updater.phase;
const promptVisible = updater.promptVisible;
const progressPercent = updater.progressPercent;
const downloadedBytes = updater.downloadedBytes;
const totalBytes = updater.totalBytes;
const error = updater.error;

const dirtyCount = computed(() => store.dirtyDocumentIds().length);
const installBlocked = computed(() => dirtyCount.value > 0);

const notes = computed(() => {
  const body = available.value?.body?.trim();
  if (!body) return '';
  return body
    .replace(/\r\n?/g, '\n')
    .replace(/^#{1,6}\s*/gm, '')
    .replace(/\*\*(.+?)\*\*/g, '$1')
    .replace(/^[-*]\s+/gm, '· ')
    .trim();
});

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

const downloadText = computed(() => {
  const done = formatBytes(downloadedBytes.value);
  const total = totalBytes.value;
  return total ? `${done} / ${formatBytes(total)}` : done;
});

function install(): void {
  if (installBlocked.value) return;
  void updater.install();
}
</script>

<template>
  <n-modal
    :show="promptVisible"
    preset="card"
    :title="`发现新版本 v${available?.version ?? ''}`"
    :style="{ width: '620px' }"
    :mask-closable="false"
    :closable="false"
  >
    <div class="dialog-body">
      <div v-if="available">
        当前版本 <strong>v{{ available.currentVersion }}</strong>，
        最新版本 <strong>v{{ available.version }}</strong>。
        <span v-if="available.date" class="update-date">发布于 {{ available.date.slice(0, 10) }}</span>
      </div>

      <n-alert v-if="dirtyCount > 0" type="warning" :bordered="true">
        有 {{ dirtyCount }} 个未保存的文档。更新完成后应用会重启，未保存的修改会丢失。
        请先选择「稍后更新」，保存文档后再从「关于 → 检查更新」继续。
      </n-alert>

      <div v-if="notes" class="update-notes">{{ notes }}</div>

      <div v-if="phase === 'downloading' || phase === 'installing'">
        <n-progress
          type="line"
          :percentage="progressPercent ?? 0"
          :indeterminate="progressPercent == null"
          :show-indicator="progressPercent != null"
          processing
        />
        <div class="dialog-note">
          {{ phase === 'installing' ? '正在安装更新…' : '正在下载更新…' }}
          <span v-if="phase === 'downloading'"> {{ downloadText }}</span>
        </div>
      </div>

      <n-alert v-if="phase === 'ready' && !error" type="success" :bordered="true">
        更新已下载并安装，应用即将自动重启。
      </n-alert>

      <n-alert v-if="error" type="error" :bordered="true">
        <div>{{ error }}</div>
        <div class="update-error-actions">
          <n-button size="tiny" secondary @click="openExternal(RELEASES_URL)">
            打开发布页手动下载
          </n-button>
        </div>
      </n-alert>
    </div>

    <template #footer>
      <n-space v-if="phase === 'downloading' || phase === 'installing'" justify="space-between" style="width: 100%">
        <span class="dialog-note">下载期间请不要关闭应用。</span>
      </n-space>
      <n-space v-else-if="phase === 'ready'" justify="space-between" style="width: 100%">
        <span class="dialog-note">如果没有自动重启，可以点右侧按钮。</span>
        <n-button type="primary" @click="updater.restart()">立即重启</n-button>
      </n-space>
      <n-space v-else justify="space-between" style="width: 100%">
        <n-button @click="updater.later()">稍后更新</n-button>
        <n-space>
          <n-button quaternary @click="updater.ignore()">忽略当前版本</n-button>
          <n-button
            type="primary"
            :disabled="installBlocked"
            :title="installBlocked ? '请先保存所有未保存的文档' : ''"
            @click="install"
          >
            {{ phase === 'error' ? '重试更新' : '立即更新' }}
          </n-button>
        </n-space>
      </n-space>
    </template>
  </n-modal>
</template>

<style scoped>
.update-date {
  margin-left: 8px;
  color: #6b7280;
  font-size: 12px;
}
.update-notes {
  max-height: 220px;
  overflow-y: auto;
  padding: 10px 12px;
  border: 1px solid #e5e7eb;
  border-radius: 8px;
  background: #f9fafb;
  color: #374151;
  font-size: 12.5px;
  line-height: 1.65;
  white-space: pre-wrap;
}
.update-error-actions {
  margin-top: 8px;
}
</style>