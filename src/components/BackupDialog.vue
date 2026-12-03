<script setup lang="ts">
import { ref, watch } from 'vue';
import { NButton, NModal, NSpin } from 'naive-ui';
import type { BackupEntry } from '../lib/types';

const props = defineProps<{ show: boolean; load: () => Promise<BackupEntry[]> }>();
const emit = defineEmits<{
  'update:show': [value: boolean];
  restore: [entry: BackupEntry];
}>();

const entries = ref<BackupEntry[]>([]);
const loading = ref(false);
const error = ref('');

const formatter = new Intl.DateTimeFormat('zh-CN', {
  year: 'numeric',
  month: '2-digit',
  day: '2-digit',
  hour: '2-digit',
  minute: '2-digit',
  second: '2-digit',
});

function formatTime(ms: number): string {
  const d = new Date(ms);
  return Number.isNaN(d.getTime()) ? String(ms) : formatter.format(d);
}

function formatSize(bytes: number): string {
  if (bytes >= 1048576) return `${(bytes / 1048576).toFixed(1)} MB`;
  return `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

async function reload(): Promise<void> {
  loading.value = true;
  error.value = '';
  try {
    entries.value = await props.load();
  } catch (err) {
    error.value = err instanceof Error ? err.message : String(err);
    entries.value = [];
  } finally {
    loading.value = false;
  }
}

watch(
  () => props.show,
  (show) => {
    if (show) void reload();
  },
  { immediate: true },
);
</script>

<template>
  <n-modal
    :show="props.show"
    preset="card"
    title="历史备份"
    :style="{ width: '580px' }"
    @update:show="emit('update:show', $event)"
  >
    <div class="dialog-body">
      <div class="dialog-note">
        每次覆盖保存前会自动备份原文件，每个文件保留最近 10 份。恢复前会先为当前文件再做一份安全备份。
      </div>
      <div v-if="loading" style="display: flex; align-items: center; justify-content: center; padding: 28px">
        <n-spin size="small" />
      </div>
      <div v-else-if="error" class="dialog-note" style="color: #dc2626">
        {{ error }}
      </div>
      <div v-else-if="!entries.length" class="recent-empty">当前文件还没有备份记录</div>
      <div v-else class="backup-list">
        <div v-for="entry in entries" :key="entry.id" class="backup-item">
          <div class="backup-item__main">
            <div class="backup-item__time">{{ formatTime(entry.createdAt) }}</div>
            <div class="backup-item__meta">{{ formatSize(entry.size) }} · {{ entry.originalPath }}</div>
          </div>
          <n-button size="small" secondary @click="emit('restore', entry)">恢复</n-button>
        </div>
      </div>
    </div>
    <template #footer>
      <div style="display: flex; justify-content: flex-end">
        <n-button @click="emit('update:show', false)">关闭</n-button>
      </div>
    </template>
  </n-modal>
</template>