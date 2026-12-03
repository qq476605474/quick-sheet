<script setup lang="ts">
import { NAlert, NButton, NModal, NSpace } from 'naive-ui';

const props = defineProps<{
  show: boolean;
  fileName: string;
  reasons: string[];
}>();
const emit = defineEmits<{
  copy: [];
  overwrite: [];
  cancel: [];
}>();
</script>

<template>
  <n-modal
    :show="props.show"
    preset="card"
    title="保存前请注意"
    :style="{ width: '540px' }"
    :mask-closable="false"
    :closable="false"
  >
    <div class="dialog-body">
      <div>
        「{{ props.fileName }}」保存时存在以下风险：
      </div>
      <n-alert type="warning" :bordered="true">
        <ul class="risk-list">
          <li v-for="reason in props.reasons" :key="reason">{{ reason }}</li>
        </ul>
      </n-alert>
      <div class="dialog-note">
        推荐「另存为副本」，保留原文件不动。覆盖保存前也会自动备份上一版本，
        万一内容不符合预期，可以从「历史备份」恢复。
      </div>
    </div>
    <template #footer>
      <n-space justify="space-between" style="width: 100%">
        <n-button @click="emit('cancel')">取消</n-button>
        <n-space>
          <n-button type="error" secondary @click="emit('overwrite')">仍然覆盖原文件</n-button>
          <n-button type="primary" @click="emit('copy')">另存为副本（推荐）</n-button>
        </n-space>
      </n-space>
    </template>
  </n-modal>
</template>