<script setup lang="ts">
import { NButton, NModal, NSpace } from 'naive-ui';

const props = defineProps<{ show: boolean; fileName: string }>();
const emit = defineEmits<{
  save: [];
  discard: [];
  cancel: [];
}>();
</script>

<template>
  <n-modal
    :show="props.show"
    preset="card"
    title="有未保存的修改"
    :style="{ width: '460px' }"
    :mask-closable="false"
    :closable="false"
  >
    <div class="dialog-body">
      <div>
        「{{ props.fileName }}」有尚未保存的修改。关闭或打开其他文件前，要先保存吗？
      </div>
      <div class="dialog-note">
        选择「不保存」会丢弃本次修改；原文件在磁盘上不会被改动。
      </div>
    </div>
    <template #footer>
      <n-space justify="space-between" style="width: 100%">
        <n-button @click="emit('cancel')">取消</n-button>
        <n-space>
          <n-button type="error" secondary @click="emit('discard')">不保存</n-button>
          <n-button type="primary" @click="emit('save')">保存</n-button>
        </n-space>
      </n-space>
    </template>
  </n-modal>
</template>