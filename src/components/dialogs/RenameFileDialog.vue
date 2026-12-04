<script setup lang="ts">
import { ref, watch } from 'vue';
import { NButton, NInput, NModal } from 'naive-ui';
import { useAppStore } from '../../stores/app';

const props = defineProps<{ show: boolean; fileName: string }>();
const emit = defineEmits<{
  (event: 'update:show', value: boolean): void;
  (event: 'renamed'): void;
}>();

const store = useAppStore();
const value = ref('');
const error = ref('');
const busy = ref(false);

function baseName(name: string): string {
  return name.replace(/\.[^.]+$/, '');
}

watch(
  () => [props.show, props.fileName] as const,
  ([show, name]) => {
    if (show) {
      value.value = baseName(name);
      error.value = '';
    }
  },
  { immediate: true },
);

function close(): void {
  if (busy.value) return;
  emit('update:show', false);
}

async function confirm(): Promise<void> {
  if (busy.value) return;
  const next = value.value.trim();
  if (!next) {
    error.value = '文件名不能为空';
    return;
  }
  busy.value = true;
  try {
    await store.renameCurrentDocument(next);
    emit('renamed');
    emit('update:show', false);
  } catch (err) {
    error.value = err instanceof Error ? err.message : String(err);
  } finally {
    busy.value = false;
  }
}
</script>

<template>
  <n-modal
    :show="show"
    preset="card"
    title="重命名文件"
    style="width: 420px"
    :bordered="false"
    @update:show="(v: boolean) => emit('update:show', v)"
  >
    <div class="rename-body">
      <n-input
        v-model:value="value"
        placeholder="输入新的文件名"
        :status="error ? 'error' : undefined"
        @keydown.enter.prevent="confirm"
      />
      <div class="rename-hint">
        未保存的文档可以连扩展名一起修改（如改为 .xls 会同步建议格式）；已保存文件扩展名保持不变，需要转换格式请使用「另存为」。
      </div>
      <div v-if="error" class="rename-error">{{ error }}</div>
    </div>
    <template #footer>
      <div class="rename-actions">
        <n-button size="small" :disabled="busy" @click="close">取消</n-button>
        <n-button size="small" type="primary" :loading="busy" @click="confirm">确定</n-button>
      </div>
    </template>
  </n-modal>
</template>

<style scoped>
.rename-body {
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.rename-hint {
  color: #6b7280;
  font-size: 12px;
}
.rename-error {
  color: #dc2626;
  font-size: 12px;
}
.rename-actions {
  display: flex;
  justify-content: flex-end;
  gap: 8px;
}
</style>