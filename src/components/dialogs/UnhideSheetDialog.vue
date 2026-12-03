<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import { NButton, NModal, NSelect } from 'naive-ui';
import { useAppStore } from '../../stores/app';

const props = defineProps<{ show: boolean }>();
const emit = defineEmits<{ (event: 'update:show', value: boolean): void }>();
const store = useAppStore();
const sheetId = ref('');
const error = ref('');

const hidden = computed(() =>
  (store.workbook?.sheets ?? []).filter((sheet) => (sheet.state ?? 'visible') === 'hidden'),
);
const options = computed(() => hidden.value.map((sheet) => ({ label: sheet.name, value: sheet.id })));

watch(
  () => props.show,
  (show) => {
    if (!show) return;
    sheetId.value = hidden.value[0]?.id ?? '';
    error.value = '';
  },
);

function close(): void {
  emit('update:show', false);
}

function confirm(): void {
  if (!sheetId.value) {
    error.value = '请选择要取消隐藏的工作表';
    return;
  }
  const result = store.unhideSheet(sheetId.value);
  if (result) {
    error.value = result;
    return;
  }
  close();
}
</script>

<template>
  <n-modal :show="show" preset="card" title="取消隐藏工作表" style="width: 400px" :bordered="false" @update:show="emit('update:show', $event)">
    <div class="dialog-body">
      <template v-if="hidden.length">
        <n-select v-model:value="sheetId" size="small" :options="options" />
      </template>
      <div v-else class="dialog-hint">当前工作簿没有被隐藏的工作表。</div>
      <div v-if="error" class="dialog-error">{{ error }}</div>
    </div>
    <template #footer>
      <div class="dialog-actions">
        <n-button size="small" @click="close">取消</n-button>
        <n-button size="small" type="primary" :disabled="!hidden.length" @click="confirm">确定</n-button>
      </div>
    </template>
  </n-modal>
</template>

<style scoped>
.dialog-body { display: flex; flex-direction: column; gap: 12px; }
.dialog-hint { color: #6b7280; font-size: 12px; }
.dialog-error { color: #dc2626; font-size: 12px; }
.dialog-actions { display: flex; justify-content: flex-end; gap: 8px; }
</style>