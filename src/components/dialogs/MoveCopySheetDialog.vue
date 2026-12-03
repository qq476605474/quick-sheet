<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import { NButton, NCheckbox, NModal, NSelect } from 'naive-ui';
import { useAppStore } from '../../stores/app';

const props = defineProps<{ show: boolean; sheetId?: string }>();
const emit = defineEmits<{ (event: 'update:show', value: boolean): void }>();
const store = useAppStore();
const target = ref(0);
const copy = ref(false);
const error = ref('');

const sheet = computed(() =>
  (store.workbook?.sheets ?? []).find((item) => item.id === props.sheetId) ?? null,
);
const sheets = computed(() => store.workbook?.sheets ?? []);
const options = computed(() => {
  const list = sheets.value.map((item, index) => ({
    label: `在「${item.name}」之前`,
    value: index,
  }));
  list.push({ label: '移到末尾', value: sheets.value.length });
  return list;
});

watch(
  () => [props.show, props.sheetId] as const,
  ([show]) => {
    if (!show) return;
    copy.value = false;
    error.value = '';
    const index = sheets.value.findIndex((item) => item.id === props.sheetId);
    target.value = Math.min(sheets.value.length, Math.max(0, index + 1));
  },
);

function close(): void {
  emit('update:show', false);
}

function confirm(): void {
  if (!sheet.value) return;
  const result = store.moveOrCopySheet(sheet.value.id, target.value, copy.value);
  if (result) {
    error.value = result;
    return;
  }
  close();
}
</script>

<template>
  <n-modal :show="show" preset="card" title="移动或复制工作表" style="width: 440px" :bordered="false" @update:show="emit('update:show', $event)">
    <div class="dialog-body">
      <div class="dialog-row">
        <span class="dialog-label">工作表</span>
        <span class="dialog-value">{{ sheet?.name ?? '—' }}</span>
      </div>
      <div class="dialog-row">
        <span class="dialog-label">位置</span>
        <n-select v-model:value="target" size="small" :options="options" style="width: 260px" />
      </div>
      <n-checkbox v-model:checked="copy">建立副本</n-checkbox>
      <div v-if="error" class="dialog-error">{{ error }}</div>
    </div>
    <template #footer>
      <div class="dialog-actions">
        <n-button size="small" @click="close">取消</n-button>
        <n-button size="small" type="primary" @click="confirm">确定</n-button>
      </div>
    </template>
  </n-modal>
</template>

<style scoped>
.dialog-body { display: flex; flex-direction: column; gap: 12px; }
.dialog-row { display: flex; align-items: center; gap: 12px; }
.dialog-label { width: 48px; color: #4b5563; font-size: 12px; }
.dialog-value { color: #1f2937; font-size: 13px; font-weight: 600; }
.dialog-error { color: #dc2626; font-size: 12px; }
.dialog-actions { display: flex; justify-content: flex-end; gap: 8px; }
</style>