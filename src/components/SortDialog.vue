<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import {
  NAlert,
  NButton,
  NModal,
  NRadioButton,
  NRadioGroup,
  NSelect,
  NSpace,
  NSwitch,
} from 'naive-ui';
import { useAppStore } from '../stores/app';
import { columnOptions } from '../lib/model/view';
import type { SortDir } from '../lib/types';

const props = defineProps<{ show: boolean }>();
const emit = defineEmits<{
  'update:show': [value: boolean];
  applied: [];
}>();

const store = useAppStore();
const col = ref(0);
const dir = ref<SortDir>('asc');
const header = ref(false);

const sheet = computed(() => store.activeSheet);
const headerRows = computed(() => {
  const current = sheet.value;
  if (!current) return 0;
  return Math.max(1, current.view.headerRows || store.detectHeaderRows(current));
});
const columns = computed(() =>
  sheet.value ? columnOptions(sheet.value, header.value ? headerRows.value : 0) : [],
);

watch(
  () => props.show,
  (show) => {
    const current = sheet.value;
    if (!show || !current) return;
    const view = current.view;
    header.value = view.headerRows > 0 || store.detectHeaderRows(current) > 0;
    col.value = view.sort?.col ?? store.selection?.x1 ?? 0;
    if (col.value > current.maxCol) col.value = Math.max(0, current.maxCol);
    dir.value = view.sort?.dir ?? 'asc';
  },
);

function apply(): void {
  store.applySort(col.value, dir.value, header.value ? headerRows.value : 0);
  emit('applied');
  emit('update:show', false);
}
</script>

<template>
  <n-modal
    :show="props.show"
    preset="card"
    title="排序"
    :style="{ width: '460px' }"
    @update:show="emit('update:show', $event)"
  >
    <div class="dialog-body">
      <n-alert type="info" :bordered="false">
        排序仅影响当前查看顺序，不会修改原文件的先后次序，也不会写回文件。
      </n-alert>
      <div>
        <div style="margin-bottom: 6px; color: #4b5563; font-size: 12.5px">排序列</div>
        <n-select v-model:value="col" filterable :options="columns" placeholder="选择列" />
      </div>
      <div>
        <div style="margin-bottom: 6px; color: #4b5563; font-size: 12.5px">顺序</div>
        <n-radio-group v-model:value="dir">
          <n-radio-button value="asc">升序</n-radio-button>
          <n-radio-button value="desc">降序</n-radio-button>
        </n-radio-group>
      </div>
      <div style="display: flex; align-items: center; justify-content: space-between">
        <span style="color: #4b5563; font-size: 12.5px">包含标题行（固定在最上方）</span>
        <n-switch v-model:value="header" />
      </div>
      <div class="dialog-note">
        数字与日期按数值大小排序，文本按拼音/字母顺序排序，空值始终排在最后。
      </div>
    </div>
    <template #footer>
      <n-space justify="end">
        <n-button @click="emit('update:show', false)">取消</n-button>
        <n-button type="primary" @click="apply">应用排序</n-button>
      </n-space>
    </template>
  </n-modal>
</template>