<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import {
  NAlert,
  NButton,
  NInput,
  NModal,
  NSelect,
  NSpace,
} from 'naive-ui';
import { useAppStore } from '../stores/app';
import { FILTER_OP_LABELS, columnOptions, modelRowAt } from '../lib/model/view';
import { cellText } from '../lib/utils';
import { getCell } from '../lib/model/workbook';
import type { FilterOp } from '../lib/types';

const props = defineProps<{ show: boolean; editIndex?: number | null }>();
const emit = defineEmits<{
  'update:show': [value: boolean];
  applied: [];
}>();

const store = useAppStore();
const col = ref(0);
const op = ref<FilterOp>('contains');
const value = ref('');

const sheet = computed(() => store.activeSheet);
const columns = computed(() =>
  sheet.value ? columnOptions(sheet.value, sheet.value.view.headerRows) : [],
);
const opOptions = Object.entries(FILTER_OP_LABELS).map(([value, label]) => ({
  value: value as FilterOp,
  label,
}));
const needsValue = computed(() => op.value !== 'empty' && op.value !== 'notEmpty');

watch(
  () => props.show,
  (show) => {
    const current = sheet.value;
    if (!show || !current) return;
    const edit =
      props.editIndex != null ? current.view.filters[props.editIndex] : undefined;
    if (edit) {
      col.value = edit.col;
      op.value = edit.op;
      value.value = edit.value;
      return;
    }
    const sel = store.selection;
    col.value = sel?.x1 ?? 0;
    if (col.value > current.maxCol) col.value = Math.max(0, current.maxCol);
    op.value = 'contains';
    const modelRow = sel ? modelRowAt(current, sel.y1) : -1;
    const cell = sel && modelRow >= 0 ? getCell(current, modelRow, col.value) : null;
    value.value = cellText(cell);
  },
);

const editing = computed(() => props.editIndex != null);

function add(): void {
  const cond = { col: col.value, op: op.value, value: needsValue.value ? value.value : '' };
  if (props.editIndex != null) {
    store.updateFilter(props.editIndex, cond);
    emit('update:show', false);
    return;
  }
  store.addFilter(cond);
  emit('applied');
  value.value = '';
}

function quick(): void {
  if (!store.quickFilterBySelection()) return;
  emit('applied');
  emit('update:show', false);
}
</script>

<template>
  <n-modal
    :show="props.show"
    preset="card"
    :title="editing ? '编辑筛选条件' : '筛选'"
    :style="{ width: '480px' }"
    @update:show="emit('update:show', $event)"
  >
    <div class="dialog-body">
      <n-alert type="info" :bordered="false">
        筛选仅影响查看范围，隐藏的行仍然保留在文件中，保存时会完整写回。
      </n-alert>
      <div>
        <div style="margin-bottom: 6px; color: #4b5563; font-size: 12.5px">列</div>
        <n-select v-model:value="col" filterable :options="columns" />
      </div>
      <div style="display: flex; gap: 8px">
        <n-select v-model:value="op" :options="opOptions" style="width: 140px; flex: none" />
        <n-input
          v-model:value="value"
          :disabled="!needsValue"
          :placeholder="needsValue ? '比较值' : '无需填写'"
          @keyup.enter="add"
        />
      </div>
      <div class="dialog-note">
        多个条件之间是「并且」关系。文本比较忽略大小写；日期列可直接输入 2024-01-31 这类日期。
      </div>
    </div>
    <template #footer>
      <n-space justify="space-between" style="width: 100%">
        <n-button secondary @click="quick">按所选单元格快速筛选</n-button>
        <n-space>
          <n-button @click="emit('update:show', false)">完成</n-button>
          <n-button type="primary" @click="add">{{ editing ? '保存修改' : '添加筛选条件' }}</n-button>
        </n-space>
      </n-space>
    </template>
  </n-modal>
</template>