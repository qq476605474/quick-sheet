<script setup lang="ts">
import { ref, watch } from 'vue';
import { NButton, NInput, NModal, NSelect, NSpace } from 'naive-ui';
import { useAppStore } from '../../stores/app';
import type { FileFormat } from '../../lib/types';

type NewFormat = 'xlsx' | 'xls' | 'csv' | 'tsv';

const props = defineProps<{ show: boolean }>();
const emit = defineEmits<{
  (event: 'update:show', value: boolean): void;
  (event: 'created'): void;
}>();

const store = useAppStore();

const FORMAT_OPTIONS: Array<{ label: string; value: NewFormat }> = [
  { label: 'Excel 工作簿 (.xlsx)', value: 'xlsx' },
  { label: 'Excel 97-2003 工作簿 (.xls)', value: 'xls' },
  { label: 'CSV 文件 (.csv)', value: 'csv' },
  { label: 'TSV 文件 (.tsv)', value: 'tsv' },
];

const name = ref('');
const format = ref<NewFormat>('xlsx');
const error = ref('');

function stripExt(value: string): string {
  return value.replace(/\.(xlsx|csv|tsv|xls)$/i, '');
}

watch(
  () => props.show,
  (show) => {
    if (!show) return;
    format.value = 'xlsx';
    name.value = store.nextNewDocumentName('xlsx');
    error.value = '';
  },
  { immediate: true },
);

function changeFormat(next: string | number): void {
  const value = String(next) as NewFormat;
  const base = stripExt(name.value.trim()) || stripExt(store.nextNewDocumentName(value));
  format.value = value;
  name.value = `${base}.${value}`;
}

function close(): void {
  emit('update:show', false);
}

function confirm(): void {
  const raw = name.value.trim();
  if (!raw) {
    error.value = '文件名不能为空';
    return;
  }
  if (/[\\/:*?"<>|]/.test(raw)) {
    error.value = '文件名不能包含 \\ / : * ? " < > | 等字符';
    return;
  }
  const match = raw.match(/\.([a-zA-Z0-9]+)$/);
  let ext: NewFormat = format.value;
  let base = raw;
  if (match) {
    const typed = match[1].toLowerCase();
    if (typed !== 'xlsx' && typed !== 'xls' && typed !== 'csv' && typed !== 'tsv') {
      error.value = '新建文件仅支持 .xlsx、.xls、.csv、.tsv';
      return;
    }
    ext = typed;
    base = raw.slice(0, -match[0].length);
  }
  if (!base || /[. ]$/.test(base)) {
    error.value = '文件名不能以点或空格结尾';
    return;
  }
  const fileName = `${base}.${ext}`;
  if (store.docTabs.some((tab) => tab.fileName.toLowerCase() === fileName.toLowerCase())) {
    error.value = '已有同名文档，请换一个名称';
    return;
  }
  store.newDocument(fileName, ext as FileFormat);
  emit('update:show', false);
  emit('created');
}
</script>

<template>
  <n-modal
    :show="show"
    preset="card"
    title="新建表格"
    style="width: 460px"
    :bordered="false"
    @update:show="(v: boolean) => emit('update:show', v)"
  >
    <div class="new-doc-body">
      <div class="new-doc-field">
        <span class="new-doc-label">文件名</span>
        <n-input
          v-model:value="name"
          placeholder="输入文件名"
          :status="error ? 'error' : undefined"
          @keydown.enter.prevent="confirm"
          @input="error = ''"
        />
      </div>
      <div class="new-doc-field">
        <span class="new-doc-label">文件类型</span>
        <n-select
          :value="format"
          :options="FORMAT_OPTIONS"
          @update:value="changeFormat"
        />
      </div>
      <div v-if="error" class="new-doc-error">{{ error }}</div>
      <div v-if="format === 'xls'" class="new-doc-warn">
        旧版 .xls 保存时会重建工作簿：仅保留值、数字格式、合并和列宽；字体、填充、边框、行高与工作表保护无法写入。
      </div>
      <div class="new-doc-hint">
        创建后可继续编辑并按所选格式保存；需要其它格式时可在「另存为」中转换。
      </div>
    </div>
    <template #footer>
      <n-space justify="end">
        <n-button @click="close">取消</n-button>
        <n-button type="primary" @click="confirm">创建</n-button>
      </n-space>
    </template>
  </n-modal>
</template>

<style scoped>
.new-doc-body {
  display: flex;
  flex-direction: column;
  gap: 12px;
}
.new-doc-field {
  display: flex;
  align-items: center;
  gap: 12px;
}
.new-doc-label {
  width: 56px;
  flex: none;
  color: #4b5563;
  font-size: 12.5px;
}
.new-doc-error {
  color: #dc2626;
  font-size: 12px;
}
.new-doc-warn {
  padding: 8px 10px;
  border-radius: 6px;
  background: #fff8e6;
  color: #7a5500;
  font-size: 12px;
  line-height: 1.6;
}
.new-doc-hint {
  color: #6b7280;
  font-size: 12px;
  line-height: 1.6;
}
</style>