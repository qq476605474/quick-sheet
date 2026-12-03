<script setup lang="ts">
import { ref, watch } from 'vue';
import { NButton, NCheckbox, NModal, NRadio, NRadioGroup, NSelect } from 'naive-ui';
import { useAppStore, type PasteSpecialOptions } from '../../stores/app';

const props = defineProps<{ show: boolean }>();
const emit = defineEmits<{ (event: 'update:show', value: boolean): void }>();
const store = useAppStore();

const mode = ref<PasteSpecialOptions['mode']>('all');
const skipBlanks = ref(false);
const transpose = ref(false);
const operation = ref<PasteSpecialOptions['operation']>('none');
const error = ref('');

const OPERATION_OPTIONS = [
  { label: '无', value: 'none' },
  { label: '加', value: 'add' },
  { label: '减', value: 'subtract' },
  { label: '乘', value: 'multiply' },
  { label: '除', value: 'divide' },
];

watch(
  () => props.show,
  (show) => {
    if (show) {
      mode.value = 'all';
      skipBlanks.value = false;
      transpose.value = false;
      operation.value = 'none';
      error.value = '';
    }
  },
);

function close(): void {
  emit('update:show', false);
}

function confirm(): void {
  const result = store.pasteSpecial({
    mode: mode.value,
    skipBlanks: skipBlanks.value,
    transpose: transpose.value,
    operation: operation.value,
  });
  if (result) {
    error.value = result;
    return;
  }
  close();
}
</script>

<template>
  <n-modal :show="show" preset="card" title="选择性粘贴" style="width: 440px" :bordered="false" @update:show="emit('update:show', $event)">
    <div class="dialog-body">
      <div class="dialog-columns">
        <div class="dialog-column">
          <div class="dialog-label">粘贴</div>
          <n-radio-group v-model:value="mode">
            <div class="radio-list">
              <n-radio value="all">全部</n-radio>
              <n-radio value="formulas">公式</n-radio>
              <n-radio value="values">数值</n-radio>
              <n-radio value="formats">格式</n-radio>
              <n-radio value="formulas-and-formats">公式和数字格式</n-radio>
              <n-radio value="values-and-formats">值和数字格式</n-radio>
            </div>
          </n-radio-group>
        </div>
        <div class="dialog-column">
          <div class="dialog-label">运算</div>
          <n-select v-model:value="operation" size="small" :options="OPERATION_OPTIONS" />
          <n-checkbox v-model:checked="skipBlanks">跳过空单元格</n-checkbox>
          <n-checkbox v-model:checked="transpose">转置</n-checkbox>
        </div>
      </div>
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
.dialog-columns { display: flex; gap: 24px; }
.dialog-column { display: flex; flex-direction: column; gap: 8px; min-width: 160px; }
.dialog-label { color: #4b5563; font-size: 12px; font-weight: 600; }
.radio-list { display: flex; flex-direction: column; gap: 8px; }
.dialog-error { color: #dc2626; font-size: 12px; }
.dialog-actions { display: flex; justify-content: flex-end; gap: 8px; }
</style>