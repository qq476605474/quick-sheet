<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import {
  NButton,
  NCheckbox,
  NInput,
  NInputNumber,
  NModal,
  NSelect,
  NSpace,
  useMessage,
} from 'naive-ui';
import { useAppStore } from '../stores/app';
import { formatNumber, isValidNumberFormat } from '../lib/format';
import { isDateFormat } from '../lib/utils';

type Category = 'general' | 'number' | 'currency' | 'percent' | 'scientific' | 'date' | 'text' | 'custom';

const props = defineProps<{ show: boolean }>();
const emit = defineEmits<{
  'update:show': [value: boolean];
  applied: [];
}>();

const message = useMessage();
const store = useAppStore();

const category = ref<Category>('general');
const decimals = ref(2);
const thousands = ref(true);
const symbol = ref('¥');
const dateCode = ref('yyyy-mm-dd');
const custom = ref('');
const convertToText = ref(true);
const convertToNumber = ref(false);

const categories: Array<{ label: string; value: Category }> = [
  { label: '常规', value: 'general' },
  { label: '数值', value: 'number' },
  { label: '货币', value: 'currency' },
  { label: '百分比', value: 'percent' },
  { label: '科学计数', value: 'scientific' },
  { label: '日期', value: 'date' },
  { label: '文本', value: 'text' },
  { label: '自定义', value: 'custom' },
];

const symbols = [
  { label: '¥ 人民币', value: '¥' },
  { label: '￥ 人民币（全角）', value: '￥' },
  { label: '$ 美元', value: '$' },
  { label: '€ 欧元', value: '€' },
  { label: '£ 英镑', value: '£' },
];

const baseDateOptions = [
  { label: '2024-01-31', value: 'yyyy-mm-dd' },
  { label: '2024/1/31', value: 'yyyy/m/d' },
  { label: '2024年1月31日', value: 'yyyy"年"m"月"d"日"' },
  { label: '2024-01-31 13:45', value: 'yyyy-mm-dd hh:mm' },
  { label: '2024-01-31 13:45:30', value: 'yyyy-mm-dd hh:mm:ss' },
  { label: '13:45:30', value: 'hh:mm:ss' },
  { label: '01-31', value: 'mm-dd' },
];

const details = computed(() => {
  void store.cellVersion;
  void store.renderVersion;
  return store.selectionDetails();
});

const selectionCount = computed(() => {
  const sel = store.selection;
  if (!sel) return 0;
  return (Math.abs(sel.y2 - sel.y1) + 1) * (Math.abs(sel.x2 - sel.x1) + 1);
});

const dateOptions = computed(() => {
  const current = details.value?.numberFormat ?? '';
  if (isDateFormat(current) && !baseDateOptions.some((item) => item.value === current)) {
    return [{ label: `${current}（当前）`, value: current }, ...baseDateOptions];
  }
  return baseDateOptions;
});

const code = computed(() => {
  switch (category.value) {
    case 'general':
      return 'General';
    case 'text':
      return '@';
    case 'number':
      return `${thousands.value ? '#,##0' : '0'}${decimals.value > 0 ? `.${'0'.repeat(decimals.value)}` : ''}`;
    case 'currency':
      return `"${symbol.value}"#,##0${decimals.value > 0 ? `.${'0'.repeat(decimals.value)}` : ''}`;
    case 'percent':
      return `0${decimals.value > 0 ? `.${'0'.repeat(decimals.value)}` : ''}%`;
    case 'scientific':
      return `0${decimals.value > 0 ? `.${'0'.repeat(decimals.value)}` : ''}E+00`;
    case 'date':
      return dateCode.value;
    case 'custom':
      return custom.value.trim();
    default:
      return 'General';
  }
});

const codeValid = computed(() => {
  const next = code.value;
  if (!next) return false;
  return next === '@' || next === 'General' || isValidNumberFormat(next);
});

const preview = computed(() => {
  if (category.value === 'text') {
    return details.value?.display || '00123';
  }
  const sample = category.value === 'date'
    ? details.value?.numberValue ?? 45292
    : details.value?.numberValue ?? 1234.567;
  if (category.value === 'general') return String(sample);
  if (!codeValid.value) return '格式代码无效';
  return formatNumber(sample, code.value);
});

const helpText = computed(() => {
  if (category.value === 'text') {
    return '文本格式下，输入 00123、身份证号、18 位单号等会按原样保存，不会转成数值。转换现有值时使用当前显示内容，已丢失的精度无法恢复。';
  }
  if (category.value === 'general') {
    return '常规格式按输入内容显示，不做额外格式化，并清除原有的数字格式。';
  }
  if (category.value === 'custom') {
    return '可使用 Excel 自定义格式代码，例如 0.00;[红色]-0.00、#,##0.00_);[红色](#,##0.00)。';
  }
  return '数字、日期格式只改变显示，不改变底层值。原本是文本的单元格需要勾选“转为数值”后才会参与数字格式。';
});

function detectCategory(z: string): Category {
  if (!z || z === 'General') return 'general';
  if (z === '@') return 'text';
  if (isDateFormat(z)) return 'date';
  if (z.includes('%')) return 'percent';
  if (/E[+-]0/i.test(z)) return 'scientific';
  if (/^["']?[¥￥$€£]/.test(z)) return 'currency';
  if (/^[#0,]+(?:\.0+)?$/.test(z)) return 'number';
  return 'custom';
}

function loadFromSelection(): void {
  const current = details.value?.numberFormat ?? '';
  category.value = detectCategory(current);
  decimals.value = (current.match(/\.(0+)/)?.[1]?.length ?? 2) as number;
  if (decimals.value > 10) decimals.value = 10;
  thousands.value = current.includes(',');
  symbol.value = current.match(/[¥￥$€£]/)?.[0] ?? '¥';
  custom.value = current || '';
  if (isDateFormat(current)) dateCode.value = current;
  convertToText.value = true;
  convertToNumber.value = false;
}

// 只在对话框打开时读取一次选区格式，避免打开期间表格刷新把用户刚选的分类重置回去
watch(
  () => props.show,
  (show) => {
    if (show) loadFromSelection();
  },
  { immediate: true },
);

function close(): void {
  emit('update:show', false);
}

function apply(): void {
  if (!codeValid.value || selectionCount.value === 0) return;
  const err = store.setSelectionNumberFormat(code.value, {
    convertToText: category.value === 'text' && convertToText.value,
    convertToNumber:
      category.value !== 'text' && category.value !== 'general' && convertToNumber.value,
    label: category.value === 'text' ? '设置文本格式' : '设置数字格式',
  });
  if (err) message.warning(err);
  emit('applied');
  close();
}
</script>

<template>
  <n-modal
    :show="props.show"
    preset="card"
    title="设置单元格格式"
    :style="{ width: '520px' }"
    :mask-closable="false"
    @update:show="emit('update:show', $event)"
    @mask-click="close"
  >
    <div class="dialog-body">
      <div class="format-dialog__row">
        <span class="format-dialog__label">格式</span>
        <n-select v-model:value="category" :options="categories" style="width: 180px" />
        <span class="format-dialog__selected">已选 {{ selectionCount }} 个单元格</span>
      </div>

      <div v-if="category === 'number' || category === 'currency' || category === 'percent' || category === 'scientific'" class="format-dialog__row">
        <span class="format-dialog__label">小数位</span>
        <n-input-number v-model:value="decimals" :min="0" :max="10" style="width: 120px" />
        <n-checkbox v-if="category === 'number' || category === 'currency'" v-model:checked="thousands">
          千位分隔符
        </n-checkbox>
      </div>

      <div v-if="category === 'currency'" class="format-dialog__row">
        <span class="format-dialog__label">货币</span>
        <n-select v-model:value="symbol" :options="symbols" style="width: 180px" />
      </div>

      <div v-if="category === 'date'" class="format-dialog__row">
        <span class="format-dialog__label">日期</span>
        <n-select v-model:value="dateCode" :options="dateOptions" style="width: 250px" />
      </div>

      <div v-if="category === 'custom'" class="format-dialog__row">
        <span class="format-dialog__label">代码</span>
        <n-input
          v-model:value="custom"
          placeholder="例如 #,##0.00"
          :status="codeValid ? undefined : 'error'"
          @keydown.enter.prevent="apply"
        />
      </div>

      <div class="format-dialog__preview">
        <span class="format-dialog__preview-label">预览</span>
        <span class="format-dialog__preview-value">{{ preview }}</span>
        <code class="format-dialog__code">{{ code || '（空）' }}</code>
      </div>

      <n-checkbox v-if="category === 'text'" v-model:checked="convertToText">
        把选中单元格的现有值转为文本（推荐）
      </n-checkbox>
      <n-checkbox
        v-else-if="category !== 'general'"
        v-model:checked="convertToNumber"
      >
        把选中单元格中看起来像数字/日期的文本转为数值
      </n-checkbox>

      <div class="dialog-note">{{ helpText }}</div>
    </div>

    <template #footer>
      <n-space justify="end">
        <n-button @click="close">取消</n-button>
        <n-button type="primary" :disabled="!codeValid || selectionCount === 0" @click="apply">
          确定
        </n-button>
      </n-space>
    </template>
  </n-modal>
</template>