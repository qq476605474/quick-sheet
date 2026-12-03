<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import { NButton, NInputNumber, NModal, NSpace } from 'naive-ui';
import { useAppStore } from '../stores/app';

const props = defineProps<{
  show: boolean;
  mode: 'row' | 'col';
  initial: number;
}>();
const emit = defineEmits<{
  'update:show': [value: boolean];
  apply: [value: number];
}>();

const store = useAppStore();
const value = ref(24);

const isRow = computed(() => props.mode === 'row');
const title = computed(() => (isRow.value ? '行高' : '列宽'));
const unit = computed(() => (isRow.value ? '像素' : '像素'));
const min = computed(() => (isRow.value ? 12 : 24));
const max = 1000;
const count = computed(() => {
  const sel = store.selection;
  if (!sel) return 0;
  return isRow.value ? Math.abs(sel.y2 - sel.y1) + 1 : Math.abs(sel.x2 - sel.x1) + 1;
});

watch(
  () => [props.show, props.mode, props.initial] as const,
  ([show, , initial]) => {
    if (show) value.value = Math.round(initial);
  },
  { immediate: true },
);

function close(): void {
  emit('update:show', false);
}

function submit(): void {
  const next = value.value;
  if (next == null || !Number.isFinite(next)) return;
  emit('apply', Math.min(max, Math.max(min.value, Math.round(next))));
  close();
}
</script>

<template>
  <n-modal
    :show="props.show"
    preset="card"
    :title="`设置${title}`"
    :style="{ width: '380px' }"
    :mask-closable="false"
    @update:show="emit('update:show', $event)"
    @mask-click="close"
  >
    <div class="dialog-body">
      <div class="size-dialog__field">
        <span class="size-dialog__label">{{ title }}</span>
        <n-input-number
          v-model:value="value"
          :min="min"
          :max="max"
          :step="isRow ? 2 : 5"
          style="width: 150px"
          @keydown.enter.prevent="submit"
        />
        <span class="size-dialog__unit">{{ unit }}</span>
      </div>
      <div class="dialog-note">
        <template v-if="count > 0">
          将应用到当前选中的 {{ count }} {{ isRow ? '行' : '列' }}；也可以直接拖动行号或列标之间的边界调整。
        </template>
        <template v-else>请先选择要调整的行或列。</template>
      </div>
    </div>
    <template #footer>
      <n-space justify="end">
        <n-button @click="close">取消</n-button>
        <n-button type="primary" :disabled="count === 0" @click="submit">确定</n-button>
      </n-space>
    </template>
  </n-modal>
</template>