<script setup lang="ts">
import { ref, watch } from 'vue';
import { NButton, NInputNumber, NModal } from 'naive-ui';
import { useAppStore } from '../../stores/app';

const props = defineProps<{ show: boolean }>();
const emit = defineEmits<{ (event: 'update:show', value: boolean): void }>();
const store = useAppStore();
const step = ref(1);
const error = ref('');

watch(
  () => props.show,
  (show) => {
    if (show) {
      step.value = 1;
      error.value = '';
    }
  },
);

function close(): void {
  emit('update:show', false);
}

function confirm(): void {
  const result = store.fillSeries(Number(step.value));
  if (result) {
    error.value = result;
    return;
  }
  close();
}
</script>

<template>
  <n-modal :show="show" preset="card" title="序列" style="width: 380px" :bordered="false" @update:show="emit('update:show', $event)">
    <div class="dialog-body">
      <div class="dialog-row">
        <span class="dialog-label">步长</span>
        <n-input-number v-model:value="step" size="small" :step="1" />
      </div>
      <div class="dialog-hint">
        按当前选区方向生成等差序列；选中的前两个单元格决定起点和步长，步长非 0 时以步长为准。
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
.dialog-row { display: flex; align-items: center; gap: 10px; }
.dialog-label { color: #4b5563; font-size: 12px; }
.dialog-hint { color: #6b7280; font-size: 12px; line-height: 1.5; }
.dialog-error { color: #dc2626; font-size: 12px; }
.dialog-actions { display: flex; justify-content: flex-end; gap: 8px; }
</style>