<script setup lang="ts">
import { ref, watch } from 'vue';
import { NButton, NInputNumber, NModal, NRadio, NRadioGroup } from 'naive-ui';
import { useAppStore } from '../../stores/app';

const props = defineProps<{ show: boolean }>();
const emit = defineEmits<{ (event: 'update:show', value: boolean): void }>();
const store = useAppStore();
const shift = ref<'right' | 'down'>('right');
const count = ref(1);
const error = ref('');

watch(
  () => props.show,
  (show) => {
    if (show) {
      shift.value = 'right';
      count.value = 1;
      error.value = '';
    }
  },
);

function close(): void {
  emit('update:show', false);
}

function confirm(): void {
  const result = store.insertCellsAt(shift.value, count.value);
  if (result) {
    error.value = result;
    return;
  }
  close();
}
</script>

<template>
  <n-modal :show="show" preset="card" title="插入单元格" style="width: 380px" :bordered="false" @update:show="emit('update:show', $event)">
    <div class="dialog-body">
      <div class="dialog-label">插入后现有单元格：</div>
      <n-radio-group v-model:value="shift">
        <n-radio value="right">活动单元格右移</n-radio>
        <n-radio value="down">活动单元格下移</n-radio>
      </n-radio-group>
      <div class="dialog-label">数量：</div>
      <n-input-number v-model:value="count" :min="1" :max="1000" size="small" style="width: 120px" />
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
.dialog-body { display: flex; flex-direction: column; gap: 10px; }
.dialog-label { color: #4b5563; font-size: 12px; }
.dialog-error { color: #dc2626; font-size: 12px; }
.dialog-actions { display: flex; justify-content: flex-end; gap: 8px; }
</style>