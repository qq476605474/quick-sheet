<script setup lang="ts">
import { ref, watch } from 'vue';
import { NButton, NInputNumber, NModal } from 'naive-ui';

const props = defineProps<{ show: boolean; title: string; label: string; initial?: number }>();
const emit = defineEmits<{
  (event: 'update:show', value: boolean): void;
  (event: 'confirm', count: number): void;
}>();

const count = ref(1);

watch(
  () => props.show,
  (show) => {
    if (show) count.value = Math.max(1, Math.min(1000, Math.round(props.initial ?? 1)));
  },
);

function close(): void {
  emit('update:show', false);
}

function confirm(): void {
  emit('confirm', Math.max(1, Math.min(1000, Math.round(count.value || 1))));
  close();
}
</script>

<template>
  <n-modal
    :show="show"
    preset="card"
    :title="title"
    style="width: 340px"
    :bordered="false"
    @update:show="emit('update:show', $event)"
  >
    <div class="count-dialog">
      <span class="count-dialog__label">{{ label }}</span>
      <n-input-number
        v-model:value="count"
        :min="1"
        :max="1000"
        size="small"
        style="width: 120px"
        @keydown.enter="confirm"
      />
    </div>
    <template #footer>
      <div class="count-dialog__actions">
        <n-button size="small" @click="close">取消</n-button>
        <n-button size="small" type="primary" @click="confirm">确定</n-button>
      </div>
    </template>
  </n-modal>
</template>

<style scoped>
.count-dialog {
  display: flex;
  align-items: center;
  gap: 10px;
}
.count-dialog__label {
  color: #4b5563;
  font-size: 12.5px;
}
.count-dialog__actions {
  display: flex;
  justify-content: flex-end;
  gap: 8px;
}
</style>