<script setup lang="ts">
import { computed, nextTick, ref, watch } from 'vue';
import { NButton, NCard, NInput, NModal, NSpace } from 'naive-ui';
import { useAppStore } from '../stores/app';

const props = defineProps<{
  show: boolean;
  sheetId?: string;
}>();
const emit = defineEmits<{
  'update:show': [value: boolean];
  renamed: [];
}>();

const store = useAppStore();
const name = ref('');
const error = ref('');
const inputRef = ref<InstanceType<typeof NInput> | null>(null);

const target = computed(() => {
  const wb = store.workbook;
  if (!wb || !props.sheetId) return null;
  return wb.sheets.find((s) => s.id === props.sheetId) ?? null;
});

watch(
  () => [props.show, props.sheetId] as const,
  async ([show]) => {
    if (!show || !target.value) return;
    name.value = target.value.name;
    error.value = '';
    await nextTick();
    inputRef.value?.focus();
  },
  { immediate: true },
);

function close(): void {
  emit('update:show', false);
}

function submit(): void {
  if (!target.value) return;
  const err = store.renameSheet(target.value.id, name.value);
  if (err) {
    error.value = err;
    return;
  }
  emit('renamed');
  close();
}
</script>

<template>
  <n-modal
    :show="props.show"
    preset="card"
    title="重命名工作表"
    :style="{ width: '420px' }"
    :mask-closable="false"
    @update:show="emit('update:show', $event)"
    @mask-click="close"
  >
    <div class="dialog-body">
      <n-input
        ref="inputRef"
        v-model:value="name"
        maxlength="31"
        show-count
        placeholder="工作表名称"
        @keyup.enter="submit"
      />
      <div v-if="error" style="color: #dc2626; font-size: 12px">{{ error }}</div>
      <div class="dialog-note">最多 31 个字符，不能包含 [ ] : * ? / \，且不能与现有工作表重名。</div>
    </div>
    <template #footer>
      <n-space justify="end">
        <n-button @click="close">取消</n-button>
        <n-button type="primary" :disabled="!name.trim()" @click="submit">确定</n-button>
      </n-space>
    </template>
  </n-modal>
</template>