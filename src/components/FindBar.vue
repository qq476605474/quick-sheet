<script setup lang="ts">
import { nextTick, ref, watch } from 'vue';
import { NButton, NInput } from 'naive-ui';
import { useAppStore } from '../stores/app';
import { cellName } from '../lib/utils';

const props = defineProps<{ focusSeq: number }>();
const emit = defineEmits<{ close: [] }>();

const store = useAppStore();
const query = ref('');
const status = ref('');
const inputRef = ref<InstanceType<typeof NInput> | null>(null);

async function focusInput(): Promise<void> {
  await nextTick();
  inputRef.value?.focus();
}

watch(
  () => props.focusSeq,
  () => {
    void focusInput();
  },
  { immediate: true },
);

function search(backwards = false): void {
  const q = query.value.trim();
  if (!q) {
    status.value = '请输入关键字';
    return;
  }
  const found = store.find(q, backwards);
  if (!found) {
    status.value = '未找到匹配项';
    return;
  }
  status.value = cellName(found.row, found.col);
}

function onEnter(event: KeyboardEvent): void {
  search(event.shiftKey);
}

function close(): void {
  store.clearFindHit();
  emit('close');
}
</script>

<template>
  <div class="find-bar">
    <n-input
      ref="inputRef"
      v-model:value="query"
      size="small"
      placeholder="在当前工作表中查找，回车下一个，Shift+回车上一个"
      style="max-width: 440px"
      clearable
      @keydown.enter="onEnter"
      @keydown.esc="close"
    />
    <n-button size="small" secondary @click="search(true)">上一个</n-button>
    <n-button size="small" secondary @click="search(false)">下一个</n-button>
    <span class="find-bar__status">{{ status }}</span>
    <n-button size="small" quaternary style="margin-left: auto" @click="close">关闭</n-button>
  </div>
</template>