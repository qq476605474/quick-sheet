<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import { NButton, NInput, NModal } from 'naive-ui';
import { useAppStore } from '../../stores/app';

const props = defineProps<{ show: boolean; sheetId?: string }>();
const emit = defineEmits<{ (event: 'update:show', value: boolean): void }>();
const store = useAppStore();
const password = ref('');
const error = ref('');
const busy = ref(false);

const sheet = computed(() =>
  (store.workbook?.sheets ?? []).find((item) => item.id === props.sheetId) ?? null,
);
const protectedNow = computed(() => {
  const id = props.sheetId;
  if (!id) return false;
  return (store.workbook?.sheets ?? []).some((item) => item.id === id && !!item.protection);
});
const title = computed(() => (protectedNow.value ? '撤销工作表保护' : '保护工作表'));

watch(
  () => [props.show, props.sheetId] as const,
  ([show]) => {
    if (show) {
      password.value = '';
      error.value = '';
    }
  },
);

function close(): void {
  if (busy.value) return;
  emit('update:show', false);
}

async function confirm(): Promise<void> {
  if (!sheet.value || busy.value) return;
  busy.value = true;
  try {
    const result = protectedNow.value
      ? await store.unprotectSheet(sheet.value.id, password.value)
      : await store.protectSheet(sheet.value.id, password.value, {});
    if (result) {
      error.value = result;
      return;
    }
    emit('update:show', false);
  } finally {
    busy.value = false;
  }
}
</script>

<template>
  <n-modal :show="show" preset="card" :title="title" style="width: 420px" :bordered="false" @update:show="emit('update:show', $event)">
    <div class="dialog-body">
      <div class="dialog-hint">
        {{
          protectedNow
            ? '输入保护密码以撤销保护。没有设置密码时直接点“确定”。'
            : '保护后，本工具内无法编辑该工作表；保护状态会写入 xlsx。密码可留空。'
        }}
      </div>
      <n-input
        v-model:value="password"
        type="password"
        show-password-on="click"
        :placeholder="protectedNow ? '保护密码' : '设置密码（可留空）'"
        @keydown.enter.prevent="confirm"
      />
      <div v-if="error" class="dialog-error">{{ error }}</div>
    </div>
    <template #footer>
      <div class="dialog-actions">
        <n-button size="small" :disabled="busy" @click="close">取消</n-button>
        <n-button size="small" type="primary" :loading="busy" @click="confirm">
          {{ protectedNow ? '撤销保护' : '保护工作表' }}
        </n-button>
      </div>
    </template>
  </n-modal>
</template>

<style scoped>
.dialog-body { display: flex; flex-direction: column; gap: 12px; }
.dialog-hint { color: #6b7280; font-size: 12px; line-height: 1.5; }
.dialog-error { color: #dc2626; font-size: 12px; }
.dialog-actions { display: flex; justify-content: flex-end; gap: 8px; }
</style>