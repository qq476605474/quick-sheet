<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref } from 'vue';
import { NButton, useDialog, useMessage } from 'naive-ui';
import { useAppStore } from '../stores/app';

const store = useAppStore();
const dialog = useDialog();
const message = useMessage();

interface TabMenuState {
  show: boolean;
  x: number;
  y: number;
  sheetId: string;
}

const menu = ref<TabMenuState>({ show: false, x: 0, y: 0, sheetId: '' });
const menuRef = ref<HTMLDivElement | null>(null);

const sheets = computed(() =>
  (store.workbook?.sheets ?? []).filter((sheet) => (sheet.state ?? 'visible') === 'visible'),
);
const hiddenCount = computed(
  () => (store.workbook?.sheets ?? []).filter((sheet) => (sheet.state ?? 'visible') === 'hidden').length,
);
const canSheet = computed(() => store.canSheetOps);
const targetSheet = computed(() =>
  (store.workbook?.sheets ?? []).find((sheet) => sheet.id === menu.value.sheetId) ?? null,
);

function warn(err: string | null): void {
  if (err) message.warning(err);
}

function addSheet(): void {
  warn(store.addSheet());
}

function openRename(sheetId: string): void {
  if (!canSheet.value) {
    message.warning('请先清除排序/筛选');
    return;
  }
  store.openDialog('rename-sheet', { sheetId });
}

function confirmDelete(sheetId: string): void {
  const sheet = store.workbook?.sheets.find((s) => s.id === sheetId);
  if (!sheet) return;
  if (!canSheet.value) {
    message.warning('请先清除排序/筛选');
    return;
  }
  if (sheet.protection) {
    message.warning('工作表已保护，请先撤销保护');
    return;
  }
  if ((store.workbook?.sheets.length ?? 0) <= 1) {
    message.warning('至少保留一个工作表');
    return;
  }
  dialog.warning({
    title: '删除工作表',
    content: `确定删除工作表「${sheet.name}」？其中的内容会一并移除。`,
    positiveText: '删除',
    negativeText: '取消',
    onPositiveClick() {
      warn(store.deleteSheet(sheetId));
    },
  });
}

function openMenu(event: MouseEvent, sheetId: string): void {
  event.preventDefault();
  event.stopPropagation();
  store.setActiveSheet(sheetId);
  const width = 210;
  const height = 270;
  menu.value = {
    show: true,
    x: Math.max(4, Math.min(event.clientX, window.innerWidth - width - 4)),
    y: Math.max(4, Math.min(event.clientY, window.innerHeight - height - 4)),
    sheetId,
  };
}

function closeMenu(): void {
  if (menu.value.show) menu.value = { ...menu.value, show: false };
}

function menuAction(action: string): void {
  const sheet = targetSheet.value;
  const id = menu.value.sheetId;
  closeMenu();
  if (!sheet) return;
  switch (action) {
    case 'insert':
      store.setActiveSheet(id);
      addSheet();
      break;
    case 'delete':
      confirmDelete(id);
      break;
    case 'rename':
      openRename(id);
      break;
    case 'move':
      store.openDialog('move-copy-sheet', { sheetId: id });
      break;
    case 'protect':
      store.openDialog('protect-sheet', { sheetId: id });
      break;
    case 'hide':
      warn(store.hideSheet(id));
      break;
    case 'unhide':
      store.openDialog('unhide-sheet');
      break;
    default:
      break;
  }
}

function onDocumentMouseDown(event: MouseEvent): void {
  const target = event.target as Node | null;
  if (target && menuRef.value?.contains(target)) return;
  closeMenu();
}

function onDocumentKeyDown(event: KeyboardEvent): void {
  if (event.key === 'Escape') closeMenu();
}

onMounted(() => {
  document.addEventListener('mousedown', onDocumentMouseDown, true);
  document.addEventListener('keydown', onDocumentKeyDown, true);
});

onBeforeUnmount(() => {
  document.removeEventListener('mousedown', onDocumentMouseDown, true);
  document.removeEventListener('keydown', onDocumentKeyDown, true);
});
</script>

<template>
  <div v-if="store.workbook && !store.isDelimited" class="sheet-tabs">
    <button
      v-for="sheet in sheets"
      :key="sheet.id"
      type="button"
      class="sheet-tab"
      :class="{ 'sheet-tab--active': sheet.id === store.activeSheetId }"
      :title="`${sheet.name}（双击重命名，右键更多操作）`"
      @click="store.setActiveSheet(sheet.id)"
      @dblclick="openRename(sheet.id)"
      @contextmenu="openMenu($event, sheet.id)"
    >
      <span v-if="sheet.protection" class="sheet-tab__lock" title="工作表已保护">🔒</span>
      <span class="sheet-tab__name">{{ sheet.name }}</span>
    </button>

    <n-button
      class="sheet-tabs__btn"
      size="tiny"
      quaternary
      :disabled="!canSheet"
      title="新建工作表"
      @click="addSheet"
    >
      ＋
    </n-button>

    <button
      v-if="hiddenCount > 0"
      type="button"
      class="sheet-tabs__unhide"
      :disabled="!canSheet"
      :title="`有 ${hiddenCount} 个隐藏的工作表，点击恢复`"
      @click="store.openDialog('unhide-sheet')"
    >
      取消隐藏（{{ hiddenCount }}）
    </button>

    <div
      v-if="menu.show"
      ref="menuRef"
      class="sheet-menu"
      :style="{ left: `${menu.x}px`, top: `${menu.y}px` }"
      @contextmenu.prevent
    >
      <button type="button" class="sheet-menu__item" :disabled="!canSheet" @click="menuAction('insert')">
        插入工作表
      </button>
      <button
        type="button"
        class="sheet-menu__item"
        :disabled="!canSheet || (store.workbook?.sheets.length ?? 0) <= 1"
        @click="menuAction('delete')"
      >
        删除工作表
      </button>
      <button type="button" class="sheet-menu__item" :disabled="!canSheet" @click="menuAction('rename')">
        重命名
      </button>
      <div class="sheet-menu__divider" />
      <button type="button" class="sheet-menu__item" :disabled="!canSheet" @click="menuAction('move')">
        移动或复制…
      </button>
      <button type="button" class="sheet-menu__item" @click="menuAction('protect')">
        {{ targetSheet?.protection ? '撤销工作表保护…' : '保护工作表…' }}
      </button>
      <div class="sheet-menu__divider" />
      <button type="button" class="sheet-menu__item" :disabled="!canSheet" @click="menuAction('hide')">
        隐藏
      </button>
      <button type="button" class="sheet-menu__item" :disabled="hiddenCount === 0" @click="menuAction('unhide')">
        取消隐藏…
      </button>
    </div>
  </div>
</template>

<style scoped>
.sheet-tabs {
  flex: none;
  display: flex;
  align-items: center;
  gap: 2px;
  height: 32px;
  padding: 0 8px;
  border-top: 1px solid #dfe3e7;
  background: #f4f5f6;
  overflow-x: auto;
  overflow-y: hidden;
  user-select: none;
  scrollbar-width: thin;
}
.sheet-tab {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  flex: none;
  height: 24px;
  padding: 0 10px;
  border: 1px solid transparent;
  border-radius: 3px;
  background: transparent;
  color: #3f464d;
  font-size: 12px;
  cursor: pointer;
}
.sheet-tab:hover {
  background: #e8ebed;
}
.sheet-tab--active {
  border-color: #b9d8c8;
  background: #fff;
  color: #217346;
  font-weight: 600;
}
.sheet-tab__lock {
  font-size: 10px;
  line-height: 1;
}
.sheet-tabs__btn {
  flex: none;
}
.sheet-tabs__unhide {
  flex: none;
  height: 22px;
  margin-left: 4px;
  padding: 0 8px;
  border: 1px solid #a9cfbb;
  border-radius: 3px;
  background: #eef7f2;
  color: #217346;
  font-size: 11px;
  white-space: nowrap;
  cursor: pointer;
}
.sheet-tabs__unhide:hover:not(:disabled) {
  background: #dcefe5;
}
.sheet-tabs__unhide:disabled {
  opacity: 0.5;
  cursor: default;
}
.sheet-menu {
  position: fixed;
  z-index: 2000;
  width: 200px;
  padding: 4px;
  border: 1px solid #d0d5dd;
  border-radius: 6px;
  background: #fff;
  box-shadow: 0 8px 24px rgba(15, 23, 42, 0.18);
}
.sheet-menu__item {
  width: 100%;
  height: 26px;
  padding: 0 8px;
  border: 0;
  border-radius: 4px;
  background: transparent;
  color: #1f2937;
  font-size: 12px;
  text-align: left;
  cursor: pointer;
}
.sheet-menu__item:hover:not(:disabled) {
  background: #e9f3ee;
}
.sheet-menu__item:disabled {
  color: #a4abb2;
  cursor: default;
}
.sheet-menu__divider {
  height: 1px;
  margin: 4px 6px;
  background: #e5e7ea;
}
</style>