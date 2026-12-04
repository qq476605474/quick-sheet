<script setup lang="ts">
import { onBeforeUnmount, onMounted, ref } from 'vue';
import { useAppStore } from '../stores/app';
import { modKey } from '../lib/platform';

const store = useAppStore();

function activate(id: string): void {
  store.switchDocument(id);
}

function close(event: MouseEvent, id: string): void {
  event.stopPropagation();
  emitClose(id);
}

const emit = defineEmits<{
  (event: 'close', id: string): void;
  (event: 'new'): void;
  (event: 'rename', id: string): void;
  (event: 'close-all'): void;
}>();

function emitClose(id: string): void {
  emit('close', id);
}

interface TabMenuState {
  show: boolean;
  x: number;
  y: number;
  id: string;
}

const menu = ref<TabMenuState>({ show: false, x: 0, y: 0, id: '' });
const menuRef = ref<HTMLDivElement | null>(null);

function onContext(event: MouseEvent, id: string): void {
  event.preventDefault();
  store.switchDocument(id);
  const width = 176;
  const height = 112;
  menu.value = {
    show: true,
    x: Math.max(4, Math.min(event.clientX, window.innerWidth - width - 4)),
    y: Math.max(4, Math.min(event.clientY, window.innerHeight - height - 4)),
    id,
  };
}

function closeMenu(): void {
  if (menu.value.show) menu.value = { ...menu.value, show: false };
}

function menuAction(action: 'close' | 'rename' | 'close-all'): void {
  const id = menu.value.id;
  closeMenu();
  if (action === 'close') emitClose(id);
  else if (action === 'rename') emit('rename', id);
  else emit('close-all');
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
  <div class="doc-tabs">
    <div class="doc-tabs__strip">
      <button
        v-for="tab in store.docTabs"
        :key="tab.id"
        type="button"
        class="doc-tab"
        :class="{ 'doc-tab--active': tab.id === store.activeDocId }"
        :title="tab.filePath || tab.fileName"
        @click="activate(tab.id)"
        @auxclick.middle.prevent="emitClose(tab.id)"
        @contextmenu="onContext($event, tab.id)"
      >
        <span class="doc-tab__dot" :class="{ 'doc-tab__dot--on': tab.dirty }" />
        <span class="doc-tab__name">{{ tab.fileName }}</span>
        <span
          class="doc-tab__close"
          role="button"
          title="关闭"
          @mousedown.stop
          @click="close($event, tab.id)"
        >
          ×
        </span>
      </button>
      <button class="doc-tab__new" type="button" :title="`新建工作簿 (${modKey}+N)`" @click="emit('new')">
        +
      </button>
    </div>
    <div
      v-if="menu.show"
      ref="menuRef"
      class="doc-menu"
      :style="{ left: `${menu.x}px`, top: `${menu.y}px` }"
      @contextmenu.prevent
    >
      <button type="button" class="doc-menu__item" @click="menuAction('close')">关闭</button>
      <button type="button" class="doc-menu__item" @click="menuAction('rename')">重命名…</button>
      <div class="doc-menu__divider" />
      <button type="button" class="doc-menu__item" @click="menuAction('close-all')">关闭全部</button>
    </div>
  </div>
</template>

<style scoped>
.doc-tabs {
  flex: none;
  background: #f0f1f2;
  border-bottom: 1px solid #d5d8dc;
  user-select: none;
}
.doc-tabs__strip {
  display: flex;
  align-items: flex-end;
  gap: 1px;
  overflow-x: auto;
  padding: 4px 6px 0;
  scrollbar-width: thin;
}
.doc-tab {
  display: flex;
  align-items: center;
  gap: 6px;
  max-width: 240px;
  min-width: 96px;
  height: 28px;
  padding: 0 8px 0 10px;
  border: 1px solid transparent;
  border-bottom: 0;
  border-radius: 6px 6px 0 0;
  background: #e5e7e9;
  color: #3d4348;
  font-size: 12px;
  cursor: pointer;
}
.doc-tab:hover {
  background: #e9ebed;
}
.doc-tab--active {
  background: #fff;
  border-color: #d5d8dc;
  color: #1f2328;
}
.doc-tab__dot {
  width: 6px;
  height: 6px;
  border-radius: 50%;
  background: transparent;
  flex: none;
}
.doc-tab__dot--on {
  background: #d97706;
}
.doc-tab__name {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.doc-tab__close {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 16px;
  height: 16px;
  margin-left: auto;
  border-radius: 3px;
  color: #6b7280;
  font-size: 14px;
  line-height: 1;
}
.doc-tab__close:hover {
  background: #d9dcdf;
  color: #111827;
}
.doc-tab__new {
  flex: none;
  width: 28px;
  height: 26px;
  margin-left: 2px;
  border: 0;
  border-radius: 5px 5px 0 0;
  background: transparent;
  color: #4b5563;
  font-size: 18px;
  line-height: 1;
  cursor: pointer;
}
.doc-tab__new:hover {
  background: #e0e3e6;
}
.doc-menu {
  position: fixed;
  z-index: 2000;
  width: 168px;
  padding: 4px;
  border: 1px solid #d0d5dd;
  border-radius: 6px;
  background: #fff;
  box-shadow: 0 8px 24px rgba(15, 23, 42, 0.18);
}
.doc-menu__item {
  display: block;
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
.doc-menu__item:hover {
  background: #e9f3ee;
}
.doc-menu__divider {
  height: 1px;
  margin: 4px 6px;
  background: #e5e7ea;
}
</style>