<script setup lang="ts">
import { computed } from 'vue';
import { useAppStore } from '../stores/app';
import { modKey } from '../lib/platform';
import { cellName } from '../lib/utils';

const store = useAppStore();

const details = computed(() => {
  void store.cellVersion;
  void store.renderVersion;
  return store.selectionDetails();
});

const sheet = computed(() => store.activeSheet);

const range = computed(() => {
  const sel = store.selection;
  if (!sel) return '';
  if (sel.x1 === sel.x2 && sel.y1 === sel.y2) return cellName(sel.y1, sel.x1);
  return `${cellName(sel.y1, sel.x1)}:${cellName(sel.y2, sel.x2)}`;
});

const cellAddress = computed(() => {
  const d = details.value;
  if (!d) return '—';
  if (store.viewActive && d.modelAddress && d.modelAddress !== d.viewAddress) {
    return `${d.viewAddress} · 原 ${d.modelAddress}`;
  }
  return d.viewAddress;
});

const cellTextOut = computed(() => {
  const d = details.value;
  if (!d) return '';
  if (d.formula) return `=${d.formula}`;
  return d.display;
});

const dimensions = computed(() => {
  void store.renderVersion;
  const current = sheet.value;
  if (!current) return '';
  return `${Math.max(0, current.maxRow + 1)} 行 × ${Math.max(0, current.maxCol + 1)} 列`;
});

const fileMeta = computed(() => {
  const wb = store.workbook;
  if (!wb) return '';
  const parts: string[] = [wb.format.toUpperCase()];
  if (wb.encoding) {
    const label =
      wb.encoding === 'utf-8-bom'
        ? 'UTF-8 BOM'
        : wb.encoding === 'gb18030'
          ? 'GB18030'
          : wb.encoding === 'utf-16le'
            ? 'UTF-16 LE'
            : wb.encoding === 'utf-16be'
              ? 'UTF-16 BE'
              : wb.encoding.toUpperCase();
    parts.push(label);
  }
  if (wb.fileSize != null && wb.fileSize > 0) {
    const size = wb.fileSize >= 1048576
      ? `${(wb.fileSize / 1048576).toFixed(1)} MB`
      : `${Math.max(1, Math.round(wb.fileSize / 1024))} KB`;
    parts.push(size);
  }
  return parts.join(' · ');
});

const dirtyLabel = computed(() => {
  if (!store.workbook) return '';
  return store.dirty ? '未保存' : '已保存';
});

/** 仅在悬停时展示具体改动数量，避免每次编辑都在状态栏闪动 */
const dirtyDetail = computed(() => {
  if (!store.workbook || !store.dirty) return '';
  const parts: string[] = [];
  if (store.dirtyCellCount > 0) parts.push(`${store.dirtyCellCount} 个单元格`);
  if (store.dirtyDimensionCount > 0) parts.push(`${store.dirtyDimensionCount} 处行高列宽`);
  if (store.structuralSheetCount > 0) parts.push(`${store.structuralSheetCount} 个工作表结构修改`);
  return parts.join('，') || '有未保存的修改';
});

const zoomPercent = computed(() => Math.round(store.zoom * 100));

function onZoomSlider(event: Event): void {
  const value = Number((event.target as HTMLInputElement).value);
  if (Number.isFinite(value)) store.setZoom(value / 100);
}
</script>

<template>
  <div class="status-bar">
    <span class="status-bar__address">{{ cellAddress }}</span>
    <span class="status-bar__value" :title="cellTextOut">{{ cellTextOut }}</span>
    <span v-if="range && range !== cellAddress" class="status-bar__meta">{{ range }}</span>
    <span class="status-bar__meta">{{ dimensions }}</span>
    <span v-if="store.showFormulas" class="status-bar__meta" style="color: #1d4ed8">公式模式</span>
    <span v-if="store.viewActive" class="status-bar__view">仅查看排序/筛选，保存不改原顺序</span>
    <span v-if="store.styleTruncated" class="status-bar__meta" style="color: #b45309">样式已降级</span>
    <span v-if="sheet && sheet.view.viewRows && sheet.view.viewRows.length === 0" class="status-bar__meta" style="color: #b45309">
      筛选结果为空
    </span>
    <span class="status-bar__meta">{{ fileMeta }}</span>
    <span class="status-bar__spacer" style="flex: 1" />
    <div class="status-zoom" :title="`缩放（按住 ${modKey} 滚动滚轮，或 ${modKey}+ / ${modKey}- / ${modKey}0）`">
      <button type="button" class="status-zoom__btn" title="缩小" @click="store.zoomOut()">−</button>
      <input
        class="status-zoom__slider"
        type="range"
        min="50"
        max="200"
        step="5"
        :value="zoomPercent"
        aria-label="缩放比例"
        @input="onZoomSlider"
      />
      <button type="button" class="status-zoom__btn" title="放大" @click="store.zoomIn()">+</button>
      <button type="button" class="status-zoom__value" title="恢复 100%" @click="store.resetZoom()">
        {{ zoomPercent }}%
      </button>
    </div>
    <span :class="store.dirty ? 'status-bar__dirty' : 'status-bar__saved'" :title="dirtyDetail">{{ dirtyLabel }}</span>
  </div>
</template>