<script setup lang="ts">
import { computed } from 'vue';
import { NButton, NCheckbox } from 'naive-ui';
import { useAppStore } from '../stores/app';
import { FILTER_OP_LABELS, columnLabel } from '../lib/model/view';

const store = useAppStore();
const sheet = computed(() => store.activeSheet);

const chips = computed(() => {
  void store.renderVersion;
  const current = sheet.value;
  if (!current) return [] as Array<{
    key: string;
    text: string;
    kind: 'sort' | 'filter';
    index: number;
  }>;
  const out: Array<{ key: string; text: string; kind: 'sort' | 'filter'; index: number }> = [];
  const view = current.view;
  if (view.sort) {
    out.push({
      key: 'sort',
      kind: 'sort',
      index: -1,
      text: `排序：${columnLabel(current, view.sort.col, view.headerRows)} ${view.sort.dir === 'asc' ? '升序 ↑' : '降序 ↓'}`,
    });
  }
  view.filters.forEach((f, index) => {
    const label = columnLabel(current, f.col, view.headerRows);
    const value = f.op === 'empty' || f.op === 'notEmpty' ? '' : `「${f.value}」`;
    out.push({
      key: `filter-${index}`,
      kind: 'filter',
      index,
      text: `${label} ${FILTER_OP_LABELS[f.op]}${value}`,
    });
  });
  return out;
});

function removeChip(chip: { kind: 'sort' | 'filter'; index: number }): void {
  if (chip.kind === 'sort') store.clearSort();
  else store.removeFilter(chip.index);
}
</script>

<template>
  <div v-if="sheet && store.viewActive" class="filter-bar">
    <span class="filter-bar__label">当前视图</span>
    <span v-for="chip in chips" :key="chip.key" class="filter-chip" :title="chip.text">
      <span
        class="filter-chip__text"
        :class="{ 'filter-chip__text--editable': chip.kind === 'filter' }"
        :title="chip.kind === 'filter' ? '点击编辑该筛选条件' : chip.text"
        @click="chip.kind === 'filter' && store.openDialog('filter', { index: chip.index })"
      >{{ chip.text }}</span>
      <button
        type="button"
        class="filter-chip__close"
        title="移除该条件"
        @click="removeChip(chip)"
      >×</button>
    </span>
    <n-checkbox
      :checked="sheet.view.headerRows > 0"
      style="margin-left: 6px"
      @update:checked="store.toggleHeaderRows"
    >
      首行是标题行
    </n-checkbox>
    <n-button
      class="filter-bar__clear"
      size="tiny"
      quaternary
      @click="store.clearView()"
    >
      清除全部
    </n-button>
  </div>
</template>