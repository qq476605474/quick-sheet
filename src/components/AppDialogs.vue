<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import { useMessage } from 'naive-ui';
import { useAppStore } from '../stores/app';
import FormatDialog from './FormatDialog.vue';
import SortDialog from './SortDialog.vue';
import FilterDialog from './FilterDialog.vue';
import SizeDialog from './SizeDialog.vue';
import SheetRenameDialog from './SheetRenameDialog.vue';
import RenameFileDialog from './dialogs/RenameFileDialog.vue';
import InsertCellsDialog from './dialogs/InsertCellsDialog.vue';
import DeleteCellsDialog from './dialogs/DeleteCellsDialog.vue';
import CountDialog from './dialogs/CountDialog.vue';
import PasteSpecialDialog from './dialogs/PasteSpecialDialog.vue';
import SeriesDialog from './dialogs/SeriesDialog.vue';
import ProtectSheetDialog from './dialogs/ProtectSheetDialog.vue';
import MoveCopySheetDialog from './dialogs/MoveCopySheetDialog.vue';
import UnhideSheetDialog from './dialogs/UnhideSheetDialog.vue';

const store = useAppStore();
const message = useMessage();

const formatShow = ref(false);
const sortShow = ref(false);
const filterShow = ref(false);
const filterEditIndex = ref<number | null>(null);
const sizeShow = ref(false);
const renameSheetShow = ref(false);
const renameFileShow = ref(false);
const insertCellsShow = ref(false);
const deleteCellsShow = ref(false);
const countShow = ref(false);
const countTitle = ref('');
const countLabel = ref('');
const countInitial = ref(1);
let countAction: ((count: number) => string | null) | null = null;
const pasteSpecialShow = ref(false);
const seriesShow = ref(false);
const protectSheetShow = ref(false);
const moveCopySheetShow = ref(false);
const unhideSheetShow = ref(false);
const targetSheetId = ref('');
const sizeMode = ref<'row' | 'col'>('row');
const sizeInitial = ref(24);
const renameSheetId = ref('');

const currentFile = computed(() => store.workbook?.fileName ?? '');

watch(
  () => store.dialogRequest,
  (request) => {
    formatShow.value = false;
    sortShow.value = false;
    filterShow.value = false;
    filterEditIndex.value = null;
    sizeShow.value = false;
    renameSheetShow.value = false;
    renameFileShow.value = false;
    insertCellsShow.value = false;
    deleteCellsShow.value = false;
    countShow.value = false;
    countInitial.value = 1;
    pasteSpecialShow.value = false;
    seriesShow.value = false;
    protectSheetShow.value = false;
    moveCopySheetShow.value = false;
    unhideSheetShow.value = false;
    if (!request) return;
    switch (request.kind) {
      case 'format-cells':
        formatShow.value = true;
        break;
      case 'sort':
        sortShow.value = true;
        break;
      case 'filter':
        filterEditIndex.value =
          typeof request.payload?.index === 'number' ? request.payload.index : null;
        filterShow.value = true;
        break;
      case 'size': {
        const mode = (request.payload?.mode as 'row' | 'col') ?? 'row';
        sizeMode.value = mode;
        sizeInitial.value =
          (request.payload?.initial as number | undefined) ??
          store.selectedDimension(mode) ??
          (mode === 'row' ? 24 : 100);
        sizeShow.value = true;
        break;
      }
      case 'rename-sheet':
        renameSheetId.value = (request.payload?.sheetId as string) ?? store.activeSheetId;
        renameSheetShow.value = true;
        break;
      case 'rename-file':
        renameFileShow.value = true;
        break;
      case 'insert-cells':
        insertCellsShow.value = true;
        break;
      case 'delete-cells':
        deleteCellsShow.value = true;
        break;
      case 'insert-rows': {
        const where = request.payload?.where === 'below' ? 'below' : 'above';
        const at = typeof request.payload?.at === 'number' ? request.payload.at : undefined;
        countTitle.value = '插入行';
        countLabel.value = '插入行数：';
        countAction = (count) => store.insertRowAt(at, where, count);
        countShow.value = true;
        break;
      }
      case 'delete-rows': {
        const at = typeof request.payload?.at === 'number' ? request.payload.at : undefined;
        countTitle.value = '删除行';
        countLabel.value = '删除行数：';
        countInitial.value =
          typeof request.payload?.count === 'number' ? request.payload.count : 1;
        countAction = (count) => store.deleteRowAt(at, count);
        countShow.value = true;
        break;
      }
      case 'insert-cols': {
        const where = request.payload?.where === 'right' ? 'right' : 'left';
        const at = typeof request.payload?.at === 'number' ? request.payload.at : undefined;
        countTitle.value = '插入列';
        countLabel.value = '插入列数：';
        countAction = (count) => store.insertColAt(at, where, count);
        countShow.value = true;
        break;
      }
      case 'delete-cols': {
        const at = typeof request.payload?.at === 'number' ? request.payload.at : undefined;
        countTitle.value = '删除列';
        countLabel.value = '删除列数：';
        countInitial.value =
          typeof request.payload?.count === 'number' ? request.payload.count : 1;
        countAction = (count) => store.deleteColAt(at, count);
        countShow.value = true;
        break;
      }
      case 'paste-special':
        pasteSpecialShow.value = true;
        break;
      case 'series':
        seriesShow.value = true;
        break;
      case 'protect-sheet':
        targetSheetId.value = (request.payload?.sheetId as string) ?? store.activeSheetId;
        protectSheetShow.value = true;
        break;
      case 'move-copy-sheet':
        targetSheetId.value = (request.payload?.sheetId as string) ?? store.activeSheetId;
        moveCopySheetShow.value = true;
        break;
      case 'unhide-sheet':
        unhideSheetShow.value = true;
        break;
      default:
        break;
    }
  },
  { deep: false },
);

function applySize(value: number): void {
  const err =
    sizeMode.value === 'row'
      ? store.setSelectedRowHeight(value)
      : store.setSelectedColWidth(value);
  if (err) store.lastError = err;
}

function applyCount(value: number): void {
  const err = countAction?.(value) ?? null;
  if (err) message.warning(err);
}
</script>

<template>
  <FormatDialog v-model:show="formatShow" />
  <SortDialog v-model:show="sortShow" />
  <FilterDialog v-model:show="filterShow" :edit-index="filterEditIndex" />
  <SizeDialog v-model:show="sizeShow" :mode="sizeMode" :initial="sizeInitial" @apply="applySize" />
  <SheetRenameDialog v-model:show="renameSheetShow" :sheet-id="renameSheetId" />
  <RenameFileDialog v-model:show="renameFileShow" :file-name="currentFile" />
  <InsertCellsDialog v-model:show="insertCellsShow" />
  <DeleteCellsDialog v-model:show="deleteCellsShow" />
  <CountDialog v-model:show="countShow" :title="countTitle" :label="countLabel" :initial="countInitial" @confirm="applyCount" />
  <PasteSpecialDialog v-model:show="pasteSpecialShow" />
  <SeriesDialog v-model:show="seriesShow" />
  <ProtectSheetDialog v-model:show="protectSheetShow" :sheet-id="targetSheetId" />
  <MoveCopySheetDialog v-model:show="moveCopySheetShow" :sheet-id="targetSheetId" />
  <UnhideSheetDialog v-model:show="unhideSheetShow" />
</template>