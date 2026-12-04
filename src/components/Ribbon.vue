<script setup lang="ts">
import { computed, ref } from 'vue';
import { NButton, NDropdown, NPopover, NSelect, useMessage, type DropdownOption } from 'naive-ui';
import { useAppStore } from '../stores/app';
import { modKey } from '../lib/platform';
import { NUMBER_FORMAT_PRESETS, formatDisplayName } from '../lib/format/formatPresets';

const emit = defineEmits<{
  (event: 'new'): void;
  (event: 'open'): void;
  (event: 'open-path', path: string): void;
  (event: 'save'): void;
  (event: 'save-as'): void;
  (event: 'rename'): void;
  (event: 'close'): void;
  (event: 'close-all'): void;
  (event: 'backup'): void;
  (event: 'about'): void;
  (event: 'quit'): void;
  (event: 'find'): void;
}>();

const props = withDefaults(defineProps<{ findActive?: boolean }>(), {
  findActive: false,
});

const store = useAppStore();
const message = useMessage();

const canEdit = computed(() => !!store.workbook);
const editable = computed(() => !!store.workbook && store.canEdit);
const hasSelection = computed(() => !!store.selection);
const sheet = computed(() => store.activeSheet);

function warn(err: string | null): void {
  if (err) message.warning(err);
}

function errorOr(err: string | null): void {
  if (err) message.error(err);
}

const FILE_OPTIONS = computed<DropdownOption[]>(() => {
  const recent = store.recentFiles.slice(0, 12);
  return [
    { label: '新建', key: 'new', props: { class: 'ribbon-menu-item' } },
    { label: '打开…', key: 'open' },
    {
      label: '最近打开',
      key: 'recent',
      disabled: recent.length === 0,
      children: recent.map((path) => ({
        label: path,
        key: `recent:${path}`,
        props: {
          title: path,
          style: 'max-width: 560px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;',
        },
      })),
    },
    { type: 'divider', key: 'd0' },
    { label: '保存', key: 'save', disabled: !canEdit.value || store.saving },
    { label: '另存为…', key: 'save-as', disabled: !canEdit.value || store.saving },
    { label: '重命名…', key: 'rename', disabled: !canEdit.value },
    { type: 'divider', key: 'd1' },
    { label: '关闭', key: 'close', disabled: !canEdit.value },
    { label: '关闭全部', key: 'close-all', disabled: !store.docTabs.length },
    { type: 'divider', key: 'd2' },
    { label: '历史备份…', key: 'backup', disabled: !canEdit.value },
    { label: '关于轻表', key: 'about' },
    { label: '退出', key: 'quit' },
  ];
});

function onFileSelect(key: string | number): void {
  const action = String(key);
  if (action.startsWith('recent:')) {
    emit('open-path', action.slice('recent:'.length));
    return;
  }
  switch (action) {
    case 'new': emit('new'); break;
    case 'open': emit('open'); break;
    case 'save': emit('save'); break;
    case 'save-as': emit('save-as'); break;
    case 'rename': emit('rename'); break;
    case 'close': emit('close'); break;
    case 'close-all': emit('close-all'); break;
    case 'backup': emit('backup'); break;
    case 'about': emit('about'); break;
    case 'quit': emit('quit'); break;
    default: break;
  }
}

const PASTE_OPTIONS: DropdownOption[] = [
  { label: '粘贴', key: 'paste' },
  { label: '选择性粘贴…', key: 'paste-special' },
];

function onPasteSelect(key: string | number): void {
  if (String(key) === 'paste-special') {
    store.openDialog('paste-special');
    return;
  }
  warn(store.pasteInternal());
}

const BORDER_OPTIONS: DropdownOption[] = [
  { label: '无框线', key: 'none' },
  { label: '所有框线', key: 'all' },
  { label: '外侧框线', key: 'outer' },
  { label: '粗匣框线', key: 'thick-outline' },
  { type: 'divider', key: 'd0' },
  { label: '上框线', key: 'top' },
  { label: '下框线', key: 'bottom' },
  { label: '左框线', key: 'left' },
  { label: '右框线', key: 'right' },
];

function onBorderSelect(key: string | number): void {
  store.setBorders(String(key) as 'none');
}

const MERGE_OPTIONS = computed<DropdownOption[]>(() => [
  { label: '合并单元格', key: 'merge', disabled: !store.mergeInfo.canMerge },
  { label: '合并后居中', key: 'merge-center', disabled: !store.mergeInfo.canMerge },
  { label: '取消合并', key: 'split', disabled: !store.mergeInfo.canSplit },
]);

function mergeWithConfirm(center: boolean): void {
  const error = store.mergeSelection();
  if (error) {
    message.warning(error);
    return;
  }
  if (center) warn(store.setSelectionAlignment({ horizontal: 'center', vertical: 'middle' }));
}

function onMergeSelect(key: string | number): void {
  const action = String(key);
  if (action === 'split') {
    warn(store.splitSelection());
    return;
  }
  if (store.mergeInfo.overwrites > 0) {
    message.warning(
      `选区中除左上角外还有 ${store.mergeInfo.overwrites} 个非空单元格，合并后只保留左上角内容；请先确认后使用。`,
    );
    return;
  }
  mergeWithConfirm(action === 'merge-center');
}

const FONT_OPTIONS = [
  'Arial',
  'Calibri',
  'Cambria',
  'Consolas',
  'Georgia',
  'Helvetica',
  'Menlo',
  'PingFang SC',
  'SimSun',
  '宋体',
  '微软雅黑',
  '等线',
].map((name) => ({ label: name, value: name }));

const FONT_SIZE_OPTIONS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72].map((size) => ({
  label: String(size),
  value: size,
}));

const NUMBER_OPTIONS = [
  { label: '常规', value: 'general' },
  { label: '数值', value: 'number' },
  { label: '货币', value: 'currency' },
  { label: '百分比', value: 'percent' },
  { label: '日期', value: 'date' },
  { label: '文本', value: 'text' },
  { label: '更多数字格式…', value: 'more' },
];

/** 当前单元格的数字格式对应的下拉项，保证切换后能显示出来而不是固定文案 */
const numberFormatKey = computed(() => {
  const code = store.activeStyle.numberFormat;
  if (!code || code === 'General') return 'general';
  const found = (Object.keys(NUMBER_FORMAT_PRESETS) as Array<keyof typeof NUMBER_FORMAT_PRESETS>).find(
    (key) => NUMBER_FORMAT_PRESETS[key] === code,
  );
  return found ?? 'custom';
});

const numberFormatOptions = computed(() => {
  if (numberFormatKey.value !== 'custom') return NUMBER_OPTIONS;
  const label = formatDisplayName(store.activeStyle.numberFormat);
  return [...NUMBER_OPTIONS, { label, value: 'custom' }];
});

function onNumberSelect(key: string | number): void {
  const action = String(key);
  if (action === 'more' || action === 'custom') {
    store.openFormatDialog();
    return;
  }
  const code = NUMBER_FORMAT_PRESETS[action as keyof typeof NUMBER_FORMAT_PRESETS];
  if (!code) return;
  warn(
    store.setSelectionNumberFormat(code, {
      convertToText: action === 'text',
      convertToNumber: action === 'general',
      label: '设置数字格式',
    }),
  );
}

function toggleThousand(): void {
  const current = sheet.value && store.selection
    ? (store.activeStyle.numberFormat || '')
    : '';
  const code = current.includes('#,##0') ? '0.00' : '#,##0.00';
  warn(store.setSelectionNumberFormat(code, { label: '千分位格式' }));
}

const INSERT_OPTIONS = computed<DropdownOption[]>(() => {
  const enabled = store.canStructureOps;
  return [
    { label: '插入单元格…', key: 'cells', disabled: !enabled },
    { type: 'divider', key: 'd0' },
    { label: '在上方插入行…', key: 'row-above', disabled: !enabled },
    { label: '在下方插入行…', key: 'row-below', disabled: !enabled },
    { label: '在左侧插入列…', key: 'col-left', disabled: !enabled },
    { label: '在右侧插入列…', key: 'col-right', disabled: !enabled },
  ];
});

const DELETE_OPTIONS = computed<DropdownOption[]>(() => {
  const enabled = store.canStructureOps;
  return [
    { label: '删除单元格…', key: 'cells', disabled: !enabled },
    { type: 'divider', key: 'd0' },
    { label: '删除行…', key: 'rows', disabled: !enabled },
    { label: '删除列…', key: 'cols', disabled: !enabled },
  ];
});

function onInsertSelect(key: string | number): void {
  switch (String(key)) {
    case 'cells': store.openDialog('insert-cells'); break;
    case 'row-above': store.openDialog('insert-rows', { where: 'above' }); break;
    case 'row-below': store.openDialog('insert-rows', { where: 'below' }); break;
    case 'col-left': store.openDialog('insert-cols', { where: 'left' }); break;
    case 'col-right': store.openDialog('insert-cols', { where: 'right' }); break;
    default: break;
  }
}

function onDeleteSelect(key: string | number): void {
  switch (String(key)) {
    case 'cells': store.openDialog('delete-cells'); break;
    case 'rows': store.openDialog('delete-rows'); break;
    case 'cols': store.openDialog('delete-cols'); break;
    default: break;
  }
}

const hiddenSheetCount = computed(
  () =>
    (store.workbook?.sheets ?? []).filter((item) => (item.state ?? 'visible') === 'hidden').length,
);

const FORMAT_OPTIONS = computed<DropdownOption[]>(() => [
  { label: '行高…', key: 'row-height' },
  { label: '列宽…', key: 'col-width' },
  { type: 'divider', key: 'd0' },
  { label: '重命名工作表', key: 'rename-sheet', disabled: !store.canSheetOps },
  { label: '移动或复制工作表…', key: 'move-sheet', disabled: !store.canSheetOps },
  { label: store.isSheetProtected ? '撤销工作表保护…' : '保护工作表…', key: 'protect-sheet' },
  { type: 'divider', key: 'd1' },
  {
    label:
      hiddenSheetCount.value > 0
        ? `取消隐藏工作表（${hiddenSheetCount.value}）…`
        : '取消隐藏工作表…',
    key: 'unhide-sheet',
    disabled: hiddenSheetCount.value === 0,
  },
]);

function onFormatSelect(key: string | number): void {
  const action = String(key);
  if (action === 'row-height' || action === 'col-width') {
    store.openDialog('size', { mode: action === 'row-height' ? 'row' : 'col' });
    return;
  }
  if (action === 'rename-sheet') {
    store.openDialog('rename-sheet', { sheetId: store.activeSheetId });
    return;
  }
  if (action === 'move-sheet') {
    store.openDialog('move-copy-sheet', { sheetId: store.activeSheetId });
    return;
  }
  if (action === 'protect-sheet') {
    store.openDialog('protect-sheet', { sheetId: store.activeSheetId });
    return;
  }
  if (action === 'unhide-sheet') {
    store.openDialog('unhide-sheet');
  }
}

const FILL_OPTIONS: DropdownOption[] = [
  { label: '向下填充', key: 'down' },
  { label: '向右填充', key: 'right' },
  { label: '向上填充', key: 'up' },
  { label: '向左填充', key: 'left' },
  { type: 'divider', key: 'd0' },
  { label: '序列…', key: 'series' },
];

function onFillSelect(key: string | number): void {
  const action = String(key);
  if (action === 'series') {
    store.openDialog('series');
    return;
  }
  warn(store.fillSelection(action as 'down'));
}

const CLEAR_OPTIONS: DropdownOption[] = [
  { label: '全部清除', key: 'all' },
  { label: '清除内容', key: 'contents' },
  { label: '清除格式', key: 'formats' },
];

function onClearSelect(key: string | number): void {
  switch (String(key)) {
    case 'all': warn(store.clearSelectionAll()); break;
    case 'contents': warn(store.clearSelectionContent()); break;
    case 'formats': warn(store.clearSelectionFormats()); break;
    default: break;
  }
}

const SORT_OPTIONS: DropdownOption[] = [
  { label: '升序', key: 'asc' },
  { label: '降序', key: 'desc' },
  { label: '自定义排序…', key: 'custom' },
];

function onSortSelect(key: string | number): void {
  const action = String(key);
  if (action === 'custom') {
    store.openDialog('sort');
    return;
  }
  const sel = store.selection;
  if (!sel || !sheet.value) {
    message.warning('请先选择要排序的列');
    return;
  }
  store.applySort(sel.x1, action === 'asc' ? 'asc' : 'desc', sheet.value.view.headerRows);
}

const FILTER_OPTIONS: DropdownOption[] = [
  { label: '按所选单元格的值筛选', key: 'quick' },
  { label: '筛选设置…', key: 'dialog' },
  { label: '清除筛选', key: 'clear' },
];

function onFilterSelect(key: string | number): void {
  switch (String(key)) {
    case 'quick':
      if (!store.quickFilterBySelection()) message.warning('请先选择一个包含筛选值的单元格');
      break;
    case 'dialog': store.openDialog('filter'); break;
    case 'clear':
      store.setFilters([]);
      warn(null);
      break;
    default: break;
  }
}

function onCut(): void {
  warn(store.cutSelection());
}

function focusAddressBox(): void {
  document.dispatchEvent(new CustomEvent('qs-focus-address'));
}

function setFill(color: string): void {
  store.setFillColor(color);
}

function setFontColor(color: string): void {
  store.setFontColor(color);
}

/** Excel 式“默认颜色 + 更多颜色”：点主按钮直接套用上次颜色，箭头展开调色板 */
const PALETTE_COLORS = [
  '#000000', '#ffffff', '#e7e6e6', '#44546a', '#4472c4',
  '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47',
  '#c00000', '#ff0000', '#ffd966', '#ffff00', '#92d050',
  '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0',
];

function loadSavedColor(key: string, fallback: string): string {
  try {
    return localStorage.getItem(key) || fallback;
  } catch {
    return fallback;
  }
}

function saveColor(key: string, color: string): void {
  try {
    localStorage.setItem(key, color);
  } catch {
    // 忽略本地存储失败
  }
}

const lastFillColor = ref(loadSavedColor('qs.lastFillColor', '#ffff00'));
const lastFontColor = ref(loadSavedColor('qs.lastFontColor', '#000000'));
const fillPaletteOpen = ref(false);
const fontPaletteOpen = ref(false);
const fillNative = ref<HTMLInputElement | null>(null);
const fontNative = ref<HTMLInputElement | null>(null);

function applyFill(color: string): void {
  if (color) {
    lastFillColor.value = color;
    saveColor('qs.lastFillColor', color);
  }
  fillPaletteOpen.value = false;
  setFill(color);
}

function applyFontColor(color: string): void {
  if (color) {
    lastFontColor.value = color;
    saveColor('qs.lastFontColor', color);
  }
  fontPaletteOpen.value = false;
  setFontColor(color);
}

function onNativeColor(event: Event, type: 'fill' | 'font'): void {
  const input = event.target as HTMLInputElement;
  if (type === 'fill') applyFill(input.value);
  else applyFontColor(input.value);
}

// 与 Excel 一致：颜色按钮的色条始终显示“上次使用的颜色”，不随当前单元格变化
const fillValue = computed(() => lastFillColor.value);
const fontColorValue = computed(() => lastFontColor.value);
const viewCount = computed(() => {
  // 排序/筛选通过 bumpRender 修改 sheet.view，必须读取 renderVersion 才会重新计算
  void store.renderVersion;
  const current = sheet.value;
  if (!current) return 0;
  return current.view.filters.length + (current.view.sort ? 1 : 0);
});
</script>

<template>
  <div class="ribbon">
    <div class="ribbon__head">
      <n-dropdown trigger="click" :options="FILE_OPTIONS" @select="onFileSelect">
        <button type="button" class="ribbon__file">文件 ▾</button>
      </n-dropdown>
      <button type="button" class="ribbon__tab ribbon__tab--active">开始</button>
      <div class="ribbon__head-spacer" />
      <div class="ribbon__quick">
        <button
          type="button"
          class="ribbon__quick-btn"
          :title="`保存 (${modKey}+S)`"
          :disabled="!canEdit || store.saving"
          @click="emit('save')"
        >
          保存
        </button>
        <button
          type="button"
          class="ribbon__quick-btn"
          :title="`撤销 (${modKey}+Z)`"
          :disabled="!canEdit || store.undoCount === 0"
          @click="store.undo()"
        >
          ↶
        </button>
        <button
          type="button"
          class="ribbon__quick-btn"
          :title="`重做 (${modKey}+Shift+Z)`"
          :disabled="!canEdit || store.redoCount === 0"
          @click="store.redo()"
        >
          ↷
        </button>
      </div>
    </div>

    <div class="ribbon__body">
      <section class="ribbon__group">
        <div class="ribbon__items ribbon__items--stack">
          <div class="ribbon__row">
            <n-dropdown trigger="click" :options="PASTE_OPTIONS" @select="onPasteSelect">
              <button
                type="button"
                class="ribbon__btn ribbon__btn--wide"
                title="粘贴（内部剪贴板优先）"
                :disabled="!editable"
              >
                <span class="ribbon__glyph">📋</span>
                <span>粘贴 ▾</span>
              </button>
            </n-dropdown>
          </div>
          <div class="ribbon__row">
            <button
              type="button"
              class="ribbon__btn ribbon__btn--small"
              :title="`剪切 (${modKey}+X)`"
              :disabled="!editable"
              @click="onCut()"
            >
              剪切
            </button>
            <button
              type="button"
              class="ribbon__btn ribbon__btn--small"
              :title="`复制 (${modKey}+C)`"
              :disabled="!editable"
              @click="warn(store.copySelection())"
            >
              复制
            </button>
            <button
              type="button"
              class="ribbon__btn ribbon__btn--small"
              :class="{ 'ribbon__btn--on': store.isFormatPainterActive() }"
              title="格式刷：选择源格式后点击目标区域"
              :disabled="!editable"
              @click="store.isFormatPainterActive() ? store.cancelFormatPainter() : store.startFormatPainter()"
            >
              格式刷
            </button>
          </div>
        </div>
        <div class="ribbon__label">剪贴板</div>
      </section>

      <section class="ribbon__group">
        <div class="ribbon__items ribbon__items--stack">
          <div class="ribbon__row">
            <n-select
              size="small"
              class="ribbon__font"
              :value="store.activeStyle.fontName"
              :options="FONT_OPTIONS"
              :disabled="!editable"
              filterable
              @update:value="(value: string) => store.setFontName(value)"
            />
            <n-select
              size="small"
              class="ribbon__size"
              :value="store.activeStyle.fontSize"
              :options="FONT_SIZE_OPTIONS"
              :disabled="!editable"
              @update:value="(value: number) => store.setFontSize(value)"
            />
            <button type="button" class="ribbon__btn ribbon__btn--icon" title="增大字号" :disabled="!editable" @click="store.adjustFontSize(1)">A⁺</button>
            <button type="button" class="ribbon__btn ribbon__btn--icon" title="减小字号" :disabled="!editable" @click="store.adjustFontSize(-1)">A⁻</button>
          </div>
          <div class="ribbon__row">
            <button type="button" class="ribbon__btn ribbon__btn--icon" :class="{ 'ribbon__btn--on': store.activeStyle.bold }" :title="`加粗 (${modKey}+B)`" :disabled="!editable" @click="store.toggleStyleFacet('bold')"><b>B</b></button>
            <button type="button" class="ribbon__btn ribbon__btn--icon" :class="{ 'ribbon__btn--on': store.activeStyle.italic }" :title="`斜体 (${modKey}+I)`" :disabled="!editable" @click="store.toggleStyleFacet('italic')"><i>I</i></button>
            <button type="button" class="ribbon__btn ribbon__btn--icon" :class="{ 'ribbon__btn--on': store.activeStyle.underline }" :title="`下划线 (${modKey}+U)`" :disabled="!editable" @click="store.toggleStyleFacet('underline')"><u>U</u></button>
            <button type="button" class="ribbon__btn ribbon__btn--icon" :class="{ 'ribbon__btn--on': store.activeStyle.strike }" title="删除线" :disabled="!editable" @click="store.toggleStyleFacet('strike')"><s>S</s></button>
            <n-dropdown trigger="click" :options="BORDER_OPTIONS" :disabled="!editable" @select="onBorderSelect">
              <button type="button" class="ribbon__btn ribbon__btn--icon" title="边框" :disabled="!editable">框</button>
            </n-dropdown>
            <div class="ribbon__color-split">
              <button
                type="button"
                class="ribbon__color"
                title="应用填充颜色（上次使用的颜色）"
                :disabled="!editable"
                @click="applyFill(lastFillColor)"
              >
                <span class="ribbon__color-glyph">填</span>
                <span class="ribbon__color-bar" :style="{ background: fillValue }" />
              </button>
              <n-popover
                trigger="manual"
                placement="bottom-start"
                :show="fillPaletteOpen"
                @update:show="(value: boolean) => (fillPaletteOpen = value)"
              >
                <template #trigger>
                  <button
                    type="button"
                    class="ribbon__color-arrow"
                    title="选择填充颜色"
                    :disabled="!editable"
                    @click="fillPaletteOpen = !fillPaletteOpen"
                  >▾</button>
                </template>
                <div class="ribbon__palette">
                  <div class="ribbon__palette-grid">
                    <button
                      v-for="color in PALETTE_COLORS"
                      :key="`fill-${color}`"
                      type="button"
                      class="ribbon__swatch"
                      :style="{ background: color }"
                      :title="color"
                      @click="applyFill(color)"
                    />
                  </div>
                  <div class="ribbon__palette-actions">
                    <button type="button" class="ribbon__palette-action" @click="applyFill('')">无填充色</button>
                    <button type="button" class="ribbon__palette-action" @click="fillNative?.click()">更多颜色…</button>
                  </div>
                </div>
              </n-popover>
              <input
                ref="fillNative"
                class="ribbon__native-color"
                type="color"
                :value="lastFillColor"
                @change="onNativeColor($event, 'fill')"
              />
            </div>
            <div class="ribbon__color-split">
              <button
                type="button"
                class="ribbon__color ribbon__color--text"
                title="应用字体颜色（上次使用的颜色）"
                :disabled="!editable"
                @click="applyFontColor(lastFontColor)"
              >
                <span class="ribbon__color-glyph">A</span>
                <span class="ribbon__color-bar" :style="{ background: fontColorValue }" />
              </button>
              <n-popover
                trigger="manual"
                placement="bottom-start"
                :show="fontPaletteOpen"
                @update:show="(value: boolean) => (fontPaletteOpen = value)"
              >
                <template #trigger>
                  <button
                    type="button"
                    class="ribbon__color-arrow"
                    title="选择字体颜色"
                    :disabled="!editable"
                    @click="fontPaletteOpen = !fontPaletteOpen"
                  >▾</button>
                </template>
                <div class="ribbon__palette">
                  <div class="ribbon__palette-grid">
                    <button
                      v-for="color in PALETTE_COLORS"
                      :key="`font-${color}`"
                      type="button"
                      class="ribbon__swatch"
                      :style="{ background: color }"
                      :title="color"
                      @click="applyFontColor(color)"
                    />
                  </div>
                  <div class="ribbon__palette-actions">
                    <button type="button" class="ribbon__palette-action" @click="applyFontColor('#000000')">自动</button>
                    <button type="button" class="ribbon__palette-action" @click="fontNative?.click()">更多颜色…</button>
                  </div>
                </div>
              </n-popover>
              <input
                ref="fontNative"
                class="ribbon__native-color"
                type="color"
                :value="lastFontColor"
                @change="onNativeColor($event, 'font')"
              />
            </div>
          </div>
        </div>
        <div class="ribbon__label">字体</div>
      </section>

      <section class="ribbon__group">
        <div class="ribbon__items ribbon__items--stack">
          <div class="ribbon__row">
            <button type="button" class="ribbon__btn ribbon__btn--icon ribbon__btn--align" :class="{ 'ribbon__btn--on': store.activeStyle.valign === 'top' }" title="顶端对齐" :disabled="!editable" @click="warn(store.setSelectionAlignment({ vertical: 'top' }))">
              <svg class="ribbon__svg" viewBox="0 0 16 16" aria-hidden="true"><path d="M2.5 2.5h11" /><path d="M4 6h8M4 9h5" /></svg>
            </button>
            <button type="button" class="ribbon__btn ribbon__btn--icon ribbon__btn--align" :class="{ 'ribbon__btn--on': store.activeStyle.valign === 'middle' }" title="垂直居中" :disabled="!editable" @click="warn(store.setSelectionAlignment({ vertical: 'middle' }))">
              <svg class="ribbon__svg" viewBox="0 0 16 16" aria-hidden="true"><path d="M2.5 2.5v11" opacity="0.35" /><path d="M2.5 7.5h11" opacity="0.35" /><path d="M4.5 5h7M4.5 9h7" /></svg>
            </button>
            <button type="button" class="ribbon__btn ribbon__btn--icon ribbon__btn--align" :class="{ 'ribbon__btn--on': store.activeStyle.valign === 'bottom' }" title="底端对齐" :disabled="!editable" @click="warn(store.setSelectionAlignment({ vertical: 'bottom' }))">
              <svg class="ribbon__svg" viewBox="0 0 16 16" aria-hidden="true"><path d="M4 7h5M4 10h8" /><path d="M2.5 13.5h11" /></svg>
            </button>
            <span class="ribbon__sep" />
            <button type="button" class="ribbon__btn ribbon__btn--icon ribbon__btn--align" :class="{ 'ribbon__btn--on': store.activeStyle.align === 'left' }" title="左对齐" :disabled="!editable" @click="warn(store.setSelectionAlignment({ horizontal: 'left' }))">
              <svg class="ribbon__svg" viewBox="0 0 16 16" aria-hidden="true"><path d="M2.5 2.5v11" /><path d="M5 4.5h8M5 8h6M5 11.5h8" /></svg>
            </button>
            <button type="button" class="ribbon__btn ribbon__btn--icon ribbon__btn--align" :class="{ 'ribbon__btn--on': store.activeStyle.align === 'center' }" title="居中" :disabled="!editable" @click="warn(store.setSelectionAlignment({ horizontal: 'center' }))">
              <svg class="ribbon__svg" viewBox="0 0 16 16" aria-hidden="true"><path d="M5 4.5h6M3.5 8h9M5 11.5h6" /></svg>
            </button>
            <button type="button" class="ribbon__btn ribbon__btn--icon ribbon__btn--align" :class="{ 'ribbon__btn--on': store.activeStyle.align === 'right' }" title="右对齐" :disabled="!editable" @click="warn(store.setSelectionAlignment({ horizontal: 'right' }))">
              <svg class="ribbon__svg" viewBox="0 0 16 16" aria-hidden="true"><path d="M13.5 2.5v11" /><path d="M3 4.5h8M5 8h6M3 11.5h8" /></svg>
            </button>
          </div>
          <div class="ribbon__row">
            <button type="button" class="ribbon__btn ribbon__btn--wide" :class="{ 'ribbon__btn--on': store.wrapActive }" title="自动换行" :disabled="!editable" @click="store.toggleWrapStyle()">↵ 自动换行</button>
            <n-dropdown trigger="click" :options="MERGE_OPTIONS" :disabled="!editable" @select="onMergeSelect">
              <button type="button" class="ribbon__btn" :disabled="!editable">合并 ▾</button>
            </n-dropdown>
          </div>
        </div>
        <div class="ribbon__label">对齐方式</div>
      </section>

      <section class="ribbon__group">
        <div class="ribbon__items ribbon__items--stack">
          <div class="ribbon__row">
            <n-select
              size="small"
              class="ribbon__number"
              :value="numberFormatKey"
              :options="numberFormatOptions"
              :disabled="!editable"
              @update:value="onNumberSelect"
            />
            <button type="button" class="ribbon__btn ribbon__btn--small" title="货币格式" :disabled="!editable" @click="warn(store.setSelectionNumberFormat(NUMBER_FORMAT_PRESETS.currency, { label: '货币格式' }))">¥</button>
            <button type="button" class="ribbon__btn ribbon__btn--small" title="百分比格式" :disabled="!editable" @click="warn(store.setSelectionNumberFormat(NUMBER_FORMAT_PRESETS.percent, { label: '百分比格式' }))">%</button>
            <button type="button" class="ribbon__btn ribbon__btn--small" title="千分位格式" :disabled="!editable" @click="toggleThousand">1,000</button>
          </div>
          <div class="ribbon__row">
            <button type="button" class="ribbon__btn ribbon__btn--small" title="增加小数位" :disabled="!editable" @click="warn(store.adjustSelectionDecimals(1))">.0⁺</button>
            <button type="button" class="ribbon__btn ribbon__btn--small" title="减少小数位" :disabled="!editable" @click="warn(store.adjustSelectionDecimals(-1))">.0⁻</button>
          </div>
        </div>
        <div class="ribbon__label">数字</div>
      </section>

      <section class="ribbon__group">
        <div class="ribbon__items ribbon__items--stack">
          <div class="ribbon__row">
            <n-dropdown trigger="click" :options="INSERT_OPTIONS" :disabled="!editable" @select="onInsertSelect">
              <button type="button" class="ribbon__btn" :disabled="!editable">插入 ▾</button>
            </n-dropdown>
            <n-dropdown trigger="click" :options="DELETE_OPTIONS" :disabled="!editable" @select="onDeleteSelect">
              <button type="button" class="ribbon__btn" :disabled="!editable">删除 ▾</button>
            </n-dropdown>
          </div>
          <div class="ribbon__row">
            <n-dropdown trigger="click" :options="FORMAT_OPTIONS" :disabled="!editable" @select="onFormatSelect">
              <button type="button" class="ribbon__btn" :disabled="!editable">格式 ▾</button>
            </n-dropdown>
          </div>
        </div>
        <div class="ribbon__label">单元格</div>
      </section>

      <section class="ribbon__group">
        <div class="ribbon__items ribbon__items--stack">
          <div class="ribbon__row">
            <button type="button" class="ribbon__btn ribbon__btn--wide" title="自动求和：对上方或左侧连续数值求和" :disabled="!editable" @click="warn(store.autoSum())">Σ 自动求和</button>
            <n-dropdown trigger="click" :options="FILL_OPTIONS" :disabled="!editable" @select="onFillSelect">
              <button type="button" class="ribbon__btn" :disabled="!editable">填充 ▾</button>
            </n-dropdown>
          </div>
          <div class="ribbon__row">
            <n-dropdown trigger="click" :options="CLEAR_OPTIONS" :disabled="!editable" @select="onClearSelect">
              <button type="button" class="ribbon__btn" :disabled="!editable">清除 ▾</button>
            </n-dropdown>
          </div>
        </div>
        <div class="ribbon__label">编辑</div>
      </section>

      <section class="ribbon__group">
        <div class="ribbon__items ribbon__items--stack">
          <div class="ribbon__row">
            <n-dropdown trigger="click" :options="SORT_OPTIONS" :disabled="!canEdit" @select="onSortSelect">
              <button type="button" class="ribbon__btn" :disabled="!canEdit">排序 ▾</button>
            </n-dropdown>
            <n-dropdown trigger="click" :options="FILTER_OPTIONS" :disabled="!canEdit" @select="onFilterSelect">
              <button type="button" class="ribbon__btn" :disabled="!canEdit">
                筛选<template v-if="sheet?.view.filters.length">（{{ sheet.view.filters.length }}）</template> ▾
              </button>
            </n-dropdown>
          </div>
          <div class="ribbon__row">
            <button type="button" class="ribbon__btn" :disabled="!canEdit || viewCount === 0" @click="store.clearView()">
              清除视图<template v-if="viewCount">（{{ viewCount }}）</template>
            </button>
          </div>
        </div>
        <div class="ribbon__label">排序和筛选</div>
      </section>

      <section class="ribbon__group">
        <div class="ribbon__items ribbon__items--stack">
          <div class="ribbon__row">
            <button
              type="button"
              class="ribbon__btn"
              :class="{ 'ribbon__btn--on': props.findActive }"
              :aria-pressed="props.findActive"
              :disabled="!canEdit"
              :title="`查找 (${modKey}+F)`"
              @click="emit('find')"
            >查找</button>
            <button type="button" class="ribbon__btn" :disabled="!canEdit" title="转到名称框" @click="focusAddressBox">转到</button>
            <button type="button" class="ribbon__btn" :disabled="!canEdit" @click="store.focusAddress('全选')">全选</button>
          </div>
          <div class="ribbon__row">
            <button type="button" class="ribbon__btn" :class="{ 'ribbon__btn--on': store.showGridlines }" @click="store.toggleGridlines()">网格线</button>
            <button type="button" class="ribbon__btn" :class="{ 'ribbon__btn--on': store.showFormulas }" @click="store.toggleFormulas()">显示公式</button>
          </div>
        </div>
        <div class="ribbon__label">查找和选择</div>
      </section>
    </div>
  </div>
</template>

<style scoped>
.ribbon {
  flex: none;
  border-bottom: 1px solid #d7dbdf;
  background: #fff;
  font-size: 12px;
  user-select: none;
}
.ribbon__head {
  display: flex;
  align-items: center;
  height: 30px;
  padding: 0 8px;
  background: #217346;
  color: #fff;
  gap: 2px;
}
.ribbon__file {
  height: 30px;
  padding: 0 14px;
  border: 0;
  background: #1a5c38;
  color: #fff;
  font-size: 13px;
  cursor: pointer;
}
.ribbon__file:hover {
  background: #164d2f;
}
.ribbon__tab {
  height: 30px;
  padding: 0 14px;
  border: 0;
  background: transparent;
  color: #e8f5ee;
  font-size: 13px;
  cursor: default;
}
.ribbon__tab--active {
  background: #fff;
  color: #217346;
  font-weight: 600;
}
.ribbon__head-spacer {
  flex: 1;
}
.ribbon__quick {
  display: flex;
  gap: 2px;
}
.ribbon__quick-btn {
  height: 22px;
  min-width: 26px;
  border: 1px solid rgba(255, 255, 255, 0.35);
  border-radius: 3px;
  background: transparent;
  color: #fff;
  font-size: 11px;
  cursor: pointer;
}
.ribbon__quick-btn:disabled {
  opacity: 0.4;
  cursor: default;
}
.ribbon__body {
  display: flex;
  align-items: stretch;
  gap: 0;
  height: auto;
  min-height: 78px;
  padding: 3px 4px 0;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: thin;
}
.ribbon__group {
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  padding: 1px 5px 0;
  border-right: 1px solid #e3e6e9;
  flex: none;
}
.ribbon__label {
  text-align: center;
  color: #667085;
  font-size: 10px;
  line-height: 14px;
  padding-top: 1px;
}
.ribbon__items {
  display: flex;
  flex-direction: column;
  gap: 3px;
}
.ribbon__row {
  display: flex;
  align-items: center;
  gap: 2px;
}
.ribbon__btn {
  height: 24px;
  padding: 0 5px;
  border: 1px solid transparent;
  border-radius: 3px;
  background: transparent;
  color: #31363b;
  font-size: 12px;
  white-space: nowrap;
  cursor: pointer;
}
.ribbon__btn:hover:not(:disabled) {
  background: #e9f3ee;
  border-color: #cfe3d8;
}
.ribbon__btn:disabled {
  color: #a4abb2;
  cursor: default;
}
.ribbon__btn--on {
  background: #d7ebe1;
  border-color: #a9cfbb;
}
.ribbon__btn--small {
  min-width: 26px;
  padding: 0 4px;
  font-size: 11px;
}
.ribbon__btn--icon {
  min-width: 24px;
  padding: 0 3px;
  font-size: 12px;
}
.ribbon__btn--align {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 22px;
  padding: 0 2px;
}
.ribbon__svg {
  width: 14px;
  height: 14px;
  fill: none;
  stroke: currentColor;
  stroke-width: 1.3;
  stroke-linecap: round;
}
.ribbon__btn--wide {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}
.ribbon__glyph {
  font-size: 13px;
}
.ribbon__font {
  width: 116px;
}
.ribbon__size {
  width: 62px;
}
.ribbon__number {
  width: 110px;
}
.ribbon__sep {
  width: 1px;
  height: 16px;
  margin: 0 2px;
  background: #e0e4e8;
}
.ribbon__color-split {
  display: flex;
  align-items: center;
}
.ribbon__color {
  position: relative;
  display: inline-flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  width: 22px;
  height: 24px;
  padding: 0;
  border: 1px solid transparent;
  border-radius: 3px;
  background: transparent;
  cursor: pointer;
}
.ribbon__color:hover:not(:disabled) {
  background: #e9f3ee;
  border-color: #cfe3d8;
}
.ribbon__color:disabled {
  cursor: default;
  opacity: 0.45;
}
.ribbon__color-arrow {
  width: 11px;
  height: 24px;
  padding: 0;
  border: none;
  background: transparent;
  color: #667085;
  font-size: 8px;
  line-height: 1;
  cursor: pointer;
}
.ribbon__color-arrow:hover:not(:disabled) {
  color: #217346;
}
.ribbon__color-arrow:disabled {
  cursor: default;
  opacity: 0.45;
}
.ribbon__native-color {
  position: fixed;
  left: -9999px;
  width: 1px;
  height: 1px;
  opacity: 0;
  pointer-events: none;
}
.ribbon__palette {
  width: 214px;
  padding: 8px;
}
.ribbon__palette-grid {
  display: grid;
  grid-template-columns: repeat(10, 1fr);
  gap: 3px;
}
.ribbon__swatch {
  width: 16px;
  height: 16px;
  padding: 0;
  border: 1px solid #c9d1da;
  border-radius: 2px;
  cursor: pointer;
}
.ribbon__swatch:hover {
  outline: 2px solid #217346;
  outline-offset: 1px;
}
.ribbon__palette-actions {
  display: flex;
  justify-content: space-between;
  gap: 8px;
  margin-top: 8px;
}
.ribbon__palette-action {
  padding: 2px 4px;
  border: none;
  border-radius: 3px;
  background: transparent;
  color: #217346;
  font-size: 12px;
  cursor: pointer;
}
.ribbon__palette-action:hover {
  background: #e9f3ee;
}
.ribbon__color-glyph {
  font-size: 11px;
  line-height: 11px;
  font-weight: 700;
}
.ribbon__color--text .ribbon__color-glyph {
  text-decoration: underline;
}
.ribbon__color-bar {
  display: block;
  width: 16px;
  height: 3px;
  margin-top: 1px;
  border-radius: 1px;
}
</style>