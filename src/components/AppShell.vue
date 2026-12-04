<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, watch } from 'vue';
import { NButton, NSpin, useDialog, useMessage } from 'naive-ui';
import { listen, type UnlistenFn } from '@tauri-apps/api/event';
import { getCurrentWebview } from '@tauri-apps/api/webview';
import { getCurrentWindow } from '@tauri-apps/api/window';
import { useAppStore } from '../stores/app';
import { isTauri, pickOpenFile, pickSaveFile, takePendingOpens } from '../lib/bridge';
import { useUpdater } from '../lib/updater';
import type { BackupEntry } from '../lib/types';
import StartPage from './StartPage.vue';
import Ribbon from './Ribbon.vue';
import DocumentTabs from './DocumentTabs.vue';
import FilterBar from './FilterBar.vue';
import FindBar from './FindBar.vue';
import FormulaBar from './FormulaBar.vue';
import GridHost from './GridHost.vue';
import SheetTabs from './SheetTabs.vue';
import StatusBar from './StatusBar.vue';
import AppDialogs from './AppDialogs.vue';
import BackupDialog from './BackupDialog.vue';
import AboutDialog from './AboutDialog.vue';
import UnsavedDialog from './dialogs/UnsavedDialog.vue';
import SaveOptionsDialog from './dialogs/SaveOptionsDialog.vue';
import NewDocumentDialog from './dialogs/NewDocumentDialog.vue';
import UpdateDialog from './dialogs/UpdateDialog.vue';

const store = useAppStore();
const updater = useUpdater();
const dialog = useDialog();
const message = useMessage();

const showFind = ref(false);
const findSeq = ref(0);
const showBackup = ref(false);
const showAbout = ref(false);
const showNewDocument = ref(false);
const dragging = ref(false);
const opening = ref(false);

const unsavedShow = ref(false);
const saveOptionsShow = ref(false);
const saveOptionsReasons = ref<string[]>([]);
let unsavedResolve: ((choice: 'save' | 'discard' | 'cancel') => void) | null = null;
let saveOptionsResolve: ((choice: 'copy' | 'overwrite' | 'cancel') => void) | null = null;

const unlisteners: UnlistenFn[] = [];
const anyDialogOpen = computed(
  () =>
    showNewDocument.value ||
    unsavedShow.value ||
    saveOptionsShow.value ||
    showBackup.value ||
    showAbout.value ||
    updater.promptVisible.value,
);
let autoCheckTimer: number | undefined;

function askUnsaved(): Promise<'save' | 'discard' | 'cancel'> {
  unsavedShow.value = true;
  return new Promise((resolve) => {
    unsavedResolve = resolve;
  });
}

function decideUnsaved(choice: 'save' | 'discard' | 'cancel'): void {
  unsavedShow.value = false;
  const resolve = unsavedResolve;
  unsavedResolve = null;
  resolve?.(choice);
}

function askSaveOptions(reasons: string[]): Promise<'copy' | 'overwrite' | 'cancel'> {
  saveOptionsReasons.value = reasons;
  saveOptionsShow.value = true;
  return new Promise((resolve) => {
    saveOptionsResolve = resolve;
  });
}

function decideSaveOptions(choice: 'copy' | 'overwrite' | 'cancel'): void {
  saveOptionsShow.value = false;
  const resolve = saveOptionsResolve;
  saveOptionsResolve = null;
  resolve?.(choice);
}

function errorText(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

function showError(title: string, err: unknown): void {
  dialog.error({
    title,
    content: errorText(err),
    positiveText: '知道了',
  });
}

function saveRiskReasons(): string[] {
  const wb = store.workbook;
  if (!wb) return [];
  // 新建文档还没有源文件，不存在「覆盖/重建会丢失原内容」的风险
  if (wb.isUntitled || !wb.filePath) return [];
  const reasons: string[] = [];
  if (wb.lossyFeatures.length) {
    reasons.push(
      `原文件包含${wb.lossyFeatures.join('、')}。这些内容无法由本工具写回，保存后会在新文件中消失。`,
    );
  }
  const structural = store.structuralSheetCount;
  if (structural > 0) {
    reasons.push(
      `有 ${structural} 个工作表发生过插入/删除行列或新建，保存时会按模型重建这些工作表，条件格式、数据验证、批注、表格对象等高级内容可能丢失。`,
    );
  }
  return reasons;
}

function copyTargetSuggestion(): string {
  const wb = store.workbook;
  if (!wb) return '';
  const ext = wb.format;
  if (wb.isUntitled || !wb.filePath) {
    // 未保存文档的 fileName 已包含建议扩展名（重命名时也会同步格式），直接使用，避免拼出 .xls.xlsx
    const match = wb.fileName.match(/\.([a-z0-9]+)$/i);
    if (match && match[1].toLowerCase() === ext) return wb.fileName;
    let base = wb.fileName || '工作簿';
    while (/\.(xlsx|xls|csv|tsv)$/i.test(base)) {
      base = base.replace(/\.(xlsx|xls|csv|tsv)$/i, '');
    }
    return `${base || '工作簿'}.${ext}`;
  }
  const base = wb.filePath.replace(/\.[^.\\/]+$/, '');
  return `${base} - 副本.${ext}`;
}

async function performSave(saveAs: boolean): Promise<boolean> {
  const wb = store.workbook;
  if (!wb || store.saving) return false;

  const wasXls = wb.format === 'xls';
  if (wb.isUntitled || !wb.filePath) saveAs = true;

  const reasons = saveRiskReasons();
  if (reasons.length && !store.saving) {
    const choice = await askSaveOptions(reasons);
    if (choice === 'cancel') return false;
    if (choice === 'copy') saveAs = true;
  }

  let target = '';
  let exportOnly = false;
  let exportExt = '';
  if (saveAs) {
    const picked = await pickSaveFile(copyTargetSuggestion(), wb.format);
    if (!picked) return false;
    target = picked;
    exportExt = target.split('.').pop()?.toLowerCase() ?? '';
    exportOnly =
      ((exportExt === 'csv' || exportExt === 'tsv') &&
        (wb.format === 'xlsx' || wb.format === 'xls')) ||
      // xlsx/csv/tsv 导出为 .xls 属于导出；.xls 另存为 .xls 会切换当前文档
      (exportExt === 'xls' && wb.format !== 'xls' && !wb.isUntitled);
  }

  try {
    const result = saveAs
      ? await store.saveToPath(target, true)
      : await store.saveInPlace(true);

    const notes: string[] = [];
    if (exportOnly && (exportExt === 'csv' || exportExt === 'tsv')) {
      notes.push(`已导出为 ${exportExt.toUpperCase()}（仅当前工作表），当前文档保持不变`);
    } else if (exportOnly && exportExt === 'xls') {
      notes.push(
        '已导出为 XLS（值、数字格式、合并和列宽；公式以计算结果保存），当前文档保持不变',
      );
    } else if (saveAs && wasXls && exportExt === 'xlsx') {
      notes.push('已另存为 .xlsx，原 .xls 文件未被改动');
    } else if (saveAs) {
      notes.push(`已保存到新文件（${exportExt.toUpperCase()}）`);
    } else if (wb.format === 'xls') {
      notes.push('已保存为旧版 XLS（已按当前内容重建）');
    } else {
      notes.push('已保存');
    }
    if (result.backup) notes.push('上一版本已备份');
    message.success(notes.join('，'));
    return true;
  } catch (err) {
    showError('保存失败', err);
    return false;
  }
}

/** 关闭指定文档前，如有未保存修改则激活它并复用未保存对话框 */
async function confirmDocumentClose(id: string): Promise<boolean> {
  if (!store.isDocumentDirty(id)) return true;
  store.activateDocument(id);
  const choice = await askUnsaved();
  if (choice === 'cancel') return false;
  if (choice === 'discard') return true;
  return performSave(false);
}

async function closeDocument(id: string): Promise<void> {
  if (store.saving) return;
  const ok = await confirmDocumentClose(id);
  if (ok) store.closeDocument(id);
}

async function closeAllDocuments(): Promise<void> {
  if (store.saving) return;
  for (const tab of [...store.docTabs]) {
    const ok = await confirmDocumentClose(tab.id);
    if (!ok) return;
  }
  store.closeAllDocuments();
  showFind.value = false;
}

async function confirmAllBeforeQuit(): Promise<boolean> {
  for (const id of store.dirtyDocumentIds()) {
    const ok = await confirmDocumentClose(id);
    if (!ok) return false;
  }
  return true;
}

async function openPath(path: string): Promise<void> {
  if (opening.value || store.loading || store.saving) return;
  if (!/\.(xlsx|xls|csv|tsv)$/i.test(path)) {
    message.warning('仅支持 xlsx / xls / csv / tsv 文件');
    return;
  }
  opening.value = true;
  try {
    await store.openWorkbook(path);
    showFind.value = false;
    store.clearFindHit();
  } catch (err) {
    void store.forgetRecent(path);
    showError('打开失败', err);
  } finally {
    opening.value = false;
  }
}

async function handleOpen(): Promise<void> {
  if (opening.value || store.loading || store.saving) return;
  try {
    const path = await pickOpenFile();
    if (path) await openPath(path);
  } catch (err) {
    showError('打开失败', err);
  }
}

function handleSaveAs(): void {
  void performSave(true);
}

function handleNew(): void {
  if (store.saving) return;
  showNewDocument.value = true;
}

function afterNewDocument(): void {
  showFind.value = false;
  store.clearFindHit();
}

function handleRenameFile(): void {
  if (!store.workbook) return;
  store.openDialog('rename-file');
}

function handleRenameDocument(id: string): void {
  store.activateDocument(id);
  handleRenameFile();
}

function quitApp(): void {
  if (!isTauri()) return;
  void getCurrentWindow().close();
}

function handleBackup(): void {
  if (!store.workbook) return;
  showBackup.value = true;
}

async function loadBackups(): Promise<BackupEntry[]> {
  return store.backupsForCurrent();
}

function handleRestore(entry: BackupEntry): void {
  const wb = store.workbook;
  if (!wb) return;
  dialog.warning({
    title: '恢复备份',
    content: `将用所选备份覆盖「${wb.fileName}」，然后重新加载文件。恢复前会为当前文件再做一份安全备份；尚未保存的修改会丢失。`,
    positiveText: '恢复并重新加载',
    negativeText: '取消',
    onPositiveClick: async () => {
      try {
        await store.restoreBackupAndReload(entry.id);
        showBackup.value = false;
        showFind.value = false;
        message.success('已恢复备份并重新加载');
      } catch (err) {
        showError('恢复失败', err);
      }
    },
  });
}

function openFind(): void {
  if (!store.workbook) return;
  showFind.value = true;
  findSeq.value += 1;
}

/** 「查找」按钮：打开后再次点击收起，与 Excel 的查找窗格一致 */
function toggleFind(): void {
  if (!store.workbook) return;
  if (showFind.value) {
    showFind.value = false;
    store.clearFindHit();
    return;
  }
  openFind();
}

function isEditingTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  const tag = target.tagName.toLowerCase();
  return tag === 'input' || tag === 'textarea' || tag === 'select' || target.isContentEditable;
}

function onGlobalKeydown(event: KeyboardEvent): void {
  const mod = event.metaKey || event.ctrlKey;
  if (!mod || event.altKey) return;
  const key = event.key.toLowerCase();

  if (key === 'n') {
    if (isEditingTarget(event.target)) return;
    event.preventDefault();
    handleNew();
    return;
  }
  if (key === 'w') {
    event.preventDefault();
    if (store.activeDocId) void closeDocument(store.activeDocId);
    return;
  }
  if (key === 'o') {
    event.preventDefault();
    void handleOpen();
    return;
  }
  if (key === 's') {
    if (!store.workbook || store.saving) return;
    event.preventDefault();
    if (event.shiftKey) handleSaveAs();
    else void performSave(false);
    return;
  }
  if (key === 'f') {
    if (!store.workbook) return;
    event.preventDefault();
    // ⌘F 与「查找」按钮一致：未打开时打开，已打开时收起
    toggleFind();
    return;
  }
  if (key === 'b' || key === 'i' || key === 'u') {
    if (anyDialogOpen.value || isEditingTarget(event.target)) return;
    if (!store.workbook || !store.selection || !store.canEdit) return;
    event.preventDefault();
    store.toggleStyleFacet(key === 'b' ? 'bold' : key === 'i' ? 'italic' : 'underline');
    return;
  }
  if ((key === '=' || key === '+') && !event.shiftKey && !isEditingTarget(event.target)) {
    if (!store.workbook) return;
    event.preventDefault();
    store.zoomIn();
    return;
  }
  if (key === '+' && !isEditingTarget(event.target)) {
    if (!store.workbook) return;
    event.preventDefault();
    store.zoomIn();
    return;
  }
  if (key === '-' && !isEditingTarget(event.target)) {
    if (!store.workbook) return;
    event.preventDefault();
    store.zoomOut();
    return;
  }
  if (key === '0' && !isEditingTarget(event.target)) {
    if (!store.workbook) return;
    event.preventDefault();
    store.resetZoom();
    return;
  }
  if (anyDialogOpen.value) return;
  if (key === '1' && !event.shiftKey && !isEditingTarget(event.target)) {
    if (!store.workbook || !store.selection) return;
    event.preventDefault();
    store.openFormatDialog();
    return;
  }
  if (key === 'z' && !isEditingTarget(event.target)) {
    if (!store.workbook) return;
    event.preventDefault();
    if (event.shiftKey) store.redo();
    else store.undo();
    return;
  }
  if (key === 'y' && !event.shiftKey && !isEditingTarget(event.target)) {
    if (!store.workbook) return;
    event.preventDefault();
    store.redo();
  }
}

function firstSupportedPath(paths: string[]): string | null {
  return paths.find((p) => /\.(xlsx|xls|csv|tsv)$/i.test(p)) ?? null;
}

async function setupTauri(): Promise<void> {
  await store.initRecent();
  if (!isTauri()) return;

  const win = getCurrentWindow();
  try {
    unlisteners.push(
      await win.onCloseRequested(async (event) => {
        if (!store.docTabs.length) return;
        if (!store.dirtyDocumentIds().length) return;
        event.preventDefault();
        const ok = await confirmAllBeforeQuit();
        if (ok) {
          try {
            await win.destroy();
          } catch {
            // 窗口可能已关闭
          }
        }
      }),
    );
  } catch {
    // 关闭保护失败不影响正常使用
  }

  try {
    unlisteners.push(
      await listen<string>('open-file', (event) => {
        if (typeof event.payload === 'string' && event.payload) void openPath(event.payload);
      }),
    );
  } catch {
    // 事件监听失败不影响正常使用
  }

  try {
    unlisteners.push(
      await listen<string>('menu-action', (event) => {
        if (anyDialogOpen.value) return;
        switch (event.payload) {
          case 'new':
            handleNew();
            break;
          case 'open':
            void handleOpen();
            break;
          case 'save':
            if (store.workbook && !store.saving) void performSave(false);
            break;
          case 'save-as':
            if (store.workbook && !store.saving) handleSaveAs();
            break;
          case 'rename':
            handleRenameFile();
            break;
          case 'close':
            if (store.activeDocId) void closeDocument(store.activeDocId);
            break;
          case 'close-all':
            void closeAllDocuments();
            break;
          case 'undo':
            if (store.workbook) store.undo();
            break;
          case 'redo':
            if (store.workbook) store.redo();
            break;
          case 'find':
            openFind();
            break;
          case 'about':
            showAbout.value = true;
            break;
        }
      }),
    );
  } catch {
    // 菜单事件监听失败不影响快捷键
  }

  try {
    unlisteners.push(
      await listen('menu-quit', () => {
        if (store.saving) return;
        // 走窗口关闭流程，未保存时由 onCloseRequested 弹出确认
        void getCurrentWindow().close();
      }),
    );
  } catch {
    // 忽略
  }

  try {
    unlisteners.push(
      await getCurrentWebview().onDragDropEvent((event) => {
        const payload = event.payload;
        if (payload.type === 'enter' || payload.type === 'over') {
          dragging.value = true;
        } else if (payload.type === 'leave') {
          dragging.value = false;
        } else if (payload.type === 'drop') {
          dragging.value = false;
          const path = firstSupportedPath(payload.paths);
          if (path) void openPath(path);
          else if (payload.paths.length) message.warning('仅支持 xlsx / xls / csv / tsv 文件');
        }
      }),
    );
  } catch {
    // 拖放不可用（例如非桌面环境）
  }

  try {
    const pending = await takePendingOpens();
    const path = firstSupportedPath(pending);
    if (path) await openPath(path);
  } catch {
    // 冷启动待打开文件读取失败时忽略
  }
}

watch(
  () => store.title,
  (title) => {
    document.title = title;
    if (isTauri()) {
      void getCurrentWindow().setTitle(title).catch(() => undefined);
    }
  },
  { immediate: true },
);

onMounted(() => {
  document.addEventListener('keydown', onGlobalKeydown, true);
  void setupTauri();
  // 不阻塞启动；给文件打开/窗口初始化留一点时间再静默检查
  autoCheckTimer = window.setTimeout(() => {
    void updater.autoCheck();
  }, 2500);
});

onBeforeUnmount(() => {
  document.removeEventListener('keydown', onGlobalKeydown, true);
  if (autoCheckTimer != null) window.clearTimeout(autoCheckTimer);
  for (const unlisten of unlisteners.splice(0)) {
    try {
      unlisten();
    } catch {
      // 忽略
    }
  }
});
</script>

<template>
  <div class="app-shell">
    <StartPage
      v-if="!store.workbook"
      @new="handleNew"
      @open="handleOpen"
      @open-path="openPath"
      @forget="store.forgetRecent"
    />

    <div v-else class="workspace">
      <DocumentTabs
        @new="handleNew"
        @close="closeDocument"
        @rename="handleRenameDocument"
        @close-all="closeAllDocuments"
      />
      <Ribbon
        :find-active="showFind"
        @new="handleNew"
        @open="handleOpen"
        @open-path="openPath"
        @save="performSave(false)"
        @save-as="handleSaveAs"
        @rename="handleRenameFile"
        @close="store.activeDocId && closeDocument(store.activeDocId)"
        @close-all="closeAllDocuments"
        @backup="handleBackup"
        @about="showAbout = true"
        @quit="quitApp"
        @find="toggleFind"
      />

      <div v-if="store.hasLossyRisk" class="banner banner--warn">
        <span class="banner__icon">!</span>
        <span class="banner__text">
          原文件包含 {{ store.workbook?.lossyFeatures.join('、') }}，覆盖保存会在新文件中丢失这些内容。
          建议另存为副本。
        </span>
        <n-button size="tiny" type="warning" secondary @click="handleSaveAs">另存为</n-button>
      </div>

      <div v-if="store.viewActive" class="banner banner--view">
        <span class="banner__icon">↕</span>
        <span class="banner__text">
          排序/筛选仅影响查看，保存时保持原行顺序与全部内容；此时行列和工作表结构操作已禁用。
        </span>
      </div>

      <FilterBar />

      <FindBar v-if="showFind" :focus-seq="findSeq" @close="showFind = false" />

      <FormulaBar />
      <GridHost />
      <SheetTabs />
      <StatusBar />
    </div>

    <div v-if="store.loading || store.saving" class="loading-mask">
      <n-spin size="small" />
      <div class="loading-text">{{ store.loadingText || '处理中…' }}</div>
    </div>

    <div v-if="dragging" class="drop-overlay">
      <div class="drop-overlay__card">松开以打开表格文件</div>
    </div>

    <AppDialogs />

    <NewDocumentDialog v-model:show="showNewDocument" @created="afterNewDocument" />

    <UnsavedDialog
      :show="unsavedShow"
      :file-name="store.workbook?.fileName ?? ''"
      @save="decideUnsaved('save')"
      @discard="decideUnsaved('discard')"
      @cancel="decideUnsaved('cancel')"
    />

    <SaveOptionsDialog
      :show="saveOptionsShow"
      :file-name="store.workbook?.fileName ?? ''"
      :reasons="saveOptionsReasons"
      @copy="decideSaveOptions('copy')"
      @overwrite="decideSaveOptions('overwrite')"
      @cancel="decideSaveOptions('cancel')"
    />

    <BackupDialog
      v-model:show="showBackup"
      :load="loadBackups"
      @restore="handleRestore"
    />

    <AboutDialog v-model:show="showAbout" />
    <UpdateDialog />
  </div>
</template>