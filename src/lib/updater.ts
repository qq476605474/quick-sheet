/**
 * 应用内更新控制器。
 *
 * 全局只保留一份状态：启动时的静默检查、关于弹窗里的手动检查、更新提示窗
 * 都读写同一个实例，避免两处各自检查、各自弹窗。
 *
 * 产品规则：
 * - 启动后异步检查，不阻塞使用；
 * - 自动检查失败保持安静，手动检查才展示错误；
 * - 「稍后更新」只关掉这一次，「忽略当前版本」持久化到 localStorage，
 *   远端版本号不变就不再自动打扰；手动检查仍然可以看到并安装。
 */
import { computed, ref } from 'vue';
import type { DownloadEvent, Update as TauriUpdate } from '@tauri-apps/plugin-updater';
import { isTauri } from './bridge';
import { loadIgnoredVersion, saveIgnoredVersion, shouldAutoPrompt } from './updatePrefs';

export type UpdatePhase =
  | 'idle'
  | 'checking'
  | 'up-to-date'
  | 'available'
  | 'downloading'
  | 'installing'
  | 'ready'
  | 'error';

export interface AvailableUpdate {
  currentVersion: string;
  version: string;
  date?: string;
  body?: string;
}

const phase = ref<UpdatePhase>('idle');
const available = ref<AvailableUpdate | null>(null);
const ignoredVersion = ref<string | null>(loadIgnoredVersion());
const promptVisible = ref(false);
const error = ref('');
const lastCheckManual = ref(false);
const downloadedBytes = ref(0);
const totalBytes = ref<number | null>(null);

let pluginUpdate: TauriUpdate | null = null;
let pendingCheck: Promise<boolean> | null = null;
let autoCheckStarted = false;
let installStarted = false;
let restartStarted = false;

const checking = computed(() => phase.value === 'checking');
const busy = computed(
  () => phase.value === 'downloading' || phase.value === 'installing' || phase.value === 'ready',
);
const progressPercent = computed(() => {
  const total = totalBytes.value;
  if (!total || total <= 0) return null;
  return Math.min(100, Math.round((downloadedBytes.value / total) * 100));
});

function errorText(err: unknown): string {
  const raw = err instanceof Error ? err.message : String(err);
  // 网络不可达、DNS 失败、Release 尚未发布或资产缺失时，插件都会给出偏技术的错误。
  // 用户只需要知道「暂时查不到更新」以及可以去哪手动下载。
  if (
    /valid release JSON|error sending request|failed to lookup|dns|tcp connect|connection|timed out|timeout|network|status code|HTTP \d{3}/i.test(
      raw,
    )
  ) {
    return '暂时无法获取更新信息，可能是网络无法访问 GitHub。请检查网络后重试，或到发布页手动下载安装包。';
  }
  return raw;
}

async function releaseCurrentUpdate(): Promise<void> {
  const current = pluginUpdate;
  pluginUpdate = null;
  if (!current) return;
  try {
    await current.close();
  } catch {
    // 释放失败不影响下一次检查
  }
}

async function runCheck(manual: boolean, showPrompt: boolean): Promise<boolean> {
  if (phase.value === 'downloading' || phase.value === 'installing' || phase.value === 'ready') {
    return false;
  }
  if (pendingCheck) {
    const found = await pendingCheck;
    if (showPrompt && found && available.value) promptVisible.value = true;
    return found;
  }

  lastCheckManual.value = manual;
  phase.value = 'checking';
  error.value = '';

  pendingCheck = (async () => {
    try {
      if (!isTauri()) {
        throw new Error('当前运行环境不支持应用内更新');
      }
      await releaseCurrentUpdate();
      available.value = null;
      downloadedBytes.value = 0;
      totalBytes.value = null;

      const { check } = await import('@tauri-apps/plugin-updater');
      const found = await check({ timeout: 20000 });
      if (!found) {
        phase.value = 'up-to-date';
        return false;
      }

      pluginUpdate = found;
      available.value = {
        currentVersion: found.currentVersion,
        version: found.version,
        date: found.date,
        body: found.body,
      };
      phase.value = 'available';

      const ignored = loadIgnoredVersion();
      ignoredVersion.value = ignored;
      // showPrompt=false 时只更新状态（关于弹窗据此显示按钮），不弹提示窗
      if (showPrompt && shouldAutoPrompt(found.version, ignored)) {
        promptVisible.value = true;
      }
      return true;
    } catch (err) {
      // 自动检查失败不打扰用户；手动检查把原因留在关于弹窗里
      error.value = errorText(err);
      phase.value = 'error';
      return false;
    } finally {
      pendingCheck = null;
    }
  })();

  return pendingCheck;
}

/** 启动时调用一次；失败保持安静。 */
export async function autoCheckForUpdates(): Promise<void> {
  if (autoCheckStarted) return;
  autoCheckStarted = true;
  if (!isTauri()) return;
  await runCheck(false, true);
}

/** 关于弹窗里的手动检查：只更新状态，不弹提示窗。返回是否发现新版本。 */
export async function manualCheckForUpdates(): Promise<boolean> {
  lastCheckManual.value = true;
  return runCheck(true, false);
}

/** 打开关于弹窗时的静默检查：发现新版本只让按钮变成「立即更新」。 */
export async function aboutCheckForUpdates(): Promise<boolean> {
  return runCheck(false, false);
}

/** 下载并安装；成功后自动重启。 */
export async function installUpdate(): Promise<void> {
  if (!pluginUpdate || installStarted) return;
  if (phase.value !== 'available' && phase.value !== 'error') return;
  if (promptVisible.value === false) promptVisible.value = true;

  installStarted = true;
  phase.value = 'downloading';
  error.value = '';
  downloadedBytes.value = 0;
  totalBytes.value = null;

  try {
    await pluginUpdate.downloadAndInstall((event: DownloadEvent) => {
      if (event.event === 'Started') {
        totalBytes.value = event.data.contentLength ?? null;
        downloadedBytes.value = 0;
      } else if (event.event === 'Progress') {
        downloadedBytes.value += event.data.chunkLength;
      } else if (event.event === 'Finished') {
        if (totalBytes.value) downloadedBytes.value = totalBytes.value;
        phase.value = 'installing';
      }
    });

    phase.value = 'ready';
    // 留一点时间让「更新已安装」显示出来，再交给系统重启
    window.setTimeout(() => {
      if (phase.value === 'ready') void restartApp();
    }, 1200);
  } catch (err) {
    error.value = errorText(err);
    phase.value = 'error';
  } finally {
    installStarted = false;
  }
}

/** 立即重启应用。自动重启失败时，弹窗会保留一个手动按钮。 */
export async function restartApp(): Promise<void> {
  if (restartStarted) return;
  restartStarted = true;
  try {
    const { relaunch } = await import('@tauri-apps/plugin-process');
    await relaunch();
  } catch (err) {
    error.value = `更新已安装，但自动重启失败：${errorText(err)}。请手动关闭并重新打开应用。`;
    phase.value = 'ready';
  } finally {
    restartStarted = false;
  }
}

/** 忽略当前远端版本：之后同一版本不再自动弹窗。 */
export function ignoreUpdate(): void {
  const version = available.value?.version;
  if (!version) return;
  saveIgnoredVersion(version);
  ignoredVersion.value = version;
  promptVisible.value = false;
}

/** 只关闭这一次提示，下次启动照常检查。 */
export function remindLater(): void {
  promptVisible.value = false;
}

export function openUpdatePrompt(): void {
  if (available.value) promptVisible.value = true;
}

export function useUpdater() {
  return {
    phase,
    available,
    ignoredVersion,
    promptVisible,
    error,
    lastCheckManual,
    downloadedBytes,
    totalBytes,
    checking,
    busy,
    progressPercent,
    autoCheck: autoCheckForUpdates,
    manualCheck: manualCheckForUpdates,
    aboutCheck: aboutCheckForUpdates,
    install: installUpdate,
    restart: restartApp,
    ignore: ignoreUpdate,
    later: remindLater,
    openPrompt: openUpdatePrompt,
  };
}