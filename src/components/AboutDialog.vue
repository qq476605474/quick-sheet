<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import { NButton, NModal, NTag } from 'naive-ui';
import { appVersion, isTauri, openExternal } from '../lib/bridge';
import { useUpdater } from '../lib/updater';

const props = defineProps<{ show: boolean }>();
const emit = defineEmits<{ 'update:show': [value: boolean] }>();

const version = ref(__APP_VERSION__);
const updater = useUpdater();
const updatePhase = updater.phase;
const latest = updater.available;
const ignoredVersion = updater.ignoredVersion;
const checkingUpdates = updater.checking;

const checkError = computed(() =>
  updater.lastCheckManual.value && updatePhase.value === 'error' ? updater.error.value : '',
);
const ignoredLatest = computed(
  () => !!latest.value && ignoredVersion.value === latest.value.version,
);

watch(
  () => props.show,
  async (show) => {
    if (!show) return;
    version.value = __APP_VERSION__;
    if (!isTauri()) return;
    try {
      version.value = await appVersion();
    } catch {
      // 保留构建时的版本号
    }
  },
);

async function checkUpdates(): Promise<void> {
  const found = await updater.manualCheck();
  if (found) {
    // 手动检查发现新版：收起关于，交给全局更新提示窗
    emit('update:show', false);
  }
}

function showUpdate(): void {
  updater.openPrompt();
  emit('update:show', false);
}

const shortcuts = [
  ['⌘ / Ctrl + N', '新建文档'],
  ['⌘ / Ctrl + O', '打开文件'],
  ['⌘ / Ctrl + S', '保存'],
  ['⌘ / Ctrl + Shift + S', '另存为'],
  ['⌘ / Ctrl + W', '关闭当前文档'],
  ['⌘ / Ctrl + Z', '撤销'],
  ['⌘ / Ctrl + Shift + Z', '重做'],
  ['⌘ / Ctrl + F', '查找 / 收起查找'],
  ['⌘ / Ctrl + 1', '设置单元格格式'],
  ['⌘ / Ctrl + + / -', '放大 / 缩小'],
  ['⌘ / Ctrl + 0', '恢复 100%'],
  ['⌘ / Ctrl + 滚轮', '以指针为中心缩放'],
];

const GITHUB_AUTHOR = 'https://github.com/qq476605474';
const GITHUB_REPO = 'https://github.com/qq476605474/quick-sheet';
const BILIBILI = 'https://space.bilibili.com/29222259';
</script>

<template>
  <n-modal
    :show="props.show"
    preset="card"
    title="关于轻表 QuickSheet"
    :style="{ width: '560px' }"
    @update:show="emit('update:show', $event)"
  >
    <div
      class="dialog-body"
      :style="{ maxHeight: 'min(62vh, 560px)', overflowY: 'auto', paddingRight: '6px' }"
    >
      <div style="display: flex; align-items: center; gap: 10px">
        <span style="font-size: 17px; font-weight: 600">轻表 QuickSheet</span>
        <n-tag size="small" :bordered="false">v{{ version }}</n-tag>
      </div>
      <div class="dialog-note">
        这是一款轻量表格工具，用于表格的简单查看与编辑。可以打开常见的表格文件，
        完成日常的浏览、查找、修改内容、常用格式与简单公式等操作；
        如果需要图表、透视表、宏、条件格式等更复杂的高级功能，请使用 Excel。
      </div>

      <section>
        <h3 class="start-section__title">版本与更新</h3>
        <div class="about-update-row">
          <span>当前版本 <strong>v{{ version }}</strong></span>
          <n-button size="small" :loading="checkingUpdates" @click="checkUpdates">
            检查更新
          </n-button>
        </div>
        <div v-if="updatePhase === 'up-to-date'" class="about-update-status">
          已是最新版本。
        </div>
        <div v-else-if="latest && updatePhase === 'available'" class="about-update-status">
          发现新版本 <strong>v{{ latest.version }}</strong>。
          <span v-if="ignoredLatest" style="color: #b45309">（已忽略此版本，仍可手动更新）</span>
          <n-button size="tiny" type="primary" secondary style="margin-left: 8px" @click="showUpdate">
            查看更新
          </n-button>
        </div>
        <div v-if="checkError" class="about-update-error">检查失败：{{ checkError }}</div>
        <div class="dialog-note">
          应用启动后会自动在后台检查新版本；有更新时会提示，但不会强制安装。
          选择「忽略当前版本」后，同一版本不再自动提醒；发布更新的版本后会再次提醒，也可以随时在这里手动检查。
        </div>
      </section>

      <section>
        <h3 class="start-section__title">支持的文件格式</h3>
        <ul class="about-list">
          <li><strong>.xlsx</strong>（Excel 2007 及以上）：支持查看、编辑和原位保存。</li>
          <li><strong>.xls</strong>（Excel 97–2003）：支持查看、编辑和原位保存；保存时会重建工作簿，仅保留值、数字格式、合并和列宽，字体/填充/边框/行高等格式与保护无法写入，覆盖前会自动备份。</li>
          <li><strong>.csv / .tsv</strong>：按原分隔符、换行风格与编码写回；只处理当前工作表，不支持隐藏和保护。</li>
        </ul>
      </section>

      <section>
        <h3 class="start-section__title">主要功能</h3>
        <ul class="about-list">
          <li>单窗口多文档标签：同时打开多个表格，支持新建、切换、关闭、关闭全部与文件重命名。</li>
          <li>单元格编辑、复制/剪切/粘贴、选择性粘贴、撤销/重做，以及带命中高亮的查找（⌘F）。</li>
          <li>字体、填充、四边边框、对齐、数字格式、合并单元格、格式刷和清除格式。</li>
          <li>插入/删除行列与单元格、调整行高列宽；工作表可新建、重命名、移动、复制、隐藏和保护。</li>
          <li>排序与筛选只影响查看，保存时保持原行顺序与全部内容。</li>
          <li>常用公式（SUM、AVERAGE、MAX、MIN、IF、ROUND 等）在应用内计算，保存时同时写入公式与结果。</li>
        </ul>
      </section>

      <section>
        <h3 class="start-section__title">关于图表等高级内容</h3>
        <div class="dialog-note">
          本工具不提供图表、透视表、图片、VBA 宏、切片器、外部链接等内容的查看或编辑。
          原文件中存在这些内容时，打开后会给出提示，保存前会再次确认，并默认建议另存为副本。
          需要处理它们时，请使用 Excel。
        </div>
      </section>

      <section>
        <h3 class="start-section__title">保真边界</h3>
        <ul class="about-list">
          <li>纯单元格修改：通过补丁写回，尽量保留原有样式、数字格式、合并、列宽、公式、批注等内容。</li>
          <li>插入/删除行列或新建工作表：受影响的工作表会按当前模型重建，条件格式、数据验证、批注、表格对象等高级内容可能丢失，保存前会提示。</li>
          <li>图表、透视表、图片、VBA、切片器、外部链接：无法写回新文件，保存前会警示，默认引导另存为副本。</li>
          <li>排序/筛选仅影响查看，保存时保持原行顺序与全部行，绝不写回文件。</li>
          <li>旧版 .xls 可原位保存，但每次保存会按当前内容重建工作簿：只保留值、数字格式、合并和列宽，样式/行高/公式/保护无法写回；覆盖前自动备份。</li>
          <li>暂不支持打开带密码或加密的 Office 文件，以及 .ods 等其他格式。</li>
        </ul>
      </section>

      <section>
        <h3 class="start-section__title">快捷键</h3>
        <div style="display: grid; grid-template-columns: 200px 1fr; row-gap: 4px; font-size: 12.5px; color: #4b5563">
          <template v-for="[key, label] in shortcuts" :key="key">
            <span style="font-family: ui-monospace, monospace">{{ key }}</span>
            <span>{{ label }}</span>
          </template>
        </div>
      </section>

      <section>
        <h3 class="start-section__title">数据安全</h3>
        <div class="dialog-note">
          保存采用「先备份、再原子写入」：每次覆盖保存前自动备份原文件，备份失败会中止保存；
          写入使用同目录临时文件 + fsync + rename，避免中途断电损坏文件。
          备份保存在应用数据目录，每个文件保留最近 10 份，可通过「文件 → 历史备份…」查看和恢复；
          恢复前会再为当前文件做一份安全备份。
        </div>
      </section>

      <section>
        <h3 class="start-section__title">作者</h3>
        <div class="dialog-note">
          作者：<strong>qq476605474</strong><br />
          用着有问题，或者想要什么功能，欢迎到 GitHub 提 issue；也欢迎来 B 站看看。
        </div>
        <div style="display: flex; flex-wrap: wrap; gap: 8px">
          <n-button size="small" type="primary" secondary @click="openExternal(GITHUB_REPO)">
            GitHub 项目主页
          </n-button>
          <n-button size="small" secondary @click="openExternal(GITHUB_AUTHOR)">作者 GitHub</n-button>
          <n-button size="small" secondary @click="openExternal(BILIBILI)">B 站</n-button>
        </div>
      </section>
    </div>
    <template #footer>
      <div style="display: flex; justify-content: space-between; align-items: center; gap: 12px">
        <span style="color: #9ca3af; font-size: 11.5px">© 2026 qq476605474 · MIT License</span>
        <n-button type="primary" @click="emit('update:show', false)">知道了</n-button>
      </div>
    </template>
  </n-modal>
</template>

<style scoped>
.about-update-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 8px 10px;
  border: 1px solid #e5e7eb;
  border-radius: 8px;
  background: #f9fafb;
}
.about-update-status {
  margin-top: 8px;
  color: #374151;
  font-size: 12.5px;
}
.about-update-error {
  margin-top: 8px;
  color: #b91c1c;
  font-size: 12.5px;
}
</style>