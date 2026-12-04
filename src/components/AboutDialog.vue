<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import { NButton, NModal, NTag, useMessage } from 'naive-ui';
import { appVersion, isTauri, openExternal } from '../lib/bridge';
import { modKey } from '../lib/platform';
import { useUpdater } from '../lib/updater';

const props = defineProps<{ show: boolean }>();
const emit = defineEmits<{ 'update:show': [value: boolean] }>();

const message = useMessage();
const version = ref(__APP_VERSION__);
const updater = useUpdater();
const updatePhase = updater.phase;
const latest = updater.available;
const checkingUpdates = updater.checking;

const updateFailed = computed(
  () => updater.lastCheckManual.value && updatePhase.value === 'error',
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
    // 打开关于时静默检查：不弹提示窗，只决定版本号后面显示「检查更新」还是「立即更新」
    void updater.aboutCheck();
  },
);

async function checkUpdates(): Promise<void> {
  const found = await updater.manualCheck();
  if (found) return;
  if (updateFailed.value) message.error(`检查失败：${updater.error.value}`);
  else if (updater.phase.value === 'up-to-date') message.success('已是最新版本');
}

function showUpdate(): void {
  updater.openPrompt();
  emit('update:show', false);
}

const shortcuts = computed(() => {
  const mod = modKey;
  return [
    [`${mod} + N`, '新建文档'],
    [`${mod} + O`, '打开文件'],
    [`${mod} + S`, '保存'],
    [`${mod} + Shift + S`, '另存为'],
    [`${mod} + W`, '关闭当前文档'],
    [`${mod} + Z`, '撤销'],
    [`${mod} + Shift + Z`, '重做'],
    [`${mod} + F`, '查找 / 收起查找'],
    [`${mod} + 1`, '设置单元格格式'],
    [`${mod} + + / -`, '放大 / 缩小'],
    [`${mod} + 0`, '恢复 100%'],
    [`${mod} + 滚轮`, '以指针为中心缩放'],
  ];
});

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
      <div class="about-title-row">
        <span class="about-title">轻表 QuickSheet</span>
        <n-tag size="small" :bordered="false">v{{ version }}</n-tag>
        <n-button
          v-if="!latest"
          size="tiny"
          quaternary
          circle
          :loading="checkingUpdates"
          title="检查更新"
          aria-label="检查更新"
          @click="checkUpdates"
        >
          <template #icon>
            <svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true">
              <path
                d="M13.2 8A5.2 5.2 0 1 1 8 2.8c1.5 0 2.9.64 3.86 1.66"
                fill="none"
                stroke="currentColor"
                stroke-width="1.5"
                stroke-linecap="round"
              />
              <path
                d="M12.2 2.2v2.6h-2.6"
                fill="none"
                stroke="currentColor"
                stroke-width="1.5"
                stroke-linecap="round"
                stroke-linejoin="round"
              />
            </svg>
          </template>
        </n-button>
        <n-button v-else size="tiny" type="primary" secondary @click="showUpdate">
          立即更新
        </n-button>
      </div>
      <div class="dialog-note">
        这是一款轻量表格工具，用于表格的简单查看与编辑。可以打开常见的表格文件，
        完成日常的浏览、查找、修改内容、常用格式与简单公式等操作；
        如果需要图表、透视表、宏、条件格式等更复杂的高级功能，请使用 Excel。
      </div>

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
          <li>单元格编辑、复制/剪切/粘贴、选择性粘贴、撤销/重做，以及带命中高亮的查找（{{ modKey }}+F）。</li>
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
.about-title-row {
  display: flex;
  align-items: center;
  gap: 10px;
}
.about-title {
  font-size: 17px;
  font-weight: 600;
}
</style>