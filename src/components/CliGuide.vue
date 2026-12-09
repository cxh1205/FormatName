<script setup lang="ts">
/**
 * 设置页里的「命令行 fmn」区块（仅桌面端显示）。
 *
 * 只做**引导**：显示状态、给出下载链接与安装命令、复制命令、重新检测。
 * 不做静默下载与自动安装（避免引入网络与权限复杂度）。
 *
 * 能力位由引擎给出（`capabilities.cliGuide`），网页端不渲染这个区块。
 */

import { ref } from 'vue'

import { engine } from '../engine'
import { EngineError, type CliStatus } from '../engine/contract'
import { copyText } from '../engine/shared/clipboard'
import { useI18n } from '../i18n'
import { useMessages } from '../i18n/messages'

const { t } = useI18n()
const { messageOf } = useMessages()

const status = ref<CliStatus | null>(null)
const checking = ref(false)
const copied = ref(false)
const error = ref<string | null>(null)

/** 重新检测已安装的桌面版。 */
async function detect(): Promise<void> {
  checking.value = true
  error.value = null
  try {
    status.value = await engine.cliStatus()
  } catch (err) {
    error.value =
      err instanceof EngineError ? messageOf('error', err.code) : String(err)
  } finally {
    checking.value = false
  }
}

/** 复制安装命令。 */
async function copyInstall(): Promise<void> {
  const hints = status.value?.installHint ?? []
  if (hints.length === 0) return
  try {
    await copyText(hints.join('\n'))
    copied.value = true
    window.setTimeout(() => {
      copied.value = false
    }, 2000)
  } catch {
    // 复制失败时保持按钮原状，用户也可以手动选中命令
  }
}

/** 打开下载链接（用户显式动作）。 */
async function openDownload(): Promise<void> {
  const url = status.value?.downloadUrl
  if (!url) return
  await engine.openUrl(url)
}

/** 打开 Release 页面（用户显式动作）。 */
async function openRelease(): Promise<void> {
  const url = status.value?.releaseUrl
  if (!url) return
  await engine.openUrl(url)
}

void detect()
</script>

<template>
  <div class="settings-group">
    <p class="settings-label">{{ t('命令行 fmn') }}</p>

    <p class="settings-note faint">
      <template v-if="error">{{ t('检测失败：{message}', { message: error }) }}</template>
      <template v-else-if="checking">{{ t('正在检测…') }}</template>
      <template v-else-if="status?.found">
        {{ t('已安装桌面版：{version}', { version: status.version ?? t('未知版本') }) }}
      </template>
      <template v-else>{{ t('没有检测到已安装的 FormatName 桌面版。') }}</template>
    </p>

    <div class="settings-row">
      <button type="button" class="btn btn-sm" @click="openDownload">{{ t('下载 fmn') }}</button>
      <button type="button" class="btn btn-ghost btn-sm" @click="openRelease">
        {{ t('打开发布页') }}
      </button>
      <button type="button" class="btn btn-ghost btn-sm" @click="copyInstall">
        {{ copied ? t('已复制') : t('复制安装命令') }}
      </button>
      <button type="button" class="btn btn-ghost btn-sm" :disabled="checking" @click="detect">
        {{ t('重新检测') }}
      </button>
    </div>

    <ul class="hints faint tiny">
      <li v-for="(hint, index) in status?.installHint ?? []" :key="index">{{ t(hint) }}</li>
    </ul>
  </div>
</template>

<style scoped>
.hints {
  margin: 0;
  padding-left: 1.1em;
  display: flex;
  flex-direction: column;
  gap: 2px;
}
</style>
