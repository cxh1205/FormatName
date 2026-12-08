import { createApp } from 'vue'
import './styles/tokens.css'
import './styles/global.css'
import App from './App.vue'
import { initializeWorkflow } from './composables/useWorkflow'
import { detectOS } from './engine/shared/platform'
import { resolvePlatform } from './engine/desktop/window'

createApp(App).mount('#app')

// 恢复上次的进度与页面状态：Web 端读 localStorage，桌面端读状态文件。
void initializeWorkflow()

// 桌面端取真实平台回填，避免 WebView 的 UA 判断失真；Web 端保持 UA 推断。
void resolvePlatform(detectOS())
