import { createApp } from 'vue'
import './styles/tokens.css'
import './styles/global.css'
import App from './App.vue'
import { resolvePlatform } from './lib/backend'

createApp(App).mount('#app')

// 桌面端取真实平台回填，避免 WebView 的 UA 判断失真；Web 端保持 UA 推断。
void resolvePlatform()
