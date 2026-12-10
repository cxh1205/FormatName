import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { defineConfig, type Plugin } from 'vite'
import vue from '@vitejs/plugin-vue'

// 版本唯一来源 = package.json.version（AGENTS.md §6）。
// 这里读一次，既注入前端常量，也填进 index.html 的占位符，避免任何地方硬编码版本号。
const packageJson = JSON.parse(
  readFileSync(fileURLToPath(new URL('./package.json', import.meta.url)), 'utf8'),
) as { version: string }
const appVersion = packageJson.version

/** 把版本号填进 index.html 的 `%APP_VERSION%` 占位符。 */
function appVersionPlugin(): Plugin {
  return {
    name: 'formatname-app-version',
    transformIndexHtml(html) {
      return html.replaceAll('%APP_VERSION%', appVersion)
    },
  }
}

// 测试相关配置在 vitest.config.ts 中，这里只保留 Web 构建所需的部分。
export default defineConfig({
  // 打包产物用相对路径：既能部署在任意子目录（GitHub Pages / 静态托管），
  // 也能被 Tauri 直接以本地文件加载。
  base: './',
  plugins: [vue(), appVersionPlugin()],
  define: {
    __APP_VERSION__: JSON.stringify(appVersion),
  },
  server: {
    // 与 src-tauri/tauri.conf.json 的 devUrl 保持一致。
    port: 5173,
    strictPort: true,
  },
})
