import { defineConfig } from 'vite'
import vue from '@vitejs/plugin-vue'

// 测试相关配置在 vitest.config.ts 中，这里只保留 Web 构建所需的部分。
export default defineConfig({
  // 打包产物用相对路径：既能部署在任意子目录（GitHub Pages / 静态托管），
  // 也能被 Tauri 直接以本地文件加载。
  base: './',
  plugins: [vue()],
  server: {
    // 与 src-tauri/tauri.conf.json 的 devUrl 保持一致。
    port: 5173,
    strictPort: true,
  },
})
