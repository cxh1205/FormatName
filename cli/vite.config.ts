import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vite'

const cliDir = path.dirname(fileURLToPath(import.meta.url))
const root = path.resolve(cliDir, '..')

/**
 * 仅用于把 fmn 打包成单文件 CommonJS，供 Node SEA 注入。
 * 不参与 GUI 构建（GUI 用根目录的 vite.config.ts）。
 */
export default defineConfig({
  root,
  publicDir: false,
  build: {
    ssr: 'cli/src/index.ts',
    outDir: path.join(cliDir, '.build'),
    emptyOutDir: true,
    target: 'node22',
    minify: true,
    rollupOptions: {
      output: {
        format: 'cjs',
        entryFileNames: 'fmn.cjs',
        codeSplitting: false,
      },
    },
  },
  ssr: {
    noExternal: true,
  },
})
