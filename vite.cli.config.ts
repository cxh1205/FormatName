import { defineConfig } from 'vite'

/**
 * 仅用于把 fmn 打包成单文件 CommonJS，供 Node SEA 注入。
 * 不参与 GUI 构建（GUI 用 vite.config.ts）。
 */
export default defineConfig({
  publicDir: false,
  build: {
    ssr: 'src/cli/index.ts',
    outDir: 'build',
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
