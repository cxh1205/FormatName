#!/usr/bin/env node
/**
 * fmn 启动器（ESM 入口）。
 *
 * 真正的逻辑编译在 cli-dist/cli/index.js（CommonJS）。本文件依赖根 package.json 的
 * "type": "module"，Node 会把它当 ESM 处理，再 import 下面这个 CommonJS 产物并执行。
 */

import '../cli-dist/cli/index.js'
