/**
 * fmn 入口。
 *
 * 编译成 CommonJS 后由 bin/fmn.js 或安装器生成的 shim 调用；
 * 也可以直接 `node cli-dist/cli/index.js <命令>`。
 */

import { boolFlag, parseArgs, strFlag } from './args'
import { COMMANDS, hasCommand } from './commands'
import { loadContext } from './context'
import { helpText } from './help'
import type { RunOptions } from './types'

function main(): void {
  const parsed = parseArgs(process.argv.slice(2))
  const opts: RunOptions = {
    json: boolFlag(parsed, 'json'),
    configPath: strFlag(parsed, 'config'),
    folder: strFlag(parsed, 'folder'),
  }

  if (parsed.help) {
    process.stdout.write(helpText(parsed.command) + '\n')
    return
  }

  if (parsed.command === '') {
    process.stdout.write(helpText() + '\n')
    return
  }

  if (!hasCommand(parsed.command)) {
    process.stderr.write(`fmn: 未知命令「${parsed.command}」\n\n`)
    process.stdout.write(helpText() + '\n')
    process.exit(1)
  }

  const ctx = loadContext(opts)
  Promise.resolve(COMMANDS[parsed.command](ctx, parsed)).catch((error: unknown) => {
    const message = error instanceof Error ? error.message : String(error)
    if (opts.json) {
      process.stdout.write(JSON.stringify({ ok: false, error: message }, null, 2) + '\n')
    } else {
      process.stderr.write(`fmn: ${message}\n`)
    }
    process.exit(1)
  })
}

main()
