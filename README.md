<div align="center">
  <img src="public/app-icon.png" width="96" alt="FormatName" />

  <h1>FormatName</h1>

  <p><strong>从花名册到统一命名，六步完成。</strong><br />本地优先 · 可撤销 · 桌面 / 网页 / 命令行三栖</p>

  <p>
    简体中文 ·
    <a href="README.en-US.md">English</a> ·
    <a href="README.zh-TW.md">繁體中文</a>
  </p>

  <p>
    <a href="https://github.com/cxh1205/FormatName/releases/latest"><img alt="release" src="https://img.shields.io/github/v/release/cxh1205/FormatName?label=release" /></a>
    <a href="LICENSE"><img alt="license" src="https://img.shields.io/github/license/cxh1205/FormatName" /></a>
    <a href="https://github.com/cxh1205/FormatName/actions/workflows/release.yml"><img alt="release build" src="https://img.shields.io/github/actions/workflow/status/cxh1205/FormatName/release.yml?label=release%20build" /></a>
    <img alt="platforms" src="https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux%20%7C%20Web-informational" />
  </p>

  <p>
    <a href="https://cxh1205.github.io/FormatName/">🌐 打开网页版</a> ·
    <a href="https://github.com/cxh1205/FormatName/releases/latest">⬇️ 下载桌面版与 fmn</a>
  </p>
</div>

---

## 这是什么

FormatName 是一个**批量重命名工具**，专为「有一份花名册、有一堆命名混乱的作业文件」这种场景设计：
读入 Excel / CSV 花名册 → 选出用于匹配的列 → 编排新文件名格式 → 列出文件 → 把文件对应到学生 → 执行改名。

- **不猜、不联网、不上传**：只读文件名与花名册，匹配过程完全在你本机完成。
- **可撤销**：桌面端与命令行每次执行都写清单（manifest），可以一键还原。
- **三栖同一套逻辑**：桌面端与 `fmn` 命令行用 Rust 实现，网页端用 TypeScript 实现，两套实现由同一份规范与一致性测试约束。
- **状态持久**：关掉再打开会回到你上次所在的步骤；回到前面替换数据时，后续步骤自动重置。

## 六步工作流

```mermaid
flowchart LR
  S1[1 传花名册] --> S2[2 选关键词] --> S3[3 排新格式] --> S4[4 列文件名] --> S5[5 对新旧名] --> S6[6 改文件名]
  S6 -. 可回到任意步骤修改 .-> S1
```

| 步骤 | 你要做的事 | 关键细节 |
| :--- | :--- | :--- |
| 1 传花名册 | 上传 `.xlsx` / `.xls` / `.xlsm` / `.csv` / `.tsv`，或粘贴 CSV / Excel 内容 | 粘贴 Excel 时优先读 `text/html` 还原行列；可切换首行是否为表头；重名表头自动编号 |
| 2 选关键词 | 查看每列统计，勾选参与匹配的列 | 默认勾选所有无重复值的列：号码类优先、姓名类次之；短序号、日期、长文本会被跳过并说明原因 |
| 3 排新格式 | 拖拽字段与分隔符，实时预览 | 分隔符是独立元素，可重复；非法文件名字符会标红并拦截 |
| 4 列文件名 | 桌面端选择作业文件夹；网页端粘贴文件名列表或上传 `.txt` | 网页端提供各 shell 的「列出文件名」命令（含写入剪贴板） |
| 5 对新旧名 | 核对每个文件的新旧名称，手动映射或自由命名 | 默认展示全部文件、待处理置顶；重名自动加 `(1)` `(2)` |
| 6 改文件名 | 桌面端直接执行；网页端复制命令到终端 | 桌面端可撤销本次重命名；网页端提供回退命令 |

## 功能一览

| 能力 | 网页版 | 桌面版 | `fmn` 命令行 |
| :--- | :---: | :---: | :---: |
| 花名册解析（xlsx / xls / csv / tsv / 粘贴） | ✅ | ✅ | ✅ |
| 列统计与关键词推荐 | ✅ | ✅ | ✅ |
| 命名格式编排 / 模板 | ✅ | ✅ | ✅ |
| 列出目录文件 | 粘贴列表 | ✅ | ✅（支持递归、过滤、排序） |
| 文件名匹配与手动映射 | ✅ | ✅ | ✅ |
| 生成终端命令（五种 shell） | ✅ | ✅ | ✅ |
| 直接执行重命名 | — | ✅ | ✅（默认 dry-run） |
| 撤销（manifest / undo） | 回退命令 | ✅ | ✅ |
| 状态持久化 | 浏览器本地 | 程序目录 `data/` | 与桌面版共享 |
| 三语界面（简体 / 繁體 / English） | ✅ | ✅ | ✅ |
| 手机浏览器（安卓返回键优先收起弹窗） | ✅ | — | — |
| 主题色与亮 / 暗模式 | ✅ | ✅ | — |
| 内容识别插件 | — | 接口预留 | — |

## 快速开始

### 网页版（30 秒）

打开 <https://cxh1205.github.io/FormatName/>，依次走完六步即可。第 4 步把文件名粘贴进来（每行一个），
第 6 步选择你用的终端格式并复制命令，到作业文件夹里执行。

想立刻试一遍，可以先用下面这份花名册（在第 1 步选「粘贴 Excel 内容」后粘贴）：

| 姓名 | 学号 | 班级 |
| :--- | :--- | :--- |
| 张三 | 2024001 | 三班 |
| 李四 | 2024002 | 三班 |
| 王五 | 2024003 | 四班 |

再准备几个文件名（每行一个）粘贴到第 4 步：

```text
张三的作业.docx
李四 作业.pdf
2024003.txt
新建PowerPoint文档.pptx
```

### 桌面版

1. 到 [最新 Release](https://github.com/cxh1205/FormatName/releases/latest) 下载对应系统的产物（见下表）。
2. **安装版**：Windows 双击 `*-setup.exe`（安装时会询问是否保留桌面 / 开始菜单快捷方式）；macOS 打开 `.dmg` 拖入「应用程序」；Linux 用 `sudo apt install ./FormatName_*_amd64.deb`。
3. **便携版**：解压 / 直接运行即可，数据写在程序同目录的 `data/`，删除目录就等于彻底清理。

### 命令行 `fmn`

```bash
# 下载对应平台的单文件后放进 PATH（不需要安装 Node）
fmn doctor                                   # 环境自检
fmn roster 名单.xlsx                         # 第 1 步：导入花名册
fmn keywords --set 姓名,学号                 # 第 2 步：选关键词
fmn format --preset name_id                  # 第 3 步：排新格式
fmn files --folder ./作业 --recursive         # 第 4 步：列文件名
fmn map --auto                               # 第 5 步：自动匹配
fmn plan                                     # 第 6 步：只看方案（默认不改盘）
fmn run --yes                                # 确认后真正执行
fmn undo                                     # 需要时一键还原
```

## 下载

所有产物都在 [最新 Release](https://github.com/cxh1205/FormatName/releases/latest) 页面，
每个文件的 MD5 列在发布说明的表格里。
文件名里的 `<版本>` 以页面为准。

| 系统 | 安装版 | 便携版 | 命令行 |
| :--- | :--- | :--- | :--- |
| Windows 10 / 11（64 位） | `FormatName_<版本>_x64-setup.exe` | `FormatName_<版本>_x64-portable.exe` | `fmn-<版本>-windows-x86_64.exe` |
| macOS（Apple Silicon） | `FormatName_<版本>_aarch64.dmg` | `FormatName_<版本>_aarch64-portable.zip` | `fmn-<版本>-macos-aarch64` |
| macOS（Intel） | `FormatName_<版本>_x86_64.dmg` | `FormatName_<版本>_x86_64-portable.zip` | `fmn-<版本>-macos-x86_64` |
| Linux（x86_64） | `FormatName_<版本>_amd64.deb` | `FormatName_<版本>_amd64.AppImage`、`FormatName_<版本>_amd64-portable.tar.gz` | `fmn-<版本>-linux-x86_64` |
| 任意 | 网页版：<https://cxh1205.github.io/FormatName/> | — | — |

> 便携版与 `fmn` 自 v3.1.1 起随 Release 发布；更早的版本只提供安装版。
> Linux 的 `.AppImage` 体积较大（内置 WebKitGTK），下载后需要 `chmod +x`；`tar.gz` 便携包需要系统已装 WebKitGTK。
> 安装包**不包含** `fmn`，命令行需要单独下载。

## `fmn` 命令行

`fmn` 与桌面版共享同一套匹配、命名与状态契约，既能逐步行进，也能一条命令跑完。

### 安装

把下载到的单文件放进 PATH 里的任意目录即可：

```bash
# macOS / Linux
install -m 755 fmn-<版本>-macos-aarch64 /usr/local/bin/fmn

# Windows（PowerShell）
New-Item -ItemType Directory -Force "$env:LOCALAPPDATA\Programs\fmn"
Move-Item fmn-<版本>-windows-x86_64.exe "$env:LOCALAPPDATA\Programs\fmn\fmn.exe"
setx PATH "$env:PATH;$env:LOCALAPPDATA\Programs\fmn"
```

桌面版的「设置 → 命令行 fmn」会显示是否已安装、版本是否一致，并提供下载入口。

### 常用命令

```text
fmn status [--json]                     进度、阻塞原因、下一步建议、状态来源
fmn doctor [--json]                     环境自检（数据目录、安装版、PATH、skill）
fmn app [--json]                        已安装桌面版的位置、版本与数据目录

fmn roster 名单.xlsx [--sheet 1]        导入花名册（也支持 - 从标准输入读）
fmn keywords --list [--json]            列统计 + 推荐（供人或 AI 选择）
fmn keywords --set 姓名,学号            指定关键词与优先级
fmn format --preset name_id             预设：all / name_id / id_name / name / id
fmn format --custom "{姓名}-{学号}"      自定义模板
fmn files --folder ./作业 --recursive   列出文件（可 --include / --exclude / --sort）
fmn map --auto                          自动匹配并采纳可信结果
fmn map --set 报告.docx=3               手动映射：文件 = 花名册行号（0 起）
fmn map --custom 报告.docx=新名字.docx   自由命名

fmn plan [--report out.json]            只算方案（不改盘）
fmn run --dry-run                       同上（默认行为）
fmn run --yes                           真正执行，并写 manifest
fmn undo [--dry-run] [--yes]            按 manifest 还原
fmn verify                              校验目录与最近一次清单是否一致

fmn skill install [--agent claude|codex|generic]   安装供 AI 使用的 skill
fmn completion bash|zsh|fish|powershell            生成补全脚本
fmn uninstall [--dry-run] [--yes]
```

### 给脚本与 AI

- 所有命令支持 `--json`，输出统一信封：`{ "ok": true, "data": …, "meta": { "version", "stateSource", "dataDir" } }`；出错时为 `{ "ok": false, "error": { "code", "message", "hint" } }`。
- 退出码：`0` 成功、`1` 一般错误、`2` 用法错误、`3` 状态未就绪、`4` 计划含问题、`5` 执行部分失败、`6` 锁或权限、`7` 目标不存在、`8` 状态冲突。
- `fmn skill install` 会把 `SKILL.md` 与参考文档一起装到常见 agent 的 skills 目录；`fmn skill doctor` 校验安装结果与版本漂移。

### 安全约定

- **默认不改盘**：`plan` / `run` 默认只输出方案，只有 `--yes` 才真正改名。
- **可回退**：每次执行写 `rename-manifest-<时间戳>.json`，`fmn undo` 据此还原；目标已存在时拒绝覆盖。
- **两阶段改名**：先改临时名再改目标名，`a → b`、`b → a` 互换也不会互相覆盖。
- **不越界**：文件名必须是单段，拒绝路径穿越；不联网、不读文件内容、不删除你的文件。

### 与桌面版共享状态

如果系统里装了桌面版，`fmn` 会自动找到它的安装路径并复用同一份状态文件：在命令行里导入的花名册、选好的关键词与格式，打开桌面版就能接着用（反之亦然）。

```bash
fmn app            # 看探测到的安装版与数据目录
fmn --isolated …   # 这次不想动桌面版的状态
fmn --data-dir …   # 显式指定数据目录
```

## 数据与隐私

- **不收集、不上传**：FormatName 不发起任何后台网络请求（唯一的联网动作是你主动点击「下载 fmn」或打开 Release 链接）。
- **桌面端**：状态写在程序所在目录的 `data/`（便携版与安装版一致），删掉程序目录即可一次清干净；目录不可写时自动回退到系统标准路径。
- **网页端**：状态（含花名册内容）保存在浏览器 `localStorage`，刷新或重开页面都能接着做。
- **只读文件名**：匹配完全基于文件名与花名册，不读取文件内容。

## 架构概览

```
前端（Vue 3） ── engine 契约 ──┬─ Web 引擎  → packages/core-ts（TypeScript 纯逻辑）
                              └─ 桌面引擎  → Tauri IPC → crates/core + crates/platform（Rust）
命令行 fmn ────────────────────────────────→ crates/core + crates/platform（Rust）
```

- **一套契约**：`src/engine/contract.ts` 定义前端能用的全部领域能力，组件与 composables 只依赖它。
- **两套引擎**：桌面端与命令行用 Rust（原生、小体积、直接操作文件系统）；网页端用 TypeScript（浏览器限制）。
- **行为一致**：规则写在 `spec/`，两端测试读同一份一致性夹具（`spec/conformance`），任何一侧漏实现都会让 CI 失败。
- **外壳很薄**：Tauri 命令只做参数转换，CLI 只做参数解析与输出，领域逻辑全部在 `core`。

## 已知限制与常见问题

| 问题 | 说明 |
| :--- | :--- |
| 网页版能直接改名吗？ | 不能。浏览器不允许网页改本地文件，网页端输出可粘贴执行的终端命令（支持 PowerShell / CMD / Git Bash / macOS Bash / Linux Bash）。 |
| 网页版能列目录吗？ | 不能。请用第 4 步给出的命令列出文件名后粘贴回来。 |
| 支持按文件内容识别吗？ | 目前只做文件名匹配。内容识别接口已预留，尚未实现。 |
| 提示「未知开发者」？ | 安装包尚未签名。macOS：右键 → 打开，或 `xattr -dr com.apple.quarantine /Applications/FormatName.app`；Windows：SmartScreen → 更多信息 → 仍要运行。 |
| 便携版和安装版有什么区别？ | 逻辑完全一致，区别只在分发方式与卸载方式；两者都把数据写在程序目录的 `data/`。 |
| `fmn` 需要 Node 吗？ | 不需要，它是原生单文件可执行程序。 |

## 贡献

欢迎任何形式的贡献：报问题、提建议、补文档、写代码。

1. **报问题**：附上系统、版本、复现步骤；桌面端请附 `data/` 下的日志，命令行请附 `fmn doctor --json` 输出。
2. **提建议**：先开 issue 讨论，避免直接写一大段实现。
3. **提交 PR**：
   - Fork 后从 `master` 切分支，一次 PR 只做一件事；
   - 提交信息使用中文，格式 `<type>: <中文描述>`（详见 [AGENTS.md](AGENTS.md) 第 12 节）；
   - 改动领域规则时，先改 `spec/` 与一致性夹具，再改两端实现；
   - 新增界面文案请同时补简体中文 / 繁體中文 / English 三份；
   - 同步更新 README（三种语言）。
4. **本地必跑检查**：

   ```bash
   pnpm install
   pnpm test:run && pnpm build
   pnpm parity                       # 两端一致性
   cargo test --workspace && cargo clippy --workspace -- -D warnings
   ```

5. **不会合并的改动**：引入后台网络请求、接入内容识别（接口已预留）、引入 Pinia / Tailwind / 组件库等重型依赖、重写界面视觉。

讨论时请对事不对人，聚焦问题本身与可复现的事实。

## 许可

[MIT](LICENSE) © FormatName contributors

## 致谢

[Tauri](https://tauri.app/) · [Vue](https://vuejs.org/) · [Vite](https://vite.dev/) · [Rust](https://www.rust-lang.org/) · [SheetJS](https://sheetjs.com/) · [calamine](https://github.com/tafia/calamine) · [clap](https://github.com/clap-rs/clap) · [vue-draggable-plus](https://github.com/Alfred-Skyblue/vue-draggable-plus) · [PapaParse](https://www.papaparse.com/) · [VueUse](https://vueuse.org/)
