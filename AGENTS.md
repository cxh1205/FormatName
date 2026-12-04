# AGENTS.md — FormatName 3.x 实现手册

本文件面向 AI 编码助手。**在写任何代码之前，先读完本文。** 项目的核心约束不是“功能多”，而是“**核心薄、插件接口先留、平台差异收敛在一个适配层**”。六步状态机、持久化递进、跨平台多态、数据随程序目录，这四件事是 3.0 区别于 2.x 的全部。

## 1. 绝对约束

- **组件层禁止直接导入 `@tauri-apps/*` 或任何插件相关 API**。所有与平台、持久化、插件生命周期相关的调用，必须经过 `src/lib/backend.ts` 和 `src/lib/pluginHost.ts`。组件和 composables 只调用这两个模块暴露的接口。
- **Rust 侧保持“薄”**：`src-tauri/` 只负责五件事——列目录、执行重命名、读写状态文件、探测程序目录可写性、在插件启用时调用外部二进制。**匹配算法、统计、格式编排、插件启用判断、步骤递进逻辑全部在 TypeScript 中实现。**
- **六步状态机不可绕过**。`step: 1 | 2 | 3 | 4 | 5 | 6`。第 5 步必须完成映射确认才能进入第 6 步。**回到前面的步骤并替换了数据时，后续步骤必须自动重置**（见第 5 节的递进规则）。
- **3.0 只实现文件名匹配**。核心代码中**不得出现任何内容提取的调用**。插件市场展示接口和“即将推出”条目，`pluginHost.ts` 提供完整的注册、安装、调用骨架，但 `useAnalysis.ts` **不调用** `pluginHost.run()`。内容识别接入是 3.1 及以后的事。
- **禁止网络请求**（插件市场中的用户主动安装操作除外，但 3.0 中插件市场以展示和接口验证为主，不强制实现真实下载）。

## 2. 项目结构

```
formatname/
├── src/                              # 共享 Vue 3 前端（桌面 + Web）
│   ├── main.ts
│   ├── App.vue                       # 六步外壳 + 步骤切换动画
│   ├── lib/
│   │   ├── backend.ts                # 唯一的平台适配层（IPC / 命令生成 / 持久化）
│   │   ├── pluginHost.ts             # 插件注册、安装、调用骨架（3.0 不接入分析）
│   │   ├── types.ts                  # 全部数据契约
│   │   └── platform.ts               # OS 检测、命令语法、路径分隔符
│   ├── composables/
│   │   ├── useWorkflow.ts            # 六步状态机 + 递进重置 + 持久化协调
│   │   ├── useRoster.ts              # 多源解析
│   │   ├── useKeywords.ts            # 关键字统计与优先级
│   │   ├── useFormatBuilder.ts       # 拖拽格式编排
│   │   ├── useFileSource.ts          # 第 4 步：获取 FileEntry[]（Web 粘贴 / 桌面选文件夹）
│   │   ├── useAnalysis.ts            # 文件名匹配 → 映射结果
│   │   └── useTheme.ts               # 主题色（紫色默认，可换）+ 亮暗模式
│   ├── components/
│   │   ├── steps/Step1Roster.vue … Step6Execute.vue
│   │   ├── KeywordStats.vue
│   │   ├── FormatDraggable.vue       # 使用 vue-draggable-plus
│   │   ├── FileSourceInput.vue       # 第 4 步的双形态输入
│   │   ├── MappingQueue.vue
│   │   ├── PluginMarket.vue
│   │   └── StepTransition.vue        # 六步之间的过渡动画容器
│   └── styles/
│       ├── tokens.css                # --accent 默认紫色，可被用户设置覆盖
│       └── global.css
├── src-tauri/
│   ├── src/
│   │   ├── main.rs
│   │   ├── lib.rs                    # 只声明模块和 re-export
│   │   ├── commands/
│   │   │   ├── rename.rs             # 执行重命名 + 写 manifest
│   │   │   ├── list.rs               # 列目录
│   │   │   └── plugin_bridge.rs      # 调用外部二进制（3.0 中仅骨架）
│   │   └── state.rs                  # 读写状态文件 + 程序目录路径解析
│   ├── Cargo.toml
│   ├── tauri.conf.json
│   └── capabilities/default.json
├── cli/                              # fmn 命令行（复用 src/lib，不引入 Tauri / Vue）
│   ├── src/
│   ├── build.mjs                     # Vite 打包 + Node SEA → 单文件可执行
│   ├── vite.config.ts                # 仅用于 CLI 单文件打包
│   └── tsconfig.json                 # CLI 类型检查配置
├── docs/                             # ROADMAP、CHANGELOG
├── skills/fmn/SKILL.md               # 供 AI 阅读的 fmn skill（唯一来源，CLI 构建时内联）
├── vitest.config.ts
└── .github/workflows/release.yml
```

## 3. 数据契约（先写 `types.ts`）

```ts
// 工作流状态：持久化的核心
export interface WorkflowState {
  step: 1 | 2 | 3 | 4 | 5 | 6;
  rosterFingerprint: string;          // 花名册内容的哈希
  roster: RosterData | null;          // Web 端持久化；桌面端可存路径或完整数据
  selectedKeywords: string[];
  formatSegments: FormatSegment[];
  fileSource: FileSourceState;        // 第 4 步的输入状态
  mappings: MappingPair[];
  version: number;
}

export interface RosterData {
  headers: string[];
  rows: string[][];
  source: 'xlsx' | 'csv' | 'clipboard-html' | 'clipboard-text';
}

export interface FormatSegment {
  id: string;
  kind: 'field' | 'separator';
  value: string;
}

// 第 4 步的输入状态：Web 和桌面共用同一个结构
export interface FileSourceState {
  mode: 'pasted-list' | 'folder';
  pastedText?: string;                // Web 端粘贴的文件名列表原文
  folderPath?: string;                // 桌面端选择的文件夹路径
  entries: string[];                  // 解析后的文件名列表（不含路径）
}

export interface MappingPair {
  fileName: string;
  rowIndex: number;       // -1 表示自定义名称
  customName?: string;
}

// 插件契约：3.0 只定义不实现
export interface PluginManifest {
  id: string;
  name: string;
  version: string;
  description: string;
  supportedExtensions: string[];
  runtimeDependency?: 'pandoc' | 'none';
  installSource: { github?: string; gitcode?: string };
  capabilities: Array<'extract-text' | 'extract-semantic' | 'ocr'>;
  requiresProgress: boolean;
  requiresCancel: boolean;
  availableInV3: boolean;             // 3.0 中为 false 的条目显示“即将推出”
}

export interface PluginInstance {
  manifest: PluginManifest;
  status: 'installed' | 'not-installed' | 'installing' | 'error';
  binaryPath?: string;
}
```

## 4. 前端界面布局设计

**整体外壳**：顶部是 `StepIndicator`（六个圆点 + 当前步骤高亮），下方是 `<StepTransition>` 包裹的 `<component :is="currentStepComponent" />`，底部是“上一步 / 下一步”操作栏。**第 6 步不显示“下一步”**，取而代之的是“执行 / 复制命令”。

**步骤切换动画**：使用 Vue 的 `<Transition name="step-slide" mode="out-in">`，`transform: translateX(±16px)` 和 `opacity` 过渡，时长 **180–220ms**，缓动 `cubic-bezier(0.2, 0.8, 0.2, 1)`。**不要使用华丽的位移或缩放**。

**各步骤的界面要点**：

- **第 1 步（传花名册）** ：三个并排的输入卡片——“上传文件”“粘贴 CSV”“粘贴 Excel 内容”。解析后显示表头确认区，允许切换首行是否为表头。**粘贴 Excel 时优先读取 `text/html`**，用 `DOMParser` 还原列位。
- **第 2 步（选关键词）** ：左列是统计卡片（非空率、唯一值数量、重复组数），右列是“匹配顺序预览”。默认勾选**所有无重复值的列**，号码类（身份证、学号、工号、手机号、邮箱等）优先，姓名类次之；3 位以内的纯数字序号、日期 / 时间列与超长文本不推荐，并展示被跳过的列。
- **第 3 步（排新格式）** ：`<VueDraggable v-model="segments" :animation="180">`。**`animation: 180` 是避让动画的关键**。分隔符是列表中的独立元素，可从下方面板拖入，也可重复出现。下方实时预览。
- **第 4 步（列文件名）** ：`FileSourceInput.vue` 根据 `backend.ts` 暴露的 `fileSourceCapability()`（值为 `'folder'` / `'paste'`）显示两种形态，**不要自己调用 `isTauri()`**：
  - **桌面端**：一个大按钮“选择作业文件夹”，调用 `invoke('list_files', { folder })`，返回 `FileEntry[]` 展示为可滚动的文件名列表。
  - **网页端**：一个 textarea，提示“把作业文件夹里的文件名粘贴到这里，每行一个”，加一个“上传 .txt 文件”的按钮作为替代。解析后同样展示为文件名列表。**网页端不列目录，这是浏览器的硬限制，UI 上要明确说明。**
- **第 5 步（对新旧名）** ：左侧是未匹配 / 重复文件队列，右侧是可搜索的花名册学生列表。点击左侧文件再点击右侧学生建立映射。提供“自由输入”入口。**3.0 中这一页不出现“内容识别”开关**，因为内容识别尚未实现。
- **第 6 步（改文件名）** ：桌面端显示重命名摘要和“执行”按钮；网页端显示命令格式切换和命令文本，提供“复制命令”。**第 6 步不显示“下一步”。**

**主题**：`tokens.css` 中 `--accent` 默认为紫色，设置页允许用户更换主色，写入持久化后即时生效。亮暗模式通过 `useColorMode` 管理，`.dark` 覆盖变量。**不要引入 Tailwind 或组件库的主题体系。**

**国际化**：界面文案通过 `src/i18n` 的 `t('中文原文', params?)` 获取，简体直接返回原文，繁体与英文对照表在 `src/i18n/zh-TW.ts`、`src/i18n/en.ts`。新增文案必须同时补两份字典；语言选择持久化在 `formatname.locale`，默认简体中文。**不要在组件里按语言写 `if` 分支，也不要硬编码非中文文案。**

## 5. 前后端解耦、持久化与跨平台多态

### 5.1 `backend.ts`：唯一的平台分叉点

```ts
export const isTauri = (): boolean => typeof window !== 'undefined' && '__TAURI__' in window;

export async function listFiles(folder: string): Promise<string[]> {
  if (isTauri()) return invoke('list_files', { folder });
  throw new Error('Web 端不列目录，文件名列表由用户粘贴');
}

export async function renameFiles(folder: string, plan: RenamePlan): Promise<RenameReport> {
  if (isTauri()) return invoke('rename_files', { folder, plan });
  throw new Error('Web 端不执行重命名');
}

export function generateCommands(plan: RenamePlan, os: 'windows' | 'macos' | 'linux'): string {
  // Windows → ren，macOS/Linux → mv；双引号转义，空格用双引号包裹
}

export async function loadWorkflowState(): Promise<WorkflowState | null> {
  if (isTauri()) return invoke('load_state');
  const raw = localStorage.getItem('formatname.workflow');
  return raw ? JSON.parse(raw) : null;
}

export async function saveWorkflowState(state: WorkflowState): Promise<void> {
  if (isTauri()) return invoke('save_state', { state });
  localStorage.setItem('formatname.workflow', JSON.stringify(state));
}
```

**组件和 composables 只调用 `backend.ts`，不关心 `isTauri()` 的分支。** 需要按平台区分行为时，用 `backend.ts` 暴露的能力函数（`fileSourceCapability()`、`canExecuteRename()`），不要自己调用 `isTauri()` 或直接 import `@tauri-apps/*`。

### 5.2 持久化：数据跟着程序走，一套接口

这是 3.0 需要在 Rust 侧做一次**路径决策**的地方。

**桌面端（安装版与免安装版一致）→ 可执行文件同目录的 `data/`**。状态文件放在程序旁的 `data/` 子目录里，卸载或删除程序目录即可一次清干净；安装版与免安装版**不再区分**持久化位置。

**程序目录不可写时的兜底**：安装到 `Program Files`、`/Applications` 等受保护目录，或从只读介质运行时，写入会失败。此时按顺序尝试程序目录，仍失败则回退到系统标准路径，保证应用能启动：

| 平台 | 回退路径 |
|---|---|
| macOS | `~/Library/Application Support/com.formatname.app/` |
| Windows | `C:\Users\<User>\AppData\Roaming\com.formatname.app\` |
| Linux | `~/.local/share/com.formatname.app/` |

**AppImage 特例**：AppImage 运行时 `current_exe()` 位于只读挂载点，因此优先使用 `.AppImage` 文件所在目录的 `data/`。

**实现方式（`src-tauri/src/state.rs`）** ：

1. **路径解析优先级**：`FORMATNAME_DATA_DIR` 环境变量 → `.AppImage` 所在目录的 `data/` → 可执行文件同目录的 `data/` → 系统标准路径。
2. **可写性探测**：在目标目录尝试创建并删除一个临时文件。失败则尝试下一个位置，并在日志中记录原因。
3. **状态文件**：`workflow.json`，扁平的 JSON，直接 `serde_json` 读写。**不要引入 SQLite**，数据量远未达到需要数据库的程度。
4. **安装器**：NSIS 安装时询问是否保留桌面 / 开始菜单快捷方式（`installer-hooks.nsh`），不保留则删除默认创建的快捷方式。

**网页端的持久化**：`localStorage` 保存 `WorkflowState`，**包括花名册内容本身**。几百行 × 几列的表格式 JSON 通常只有几十 KB，`localStorage` 的 5 MB 上限完全够用。这样用户刷新页面或第二天再打开时，**不需要重新上传花名册**，直接恢复到上次的步骤和已选关键词。文件列表（第 4 步的 `entries`）也可以持久化，体积同样很小。

### 5.3 状态递进的规则（`useWorkflow.ts`）

1. 每次进入应用时读取持久化的 `WorkflowState`。如果存在且花名册数据有效（Web 端从 `localStorage` 恢复，桌面端从状态文件恢复或重新关联路径），**`step` 直接恢复到上次的位置**。
2. 用户在**第 1 步**替换了花名册，计算新指纹。指纹不同则**清空第 2–6 步的全部派生状态**，`step` 重置为 2。
3. 用户在**第 2 步**修改了关键字勾选，清空第 3–6 步的派生状态，`step` 重置为 3。
4. 用户在**第 3 步**修改了格式编排，清空第 5–6 步的派生状态（第 4 步的文件列表保留），`step` 重置为 4。
5. 用户在**第 4 步**更换了文件来源，清空第 5–6 步的派生状态，`step` 重置为 5。
6. **第 5 步的映射是用户手动决策的产物**，只在花名册被替换或文件来源被更换时清空，关键字和格式的变化不自动清空映射。
7. 保存时机：每次步骤切换、每次关键状态变更后防抖保存（约 300ms），避免频繁写盘。页面隐藏或卸载时（`pagehide` / `visibilitychange`）要立刻 flush 一次，避免防抖窗口内丢进度。
8. **重置只回退、不自动前进**：落地语义是 `step = min(当前步骤, 目标步骤)`。用户正停在被修改的那一步时保持不动，避免编辑中途被弹走；需要前进时由调用方显式 `goTo()` / `next()`。唯一例外是第 1 步确认新花名册后落到第 2 步。
9. **第 6 条优先于第 3、4 条**：改关键字只清空格式，改格式只影响生成的新名字，二者都**不自动清空映射**——`mappings` 是用户手动决策的产物，只随花名册替换或文件来源更换清空。启动恢复时要用 `clampStepToData()` 把 `step` 钳制到数据支持的范围内（例如 `step` 为 5 但花名册为空时必须退回第 1 步）。

### 5.4 操作系统识别

`platform.ts` 的 `detectOS()`：桌面端通过 `@tauri-apps/plugin-os` 的 `platform()` 获取，网页端通过 `navigator.userAgent` 推断。命令生成和路径分隔符基于这个结果。**不要假设用户一定在 Windows 上。**

## 6. 插件接口（3.0 只留骨架）

### 6.1 插件不是 Tauri 的 Rust 插件

FormatName 的插件是**可独立分发的外部二进制 + 一份 manifest**，由 `pluginHost.ts` 管理生命周期。Tauri 的 plugin 是编译时依赖，无法运行时安装，**不要混用**。

### 6.2 3.0 的插件范围

`pluginHost.ts` 提供完整的接口：`registerManifest`、`install`、`uninstall`、`run`、`getInstances`。`PluginMarket.vue` 展示插件列表，其中：

- `availableInV3: true` 的条目可以正常展示安装按钮（3.0 中可保留一个纯文本插件的占位实现，用于验证调用链）。
- `availableInV3: false` 的条目（Office、PDF、OCR、图片 / 视频 / 录音语义）显示“即将推出”标签，**安装按钮禁用**，点击时弹出说明：“内容识别将在后续版本提供，3.0 仅基于文件名匹配。”

**`useAnalysis.ts` 在 3.0 中不调用 `pluginHost.run()`。** 第 5 步的映射完全基于文件名。这是硬性边界，不要在实现过程中“顺手”接入。

### 6.3 为后续版本预留的调用链

`pluginHost.run(pluginId, filePath, options)` 的签名在 3.0 就定好：返回 `AsyncIterable<ExtractResult>` 或 `Promise<ExtractResult>`，带 `signal: AbortSignal`。Rust 侧 `plugin_bridge.rs` 提供 `run_plugin` 命令的骨架，3.0 中不注册到 `invoke_handler`。这样 3.1 接入时不需要改动接口。

## 7. 明确禁止的事项

- ❌ 不要在 `components/` 中直接 `import { invoke }` 或 `import { Store }`。
- ❌ 不要在 3.0 中实现任何内容提取调用。插件接口存在不等于功能存在。
- ❌ 不要在核心代码中写 `if (extension === '.pdf')` 这类硬编码。
- ❌ 不要忽略程序目录的可写性。状态文件默认放程序同目录的 `data/`，但目录不可写时必须回退系统路径，不能直接启动失败。
- ❌ 不要在网页端拒绝持久化花名册。`localStorage` 的体积完全够用，拒绝持久化只会让用户体验倒退。
- ❌ 不要在花名册被替换时保留旧的映射。
- ❌ 不要为“避让动画”引入重型动画库。`vue-draggable-plus` 的 `animation` 选项已足够，必要时用 CSS transition 补充，不引入 GSAP / Anime.js。
- ❌ 不要引入 Pinia / Vuex。状态用 composables 的模块级 `ref` / `reactive`，通过 `useWorkflow()` 共享。

## 8. 测试与验收

- Vitest 覆盖核心纯函数：`buildNewName`、匹配优先级排序、**六步递进重置逻辑**（重点是第 4 步更换文件来源时的重置）、命令生成（三平台各一组）、`parseFileList`（粘贴文本按行拆分、去空行）。
- 手动验收清单：
  - `pnpm dev`（Web）下六步可走通，第 4 步粘贴文件名列表后进入映射，命令生成可执行。
  - **Web 端刷新页面后，花名册、已选关键词、格式编排、文件列表全部恢复**，不需要重新上传。
  - `pnpm tauri dev`（桌面）下六步可走通，第 4 步选择文件夹后列出文件，重命名后文件实际改名。
  - **桌面端（安装版与免安装版）运行后，状态文件都出现在可执行文件同目录的 `data/` 下**；把程序移到只读目录后，状态文件回退到系统标准路径，应用仍可启动。
  - 安装版安装过程中会询问是否保留桌面 / 开始菜单快捷方式；选择“否”后对应快捷方式不存在。
  - 关闭应用再打开，`step` 恢复到上次位置。
  - 第 1 步替换花名册 → 第 2–6 步清空（关键词、格式、映射全清，文件列表保留）；第 2 步改关键词 → 格式清空、映射保留；第 3 步修改格式 → 第 4 步文件列表与第 5 步映射都保留；第 4 步更换文件来源 → 映射清空，关键词与格式保留。
  - 拖拽格式元素时，其他元素有约 180ms 的平滑避让。
  - 插件市场中 `availableInV3: false` 的条目显示“即将推出”，按钮禁用。

## 9. CI 与分发

- `release.yml`：`tauri-action` 构建三平台安装包 + 免安装产物；Windows 额外 `--no-bundle` 单文件 exe；macOS 把 `.app` 压成 zip；Linux 保留 `.deb` 和 `.AppImage`。
- **免安装版构建时不再需要写 `portable.flag`**：桌面端默认就把数据放在程序同目录的 `data/`。安装器通过 `installer-hooks.nsh` 询问是否保留桌面 / 开始菜单快捷方式。
- **Web 部署单独 job**：`pnpm build` 后 `actions/deploy-pages` 推送到 GitHub Pages。Web 构建不需要 Rust，可以和 Tauri 构建并行。
- **CLI 单独 job**：`pnpm build:cli` 用 Vite 打包 + Node SEA 生成**单文件可执行程序**（Windows `fmn.exe` / macOS、Linux `fmn`），CI 在三平台矩阵各构建一份并上传 artifact，再由 `release-assets` job 附加到 Release。目标机器不需要 Node；**不随桌面安装包分发**（CLI 约 82 MB，安装包只装 GUI）。
- 插件二进制的分发不在主应用的 Release 中，3.0 也不实际分发插件二进制。

## 10. 提交粒度与提交信息规范

### 10.1 硬性规则：提交信息一律使用中文

**所有提交信息必须使用中文撰写。** 具体约定：

- 格式为 `<type>: <中文描述>`。`type` 沿用 Conventional Commits 的英文关键字（`chore` / `feat` / `fix` / `refactor` / `test` / `docs` / `ci` / `style` / `perf`），**冒号之后的部分必须用中文**，不使用英文描述。
- 标题行控制在约 50 个汉字以内，以动词开头，说清「做了什么」而不是「改了哪些文件」。
- 需要补充说明时，空一行后写中文正文，用 `-` 分条列要点。
- 禁止 `update`、`fix bug`、`wip`、`修改`、`提交` 这类无信息量的描述；也不要中英混杂写半句英文。
- 中文与英文技术名词之间保留空格，代码标识符用反引号包裹，例如 `feat: 可拖拽格式编排（vue-draggable-plus，animation: 180）`。
- 回退提交同样用中文，如 `revert: 回滚第 5 步映射队列的错误配对逻辑`。

### 10.2 建议的 11 个提交

按下列粒度拆分提交，每条提交只做一件事（中文描述里出现「与」时，说明两部分必须同时成立，不能只做一半）：

1. `chore: 搭建 Vite + Vue3 + Vitest 脚手架、Tauri 2 与 backend 适配层`
2. `feat: 六步外壳、步骤切换动画与主题变量`
3. `feat: 工作流状态持久化（桌面 appDataDir + 便携模式 + Web localStorage）`
4. `feat: 花名册解析（文件 / CSV 粘贴 / Excel 粘贴）`
5. `feat: 关键字统计与优先级排序`
6. `feat: 可拖拽格式编排（vue-draggable-plus，animation: 180）`
7. `feat: 文件来源输入（Web 粘贴列表 / 桌面选目录）与工作流重置规则`
8. `feat: 文件名匹配与映射队列`
9. `feat: 插件宿主骨架与插件市场界面（availableInV3 标记）`
10. `feat: 重命名执行（桌面）与命令生成（Web）`
11. `ci: 发布工作流、Pages 部署与便携标记`