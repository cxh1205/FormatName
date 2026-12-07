# shell-commands — 五种 shell 的命令生成规则

> 本文件是「shell 命令生成」领域的**唯一规则来源**。网页端（TypeScript）与桌面端 / CLI（Rust）
> 必须实现同一份规则，输出**逐字节相同**的命令文本。
> 对应一致性夹具：`spec/conformance/shell-commands.json`（两端读同一份 JSON 断言）。
>
> 本文件只描述**规则**。任何「以某份实现为准」的说法都不允许出现在这里：每条规则都写成了
> 可直接实现的字符级规则与固定字面量。

---

## 1. 适用范围

本领域只产出**命令文本**，不执行命令、不读目录、不改文件。

包含两个生成器：

| 生成器 | 用途 | 出现位置 |
| :--- | :--- | :--- |
| `generateRenameCommands` | 由重命名计划生成「一批改名命令」 | 第 6 步「复制命令」 |
| `generateListCommands` | 生成「列出当前目录文件名」的命令 | 第 4 步「粘贴文件列表」 |

不包含（见 §7）：`terminalGuide` 等 UI 文案。

---

## 2. 统一字段名与类型

两端使用**同名同形**的类型与字段名（Rust 侧 DTO 一律 `#[serde(rename_all = "camelCase")]`，枚举值用 kebab-case 字符串）：

```ts
/** 五种 shell 的唯一标识。 */
export type ShellKind = 'powershell' | 'cmd' | 'git-bash' | 'macos-bash' | 'linux-bash'

/** 一条改名动作：from 是现有文件名，to 是目标文件名。 */
export interface RenamePair {
  from: string
  to: string
}
```

`ShellKind` 的**取值集合恰好是**这五个字符串，不多不少；未知值一律视为非法输入，不允许静默降级到某个默认 shell。

`RenamePair.from` / `RenamePair.to` 都是**完整文件名**（含扩展名），不含路径分隔符，不含引号包裹。
两端在生成命令时**原样使用**这两个字符串，不做 trim、不做 Unicode 归一化（NFC / NFD 不做）、
不区分大小写、不替换路径分隔符。

函数签名（两端一一对应）：

```ts
generateRenameCommands(pairs: readonly RenamePair[], shell: ShellKind): string
generateListCommands(shell: ShellKind, clipboard: boolean): string
```

Rust 侧建议同名函数：

```rust
pub enum ShellKind { Powershell, Cmd, GitBash, MacosBash, LinuxBash } // serde(rename_all = "kebab-case")
pub struct RenamePair { pub from: String, pub to: String }

pub fn generate_rename_commands(pairs: &[RenamePair], shell: ShellKind) -> String
pub fn generate_list_commands(shell: ShellKind, clipboard: bool) -> String
```

---

## 3. 字符处理总表

| shell | 重命名模板 | 被改写的字符 | 其余字符 |
| :--- | :--- | :--- | :--- |
| `powershell` | `Rename-Item -LiteralPath '<from>' -NewName '<to>'` | `'` → `''` | 全部原样（含 `"` `$` 反引号 `*` `?` `\`） |
| `cmd` | `ren "<from>" "<to>"` | `"` → 删除 | 全部原样（含 `%` `!` `^` `&` `|` `\`） |
| `git-bash` / `macos-bash` / `linux-bash` | `mv -- "<from>" "<to>"` | `"` `\` `$` 反引号 各前置一个 `\` | 全部原样 |

三种 POSIX shell（`git-bash` / `macos-bash` / `linux-bash`）的重命名命令**逐字节完全相同**：
它们共用同一个 `mv --` 模板，shell 名字只影响 §6 的「列目录」命令里的剪贴板程序。

---

## 4. 重命名命令的引用规则（逐字节）

### 4.1 PowerShell（`powershell`）

模板（单引号内是原样内容）：

```
Rename-Item -LiteralPath '<from>' -NewName '<to>'
```

- 整条命令由四段组成，段与段之间用**一个半角空格（U+0020）**分隔：
  `Rename-Item` / `-LiteralPath` / `<引用后的 from>` / `-NewName` / `<引用后的 to>`。
- `<from>` / `<to>` 各自**单独**用一对 ASCII 单引号（U+0027）包裹。
- 引用规则：把名字里的**每一个** ASCII 单引号替换成**两个** ASCII 单引号；其它字符**一个字节都不改**。

  逐字符算法：

  ```
  for c in value.chars():
      if c == '\'': out += "''"
      else:          out += c
  quote(value) = "'" + out + "'"
  ```

- 单引号串内 PowerShell **不做任何**插值与转义，因此 `$`、`${...}`、反引号、`"`、`\` 都按字面量处理，
  生成器**不得**对它们加反斜杠或做任何替换。
- 用 `-LiteralPath`（不是 `-Path`）：`-Path` 会把 `*` `?` `[` `]` 当通配符，`-LiteralPath` 按字面量处理。
  因此生成器**不得**转义通配符。
- 示例：

  | from | to | 输出 |
  | :--- | :--- | :--- |
  | `张三 作业.docx` | `张三_01.docx` | `Rename-Item -LiteralPath '张三 作业.docx' -NewName '张三_01.docx'` |
  | `李四's.pdf` | `王五's 作业.pdf` | `Rename-Item -LiteralPath '李四''s.pdf' -NewName '王五''s 作业.pdf'` |
  | ``报表$100`v"数据.txt`` | `报表2024$v"数据.txt` | ``Rename-Item -LiteralPath '报表$100`v"数据.txt' -NewName '报表2024$v"数据.txt'`` |

### 4.2 CMD（`cmd`）

模板：

```
ren "<from>" "<to>"
```

- 三段：`ren` / `<引用后的 from>` / `<引用后的 to>`，段间**一个半角空格**。
- `<from>` / `<to>` 各自用一对 ASCII 双引号（U+0022）包裹。
- 引用规则：把名字里的**每一个** ASCII 双引号**删除**（不是转义、不是替换成别的字符），其余字符原样保留。

  逐字符算法：

  ```
  quote(value) = '"' + value.chars().filter(|c| *c != '"').collect::<String>() + '"'
  ```

- `%` `!` `^` `&` `|` `<` `>` 等 CMD 元字符**不转义**（双引号内的 `&` `|` 在交互式命令行里不是操作符）。
  `%` 的变量展开在交互式命令行与批处理里语义不同，本 spec **不做任何处理**。
- Windows 文件名本身不允许出现 `"`，所以这条规则是兜底；剔除后命令仍然合法可执行。
- 示例：

  | from | to | 输出 |
  | :--- | :--- | :--- |
  | `张三 作业.docx` | `张三_01.docx` | `ren "张三 作业.docx" "张三_01.docx"` |
  | `a"b.docx` | `c"d.docx` | `ren "ab.docx" "cd.docx"` |
  | `100%&x.txt` | `100%&x 备份.txt` | `ren "100%&x.txt" "100%&x 备份.txt"` |

### 4.3 POSIX（`git-bash` / `macos-bash` / `linux-bash`）

模板：

```
mv -- "<from>" "<to>"
```

- 四段：`mv` / `--` / `<引用后的 from>` / `<引用后的 to>`，段间**一个半角空格**。
- `<from>` / `<to>` 各自用一对 ASCII 双引号（U+0022）包裹。
- 引用规则：把名字里的下列**每一个**字符前置**一个** ASCII 反斜杠（U+005C）：
  `"`（U+0022）、`\`（U+005C）、`$`（U+0024）、反引号（U+0060）。其余字符原样保留。

  逐字符算法（**单趟、从左到右**，插入的反斜杠不再参与转义）：

  ```
  for c in value.chars():
      if c == '"' || c == '\\' || c == '$' || c == '`': out += '\\'
      out += c
  quote(value) = '"' + out + '"'
  ```

- `--` 用来终止选项解析：名字以 `-` 开头时不会被 `mv` 当成选项。生成器**不得**省略 `--`。
- 双引号内 `*` `?` `[` `]` 已是字面量，**不转义**。
- 中文、emoji、全角字符等非 ASCII 字符**原样透传**（不转义、不归一化）。
- 示例：

  | from | to | 输出 |
  | :--- | :--- | :--- |
  | `张三 作业.docx` | `张三_01.docx` | `mv -- "张三 作业.docx" "张三_01.docx"` |
  | `a$(rm -rf).docx` | ``b`x`.docx`` | ``mv -- "a\$(rm -rf).docx" "b\`x\`\`.docx"`` |
  | `c\d.txt` | `e"f.txt` | `mv -- "c\\d.txt" "e\"f.txt"` |

> 上表单元格里的反斜杠是**真实的一个反斜杠**；表格展示时不要额外转义。

---

## 5. `generateRenameCommands`

输入：`pairs`（有序的改名对）与 `shell`；输出：一段命令文本。

规则（逐字节）：

1. **`pairs` 为空 → 返回空字符串 `""`**（长度 0，不是 `"\n"`，不是 `" "`）。
2. 非空时，按 `pairs` 的**输入顺序**逐条生成命令（顺序即 `entries` 顺序，不排序、不去重、不合并）。
3. 条与条之间用**一个 LF（U+000A）**连接。
4. **末尾不追加换行**：结果最后一个字符是命令的最后一个字符，不是 `U+000A`。
5. 整段结果**不含 CR（U+000D）**；行分隔符只有 LF。
6. 结果文本是 UTF-8；中文 / emoji 以原始码位输出。

形状：

```
<第 1 条命令>\n<第 2 条命令>\n…\n<第 N 条命令>      （无末尾 \n）
```

示例（`powershell`，两条）：

```
Rename-Item -LiteralPath 'a.txt' -NewName 'b.txt'
Rename-Item -LiteralPath 'c d.txt' -NewName 'e f.txt'
```

---

## 6. `generateListCommands`

输入：`shell` 与 `clipboard`（布尔，缺省 / `false` 即「只打印」）；输出：**一行**命令文本。

- 结果**只有一行**，**不含 LF**，**末尾不追加换行**。
- `clipboard === false`：输出「只打印」的形态。
- `clipboard === true`：输出「打印的同时写入剪贴板」的形态。

### 6.1 `clipboard: false`（plain）——逐字固定

| shell | 输出（逐字） |
| :--- | :--- |
| `powershell` | `Get-ChildItem -File -Name` |
| `cmd` | `dir /b /a-d` |
| `git-bash` | `ls -1p \| grep -v '/$'` |
| `macos-bash` | `ls -1p \| grep -v '/$'` |
| `linux-bash` | `ls -1p \| grep -v '/$'` |

即：三种 POSIX shell 的 plain 形态**逐字节相同**；`grep -v '/$'` 里的单引号是**字面单引号**，
`$` 是普通字符，不是变量。

### 6.2 `clipboard: true`——逐字固定

| shell | 输出（逐字） |
| :--- | :--- |
| `powershell` | `$f = Get-ChildItem -File -Name; $f; $f \| Set-Clipboard` |
| `cmd` | `dir /b /a-d & dir /b /a-d \| clip` |
| `git-bash` | `ls -1p \| grep -v '/$' \| tee >(clip.exe)` |
| `macos-bash` | `ls -1p \| grep -v '/$' \| tee >(pbcopy)` |
| `linux-bash` | `ls -1p \| grep -v '/$' \| tee >(xclip -selection clipboard)` |

要点：

- PowerShell 形态是**三条**用 `; `（分号 + 空格）分隔的语句：先给 `$f` 赋值、再打印 `$f`、再写剪贴板。
- CMD 形态用 ` & `（空格 + `&` + 空格）分隔两条命令：`&` 在这里只起「顺序执行」作用。
- 三种 POSIX shell 的 clipboard 形态 = §6.1 的 plain 形态 + ` | tee >(` + 剪贴板程序 + `)`：
  - `git-bash` → `clip.exe`
  - `macos-bash` → `pbcopy`
  - `linux-bash` → `xclip -selection clipboard`（含两个 `-` 参数，`-selection` 与 `clipboard` 之间是**一个**空格）
- `tee >(...)` 里的 `>(` 与 `)` 是**字面字符**，不是占位符。

---

## 7. 回退命令（rollback）

回退命令**不另写一套生成器**，而是把计划里的 `from` / `to` 互换后，交给**同一个** `generateRenameCommands`：

```
回退 pairs[i] = { from: 计划 pairs[i].to, to: 计划 pairs[i].from }
回退命令 = generateRenameCommands(回退 pairs, 同一个 shell)
```

规则：

1. 互换**逐条**进行，**顺序不变**（第 i 条回退对应第 i 条计划）。
2. 互换后**再套用** §4 的引用规则：被转义的是**互换后的** `from` / `to`。
3. 行数与 §5 相同：空计划 → 空串；非空 → 每条一行、LF 连接、末尾无换行。
4. 回退命令与正向命令在**同一种 shell 下**生成；切换 shell 时回退命令同步切换。

示例（`linux-bash`，计划 `张三 作业.docx → 张三_01.docx`）：

```
mv -- "张三_01.docx" "张三 作业.docx"
```

> 桌面端 / CLI 的真实撤销走 manifest（按记录的真实改名反向执行），**不依赖**本节生成的文本；
> 本节的文本只服务于网页端「复制回退命令到终端执行」。

---

## 8. 不进 core 的部分

| 内容 | 归属 | 理由 |
| :--- | :--- | :--- |
| `terminalGuide(os)` 及其返回值（`title` / `steps` / `note`） | **前端** | UI 文案；core 不产出任何文案 |
| `ShellOption.label`（`PowerShell` / `CMD` / `Git Bash` / `macOS Bash` / `Linux Bash`） | **前端** | UI 文案；core 只产出 `ShellKind` 枚举值 |
| `shellGroups()` 的分组标签（`Windows` / `macOS` / `Linux`） | **前端** | UI 文案 |
| `defaultShellFor(os)`（`windows→powershell`、`macos→macos-bash`、`linux→linux-bash`） | 前端或 core 均可 | 纯枚举映射、无文案；若进 core，必须只返回 `ShellKind` |

两端 core **只允许**导出本文件 §2 的类型与 §5 / §6 的两个生成器（以及 §7 的互换规则所需的纯函数）。

---

## 9. 两端实现要求

1. **spec-first**：规则变更先改本文件与 `spec/conformance/shell-commands.json`，再改两端实现。
2. **同一份夹具**：两端测试读**同一份** `spec/conformance/shell-commands.json`，逐 `id` 断言 `expected.command`。
3. **case id 标注**：TypeScript 侧 `// @case <id>`，Rust 侧 `#[case("<id>")]` 或 `// @case <id>`，
   供 `scripts/check-parity.mjs` 统计双向覆盖。
4. **断言方式**：比较**字符串逐字节相等**（TS `toBe`、Rust `assert_eq!`），
   **不要**先 trim / 归一化 / 折叠空白再比较 —— 行尾有没有 LF 必须被测出来。
5. **字符级处理**：两端都按 Unicode 标量值（char / Rust `char`）处理，**不要**按 UTF-8 字节处理，
   否则多字节字符被拆开时行为会不同（虽然转义目标字符都是 ASCII，但 `char` 遍历更安全）。
6. **不引入正则以外的行为差异**：例如 TS 的 `String.replace` 与 Rust 的 `replace` 语义一致即可；
   POSIX 的转义必须是**单趟**处理（不能用「先替换 `\` 再替换其它」的多次替换写法，
   否则新插入的反斜杠会被二次转义）。

### 9.1 两端伪码（等价实现要求）

TypeScript：

```ts
function quotePowerShell(value: string): string {
  return `'${value.replace(/'/g, "''")}'`
}
function quoteCmd(value: string): string {
  return `"${value.replace(/"/g, '')}"`
}
function quotePosix(value: string): string {
  return `"${value.replace(/(["\\$`])/g, '\\$1')}"`
}
```

Rust（等价，单趟）：

```rust
fn quote_powershell(value: &str) -> String {
    let mut out = String::from("'");
    for c in value.chars() {
        if c == '\'' { out.push_str("''"); } else { out.push(c); }
    }
    out.push('\'');
    out
}
fn quote_cmd(value: &str) -> String {
    let mut out = String::from("\"");
    for c in value.chars() { if c != '"' { out.push(c); } }
    out.push('"');
    out
}
fn quote_posix(value: &str) -> String {
    let mut out = String::from("\"");
    for c in value.chars() {
        if c == '"' || c == '\\' || c == '$' || c == '`' { out.push('\\'); }
        out.push(c);
    }
    out.push('"');
    out
}
```

---

## 10. 夹具与规则的对应表

`spec/conformance/shell-commands.json` 的 `input` 有三种形状：

| 形状 | 字段 | 用在 |
| :--- | :--- | :--- |
| 重命名类 | `{ shell: ShellKind, pairs: RenamePair[] }` | `shell-*`、`rollback-commands` |
| 列表类 | `{ shell: ShellKind, clipboard: boolean }` | `list-plain-*`、`list-clipboard-*` |
| 回退类 | `{ shell: ShellKind, pairs: RenamePair[] }` | `rollback-commands`（`pairs` 是**正向**计划，`expected` 是互换后的回退命令） |

`expected` 一律是 `{ "command": string }`。

| case id | 锁住的规则 |
| :--- | :--- |
| `shell-powershell-basic` | §4.1 模板与单引号包裹 |
| `shell-powershell-quote` | §4.1 单引号翻倍；`$` / 反引号 / `"` 原样保留 |
| `shell-cmd-basic` | §4.2 模板与双引号包裹 |
| `shell-cmd-quote` | §4.2 剔除双引号；`%` `&` 不转义 |
| `shell-posix-basic` | §4.3 模板与双引号包裹（三种 POSIX 相同） |
| `shell-posix-escape` | §4.3 转义 `"` `\` `$` 反引号 |
| `shell-empty-plan` | §5 规则 1：空计划 → 空串 |
| `shell-cjk-emoji` | §4.3 中文 / emoji 原样透传 |
| `shell-newline-join` | §5 规则 2–5：顺序、LF 连接、末尾无换行 |
| `list-plain-powershell` | §6.1 PowerShell plain 逐字 |
| `list-plain-cmd` | §6.1 CMD plain 逐字 |
| `list-plain-git-bash` | §6.1 Git Bash plain 逐字 |
| `list-plain-macos-bash` | §6.1 macOS Bash plain 逐字 |
| `list-plain-linux-bash` | §6.1 Linux Bash plain 逐字 |
| `list-clipboard-powershell` | §6.2 PowerShell clipboard 逐字 |
| `list-clipboard-cmd` | §6.2 CMD clipboard 逐字 |
| `list-clipboard-git-bash` | §6.2 Git Bash clipboard 逐字（`clip.exe`） |
| `list-clipboard-macos-bash` | §6.2 macOS Bash clipboard 逐字（`pbcopy`） |
| `list-clipboard-linux-bash` | §6.2 Linux Bash clipboard 逐字（`xclip -selection clipboard`） |
| `rollback-commands` | §7 from/to 互换后走同一生成器 |

---

## 11. 与升级手册 §4.5 的差异说明

手册 §4.5 用省略号简写了两处，本文件给出完整字面量：

| 手册写法 | 本文件的完整写法 |
| :--- | :--- |
| git-bash 的 `… \| tee >(clip.exe)` | `ls -1p \| grep -v '/$' \| tee >(clip.exe)` |
| macOS 的 `pbcopy` / Linux 的 `xclip -selection clipboard`（未给 plain 形态） | macOS：`ls -1p \| grep -v '/$' \| tee >(pbcopy)`；Linux：`ls -1p \| grep -v '/$' \| tee >(xclip -selection clipboard)`；plain 形态见 §6.1 |

除此之外，手册 §4.5 的规则与本文件一致（PowerShell 单引号翻倍、CMD 剔除双引号、
POSIX 转义双引号 / 反斜杠 / 美元号 / 反引号、空计划返回空串、LF 连接、末尾不追加换行、
回退 = from/to 互换、`terminalGuide` 留在前端）。本文件**没有**引入任何与现状实现不同的行为。
