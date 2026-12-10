<div align="center">
  <img src="public/app-icon.png" width="96" alt="FormatName" />

  <h1>FormatName</h1>

  <p><strong>從花名冊到統一命名，六步完成。</strong><br />本機優先 · 可復原 · 桌面 / 網頁 / 命令列三棲</p>

  <p>
    <a href="README.md">简体中文</a> ·
    <a href="README.en-US.md">English</a> ·
    繁體中文
  </p>

  <p>
    <a href="https://github.com/cxh1205/FormatName/releases/latest"><img alt="release" src="https://img.shields.io/github/v/release/cxh1205/FormatName?label=release" /></a>
    <a href="LICENSE"><img alt="license" src="https://img.shields.io/github/license/cxh1205/FormatName" /></a>
    <a href="https://github.com/cxh1205/FormatName/actions/workflows/release.yml"><img alt="release build" src="https://img.shields.io/github/actions/workflow/status/cxh1205/FormatName/release.yml?label=release%20build" /></a>
    <img alt="platforms" src="https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux%20%7C%20Web-informational" />
  </p>

  <p>
    <a href="https://cxh1205.github.io/FormatName/">🌐 開啟網頁版</a> ·
    <a href="https://github.com/cxh1205/FormatName/releases/latest">⬇️ 下載桌面版與 fmn</a>
  </p>
</div>

---

## 這是什麼

FormatName 是一個**批次重新命名工具**，專為「有一份花名冊、有一堆命名混亂的作業檔案」這種情境設計：
讀入 Excel / CSV 花名冊 → 選出用於比對的欄 → 編排新檔名格式 → 列出檔案 → 把檔案對應到學生 → 執行重新命名。

- **不猜、不連網、不上傳**：只讀檔名與花名冊，比對過程完全在你的電腦上完成。
- **可復原**：桌面版與命令列每次執行都會寫清單（manifest），可以一鍵還原。
- **三棲同一套邏輯**：桌面版與 `fmn` 命令列以 Rust 實作，網頁版以 TypeScript 實作，兩套實作由同一份規格與一致性測試約束。
- **狀態持久**：關掉再開啟會回到你上次所在的步驟；回到前面替換資料時，後續步驟會自動重置。

## 六步工作流程

```mermaid
flowchart LR
  S1[1 傳花名冊] --> S2[2 選關鍵詞] --> S3[3 排新格式] --> S4[4 列檔名] --> S5[5 對新舊名] --> S6[6 改檔名]
  S6 -. 可回到任意步驟修改 .-> S1
```

| 步驟 | 你要做的事 | 關鍵細節 |
| :--- | :--- | :--- |
| 1 傳花名冊 | 上傳 `.xlsx` / `.xls` / `.xlsm` / `.csv` / `.tsv`，或貼上 CSV / Excel 內容 | 貼上 Excel 時優先讀 `text/html` 還原欄列；可切換首列是否為表頭；重複表頭自動編號 |
| 2 選關鍵詞 | 檢視每欄統計，勾選參與比對的欄 | 預設勾選所有無重複值的欄：號碼類優先、姓名類次之；短序號、日期、長文字會被略過並說明原因 |
| 3 排新格式 | 拖曳欄位與分隔符，即時預覽 | 分隔符是獨立元素，可重複；非法檔名字元會標紅並攔截 |
| 4 列檔名 | 桌面版選擇作業資料夾；網頁版貼上檔名清單或上傳 `.txt` | 網頁版提供各種 shell 的「列出檔名」命令（含寫入剪貼簿） |
| 5 對新舊名 | 核對每個檔案的新舊名稱，手動對應或自由命名 | 預設顯示全部檔案、待處理置頂；重名自動加 `(1)` `(2)` |
| 6 改檔名 | 桌面版直接執行；網頁版複製命令到終端機 | 桌面版可撤銷本次重新命名；網頁版提供回退命令 |

## 功能一覽

| 能力 | 網頁版 | 桌面版 | `fmn` 命令列 |
| :--- | :---: | :---: | :---: |
| 花名冊解析（xlsx / xls / csv / tsv / 貼上） | ✅ | ✅ | ✅ |
| 欄位統計與關鍵詞推薦 | ✅ | ✅ | ✅ |
| 命名格式編排 / 範本 | ✅ | ✅ | ✅ |
| 列出資料夾內檔案 | 貼上清單 | ✅ | ✅（支援遞迴、過濾、排序） |
| 檔名比對與手動對應 | ✅ | ✅ | ✅ |
| 產生終端機命令（五種 shell） | ✅ | ✅ | ✅ |
| 直接執行重新命名 | — | ✅ | ✅（預設 dry-run） |
| 復原（manifest / undo） | 回退命令 | ✅ | ✅ |
| 狀態持久化 | 瀏覽器本機 | 程式目錄 `data/` | 與桌面版共用 |
| 三語介面（简体 / 繁體 / English） | ✅ | ✅ | ✅ |
| 手機瀏覽器（安卓返回鍵優先收起彈窗） | ✅ | — | — |
| 主色與亮 / 暗模式 | ✅ | ✅ | — |
| 內容辨識外掛 | — | 介面預留 | — |

## 快速開始

### 網頁版（30 秒）

開啟 <https://cxh1205.github.io/FormatName/>，依序走完六步即可。第 4 步把檔名貼上來（每行一個），
第 6 步選擇你使用的終端機格式並複製命令，到作業資料夾裡執行。

想立刻試一遍，可以先用下面這份花名冊（在第 1 步選「貼上 Excel 內容」後貼上）：

| 姓名 | 學號 | 班級 |
| :--- | :--- | :--- |
| 張三 | 2024001 | 三班 |
| 李四 | 2024002 | 三班 |
| 王五 | 2024003 | 四班 |

再準備幾個檔名（每行一個）貼到第 4 步：

```text
張三的作業.docx
李四 作業.pdf
2024003.txt
新建PowerPoint簡報.pptx
```

### 桌面版

1. 到[最新 Release](https://github.com/cxh1205/FormatName/releases/latest)下載對應系統的產物（見下表）。
2. **安裝版**：Windows 雙擊 `*-setup.exe`（安裝時會詢問是否保留桌面 / 開始功能表捷徑）；macOS 開啟 `.dmg` 拖入「應用程式」；Linux 使用 `sudo apt install ./FormatName_*_amd64.deb`。
3. **免安裝版**：解壓縮 / 直接執行即可，資料寫在程式同目錄的 `data/`，刪除目錄就等於徹底清理。

### 命令列 `fmn`

```bash
# 下載對應平台的單一檔案後放進 PATH（不需要安裝 Node）
fmn doctor                                   # 環境自我檢查
fmn roster 名冊.xlsx                          # 第 1 步：匯入名冊
fmn keywords --set 姓名,學號                  # 第 2 步：選關鍵詞
fmn format --preset name_id                   # 第 3 步：排新格式
fmn files --folder ./作業 --recursive          # 第 4 步：列出檔名
fmn map --auto                                # 第 5 步：自動配對
fmn plan                                      # 第 6 步：只看計畫（預設不改磁碟）
fmn run --yes                                # 確認後真正執行
fmn undo                                     # 需要時一鍵還原
```

## 下載

所有產物都在[最新 Release](https://github.com/cxh1205/FormatName/releases/latest)頁面，
每個檔案的 MD5 列在發布說明的表格裡。
檔名裡的 `<版本>` 以頁面為準。

| 系統 | 安裝版 | 免安裝版 | 命令列 |
| :--- | :--- | :--- | :--- |
| Windows 10 / 11（64 位元） | `FormatName_<版本>_x64-setup.exe` | `FormatName_<版本>_x64-portable.exe` | `fmn-<版本>-windows-x86_64.exe` |
| macOS（Apple Silicon） | `FormatName_<版本>_aarch64.dmg` | `FormatName_<版本>_aarch64-portable.zip` | `fmn-<版本>-macos-aarch64` |
| macOS（Intel） | `FormatName_<版本>_x86_64.dmg` | `FormatName_<版本>_x86_64-portable.zip` | `fmn-<版本>-macos-x86_64` |
| Linux（x86_64） | `FormatName_<版本>_amd64.deb` | `FormatName_<版本>_amd64.AppImage`、`FormatName_<版本>_amd64-portable.tar.gz` | `fmn-<版本>-linux-x86_64` |
| 任意 | 網頁版：<https://cxh1205.github.io/FormatName/> | — | — |

> 免安裝版與 `fmn` 自 v3.1.1 起隨 Release 發布；更早的版本只提供安裝版。
> Linux 的 `.AppImage` 體積較大（內建 WebKitGTK），下載後需要 `chmod +x`；`tar.gz` 免安裝包需要系統已安裝 WebKitGTK。
> 安裝包**不包含** `fmn`，命令列需要另外下載。

## `fmn` 命令列

`fmn` 與桌面版共用同一套比對、命名與狀態契約，既能逐步進行，也能一條命令跑完。

### 安裝

把下載到的單一檔案放進 PATH 裡的任意目錄即可：

```bash
# macOS / Linux
install -m 755 fmn-<版本>-macos-aarch64 /usr/local/bin/fmn

# Windows（PowerShell）
New-Item -ItemType Directory -Force "$env:LOCALAPPDATA\Programs\fmn"
Move-Item fmn-<版本>-windows-x86_64.exe "$env:LOCALAPPDATA\Programs\fmn\fmn.exe"
setx PATH "$env:PATH;$env:LOCALAPPDATA\Programs\fmn"
```

桌面版的「設定 → 命令列 fmn」會顯示是否已安裝、版本是否一致，並提供下載入口。

### 常用命令

```text
fmn status [--json]                     進度、阻塞原因、下一步建議、狀態來源
fmn doctor [--json]                     環境自我檢查（資料目錄、安裝版、PATH、skill）
fmn app [--json]                        已安裝桌面版的位置、版本與資料目錄

fmn roster 名冊.xlsx [--sheet 1]        匯入花名冊（也支援 - 從標準輸入讀）
fmn keywords --list [--json]            欄位統計 + 推薦（供人或 AI 選擇）
fmn keywords --set 姓名,學號            指定關鍵詞與優先順序
fmn format --preset name_id             預設：all / name_id / id_name / name / id
fmn format --custom "{姓名}-{學號}"      自訂範本
fmn files --folder ./作業 --recursive   列出檔案（可 --include / --exclude / --sort）
fmn map --auto                          自動比對並採納可信結果
fmn map --set 報告.docx=3               手動對應：檔案 = 花名冊列號（0 起）
fmn map --custom 報告.docx=新名字.docx   自由命名

fmn plan [--report out.json]            只算計畫（不動磁碟）
fmn run --dry-run                       同上（預設行為）
fmn run --yes                           真正執行，並寫 manifest
fmn undo [--dry-run] [--yes]            依 manifest 還原
fmn verify                              驗證目錄與最近一次清單是否一致

fmn skill install [--agent claude|codex|generic]   安裝供 AI 使用的 skill
fmn completion bash|zsh|fish|powershell            產生自動完成腳本
fmn uninstall [--dry-run] [--yes]
```

### 給腳本與 AI

- 所有命令支援 `--json`，輸出統一信封：`{ "ok": true, "data": …, "meta": { "version", "stateSource", "dataDir" } }`；出錯時為 `{ "ok": false, "error": { "code", "message", "hint" } }`。
- 結束碼：`0` 成功、`1` 一般錯誤、`2` 用法錯誤、`3` 狀態未就緒、`4` 計畫含問題、`5` 執行部分失敗、`6` 鎖或權限、`7` 目標不存在、`8` 狀態衝突。
- `fmn skill install` 會把 `SKILL.md` 與參考文件一起裝到常見 agent 的 skills 目錄；`fmn skill doctor` 驗證安裝結果與版本漂移。

### 安全約定

- **預設不動磁碟**：`plan` / `run` 預設只輸出計畫，只有 `--yes` 才真正重新命名。
- **可回退**：每次執行寫 `rename-manifest-<時間戳>.json`，`fmn undo` 據此還原；目標已存在時拒絕覆寫。
- **兩階段改名**：先改暫存名再改目標名，`a → b`、`b → a` 互換也不會互相覆寫。
- **不越界**：檔名必須是單一段落，拒絕路徑穿越；不連網、不讀檔案內容、不刪除你的檔案。

### 與桌面版共用狀態

如果系統裡裝了桌面版，`fmn` 會自動找到它的安裝路徑並重用同一份狀態檔：在命令列匯入的花名冊、選好的關鍵詞與格式，開啟桌面版就能接著用（反之亦然）。

```bash
fmn app            # 看探測到的安裝版與資料目錄
fmn --isolated …   # 這次不想動桌面版的狀態
fmn --data-dir …   # 明確指定資料目錄
```

## 資料與隱私

- **不蒐集、不上傳**：FormatName 不會發起任何背景網路請求（唯一的連網動作是你主動點擊「下載 fmn」或開啟 Release 連結）。
- **桌面版**：狀態寫在程式所在目錄的 `data/`（免安裝版與安裝版一致），刪掉程式目錄即可一次清乾淨；目錄不可寫入時自動回退到系統標準路徑。
- **網頁版**：狀態（含花名冊內容）儲存在瀏覽器 `localStorage`，重新整理或重開頁面都能接著做。
- **只讀檔名**：比對完全基於檔名與花名冊，不讀取檔案內容。

## 架構概覽

```
前端（Vue 3） ── engine 契約 ──┬─ 網頁引擎  → packages/core-ts（TypeScript 純邏輯）
                              └─ 桌面引擎  → Tauri IPC → crates/core + crates/platform（Rust）
命令列 fmn ────────────────────────────────→ crates/core + crates/platform（Rust）
```

- **一套契約**：`src/engine/contract.ts` 定義前端能用的全部領域能力，元件與 composables 只依賴它。
- **兩套引擎**：桌面版與命令列用 Rust（原生的、小體積、可直接操作檔案系統）；網頁版用 TypeScript（瀏覽器限制）。
- **行為一致**：規則寫在 `spec/`，兩端測試讀同一份一致性夾具（`spec/conformance`），任何一側漏實作都會讓 CI 失敗。
- **外殼很薄**：Tauri 命令只做參數轉換，命令列只做參數解析與輸出，領域邏輯全部在 `core`。

## 已知限制與常見問題

| 問題 | 說明 |
| :--- | :--- |
| 網頁版能直接改名嗎？ | 不能。瀏覽器不允許網頁修改本機檔案，網頁版輸出可貼上執行的終端機命令（支援 PowerShell / CMD / Git Bash / macOS Bash / Linux Bash）。 |
| 網頁版能列出資料夾嗎？ | 不能。請用第 4 步給出的命令列出檔名後貼回來。 |
| 支援依檔案內容辨識嗎？ | 目前只做檔名比對。內容辨識介面已預留，尚未實作。 |
| 出現「未識別的開發者」？ | 安裝包尚未簽章。macOS：右鍵 → 開啟，或 `xattr -dr com.apple.quarantine /Applications/FormatName.app`；Windows：SmartScreen → 更多資訊 → 仍要執行。 |
| 免安裝版和安裝版有什麼差別？ | 邏輯完全一致，差別只在散布方式與解除安裝方式；兩者都把資料寫在程式目錄的 `data/`。 |
| `fmn` 需要 Node 嗎？ | 不需要，它是原生單一檔案可執行程式。 |

## 貢獻

歡迎任何形式的貢獻：回報問題、提出建議、補文件、寫程式。

1. **回報問題**：附上系統、版本、重現步驟；桌面版請附 `data/` 下的日誌，命令列請附 `fmn doctor --json` 輸出。
2. **提出建議**：先開 issue 討論，避免直接寫一大段實作。
3. **送出 PR**：
   - Fork 後從 `master` 切分支，一次 PR 只做一件事；
   - 提交訊息使用中文，格式 `<type>: <中文描述>`（詳見 [AGENTS.md](AGENTS.md) 第 12 節）；
   - 變更領域規則時，先改 `spec/` 與一致性夾具，再改兩端實作；
   - 新增介面文案請同時補简体中文 / 繁體中文 / English 三份；
   - 同步更新 README（三種語言）。
4. **本機必跑檢查**：

   ```bash
   pnpm install
   pnpm test:run && pnpm build
   pnpm parity                       # 兩端一致性
   cargo test --workspace && cargo clippy --workspace -- -D warnings
   ```

5. **不會合併的變更**：引入背景網路請求、接入內容辨識（介面已預留）、引入 Pinia / Tailwind / 元件庫等重型相依、重寫介面視覺。

討論時請對事不對人，聚焦問題本身與可重現的事實。

## 授權

[MIT](LICENSE) © FormatName contributors

## 致謝

[Tauri](https://tauri.app/) · [Vue](https://vuejs.org/) · [Vite](https://vite.dev/) · [Rust](https://www.rust-lang.org/) · [SheetJS](https://sheetjs.com/) · [calamine](https://github.com/tafia/calamine) · [clap](https://github.com/clap-rs/clap) · [vue-draggable-plus](https://github.com/Alfred-Skyblue/vue-draggable-plus) · [PapaParse](https://www.papaparse.com/) · [VueUse](https://vueuse.org/)
