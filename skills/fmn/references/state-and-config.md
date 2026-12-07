# 状态结构与共享配置

## 状态文件

```
<数据目录>/
├── workflow.json                 # 工作流状态（GUI 与 CLI 共用）
├── settings.json                 # 界面偏好（locale / theme / accent / shell）
├── rename-manifest-<时间戳>.json # 每次执行重命名写一份
└── .lock                         # 写状态时的咨询锁
```

### 数据目录怎么找

按顺序：

1. `--data-dir <dir>`（兼容旧名 `--config <path>`）；
2. 环境变量 `FORMATNAME_DATA_DIR`（兼容别名 `FNM_DATA_DIR`）；
3. **已安装的 FormatName 桌面版的数据目录**（`fmn app` 能看到探测结果）；
4. AppImage：`.AppImage` 文件所在目录的 `data/`；
5. 可执行文件同目录的 `data/`（Windows 便携版、Linux tar.gz 便携版）；
6. macOS：可执行文件在 `Foo.app/Contents/MacOS/` 里时，数据目录取 **`.app` 所在目录**的 `data/`
   （不写进应用包内；旧版本写进包内的数据会被复制迁移一次，旧目录保留）；
7. 系统标准路径（`%APPDATA%` / `~/Library/Application Support` / `~/.local/share` 下的
   `com.formatname.app`）；
8. 临时目录兜底。

`--isolated` 跳过第 3 步，用独立状态目录（`%APPDATA%\fmn` 或 `~/.config/fmn`），
适合与桌面端并行处理另一批作业。

### 状态结构（v2）

```json
{
  "step": 3,
  "rosterFingerprint": "a4187023:2",
  "roster": {
    "headers": ["姓名", "学号"],
    "rows": [["张三", "01"], ["李四", "02"]],
    "source": "csv"
  },
  "selectedKeywords": ["姓名"],
  "formatSegments": [
    { "id": "field-1", "kind": "field", "value": "姓名" },
    { "id": "sep-1", "kind": "separator", "value": "_" }
  ],
  "fileSource": { "mode": "folder", "folderPath": "D:\\作业", "entries": ["张三.docx"] },
  "mappings": [{ "fileName": "张三.docx", "rowIndex": 0 }],
  "version": 2,
  "revision": 7,
  "updatedAt": "2026-01-01T00:00:00Z"
}
```

| 字段 | 含义 |
| :--- | :--- |
| `step` | 当前步骤（1–6） |
| `rosterFingerprint` | 花名册内容的哈希，用来判断「是否换了花名册」 |
| `roster` | 花名册内容（`rows` 不含表头行） |
| `selectedKeywords` | 参与匹配的列，顺序即优先级 |
| `formatSegments` | 命名格式：字段段与分隔符段 |
| `fileSource` | 文件来源：`pasted-list` 或 `folder` |
| `mappings` | 文件到花名册行的映射 |
| `version` | 状态结构版本（当前 2） |
| `revision` | 单调递增的写入序号，用于并发检测 |
| `updatedAt` | 最近一次写入时间（ISO 8601） |

### 版本与迁移

- 旧版本（v1）的状态会被**自动迁移**到 v2：补上 `revision` 与 `updatedAt`，其余字段原样保留，**不丢数据**。
- 未知版本（例如 v99）会被丢弃并从第 1 步重新开始。
- v1 的花名册指纹按 UTF-16 计算，与 v2 的 UTF-8 不同：迁移后重新导入同一份花名册会被判为「换了花名册」，
  第 2–6 步的派生状态（关键词 / 格式 / 映射）会被清空，**文件列表不受影响**。

## 并发

- 写状态前会取 `<数据目录>/.lock`（最多等 5 秒，超时报 `LOCKED`）。
- 写入是「临时文件 + 原子替换」，中途失败不会留下半个文件。
- `revision` 用于检测并发写：桌面端与 CLI 同时改状态时，后写的一方会拿到 `CONFLICT`（退出码 8），
  这时**重新载入**状态再继续，不要强行覆盖。
- 桌面端在窗口重新聚焦、以及收到 `state_changed` 事件时会重载状态，因此 CLI 的改动能立刻反映到界面上。

## 旧配置迁移

早期版本的 CLI 把配置放在 `%APPDATA%\fmn\fmn.config.json`（macOS / Linux 为 `~/.config/fmn/`）。
新版本第一次运行时，如果新位置还没有状态、旧文件存在，会**导入一次**并保留旧文件（不删除）。
导入后 `fmn config path` 会显示新的状态文件位置。

## 只读目录

数据目录不可写时（例如程序放在只读目录里），会依次回退到系统标准路径与临时目录，
保证程序仍能启动；`fmn doctor` 会显示当前实际使用的目录。
