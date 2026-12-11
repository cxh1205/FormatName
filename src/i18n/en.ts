/** English dictionary keyed by the Simplified Chinese source text. */
const en: Record<string, string> = {
  // App shell
  '设置': 'Settings',
  '简体中文': '简体中文',
  '繁體中文': '繁體中文',
  '语言': 'Language',
  '正在恢复上次进度…': 'Restoring your last session…',
  '保存中…': 'Saving…',
  '已自动保存': 'Saved automatically',
  '尚未保存': 'Not saved yet',
  '工作流状态会在步骤切换与关键改动后自动保存':
    'Workflow state is saved automatically after step changes and key edits',
  '最小化': 'Minimize',
  '最大化 / 还原': 'Maximize / Restore',
  '关闭': 'Close',
  '上一步': 'Back',
  '下一步': 'Next',
  '本步已就绪，可以继续。': 'This step is ready. You can continue.',
  '执行后仍可回到任意步骤修改，改动会自动重置后续结果。':
    'You can still go back and edit any step after running. Changes reset later results.',

  // Six steps
  '传花名册': 'Import roster',
  '选关键词': 'Pick keywords',
  '排新格式': 'Build format',
  '列文件名': 'List files',
  '对新旧名': 'Match names',
  '改文件名': 'Rename files',
  '上传表格或粘贴花名册，确认表头': 'Upload a table or paste a roster, then confirm the header',
  '查看列统计，按推荐策略勾选参与匹配的列':
    'Review column stats and tick the columns used for matching',
  '拖拽编排命名格式，分隔符是独立元素':
    'Drag to build the naming format; separators are separate elements',
  '确认要重命名的文件': 'Confirm the files to rename',
  '把每个文件对应到学生，核对新旧名称': 'Map each file to a student and review the new names',
  '执行重命名，或复制终端命令': 'Run the rename, or copy a terminal command',

  // Settings
  '外观': 'Appearance',
  '主题': 'Theme',
  '亮色': 'Light',
  '暗色': 'Dark',
  '跟随系统': 'System',
  '当前生效：{mode}': 'Active: {mode}',
  '（跟随系统）': ' (follows system)',
  '主色': 'Accent color',
  '自定义': 'Custom',
  '恢复默认': 'Reset',
  '关闭设置': 'Close settings',
  '工作流步骤': 'Workflow steps',
  '紫罗兰': 'Violet',
  '海蓝': 'Ocean blue',
  '青碧': 'Teal',
  '松绿': 'Pine green',
  '琥珀': 'Amber',
  '玫红': 'Rose',

  // Validation and strategy
  '请先解析花名册': 'Parse a roster first',
  '至少勾选一个关键词列': 'Select at least one keyword column',
  '命名格式中至少需要一个字段': 'The format needs at least one field',
  '请先选择作业文件夹': 'Choose the assignment folder first',
  '请粘贴文件名列表': 'Paste a file list',
  '还有文件未映射到学生': 'Some files are not mapped to a student',
  '内置策略（姓名优先）': 'Built-in (name first)',
  '检测到姓名类列，优先用姓名匹配': 'Name-like columns found; matching by name first',
  '没有姓名类列，改用学号 / 工号 / 证件号类列':
    'No name-like column; using student number / employee ID columns',
  '没有姓名或学号类列，改用重复率为 0 的列':
    'No name or ID column; using columns with no duplicate values',
  '所有列都有重复值，先选唯一值最多的一列':
    'Every column has duplicates; picking the one with the most unique values',
  '没有可用的关键词列': 'No usable keyword column',

  // Step 1
  '上传文件': 'Upload file',
  '支持 .xlsx / .xls / .csv 表格文件，也可以直接把文件拖进来。':
    'Supports .xlsx / .xls / .csv tables, or drop a file here.',
  '解析中…': 'Reading…',
  '选择文件': 'Choose file',
  '粘贴 CSV': 'Paste CSV',
  '逗号、制表符、分号都能识别，带引号的字段也能正确解析。':
    'Commas, tabs and semicolons are detected; quoted fields are supported.',
  '解析 CSV': 'Parse CSV',
  '粘贴 Excel 内容': 'Paste Excel content',
  '在 Excel 里选中区域后复制，直接在本区域按 Ctrl+V。':
    'Select a range in Excel and copy it, then press Ctrl+V here.',
  '点这里，然后按 Ctrl / Cmd + V 粘贴': 'Click here, then press Ctrl / Cmd + V',
  '优先读取剪贴板里的 HTML 表格，保留原有行列；拿不到表格时按纯文本解析。':
    'Reads the clipboard HTML table first to keep columns; falls back to plain text.',
  '首行是表头': 'First row is the header',
  '{rows} 行 · {cols} 列': '{rows} rows · {cols} columns',
  '共 {rows} 行 · {cols} 列': '{rows} rows · {cols} columns',
  '已解析 {rows} 行数据': 'Parsed {rows} data rows',
  '还没有解析出花名册': 'No roster parsed yet',
  '清空重来': 'Start over',
  '使用这份花名册': 'Use this roster',
  'Excel 文件': 'Excel file',
  'Excel 粘贴': 'Excel paste',
  '文本粘贴': 'Text paste',

  // Step 2
  '已选 {count} 列': '{count} column(s) selected',
  '还没有花名册数据': 'No roster data yet',
  '请回到第 1 步上传或粘贴花名册。': 'Go back to step 1 to upload or paste a roster.',
  '推荐依据：{reason}': 'Why: {reason}',
  '推荐勾选：{headers}': 'Suggested: {headers}',
  '列统计': 'Column stats',
  '唯一值越多的列越适合做关键词；非空率低或重复组多，说明这一列容易匹配失败或撞车。':
    'Columns with more unique values work better as keywords; low fill rate or many duplicate groups make matching fail or collide.',
  '匹配顺序': 'Match order',
  '使用推荐': 'Use suggestion',
  '上移': 'Move up',
  '提高优先级': 'Higher priority',
  '下移': 'Move down',
  '降低优先级': 'Lower priority',
  '移除': 'Remove',
  '还没有勾选任何列。至少勾选一列才能继续。':
    'No columns selected yet. Select at least one to continue.',
  '排在前面的列优先参与匹配；前一列对不上时才用下一列。':
    'Earlier columns are matched first; later columns are used only when earlier ones fail.',
  '全部取消': 'Clear all',
  '这些取值重复，匹配时会撞车': 'These values repeat and will collide during matching',
  '重复的取值需要在第 5 步手动指定，或补充更多关键词列来提高区分度。':
    'Duplicate values must be picked manually in step 5, or add more keyword columns to tell them apart.',
  '匹配顺序：{order}': 'Match order: {order}',
  '第 {index} 列': 'Column {index}',
  '优先级 {priority}': 'Priority {priority}',
  '非空率': 'Fill rate',
  '唯一值': 'Unique',
  '重复组': 'Duplicate groups',

  // Step 3
  '空格式': 'Empty format',
  '花名册还没有表头': 'The roster has no header yet',
  '请回到第 1 步重新解析花名册。': 'Go back to step 1 and parse the roster again.',
  '字段（拖到上方任意位置，点击则加到末尾）':
    'Fields (drag anywhere above, or click to append)',
  '拖入或点击添加字段「{value}」': 'Drag in or click to add the field "{value}"',
  '分隔符（拖到上方任意位置，点击则加到末尾）':
    'Separators (drag anywhere above, or click to append)',
  '拖入或点击添加分隔符「{value}」': 'Drag in or click to add the separator "{value}"',
  '自定义分隔符': 'Custom separator',
  '添加': 'Add',
  '添加自定义分隔符': 'Add a custom separator',
  '请换一个字符': 'Please use another character',
  '花名册里有文件名不支持的字符': 'The roster contains characters that are not allowed in file names',
  '生成的名字会自动去掉它们': 'generated names will drop them automatically',
  '实时预览': 'Live preview',
  '扩展名保持不变，这里只显示主名': 'The extension is kept; only the base name is shown',
  '花名册没有数据行，无法预览。': 'The roster has no data rows to preview.',
  '（空文件名）': '(empty file name)',
  '重名': 'Duplicate',
  '仅显示前 {shown} 行，共 {total} 行。': 'Showing the first {shown} of {total} rows.',
  '格式中至少需要一个字段': 'The format needs at least one field',
  '{count} 组重名，可在第 5 步手动区分': '{count} duplicate group(s); resolve them in step 5',
  '格式已就绪': 'Format ready',
  '重置为默认': 'Reset to default',
  '拖动整块调整顺序': 'Drag to reorder',
  '移除 {name}': 'Remove {name}',
  '空格': 'Space',

  // Step 4
  '{count} 个文件': '{count} file(s)',
  '暂无文件': 'No files',
  '来源：桌面文件夹': 'Source: desktop folder',
  '来源：网页粘贴': 'Source: pasted list',
  '更换文件来源会清空第 5–6 步的映射，花名册与格式保留。':
    'Changing the source clears mappings in steps 5–6; the roster and format are kept.',
  '已选': 'Selected',

  // Step 5
  '{mapped} / {total} 已映射': '{mapped} / {total} mapped',
  '还有 {count} 个文件未映射': '{count} file(s) still unmapped',
  '映射完成，可以继续': 'Mapping complete. You can continue.',
  '还没有文件清单': 'No file list yet',
  '3.0 只做文件名匹配，不读取文件内容。': '3.0 matches file names only; file contents are not read.',

  // Mapping queue
  '已映射': 'Mapped',
  '需裁决': 'Needs review',
  '未匹配': 'Unmatched',
  '还没有花名册': 'No roster yet',
  '请回到第 1 步解析花名册后再做映射。': 'Go back to step 1 and parse a roster before mapping.',
  '共 {count} 个文件': '{count} files in total',
  '已映射 {count}': '{count} mapped',
  '待处理 {count}': '{count} pending',
  '重复 {count}': '{count} duplicate',
  '未匹配 {count}': '{count} unmatched',
  '自动编号 {count}': '{count} auto-numbered',
  '重复映射 {count} 组': '{count} duplicate mapping group(s)',
  '重新自动匹配': 'Auto-match again',
  '清空映射': 'Clear mappings',
  '文件队列': 'File queue',
  '全部 {count}': 'All {count}',
  '重名·已编号': 'Duplicate · numbered',
  '同一学生重复': 'Same student twice',
  '{count} 个候选人': '{count} candidate(s)',
  '用建议': 'Use suggestion',
  '取消': 'Cancel',
  '原名': 'Old name',
  '新名': 'New name',
  '待命名': 'Unnamed',
  '所有文件都处理完了。': 'All files are processed.',
  '这个筛选下没有文件。': 'No files match this filter.',
  '花名册': 'Roster',
  '搜索学生': 'Search students',
  '正在为 {name} 选择学生': 'Choosing a student for {name}',
  '先在左侧点一个文件，再点右侧学生完成映射':
    'Pick a file on the left, then a student on the right to map it',
  '已被 {count} 个文件占用': 'Used by {count} file(s)',
  '没有匹配的学生': 'No matching student',
  '自由输入新文件名（如：张三 补交）': 'Enter a new file name (e.g. 张三 补交)',
  '自由输入新文件名': 'Custom file name',
  '使用': 'Use',
  '自定义名称不关联花名册行；关键词为 {keywords}。':
    'A custom name is not linked to a roster row; keywords: {keywords}.',
  '（未选择）': '(none selected)',

  // File source
  '选择作业文件夹': 'Choose assignment folder',
  '桌面端': 'Desktop',
  '应用会读取该文件夹下的文件（不递归、跳过子目录与隐藏文件）。':
    'Reads files directly in this folder (not recursive; subfolders and hidden files are skipped).',
  '读取中…': 'Reading…',
  '刷新列表': 'Refresh list',
  '清空': 'Clear',
  '或直接输入文件夹路径，例如 D:\\作业': 'Or type a folder path, e.g. D:\\homework',
  '文件夹路径': 'Folder path',
  '校验路径并读取其中的文件': 'Validate the path and list its files',
  '使用此路径': 'Use this path',
  '系统选择框只返回文件夹路径，无法读取框内已打开的文件；选完或输入后，下方会列出该文件夹里的文件。':
    'The system picker returns only a folder path and cannot read files already open in it; after choosing or typing, the files are listed below.',
  '获取文件名列表（自动复制）': 'Get the file-name list (auto-copied)',
  '粘贴文件名列表': 'Paste a file-name list',
  '网页端': 'Web',
  '把作业文件夹里的文件名粘贴到这里，每行一个。浏览器不允许网页读取本地目录，这是硬限制，所以网页端以「生成命令」而不是「直接重命名」的方式工作。':
    'Paste the file names from the assignment folder here, one per line. Browsers cannot read local folders, so the web version generates commands instead of renaming directly.',
  '解析列表': 'Parse list',
  '上传 .txt 文件': 'Upload .txt',
  '文件清单': 'File list',
  '执行后文件名会打印并复制到剪贴板（需要安装 xclip 或 wl-copy）；回到本页在输入框按 Ctrl / Cmd + V 粘贴。':
    'The file names are printed and copied to the clipboard (requires xclip or wl-copy); come back and press Ctrl / Cmd + V.',
  '执行后文件名会打印在终端，同时写入剪贴板；回到本页在输入框按 Ctrl / Cmd + V 直接粘贴。':
    'The file names are printed in the terminal and copied to the clipboard; come back and press Ctrl / Cmd + V.',

  // Command panel / guide
  '复制失败：{message}': 'Copy failed: {message}',
  '命令': 'Command',
  '如何在这个文件夹里打开终端': 'How to open a terminal in this folder',
  '如何打开终端': 'How to open a terminal',
  '（还没有可生成的命令）': '(no commands yet)',
  '已复制': 'Copied',
  '复制命令': 'Copy commands',
  '命令格式': 'Command format',
  '其他命令格式': 'Other command formats',
  '选择命令格式': 'Choose a command format',
  '知道了': 'Got it',

  // Step 6
  '{count} 个文件待改名': '{count} file(s) to rename',
  '有 {count} 个问题需要先解决': '{count} issue(s) must be resolved first',
  '还有 {count} 个问题未显示。': '{count} more issue(s) not shown.',
  '未选择文件夹': 'No folder selected',
  '自动编号 {count} 个重名': '{count} duplicate(s) auto-numbered',
  '改名结果会写入状态目录下的 rename-manifest JSON，便于回查。':
    'Results are written to a rename-manifest JSON in the state folder for later review.',
  '没有需要改名的文件。': 'No files need renaming.',
  '执行中…': 'Running…',
  '执行重命名（{count}）': 'Run rename ({count})',
  '重新读取文件夹': 'Reload folder',
  '成功 {count} 个': '{count} succeeded',
  '，失败 {count} 个': ', {count} failed',
  '回退（撤销本次重命名）': 'Rollback (undo this rename)',
  '如果刚才的结果不对，可以按反向计划把文件改回原名；回退同样会写 manifest。':
    'If the result is wrong, use the reverse plan to restore the old names; rollback also writes a manifest.',
  '回退中…': 'Rolling back…',
  '撤销本次重命名': 'Undo this rename',
  '回退成功 {count} 个': '{count} rolled back',
  '网页端不执行重命名。请先按「如何打开终端」的提示在作业文件夹里打开终端，再粘贴下面的命令。':
    'The web version cannot rename files. Open a terminal in the assignment folder first, then paste the commands below.',
  '重命名命令': 'Rename commands',
  '命令里的引号已按所选终端处理；每条命令对应一个文件。':
    'Quotes follow the selected shell; each command handles one file.',
  '共 {count} 条命令；切换命令格式后会自动记住选择。':
    '{count} command(s); your shell choice is remembered.',
  '回退命令（万一改错了）': 'Rollback commands (in case of mistakes)',
  '在同一个作业文件夹执行下面的反向命令，可以把文件名改回原来的样子。':
    'Run these reverse commands in the same folder to restore the original names.',
  '复制回退命令': 'Copy rollback commands',
  '第 6 步不显示“下一步”': 'Step 6 has no "Next" button',
  '执行后仍可回到第 4 步刷新文件清单。': 'You can still go back to step 4 to refresh the file list.',
  '复制命令后可在任意平台的终端执行。': 'Run the copied commands in a terminal on any platform.',

  // Keyword recommendation (3.0.1)
  '内置策略（号码优先）': 'Built-in (numbers first)',
  '号码类优先，姓名类次之，其余无重复列一并勾选；短数字序号、日期与长文本不推荐':
    'Numbers first, names second, then all other unique columns; short serial numbers, dates and long text are skipped',
  '已推荐 {count} 列：号码类优先，姓名类次之，其余唯一列一并勾选':
    '{count} column(s) suggested: numbers first, names second, then all other unique columns',
  '没有无重复列，先选唯一值最多的一列':
    'No unique column found; picking the column with the most unique values',
  '没有适合作为关键词的列（短序号或长文本不建议参与匹配）':
    'No suitable keyword column (short serial numbers and long text should not be matched)',
  '已跳过不适合参与匹配的列：{headers}': 'Skipped unsuitable columns: {headers}',

  // Command-line fmn guide
  '命令行 fmn': 'Command-line fmn',
  '检测失败：{message}': 'Detection failed: {message}',
  '正在检测…': 'Detecting…',
  '已安装桌面版：{version}': 'Desktop app found: {version}',
  '未知版本': 'Unknown version',
  '没有检测到已安装的 FormatName 桌面版。': 'No installed FormatName desktop app was detected.',
  '下载 fmn': 'Download fmn',
  '打开发布页': 'Open releases page',
  '复制安装命令': 'Copy install steps',
  '重新检测': 'Detect again',
  '把 fmn 放进 PATH（Windows：把解压目录加进 PATH 后用 setx PATH 确认）。':
    'Put fmn on PATH (on Windows: add the extracted folder to PATH, then confirm with setx PATH).',
  '装好后运行 fmn doctor 自检，并用 fmn status 确认与桌面端共用同一份状态。':
    'Afterwards run fmn doctor to self-check, and fmn status to confirm it shares state with the desktop app.',
  '网页版无法探测本机是否安装 fmn，状态固定为「未检测到」。':
    'The web version cannot detect whether fmn is installed locally; the status is always "not detected".',
  '需要在终端里直接执行重命名时，可从 Release 页面下载 fmn 并加入 PATH，再运行 fmn status 验证。':
    'To run renames straight from a terminal, download fmn from the releases page, put it on PATH and verify with fmn status.',

  // 错误提示：界面里不得出现裸码或未翻译的文案
  '未知错误': 'Unknown error',
  '选择文件夹失败：{message}': 'Could not open the folder: {message}',
  '无法使用该文件夹：{message}': 'Cannot use this folder: {message}',
  '读取目录失败：{message}': 'Could not read the folder: {message}',
  '读取文件失败：{message}': 'Could not read the file: {message}',
  '解析失败：{message}': 'Parsing failed: {message}',
  '执行失败：{message}': 'Rename failed: {message}',
  '回退失败：{message}': 'Rollback failed: {message}',
  '浏览器拒绝了复制请求': 'The browser refused the copy request',

  // 第 4 步：文件来源
  '还没有选择文件夹': 'No folder selected yet',
  '网页版无法读取目录，请粘贴文件名列表':
    'The web version cannot read folders; paste the file name list instead',
  '请输入文件夹路径': 'Enter a folder path',
  '没有解析到文件名，请每行粘贴一个': 'No file names parsed; paste one per line',
  '张三的作业.docx': 'Zhang San homework.docx',
  '李四 作业.pdf': 'Li Si homework.pdf',
  '王五.docx': 'Wang Wu.docx',

  // 第 1 步：花名册
  '没有解析到数据，请确认表格里有表头与至少一行数据':
    'Nothing was parsed; make sure the sheet has a header row and at least one data row',
  '请先粘贴 CSV 内容': 'Paste CSV content first',
  '没有解析到表格数据，请检查内容或换一种输入方式':
    'No table data was parsed; check the content or try another input method',
  '剪贴板里没有可解析的表格内容': 'No parseable table content in the clipboard',
  '花名册没有有效数据行': 'The roster has no valid data rows',
  '姓名,学号,班级': 'Name,Student ID,Class',
  '张三,01,三班': 'Zhang San,01,Class 3',

  // 第 3 步：格式编排
  '该列有 {count} 个单元格包含文件名不支持的字符：{chars}':
    '{count} cell(s) in this column contain characters that file names cannot use: {chars}',
  '包含文件名不支持的字符：{chars}': 'Contains characters that file names cannot use: {chars}',
  '文件名不支持这些字符：{chars}': 'File names cannot use these characters: {chars}',
  '把下方的字段与分隔符拖进来，或直接点击添加':
    'Drag fields and separators up here, or click to add them',

  // 第 5 步：映射
  '目标名重复，已自动追加编号': 'The target name was duplicated and auto-numbered',
  '同一学生被多个文件占用': 'Several files are mapped to the same student',
  '未知行': 'Unknown row',

  // 第 6 步：执行
  'Web 端不执行重命名，请复制命令到终端运行':
    'The web version cannot rename files; copy the commands and run them in a terminal',
  'Web 端不执行重命名，请复制回退命令到终端运行':
    'The web version cannot roll back; copy the rollback commands and run them in a terminal',
  '还没有选择作业文件夹，请回到第 4 步': 'No folder selected yet; go back to step 4',
  '还没有选择作业文件夹': 'No folder selected yet',
  '还有未解决的问题，先回到对应步骤修正':
    'Some issues are unresolved; fix them in the matching steps first',
  '没有需要重命名的文件': 'No files need renaming',
  '没有可回退的文件': 'No files to roll back',
  '请先执行一次重命名，再回退': 'Run a rename first, then roll back',

  // 「如何打开终端」弹窗（文案来自核心，界面按语言翻译）
  '在 Windows 中打开终端': 'Open a terminal on Windows',
  '在资源管理器里打开作业文件夹。': 'Open the assignment folder in File Explorer.',
  '点一下地址栏，输入 powershell 或 cmd 后按回车；终端会直接定位到该文件夹。':
    'Click the address bar, type powershell or cmd and press Enter; the terminal opens right in that folder.',
  '也可以按住 Shift 右键空白处，选择「在此处打开 PowerShell 窗口」（或「在此处打开命令窗口」）。':
    'Or hold Shift and right-click the blank area, then choose "Open PowerShell window here" (or "Open Command Window here").',
  'Git Bash 用户：右键空白处 → 「Git Bash Here」。':
    'Git Bash users: right-click the blank area → "Git Bash Here".',
  '路径里有中文或空格时，先确认终端标题栏显示的目录就是作业文件夹。':
    'If the path contains Chinese characters or spaces, check that the terminal title shows the assignment folder.',
  '在 macOS 中打开终端': 'Open a terminal on macOS',
  '在访达里打开作业文件夹。': 'Open the assignment folder in Finder.',
  '右键文件夹 → 服务 → 「新建位于文件夹位置的终端窗口」。':
    'Right-click the folder → Services → "New Terminal at Folder".',
  '或者打开「终端」，输入 cd 加一个空格，把文件夹拖进窗口后回车。':
    'Or open Terminal, type cd followed by a space, drag the folder into the window and press Enter.',
  '不确定路径时，可以在终端里输入 pwd 确认当前目录。':
    'If you are unsure about the path, type pwd in the terminal to confirm the current directory.',
  '在 Linux 中打开终端': 'Open a terminal on Linux',
  '在文件管理器里打开作业文件夹。': 'Open the assignment folder in the file manager.',
  '右键空白处 → 「在终端中打开」。': 'Right-click the blank area → "Open in Terminal".',
  '或者打开终端，输入 cd 后把文件夹拖进窗口再回车。':
    'Or open a terminal, type cd, drag the folder into the window and press Enter.',
  '不同桌面环境的右键菜单名称略有差异，找「Open in Terminal」即可。':
    'Right-click menu names differ between desktop environments; look for "Open in Terminal".',
}

export default en
