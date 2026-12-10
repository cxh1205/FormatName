<div align="center">
  <img src="public/app-icon.png" width="96" alt="FormatName" />

  <h1>FormatName</h1>

  <p><strong>From roster to consistent filenames, in six steps.</strong><br />Local-first · Reversible · Desktop, Web and CLI</p>

  <p>
    <a href="README.md">简体中文</a> ·
    English ·
    <a href="README.zh-TW.md">繁體中文</a>
  </p>

  <p>
    <a href="https://github.com/cxh1205/FormatName/releases/latest"><img alt="release" src="https://img.shields.io/github/v/release/cxh1205/FormatName?label=release" /></a>
    <a href="LICENSE"><img alt="license" src="https://img.shields.io/github/license/cxh1205/FormatName" /></a>
    <a href="https://github.com/cxh1205/FormatName/actions/workflows/release.yml"><img alt="release build" src="https://img.shields.io/github/actions/workflow/status/cxh1205/FormatName/release.yml?label=release%20build" /></a>
    <img alt="platforms" src="https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux%20%7C%20Web-informational" />
  </p>

  <p>
    <a href="https://cxh1205.github.io/FormatName/">🌐 Open the web app</a> ·
    <a href="https://github.com/cxh1205/FormatName/releases/latest">⬇️ Download desktop &amp; fmn</a>
  </p>
</div>

---

## What it is

FormatName is a **batch renaming tool** built for one very common situation: you have a roster (spreadsheet) and a folder full of inconsistently named assignment files.
Import the roster → pick the columns to match on → design the new filename format → list the files → map files to students → rename.

- **No guessing, no network, no uploads**: only filenames and your roster are read, and everything happens on your machine.
- **Reversible**: the desktop app and the CLI write a manifest for every run, so a rename can be undone.
- **One behaviour, three surfaces**: the desktop app and the `fmn` CLI are implemented in Rust, the web app in TypeScript; both implementations are pinned to the same specification and the same conformance fixtures.
- **Persistent state**: reopen the app and you land on the step you left; go back and replace data, and the dependent steps reset automatically.

## The six-step workflow

```mermaid
flowchart LR
  S1[1 Import roster] --> S2[2 Pick keywords] --> S3[3 Build format] --> S4[4 List files] --> S5[5 Map names] --> S6[6 Rename]
  S6 -. jump back and edit .-> S1
```

| Step | What you do | Details |
| :--- | :--- | :--- |
| 1 Import roster | Upload `.xlsx` / `.xls` / `.xlsm` / `.csv` / `.tsv`, or paste CSV / Excel content | Pasted Excel is read from `text/html` so columns survive; toggle whether the first row is a header; duplicate headers are numbered |
| 2 Pick keywords | Review per-column statistics and tick the columns used for matching | Every column with unique values is ticked by default: ID-like columns first, name-like second; short serials, dates and long text are skipped with a stated reason |
| 3 Build format | Drag fields and separators, watch the live preview | Separators are first-class elements and may repeat; illegal filename characters are highlighted and blocked |
| 4 List files | Desktop: pick the assignment folder. Web: paste the filename list or upload a `.txt` | The web app gives you the "list filenames" command for each shell (optionally copying to the clipboard) |
| 5 Map names | Review old → new names, map manually or type a free-form name | All files are shown with pending ones on top; collisions get `(1)` `(2)` suffixes |
| 6 Rename | Desktop: execute. Web: copy the command into a terminal | Desktop can undo the run; the web app gives you the rollback command |

## Feature matrix

| Capability | Web | Desktop | `fmn` CLI |
| :--- | :---: | :---: | :---: |
| Roster parsing (xlsx / xls / csv / tsv / paste) | ✅ | ✅ | ✅ |
| Column statistics & keyword recommendation | ✅ | ✅ | ✅ |
| Naming format builder / templates | ✅ | ✅ | ✅ |
| List files in a folder | paste a list | ✅ | ✅ (recursive, filters, sorting) |
| Filename matching & manual mapping | ✅ | ✅ | ✅ |
| Generate terminal commands (five shells) | ✅ | ✅ | ✅ |
| Execute the rename | — | ✅ | ✅ (dry-run by default) |
| Undo (manifest / `undo`) | rollback command | ✅ | ✅ |
| Persistent state | browser storage | `data/` next to the app | shared with the desktop app |
| Three UI languages (简体 / 繁體 / English) | ✅ | ✅ | ✅ |
| Mobile browsers (Android Back closes the open dialog first) | ✅ | — | — |
| Accent colour & light / dark mode | ✅ | ✅ | — |
| Content-recognition plugins | — | interface reserved | — |

## Quick start

### Web app (30 seconds)

Open <https://cxh1205.github.io/FormatName/> and walk through the six steps. Paste the filenames into step 4 (one per line), then pick your shell in step 6, copy the command and run it inside the assignment folder.

To try it right away, paste this roster into step 1 ("paste Excel content"):

| Name | Student ID | Class |
| :--- | :--- | :--- |
| Alice Zhang | 2024001 | Class 3 |
| Bob Li | 2024002 | Class 3 |
| Carol Wang | 2024003 | Class 4 |

Then paste these filenames into step 4:

```text
Alice Zhang assignment.docx
Bob Li assignment.pdf
2024003.txt
Untitled presentation.pptx
```

### Desktop app

1. Download the artifact for your system from the [latest release](https://github.com/cxh1205/FormatName/releases/latest) (table below).
2. **Installer**: Windows — run `*-setup.exe` (you are asked whether to keep desktop / start-menu shortcuts); macOS — open the `.dmg` and drag the app into Applications; Linux — `sudo apt install ./FormatName_*_amd64.deb`.
3. **Portable**: unzip / run directly. Data is written to `data/` next to the executable, so deleting the folder removes everything.

### `fmn` CLI

```bash
# Put the single-file binary on your PATH (no Node required)
fmn doctor                                    # environment self-check
fmn roster roster.xlsx                        # step 1: import the roster
fmn keywords --set name,id                    # step 2: pick the keyword columns
fmn format --preset name_id                   # step 3: arrange the name format
fmn files --folder ./hw --recursive           # step 4: list the files
fmn map --auto                                # step 5: match automatically
fmn plan                                      # step 6: print the plan only (no writes)
fmn run --yes                                 # execute once you are happy with the plan
fmn undo                                      # revert if needed
```

## Downloads

Every artifact lives on the [latest release](https://github.com/cxh1205/FormatName/releases/latest) page;
each file's MD5 is listed in the download table of the release notes.
Replace `<version>` with the version shown there.

| OS | Installer | Portable | CLI |
| :--- | :--- | :--- | :--- |
| Windows 10 / 11 (64-bit) | `FormatName_<version>_x64-setup.exe` | `FormatName_<version>_x64-portable.exe` | `fmn-<version>-windows-x86_64.exe` |
| macOS (Apple Silicon) | `FormatName_<version>_aarch64.dmg` | `FormatName_<version>_aarch64-portable.zip` | `fmn-<version>-macos-aarch64` |
| macOS (Intel) | `FormatName_<version>_x86_64.dmg` | `FormatName_<version>_x86_64-portable.zip` | `fmn-<version>-macos-x86_64` |
| Linux (x86_64) | `FormatName_<version>_amd64.deb` | `FormatName_<version>_amd64.AppImage`, `FormatName_<version>_amd64-portable.tar.gz` | `fmn-<version>-linux-x86_64` |
| Any | Web app: <https://cxh1205.github.io/FormatName/> | — | — |

> Portable builds and `fmn` ship with releases from v3.1.1 onwards; earlier releases only contain installers.
> The Linux `.AppImage` is large (it bundles WebKitGTK) and needs `chmod +x` after download; the `tar.gz` portable build expects WebKitGTK to be installed on the system.
> Installers do **not** bundle `fmn` — download the CLI separately.

## The `fmn` CLI

`fmn` shares the matching, naming and state contracts with the desktop app. You can walk the steps one by one or finish in a single command.

### Install

Put the downloaded single file anywhere on your PATH:

```bash
# macOS / Linux
install -m 755 fmn-<version>-macos-aarch64 /usr/local/bin/fmn

# Windows (PowerShell)
New-Item -ItemType Directory -Force "$env:LOCALAPPDATA\Programs\fmn"
Move-Item fmn-<version>-windows-x86_64.exe "$env:LOCALAPPDATA\Programs\fmn\fmn.exe"
setx PATH "$env:PATH;$env:LOCALAPPDATA\Programs\fmn"
```

The desktop app's **Settings → Command-line fmn** section shows whether `fmn` is installed, whether the version matches, and offers a download link.

### Common commands

```text
fmn status [--json]                     progress, blocker, suggested next command, state source
fmn doctor [--json]                     self-check (data dir, installed app, PATH, skill)
fmn app [--json]                        installed desktop app: path, version, data dir

fmn roster roster.xlsx [--sheet 1]      import a roster (use - to read from stdin)
fmn keywords --list [--json]            column statistics + recommendation (for humans and agents)
fmn keywords --set name,student_id      choose keywords and their priority
fmn format --preset name_id             presets: all / name_id / id_name / name / id
fmn format --custom "{name}-{id}"       custom template
fmn files --folder ./hw --recursive     list files (--include / --exclude / --sort)
fmn map --auto                          auto-match and accept confident results
fmn map --set report.docx=3             manual mapping: file = roster row (0-based)
fmn map --custom report.docx=New.docx   free-form name

fmn plan [--report out.json]            compute the plan only (no disk changes)
fmn run --dry-run                       same as above (the default)
fmn run --yes                           actually rename and write a manifest
fmn undo [--dry-run] [--yes]            revert from the manifest
fmn verify                              check the folder against the latest manifest

fmn skill install [--agent claude|codex|generic]   install the agent skill
fmn completion bash|zsh|fish|powershell            shell completions
fmn uninstall [--dry-run] [--yes]
```

### For scripts and agents

- Every command accepts `--json` and returns one envelope: `{ "ok": true, "data": …, "meta": { "version", "stateSource", "dataDir" } }`, or `{ "ok": false, "error": { "code", "message", "hint" } }` on failure.
- Exit codes: `0` success, `1` generic error, `2` usage error, `3` state not ready, `4` plan has problems, `5` partial execution failure, `6` lock or permission, `7` target not found, `8` state conflict.
- `fmn skill install` copies `SKILL.md` plus its reference documents into the skills directory of common agents; `fmn skill doctor` validates the installation and reports version drift.

### Safety

- **Nothing is written by default**: `plan` / `run` only print the plan unless you pass `--yes`.
- **Reversible**: each run writes `rename-manifest-<timestamp>.json`; `fmn undo` replays it and refuses to overwrite existing files.
- **Two-phase renaming**: files are moved to temporary names first, so `a → b` and `b → a` swaps cannot clobber each other.
- **No escaping the folder**: names must be single path segments; no network, no file contents read, no user files deleted.

### Sharing state with the desktop app

If the desktop app is installed, `fmn` finds it and reuses the same state file: a roster, keywords or format set on the command line are waiting for you in the GUI, and vice versa.

```bash
fmn app            # show the detected app and data directory
fmn --isolated …   # do not touch the desktop app's state for this run
fmn --data-dir …   # point at an explicit data directory
```

## Data & privacy

- **Nothing collected, nothing uploaded**: FormatName makes no background network requests (the only network actions are the ones you trigger, such as downloading `fmn` or opening a release page).
- **Desktop**: state lives in `data/` next to the executable (identical for installer and portable builds), so deleting the program folder removes everything; if that directory is not writable, it falls back to the standard system location.
- **Web**: state (including the roster itself) is kept in `localStorage`, so a refresh or a new session picks up where you left off.
- **Filenames only**: matching uses filenames and the roster; file contents are never read.

## Architecture at a glance

```
Frontend (Vue 3) ── engine contract ──┬─ Web engine     → packages/core-ts (pure TypeScript)
                                     └─ Desktop engine → Tauri IPC → crates/core + crates/platform (Rust)
fmn CLI ───────────────────────────────────────────────→ crates/core + crates/platform (Rust)
```

- **One contract**: `src/engine/contract.ts` lists every capability the UI may use; components and composables depend on nothing else.
- **Two engines**: Rust for desktop and CLI (native, small, direct filesystem access); TypeScript for the browser.
- **Same behaviour**: the rules live in `spec/`, and both sides are tested against the same conformance fixtures (`spec/conformance`) — a missing implementation on either side fails CI.
- **Thin shells**: Tauri commands only translate arguments, the CLI only parses arguments and formats output; all domain logic sits in `core`.

## Limitations & FAQ

| Question | Answer |
| :--- | :--- |
| Can the web app rename files directly? | No. Browsers do not allow web pages to modify local files, so the web app emits terminal commands you paste and run (PowerShell / CMD / Git Bash / macOS Bash / Linux Bash). |
| Can the web app list a folder? | No. Use the command shown in step 4, then paste the output back. |
| Does it recognise file contents? | Not yet — matching is filename-based. The interface for content recognition is reserved but not implemented. |
| "Unidentified developer" warning? | The builds are unsigned. macOS: right-click → Open, or `xattr -dr com.apple.quarantine /Applications/FormatName.app`; Windows: SmartScreen → More info → Run anyway. |
| Installer vs portable? | Identical behaviour; only distribution and uninstall differ. Both keep data in `data/` next to the program. |
| Does `fmn` need Node? | No — it is a native single-file executable. |

## Contributing

All kinds of contributions are welcome: issues, ideas, docs, code.

1. **Report a bug**: include OS, version and reproduction steps; for the desktop app attach the logs from `data/`, for the CLI attach `fmn doctor --json`.
2. **Suggest a feature**: open an issue and discuss before writing a large patch.
3. **Send a pull request**:
   - Fork, branch from `master`, and keep one PR to one concern;
   - Commit messages are written in Chinese using `<type>: <中文描述>` (see [AGENTS.md](AGENTS.md) §12);
   - When you change domain rules, update `spec/` and the conformance fixtures first, then both implementations;
   - New UI strings must be added to all three languages (简体中文 / 繁體中文 / English);
   - Keep the three READMEs in sync.
4. **Checks to run locally**:

   ```bash
   pnpm install
   pnpm test:run && pnpm build
   pnpm parity                       # cross-engine conformance
   cargo test --workspace && cargo clippy --workspace -- -D warnings
   ```

5. **What will not be merged**: background network requests, content-recognition integration (the interface is reserved), heavy dependencies such as Pinia / Tailwind / component libraries, and visual rewrites of the UI.

Keep discussions focused on the problem and on reproducible facts.

## License

[MIT](LICENSE) © FormatName contributors

## Acknowledgements

[Tauri](https://tauri.app/) · [Vue](https://vuejs.org/) · [Vite](https://vite.dev/) · [Rust](https://www.rust-lang.org/) · [SheetJS](https://sheetjs.com/) · [calamine](https://github.com/tafia/calamine) · [clap](https://github.com/clap-rs/clap) · [vue-draggable-plus](https://github.com/Alfred-Skyblue/vue-draggable-plus) · [PapaParse](https://www.papaparse.com/) · [VueUse](https://vueuse.org/)
