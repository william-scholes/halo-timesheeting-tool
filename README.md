# HaloPSA Weekly Timesheet & Work Notes Tool

A Windows PowerShell + WPF desktop tool for HaloPSA that combines **crash-safe daily work-note logging**, optional **100% local AI summarization via `llama.cpp`**, and a **weekly Mon–Sun timesheet submission grid**.

> **Project Lineage:** This is an extended standalone edition originally built on [jaredivan/halo-timesheeting-tool](https://github.com/jaredivan/halo-timesheeting-tool), maintained independently with a 2-tab daily logging workflow, local LLM pipeline, Quick Time support, and safety hardening.

---

## Key Features

### Work Notes Tab (Default, Dark Mode)
- **Inline Work Blocks:** Log daily entries with a searchable Ticket dropdown (`#ID | Client | Project | Summary`), 15-minute `Start` / `End` time pickers (`07:00`–`20:00`), and multi-line notes.
- **Crash-Safe Atomic Persistence:** Automatically saves work logs as Markdown under `local_data/` with rolling `.snapshots/` backups, crash recovery, and week navigation.
- **Fast Day Management:** Import pasted scratchpad logs (`Paste Raw Notepad++`), wipe a single day cleanly (`Clear Day`), and keep working offline using the cached ticket catalog.

### Local AI Summarization (`llama.cpp`)
- **Zero Cloud Dependency:** Launches and manages a local `llama-server.exe` bound strictly to `127.0.0.1` (tested with Gemma 4 E4B `Q4_K_M` GGUF) and stops managed servers cleanly when done.
- **Deterministic Time Math:** Aggregates block durations per ticket/day and applies ceiling rounding to `0.25h` increments, caching AI summaries to avoid redundant model runs.
- **AI Work Notes Review & Reconciliation:** Interactive review dialog to assign unmatched blocks (`Move Mapped Rows -> Ready`), toggle **Add On Top** vs. replace against existing Halo hours, edit notes inline, and apply reconciled rows straight to the grid.

### Timesheet Grid Tab
- **Full Mon–Sun Matrix:** Handles **Consulting**, **Project**, **Service Request** (private status-preserving posting), **Evergreen**, and **Quick Time** (`Admin` `#-101` / `Internal Meeting` `#-102` via `POST /api/TimesheetEvent`).
- **Per-Day Notes & Overrides:** Supports independent per-day `DayNotes` with cell hover tooltips, right-click cell note editing, per-row charge-code selection, Override popups (`Note`, charge code, end time), and `0.25h` diff validation.

### Token & Submission Safety
- **Live JWT Expiry Badge:** Decodes your Bearer token locally to show remaining lifetime (`Valid`, `Expiring Soon`, `Expired`) and warns before submitting.
- **Mid-Submit HTTP `401` Recovery:** Pauses cleanly if your token expires mid-submission so you can paste a fresh token and resume from the exact remaining entries.
- **Human-Error Guards:** Checks for week mismatches, warns on unsubmitted grid changes before reloading or closing, and shows a full pre-submit confirmation summary.

---

## Requirements

- **OS:** Windows 10 / Windows 11 (uses WPF assemblies)
- **PowerShell:** PowerShell 7+ (`pwsh`) recommended; Windows PowerShell 5.1 is also supported
- **HaloPSA:** Valid HaloPSA account and Bearer token (copied from browser DevTools)
- **Optional Local AI:** [`llama.cpp`](https://github.com/ggml-org/llama.cpp) (`llama-server.exe`) and a local `.gguf` model (store large binaries outside synced folders like OneDrive, e.g., `C:\apps\llama.cpp\` and `C:\apps\models\`)

---

## Quick Start

1. **Clone the repository:**
   ```powershell
   git clone https://github.com/william-scholes/halo-timesheeting-tool.git
   cd halo-timesheeting-tool
   ```

2. **Configure your HaloPSA tenant URL:**
   Copy `config.example.json` to `local_data\config.json` and set `"halo_url"` to your organization's HaloPSA URL (for example, `https://your-company.halopsa.com`), or configure it in the app's **AI Settings** dialog on first launch.

3. **Launch the application:**
   ```powershell
   pwsh -NoProfile -ExecutionPolicy Bypass -File .\Halo_TimeSheetTool.ps1
   ```
   You can also launch via `Halo Timesheets.lnk` (or Windows PowerShell `powershell.exe`).

4. **(Optional) Configure local AI summarization:**
   In `local_data\config.json` (or via the in-app **AI Settings** dialog), set `llama_server_path` and `model_path` to your local `llama-server.exe` and `.gguf` model.

5. **Read the illustrated guide:**
   Open `USER_GUIDE.html` in any browser or click **How It Works** in the app's top bar for full step-by-step screenshots and workflow details.

---

## Repository Structure

| File / Folder | Purpose |
| :--- | :--- |
| `Halo_TimeSheetTool.ps1` | Main WPF application entry point, shared top bar, Work Notes tab, Timesheet Grid tab, and HaloPSA API logic |
| `lib/TokenHelper.ps1` | JWT Bearer token expiry decoding and live status calculation |
| `lib/WorkLogStore.ps1` | Atomic Markdown work-log storage, snapshot backups, crash recovery, and ticket cache |
| `lib/TimeAggregator.ps1` | Duration calculation, `0.25h` ceiling rounding, raw Notepad++ parser, and Halo grid reconciliation |
| `lib/LlamaCppClient.ps1` | Managed `llama-server.exe` lifecycle and structured JSON-schema prompt calls |
| `lib/ImportReviewDialog.ps1` | Interactive **AI Work Notes Review & Reconciliation** modal dialog |
| `config.example.json` | Template for `local_data\config.json` (HaloPSA tenant `halo_url` plus `llama-server.exe` & GGUF model settings) |
| `USER_GUIDE.html` | Self-contained offline HTML user guide with embedded screenshots |
| `Halo Timesheets.lnk` | Windows shortcut for launching the tool |

---

## Privacy & Local Data

- Bearer tokens are held in memory only for the active session and never written to disk.
- All work notes, snapshots, cached tickets, AI summary caches, and personal settings live inside `local_data/`, which is excluded from Git in `.gitignore` alongside `config.json`, `*.har`, `*.gguf`, `*.jwt`, `*.log`, and `.env`.
- Local AI summarization sends prompts only to `127.0.0.1` (`llama-server.exe`); no notes leave your machine for AI processing.

---

## Attribution & License

- Originally derived from [jaredivan/halo-timesheeting-tool](https://github.com/jaredivan/halo-timesheeting-tool).
- Licensed under the [MIT License](LICENSE).
