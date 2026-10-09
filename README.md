# XLS → XLSX Converter

A standalone Windows Forms app, spun out of `ITHelpdeskToolkit`'s Excel
troubleshooter, dedicated to one job: converting legacy `.xls` (and
`.xlsb`/`.xlsm`/`.xlt`/`.xlw`) workbooks to `.xlsx`.

---

### 💼 Work With Me

Enjoying this project or need something custom?

I'm available for freelance work, whether it's **building something new, fixing issues, or improving existing projects**.

[![Hire Me on Fiverr](https://img.shields.io/badge/Hire_Me_on-Fiverr-1DBF73?style=for-the-badge)](https://www.fiverr.com/s/0DDdX0r)

---

Styled like Excel itself (green ribbon header, white cards, flat green
buttons), it supports:

- **Multi-select** via the "Add Files…" dialog (`Multiselect = true`)
- **Drag & drop** — drop one or many files onto the dashed drop zone, the
  file list, or anywhere on the window; dropping a folder picks up every
  supported workbook inside it
- Per-file status in the list (Queued → Converting… → ✓ Done / ✗ Failed)
- Option to save `.xlsx` files next to the source, or into a chosen output
  folder
- Uses a hidden Excel COM instance to do the actual conversion (same
  technique as the toolkit's `ExcelRepairService`), so formatting and
  formulas come out exactly as a real "Save As" would produce. **Desktop
  Microsoft Excel must be installed** on the machine that runs this app —
  there's no bundled conversion engine.

## Project layout

```
ExcelConverterTool/
├── Program.cs                    entry point
├── MainForm.cs                   the whole UI (drop zone, list, buttons)
├── Controls/ExcelButton.cs       flat, rounded, Excel-green button
├── Theme/ExcelColors.cs          Excel-styled color palette
├── Services/ConversionService.cs Excel COM conversion via PowerShell
├── ExcelConverterTool.csproj
└── .github/workflows/build.yml   CI build → downloadable .exe artifact
```

## Building it — you don't need a local dev environment

I built this in a Linux sandbox, which can't compile a Windows Desktop
(WinForms) app — that needs the .NET *Windows* desktop workload, which only
installs on Windows. So instead of a compiled .exe, you're getting the full
source **plus a GitHub Actions workflow that builds it for you for free**:

1. Push this folder to a GitHub repo (or add it to your existing
   `ITHelpdeskToolkit` repo as a second project/folder).
2. GitHub Actions will automatically run `.github/workflows/build.yml` on
   push, using a free `windows-latest` runner.
3. When the run finishes, open the workflow run → **Artifacts** →
   download `ExcelConverterTool-win-x64`. That's a single, self-contained
   `ExcelConverterTool.exe` — no .NET install required to run it.
4. You can also trigger it manually anytime from the **Actions** tab
   ("Run workflow" button — `workflow_dispatch` is enabled).

### If you do get access to a Windows machine with .NET 8 SDK

```powershell
cd ExcelConverterTool
dotnet run                     # run directly
# or, to produce a standalone exe:
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -o publish
```

The exe will be at `publish\ExcelConverterTool.exe`.

## Notes / possible follow-ups

- Conversion runs one file at a time on the UI thread's async loop (simple
  and reliable); if you routinely convert 50+ files, say so and I can move
  it to a background `Task` queue with cancellation and a progress bar
  that doesn't rely on `Application.DoEvents()`.
- No app icon is wired up — drop an `.ico` into `Assets\app.ico` and the
  `.csproj` will pick it up automatically (see the `ApplicationIcon`
  condition).
