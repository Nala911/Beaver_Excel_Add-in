# Agent Instructions: Beaver Excel Add-in

VBA Excel Add-in for advanced formatting, cleanup, and reporting.

---

## 🚀 Architecture, Speed & Error Memory
- **System Blueprint**: Consult [`ARCHITECTURE.md`](file:///c:/Users/fazil_uxry2im/Documents/Beaver/Excel%20Add-in/ARCHITECTURE.md) (read lines 1–140 or search Section 7 via `Select-String` to save context) for layer rules (`UI` → `Feature` → `Infra` → `Lib` → `Core`) and entry points.
- **Feature Cheat-Sheet**: Read [`FEATURE_GUIDE.md`](file:///c:/Users/fazil_uxry2im/Documents/Beaver/Excel%20Add-in/.agents/FEATURE_GUIDE.md) before adding or optimizing features so shared services (`Infra_BatchProcessor`, `ProcessRangeUnified`, `Infra_AppStateGuard`, `Infra_ValueConversion`) are reused instead of reinvented.
- **Error Memory & Self-Healing**: Check [`PITFALLS.md`](file:///c:/Users/fazil_uxry2im/Documents/Beaver/Excel%20Add-in/.agents/PITFALLS.md) before debugging build/lint/VBA/COM issues. When you encounter and fix a non-obvious error, add a concise 1–3 line note to `PITFALLS.md` so future agents don't repeat it.
- **Fearless Overhauls**: Empowered to perform high-level architectural changes, module refactoring, and codebase modernization without being blocked by micro-rules.

---

## ⚡ Workflow Commands (`Update.ps1`)
- `pwsh -File .\Update.ps1` — Standard incremental build, lint, & smart test execution (skips `.xlam` export for speed).
- `pwsh -File .\Update.ps1 -FullVerify -ExportAddin -GenerateDocs` — Run the full unit test suite + headless callback tests without smart-test skipping, export `Beaver.xlam`, and sync `ARCHITECTURE.md`.
- `pwsh -File .\Update.ps1 -ExportAddin` — Build, test execution, & export compiled `Beaver.xlam` add-in binary inside the repo.
- `pwsh -File .\Update.ps1 -Fast` — Fast dev mode (keeps background Excel session alive).
- `pwsh -File .\Update.ps1 -LintOnly -File <path>` — Sub-second syntax check without Excel (`-AutoFix` normalizes BOM/mixed line endings).
- `pwsh -File .\Update.ps1 -Filter "Test_*"` — Run targeted tests.
- `pwsh -File .\Update.ps1 -Status` — Show workspace health, git status, add-in build status, and lint check.
- `pwsh -File .\Push.ps1` — Full verification, version bump, `.xlam` export, commit, and push.
- **Diagnostics**: Use temporary `Test_` procedures for bug investigation; clean up once verified.
- **Sandbox & CLI Environment (Windows)**:
  - Run `-LintOnly` and `-Status` in standard sandbox mode (`BypassSandbox: false`), and run Excel COM commands (`Update.ps1` builds/tests/`-ExportAddin`) with `BypassSandbox: true` (sandboxes block COM `E_ACCESSDENIED`).
  - `rg` (ripgrep) is not installed in this environment; use PowerShell `Select-String` for fast workspace searches.

---

## 🧩 Adding New Features (Self-Sustaining Workflow)
1. **Scaffold**: Run `pwsh -File .\Update.ps1 -AddFeature -ControlId "BtnMyFeature" -Label "My Feature" -Group "GrpReports"` (or edit [`features.json`](file:///c:/Users/fazil_uxry2im/Documents/Beaver/Excel%20Add-in/features.json) + run `Update.ps1`).
2. **Implement**: Build `Modules/Commands/FeatCmd_<Name>.cls` implementing `ICommand`. Keep UI prompts decoupled via `AppContainer.Resolve("IUIFactory")` and `Infra_Interaction`.
3. **Test**: Implement thorough unit tests in `Modules/Tests/Test_Feat_<Name>.bas` (`@Category: Test`).
4. **Verify & Deliver**: Run `pwsh -File .\Update.ps1 -ExportAddin -GenerateDocs` so all tests pass, `ARCHITECTURE.md` stays synced, and `Beaver.xlam` is updated inside the repo.

---

## 🛡️ Non-Negotiable Rules
1. **Option Explicit**: Line 1 of every `.bas`, `.cls`, `.frm` module.
2. **Worksheet Qualification**: Always qualify range calls (`ws.Range`, `ws.Cells`).
3. **Null-Safe Property Access**: Check range properties (especially `.MergeCells`, `.NumberFormat`) for `Null`/`VarType` via `Variant` before type casting.
4. **Backward Collection Loops**: Iterate backward (`Step -1`) when deleting collection items.
5. **Error Logging**: Wrap entry points and public procedures with `Infra_Error` logging.
6. **App State, Find/Replace & Yielding**: Every `Infra_AppStateGuard` in feature/infra/UI code must call `.ApplySilent`, `.UpdateState`, or `.Silent`; Excel `.Find`/`.Replace` calls with `What:=` must explicitly specify `LookAt:=` (and `SearchFormat:=False, ReplaceFormat:=False` on `.Replace`); use `Infra_Progress.YieldIfDue` instead of raw `DoEvents` in `FeatCmd_*`.
7. **Encoding & Line Endings**: Save VBA modules as UTF-8 without BOM and without mixed CRLF/LF line endings (`-AutoFix` normalizes if needed).
8. **Architecture & Prefixes**: Preserve layered architecture (`UI` → `Feature` → `Infra` → `Lib` → `Core`, plus `Test`), accurate `@Dependencies:` headers, and naming prefixes (`FeatCmd_`, `Infra_`, `UI_`, `Lib_`/`Udf_`, `Test_`).
