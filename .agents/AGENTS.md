# Agent Instructions: Beaver Excel Add-in

VBA Excel Add-in for advanced formatting, cleanup, and reporting.

---

## 🚀 Architecture & Mandate
- **System Architecture**: Consult [`ARCHITECTURE.md`](file:///c:/Users/fazil_uxry2im/Documents/Beaver/Excel%20Add-in/ARCHITECTURE.md) for subsystem maps, sequence diagrams, layer dependency rules (`UI` → `Feature` → `Infra` → `Lib` → `Core`), and entry point mappings before refactoring or adding features.
- **Fearless Overhauls**: Empowered to perform high-level architectural changes, module refactoring, and codebase modernization without being blocked by micro-rules.

---

## ⚡ Workflow Commands (`Update.ps1`)
- `pwsh -File .\Update.ps1` — Standard build, lint, & test execution (skips `.xlam` export for speed).
- `pwsh -File .\Update.ps1 -ExportAddin` — Full build, test execution, & export compiled `Beaver.xlam` add-in binary inside the repo.
- `pwsh -File .\Update.ps1 -Fast` — Fast dev mode (keeps background Excel session alive).
- `pwsh -File .\Update.ps1 -LintOnly -File <path>` — Sub-second syntax check without Excel.
- `pwsh -File .\Update.ps1 -Filter "Test_*"` — Run targeted tests.
- `pwsh -File .\Update.ps1 -Status` — Show workspace health, git status, add-in build status, and lint check.
- `pwsh -File .\Push.ps1` — Full verification, version bump, `.xlam` export, commit, and push.
- **Diagnostics**: Use temporary `Test_` procedures for bug investigation; clean up once verified.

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
3. **Null-Safe Property Access**: Check range properties for `Null` before type casting.
4. **Backward Collection Loops**: Iterate backward (`Step -1`) when deleting collection items.
5. **Error Logging**: Wrap entry points and public procedures with `Infra_Error` logging.
6. **Architecture & Prefixes**: Preserve layered architecture (`UI` → `Feature` → `Infra` → `Lib` → `Core`, plus `Test`), accurate `@Dependencies:` headers, and naming prefixes (`FeatCmd_`, `Infra_`, `UI_`, `Lib_`/`Udf_`, `Test_`).
