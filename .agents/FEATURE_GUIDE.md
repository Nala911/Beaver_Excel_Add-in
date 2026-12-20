# Feature & Improvement Cheat-Sheet

Fast-path reference for adding features, improving performance, and saving context window.

---

## 1. Context-Saving Lookup Rules
- **Don't read whole files**: Use `Select-String -Path "Modules\...\*.cls" -Pattern "..."` first, then `read_file` with `StartLine`/`EndLine` (<150 lines).
- **Don't read all of `ARCHITECTURE.md`**: Lines 1–95 cover rules, lifecycle, and subsystems; lines 96–140 cover UI entry points; search Section 7 for a specific module instead of reading the whole table.
- **Targeted test runs**: Use `-Filter "Test_Feat_<Name>*"` during iteration; run `-ExportAddin` (or `-FullVerify -ExportAddin -GenerateDocs` for structural/cross-cutting changes) at delivery.

## 2. Adding or Improving a Feature
1. **Scaffold** (new feature only): `pwsh -File .\Update.ps1 -AddFeature -ControlId "BtnMyFeat" -Label "My Feat" -Group "GrpReports"` (or edit `features.json`).
2. **Command class**: `Modules/Commands/FeatCmd_<Name>.cls` implementing `ICommand` (and `IBatchProcessor` / `ICellTransformer` for range transforms).
3. **Decoupled UI**: Put option pickers in `Modules/UI/UI_Dialog<Name>.bas` + typed request in `Modules/Core/<Name>Request.cls`, resolved via `AppContainer.Resolve("IUIFactory")`.
4. **Unit tests**: Add `Modules/Tests/Test_Feat_<Name>.bas` (`@Category: Test`).
5. **Deliver**: Run `pwsh -File .\Update.ps1 -Filter "Test_Feat_<Name>*" -ExportAddin` (or `-FullVerify -ExportAddin -GenerateDocs` for wider changes) so `Beaver.xlam` is updated.

## 3. Shared Services to Reuse (Do Not Reimplement)
| Need | Use | Module |
| :--- | :--- | :--- |
| Suppress ScreenUpdating/Calc/Events | `Infra_AppStateGuard` (`.ApplySilent`) | `Modules/Infrastructure/Infra_AppStateGuard.cls` |
| Multi-sheet / range batch loop + Undo | `Infra_BatchProcessor.Execute` | `Modules/Infrastructure/Infra_BatchProcessor.bas` |
| In-memory 2D array cell transform | `Infra_CommandSupport.ProcessRangeUnified` | `Modules/Infrastructure/Infra_CommandSupport.bas` |
| Responsive yielding in loops | `Infra_Progress.YieldIfDue` | `Modules/Infrastructure/Infra_Progress.bas` |
| Number/text/date parsing (incl. Indian ₹/lakh) | `Infra_ValueConversion.TryConvertToNumber` | `Modules/Infrastructure/Infra_ValueConversion.bas` |
| Prompts, progress, info/warnings | `Infra_Interaction` | `Modules/Infrastructure/Infra_Interaction.bas` |
| Error tracking & logging | `Infra_Error.Track` / `HandleError` | `Modules/Infrastructure/Infra_Error.cls` |
| Snapshot Undo | `Infra_Undo` | `Modules/Infrastructure/Infra_Undo.bas` |
