# Project Pitfalls & Error Memory

Living log of verified build, lint, VBA, and Excel COM traps in this repo.
**Protocol**: When you encounter a non-trivial error, fix the root cause and add a concise 1–3 line entry here (under 100 lines total; prune/merge stale items).

---

## Build, CLI & Sandbox
1. **Excel COM requires `BypassSandbox: true`**: Sandboxed shells block Excel COM (`E_ACCESSDENIED` / `0x80070005`). Run `-LintOnly` and `-Status` with `BypassSandbox: false`, and any `Update.ps1` build/test/`-ExportAddin` command with `BypassSandbox: true`.
2. **`rg` is not installed**: Use PowerShell `Select-String -Path ... -Pattern ...` for workspace search.
3. **Comment-only edits don't trigger rebuilds**: `Get-VbaStructuralHash` strips VBA comments (`'`) before hashing. To force-import a module into `Beaver.xlsm`, pass `-File "Modules/.../MyModule.bas"`.
4. **Pre-existing mixed line endings on `-Force`**: `Update.ps1 -LintOnly -Force` checks all files for mixed CRLF/LF. Run `Update.ps1 -LintOnly -AutoFix` (or `-Force -AutoFix`) to normalize before `-Force` lints.
5. **Workbook sync drift & incremental deferred saves**: Never save `Beaver.xlsm` manually in VBE after failed runs. Note that `Test.ps1` closes `$testWorkbook.Close($false)` in `finally`, which can discard deferred incremental VBA imports before `Update.ps1` Save-On-Success; always verify/use `pwsh -File .\Update.ps1 -Force -AutoFix` when syncing `.bas`/`.cls`/`.frm` edits into `Beaver.xlsm`.

## VBA & Excel Runtime
6. **`Infra_AppStateGuard` must be activated**: `Dim g As New Infra_AppStateGuard` alone does nothing; always call `g.ApplySilent`, `g.UpdateState`, or `g.Silent` (Linter Rule H).
7. **`.MergeCells` / `.NumberFormat` return `Null` on mixed ranges**: Read into a `Variant` and check `IsNull(v)` or `VarType(v) = vbBoolean` / `vbString` before casting (Linter Rule I).
8. **`.Find` / `.Replace` inherit sticky Excel dialog state**: Always specify `LookAt:=` on `.Find`/`.Replace` with `What:=`, plus `SearchFormat:=False, ReplaceFormat:=False` on `.Replace` (Linter Rule J).
9. **No raw `DoEvents` in `FeatCmd_*`**: Use `Infra_Progress.YieldIfDue` inside loops to keep Excel responsive without UI-freeze overhead (Linter Rule K).
10. **Indian lakh/crore numbers (`12,84,014.61`) & `IsNumeric`**: Excel/US locales keep Indian-grouped text as strings, while VBA `IsNumeric` on `en-US` accepts arbitrary commas (even `"1,23,45"`). Always use `Infra_ValueConversion.TryConvertToNumber` (includes `StripIndianGroupingCommas`), and don't assert `Not IsNumeric("1,23,45")` on `en-US`.
11. **UTF-8 without BOM**: Always save `.bas`, `.cls`, `.frm` as UTF-8 without BOM and consistent line endings (Linter Rule G).
12. **VBA `And`/`Or` do not short-circuit**: Guard bounds checks like `If idx <= fLen Then ch = AscW(Mid$(s, idx, 1))` in nested `If`s — `If idx <= fLen And AscW(Mid$(s, idx, 1)) = ...` evaluates both sides and throws Error 5 when `idx > fLen`.
13. **Dependency scans on huge workbooks**: Avoid eager per-cell formula parsing or per-cell subroutine calls on 40k+ formulas; use Excel's native `Range.DirectDependents` for same-sheet lookups and fast A1 bounds pre-filtering before `ParseFormulaReferencesCore`.
