[CmdletBinding()]
param(
    [switch]$Force,
    [switch]$SkipLint,
    [switch]$Clean,
    [switch]$AutoFix,
    [string[]]$File
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

. (Join-Path $PSScriptRoot "BuildSupport.ps1")
. (Join-Path $PSScriptRoot "Linter.ps1")

# Initialize global caches to satisfy StrictMode
$global:BeaverLintStatusCache = @{}
$global:BeaverTestManifestCache = @{}
$global:BeaverBuildStateCache = $null
$global:BeaverFeatureManifestCache = $null
$global:BeaverFileContentCache = $null

# --- Helper Functions (Moved to lib\Generators.ps1 and lib\RibbonUtils.ps1) ---
# --- Build Execution ---

if ($Clean) {
    Write-Host "Running clean stage..." -ForegroundColor Cyan
    if (Test-Path $buildStatePath) {
        Remove-Item $buildStatePath -Force -ErrorAction SilentlyContinue
        Write-Host "  Cleared build state cache (.build_state.json)." -ForegroundColor Green
    }
    $stoppedAny = Remove-OrphanedExcelProcesses
    if (-not $stoppedAny) {
        Write-Host "  No orphaned Excel processes to clean." -ForegroundColor Gray
    }
    Write-Host "Clean complete." -ForegroundColor Green
    exit 0
}

$sharedExcel = $null
$excelWasAlreadyOpen = $false

try {
    # --- Change Detection ---
    $projectChanges = Get-ProjectChanges -Force:$Force
    $changedFiles = $projectChanges.ChangedFiles
    $deletedFiles = $projectChanges.DeletedFiles
    $manifestChanged = $projectChanges.ManifestChanged
    $manifestStructureChanged = $projectChanges.ManifestStructureChanged
    $hasAnyChanges = $projectChanges.HasAnyChanges

    if ($null -ne $File -and $File.Count -gt 0) {
        $normalizedFiles = @()
        foreach ($f in $File) {
            $rel = $f.Replace("\", "/")
            if ($rel.StartsWith("./")) { $rel = $rel.Substring(2) }
            $normalizedFiles += $rel
        }
        $changedFiles = $normalizedFiles
        $hasAnyChanges = $true
        $manifestChanged = ($changedFiles -contains "features.json")
        $manifestStructureChanged = $manifestChanged
    }

    if (-not $hasAnyChanges -and (Test-Path $excelPath) -and -not $Force) {
        Write-Host "No changes detected. Build skipped." -ForegroundColor Green
        if ($null -ne $global:BeaverBuildLog) {
            $global:BeaverBuildLog.buildMode = "skipped"
        }
        Save-BuildLog -Status "success"
        exit 0
    }

    if ($manifestChanged -and -not $manifestStructureChanged) {
        Write-Host "  Manifest changed but structure is identical (metadata-only update)." -ForegroundColor Yellow
    }

    Record-BuildChanges -ManifestChanged $manifestChanged -ManifestStructureChanged $manifestStructureChanged -ChangedFiles $changedFiles -DeletedFiles $deletedFiles -Force $Force

    $forceFullBuild = (-not (Test-Path $excelPath) -or $Force)

    if ($forceFullBuild) {
        Write-Host "Performing clean full build..." -ForegroundColor Cyan
    } else {
        Write-Host "Performing incremental build..." -ForegroundColor Cyan
        Write-Host "  Changed files: $($changedFiles.Count), Deleted files: $($deletedFiles.Count)" -ForegroundColor Yellow
    }

    Invoke-Stage -Stage "manifest_sync" -Action {
        if ($forceFullBuild -or $manifestChanged) {
            Sync-FeatureManifest -ManifestPath $featureManifestPath -ConfigPath $configPath -RibbonPath $ribbonXmlPath
            return "features synced from features.json"
        } else {
            return "skipped (manifest unchanged)"
        }
    } | Out-Null

    Invoke-Stage -Stage "command_registry_generation" -Action {
        $helpManifestPath = Join-Path $modulesDir "Libraries\Lib_HelpManifest.bas"
        $udfRegistryPath = Join-Path $modulesDir "Libraries\Lib_UdfRegistry.bas"
        $registryMissing = -not (Test-Path $commandRegistryPath)
        $helpMissing = -not (Test-Path $helpManifestPath)
        $udfMissing = -not (Test-Path $udfRegistryPath)
        $configManifestMissing = -not (Test-Path $configManifestPath)
        $registryGenerated = $false
        $helpGenerated = $false
        $udfGenerated = $false
        $configManifestGenerated = $false
        
        if ($forceFullBuild -or $manifestStructureChanged -or $manifestChanged -or $registryMissing -or $helpMissing -or $udfMissing -or $configManifestMissing) {
            if ($forceFullBuild -or $manifestStructureChanged -or $registryMissing) {
                Sync-CommandRegistry -ManifestPath $featureManifestPath -OutputPath $commandRegistryPath
                $registryGenerated = $true
            }
            if ($forceFullBuild -or $manifestChanged -or $helpMissing) {
                Sync-HelpManifest -ManifestPath $featureManifestPath -OutputPath $helpManifestPath
                $helpGenerated = $true
            }
            if ($forceFullBuild -or $manifestChanged -or $udfMissing) {
                Sync-UdfRegistry -ManifestPath $featureManifestPath -OutputPath $udfRegistryPath
                $udfGenerated = $true
            }
            if ($forceFullBuild -or $manifestChanged -or $configManifestMissing) {
                Sync-ConfigManifest -ManifestPath $featureManifestPath -ConfigPath $configPath -OutputPath $configManifestPath
                $configManifestGenerated = $true
            }
            
            if (-not $forceFullBuild) {
                $generatedRelPaths = @()
                if ($registryGenerated) { $generatedRelPaths += "Modules/Infrastructure/Infra_CommandRegistry.bas" }
                if ($helpGenerated) { $generatedRelPaths += "Modules/Libraries/Lib_HelpManifest.bas" }
                if ($udfGenerated) { $generatedRelPaths += "Modules/Libraries/Lib_UdfRegistry.bas" }
                if ($configManifestGenerated) { $generatedRelPaths += "Modules/Infrastructure/Infra_ConfigManifest.bas" }

                foreach ($relPath in $generatedRelPaths) {
                    if ($changedFiles -notcontains $relPath) {
                        if (Test-BuildStateFileChanged -RelativePath $relPath -BuildState $buildState) {
                            $script:changedFiles += $relPath
                        }
                    }
                }
            }
            
            $refreshed = @()
            if ($registryGenerated) { $refreshed += "command registry" }
            if ($helpGenerated) { $refreshed += "help manifest" }
            if ($udfGenerated) { $refreshed += "UDF registry" }
            if ($configManifestGenerated) { $refreshed += "config manifest" }
            
            if ($refreshed.Count -gt 0) {
                return ($refreshed -join ", ") + " refreshed"
            }
            return "skipped (generated files already current)"
        } else {
            return "skipped (manifest unchanged)"
        }
    } | Out-Null

    Invoke-Stage -Stage "ui_entry_generation" -Action {
        if ($forceFullBuild -or $manifestStructureChanged) {
            Sync-UiRibbonModule -ManifestPath $featureManifestPath -OutputPath $uiRibbonPath
            Sync-UiHotkeysModule -ManifestPath $featureManifestPath -OutputPath $uiHotkeysPath
            if (-not $forceFullBuild) {
                foreach ($relPath in @("Modules/UI/UI_Ribbon.bas", "Modules/UI/UI_Hotkeys.bas")) {
                    if ($changedFiles -notcontains $relPath) {
                        if (Test-BuildStateFileChanged -RelativePath $relPath -BuildState $buildState) {
                            $script:changedFiles += $relPath
                        }
                    }
                }
            }
            return "UI entry modules refreshed"
        } else {
            return "skipped (manifest unchanged)"
        }
    } | Out-Null

    Invoke-Stage -Stage "test_manifest_generation" -Action {
        $hasBasChanges = @($changedFiles | Where-Object { $_ -match "\.bas$" }).Count -gt 0
        if ($forceFullBuild -or $hasBasChanges) {
            Sync-TestManifest -SourceDir $modulesDir -OutputPath $testManifestPath
            
            # Explicitly append regenerated manifest to changed files for import
            if (-not $forceFullBuild) {
                $relPath = "Modules/Tests/Test_Manifest.bas"
                if ($changedFiles -notcontains $relPath) {
                    if (Test-BuildStateFileChanged -RelativePath $relPath -BuildState $buildState) {
                        $script:changedFiles += $relPath
                    }
                }
            }
            return "test manifest refreshed"
        } else {
            return "skipped (no test file changes)"
        }
    } | Out-Null

    Invoke-Stage -Stage "validation" -Action {
        $filesToValidate = if ($forceFullBuild) { $null } else { $changedFiles }
        $validRibbon = if ($forceFullBuild -or $manifestChanged) { Test-RibbonValidity -XmlPath $ribbonXmlPath -ModulesDir $modulesDir } else { $true }
        
        $validLint = $true
        $validForms = $true
        
        if (-not $SkipLint) {
            $validLint = Invoke-VbaLint -SourceDir $modulesDir -FilesToProcess $filesToValidate -AutoFix:$AutoFix
            $validForms = Test-FormFilesValidity -SourceDir $modulesDir -FilesToProcess $filesToValidate
            $null = Invoke-TestCoverageAudit -SourceDir $modulesDir
        } else {
            Write-Host "  Skipping linting, syntax, and form validity checks (-SkipLint)." -ForegroundColor Yellow
        }

        if (-not ($validRibbon -and $validLint -and $validForms)) {
            throw "Pre-deployment validation failed"
        }

        if ($SkipLint) {
            return "ribbon validated (syntax and lint skipped)"
        } else {
            return "ribbon, syntax, lint, and form checks passed"
        }
    } | Out-Null

    # --- environment_checks ---
    Invoke-Stage -Stage "environment_checks" -Action {
        if (-not (Test-Path $excelPath)) {
            throw "Excel file not found: $excelPath"
        }

        # 1. Check if the file is actually locked (Fast check, no COM overhead)
        if (-not (Test-FileLocked -Path $excelPath)) {
            # If not locked but a lock file exists, it's orphaned. We can safely remove it.
            $lockFile = Join-Path $projectRoot ("~$" + (Split-Path $excelPath -Leaf))
            if (Test-Path $lockFile) {
                Remove-Item $lockFile -Force -ErrorAction SilentlyContinue
            }
            return "workbook available"
        }

        # 1.5 For incremental builds where the ribbon XML did not change, we can leave the workbook open and reuse the running Excel session
        if (-not $forceFullBuild -and -not $manifestChanged) {
            $activeWbInfo = Get-ActiveExcelWorkbook -WorkbookPath $excelPath
            if ($null -ne $activeWbInfo) {
                # Workbook is open in a running Excel session, and we can reuse it!
                Release-ComObjectSafely $activeWbInfo.Workbook
                Release-ComObjectSafely $activeWbInfo.Excel
                return "workbook open in active session (reuse active)"
            }
        }

        Write-Host "Excel workbook is locked. Attempting to close it..." -ForegroundColor Yellow
        $closedGracefully = $false
        
        try {
            $activeWbInfo = Get-ActiveExcelWorkbook -WorkbookPath $excelPath
            if ($null -ne $activeWbInfo) {
                $activeExcel = $activeWbInfo.Excel
                $wbFound = $activeWbInfo.Workbook
                
                $activeExcel.DisplayAlerts = $false
                
                $otherVisibleWorkbooks = 0
                foreach ($otherWb in $activeExcel.Workbooks) {
                    if ($otherWb.FullName -ne $excelPath) {
                        $hasVisibleWindow = $false
                        try {
                            foreach ($win in $otherWb.Windows) {
                                if ($win.Visible) {
                                    $hasVisibleWindow = $true
                                    break
                                }
                            }
                        } catch {
                            $hasVisibleWindow = $true
                        }
                        if ($hasVisibleWindow) {
                            $otherVisibleWorkbooks++
                        }
                    }
                }

                $wbFound.Close($true)
                Write-Host "  Closed $($wbFound.Name) successfully." -ForegroundColor Green
                $closedGracefully = $true

                if ($otherVisibleWorkbooks -eq 0) {
                    Write-Host "  No other visible workbooks open. Closing Excel application..." -ForegroundColor Green
                    $activeExcel.Quit()
                }
                
                Release-ComObjectSafely $wbFound
                Release-ComObjectSafely $activeExcel
            }
        } catch {
            Write-Warning "Graceful close via COM failed: $($_.Exception.Message)"
        }

        # 3. If still locked, clean up only orphaned automation Excel processes (never user windows)
        if (Test-FileLocked -Path $excelPath) {
            $null = Remove-OrphanedExcelProcesses
        }

        # Final verify
        if (Test-FileLocked -Path $excelPath) {
            throw "Excel file '$excelPath' is still open and locked. Please close it manually and retry."
        }

        return "lock cleared"
    } | Out-Null

    # --- workbook_update ---
    Invoke-Stage -Stage "workbook_update" -Action {
        $compsToRemove = @()
        $filesToImport = @()
        $thisWorkbookChanged = ($changedFiles -contains "ThisWorkbook.cls")

        if (-not $forceFullBuild) {
            # Incremental Mode: Calculate components to remove/import
            foreach ($relPath in ($changedFiles + $deletedFiles)) {
                if ($relPath -eq "features.json" -or $relPath -eq "ThisWorkbook.cls") { continue }
                if ($relPath -notmatch "\.(bas|cls|frm)$") { continue }
                
                $filePath = Join-Path $projectRoot $relPath
                $compName = $null
                
                if ($changedFiles -contains $relPath) {
                    $compName = Get-VbaComponentNameFromFile -FilePath $filePath
                } else {
                    $fileName = Split-Path $relPath -Leaf
                    $compName = [System.IO.Path]::GetFileNameWithoutExtension($fileName)
                }
                
                if ($null -ne $compName -and $compName -ne "") {
                    $compsToRemove += $compName
                }
                
                if ($changedFiles -contains $relPath) {
                    $filesToImport += $filePath
                }
            }
        }

        $hasVbaChanges = ($forceFullBuild -or $compsToRemove.Count -gt 0 -or $filesToImport.Count -gt 0 -or $thisWorkbookChanged)

        if (-not $hasVbaChanges) {
            return "skipped (no VBA code changes)"
        }

        $session = Initialize-ExcelWorkbookSession -Purpose "workbook update"
        $excel = $session.Excel
        $workbook = $session.Workbook
        $wasAlreadyOpen = $session.WasAlreadyOpen
        $script:excelWasAlreadyOpen = $wasAlreadyOpen
        $script:workbookWasAlreadyOpen = $session.WorkbookWasAlreadyOpen
        $script:sharedExcel = $excel
        
        $vbaProject = $workbook.VBProject
        $btn = $null
        $activePane = $null
        $commandBars = $null
        $cb = $null

        $origScreenUpdating = $true
        $origEvents = $true
        $origCalculation = -4105

        try {
            try {
                if ($null -ne $excel) {
                    $origScreenUpdating = $excel.ScreenUpdating
                    $origEvents = $excel.EnableEvents
                    $origCalculation = $excel.Calculation

                    $excel.ScreenUpdating = $false
                    $excel.EnableEvents = $false
                    $excel.Calculation = -4135 # xlCalculationManual

                    # Hide VBE window during imports to prevent drawing/rendering CPU overhead
                    if ($null -ne $excel.VBE) {
                        $excel.VBE.MainWindow.Visible = $false
                    }
                }
            } catch {}

            Write-Host "Updating modules..."
            
            if ($forceFullBuild) {
                # Purge all components: collect names to prevent iterator modification exceptions
                $compsToRemoveNames = @()
                $componentsCollection = $vbaProject.VBComponents
                foreach ($comp in $componentsCollection) {
                    if (($comp.Type -ge 1 -and $comp.Type -le 3) -and ($comp.Name -ne "ThisWorkbook")) {
                        $compsToRemoveNames += $comp.Name
                    }
                    Release-ComObjectSafely $comp
                }
                Release-ComObjectSafely $componentsCollection
                $vbaSourceFiles = Get-ChildItem -Path $modulesDir -Include *.bas, *.cls, *.frm -Recurse
                $filesToImport = @($vbaSourceFiles | ForEach-Object { $_.FullName })
                $compsToRemove = $compsToRemoveNames
            } else {
                # Incremental Mode: $compsToRemove already contains string names. No conversion needed.
            }

            if ($compsToRemove.Count -gt 0) {
                $componentsCollection = $vbaProject.VBComponents
                foreach ($compName in $compsToRemove) {
                    try {
                        $comp = $null
                        try {
                            $comp = $componentsCollection.Item($compName)
                        } catch {
                            # Component does not exist in workbook yet (e.g. newly created file)
                            $comp = $null
                        }
                        if ($null -ne $comp) {
                            $componentsCollection.Remove($comp)
                            Write-Host "  Removed component: $compName"
                            Release-ComObjectSafely $comp
                        }
                    } catch {
                        throw "Failed to remove existing VBA component '$compName': $($_.Exception.Message). Please ensure Excel is not in break mode or busy."
                    }
                }
                Release-ComObjectSafely $componentsCollection
            }

            $tempImportDir = Join-Path ([System.IO.Path]::GetTempPath()) ("BeaverAddin-VbaImport-" + [System.Guid]::NewGuid().ToString("N"))

            try {
                foreach ($filePath in $filesToImport) {
                    $fileName = Split-Path $filePath -Leaf
                    Write-Host "  Importing $($fileName)..."
                    $importPath = New-NormalizedImportCopy -SourcePath $filePath -TempRoot $tempImportDir

                    # Only copy companion .frx if we actually normalized it (meaning $importPath is inside $tempImportDir)
                    if ($importPath -ne $filePath -and ($filePath -match "\.frm$")) {
                        $frxPath = [System.IO.Path]::ChangeExtension($filePath, ".frx")
                        if (Test-Path $frxPath) {
                            $tempFrxPath = Join-Path $tempImportDir ([System.IO.Path]::GetFileName($frxPath))
                            Copy-Item -Path $frxPath -Destination $tempFrxPath -Force
                        }
                    }

                    $vbaProject.VBComponents.Import($importPath) | Out-Null
                }
            } finally {
                if (Test-Path $tempImportDir) {
                    Remove-Item -Path $tempImportDir -Recurse -Force -ErrorAction SilentlyContinue
                }
            }

            $thisWorkbookChanged = ($changedFiles -contains "ThisWorkbook.cls")
            if ((Test-Path $diskThisWorkbookCls) -and ($forceFullBuild -or $thisWorkbookChanged)) {
                Write-Host "  Updating ThisWorkbook..."
                $twCode = $vbaProject.VBComponents.Item("ThisWorkbook").CodeModule
                if ($twCode.CountOfLines -gt 0) { $twCode.DeleteLines(1, $twCode.CountOfLines) }
                $lines = Get-Content $diskThisWorkbookCls | Where-Object {
                    $_ -notmatch "^VERSION\s+\d+\.\d+" -and
                    $_ -notmatch "^BEGIN\s*$" -and
                    $_ -notmatch "^\s+MultiUse\s*=" -and
                    $_ -notmatch "^END\s*$" -and
                    $_ -notmatch "^Attribute\s+"
                }
                $twCode.AddFromString([string]::Join("`r`n", $lines))
            }

            $excelPid = Get-ExcelProcessId -ExcelApplication $excel
            $signalFile = Join-Path $env:TEMP ("BeaverBuildSignal_" + [System.Guid]::NewGuid().ToString("N") + ".tmp")
            $watcher = $null

            if ($excelPid -gt 0) {
                $watcher = Start-ExcelWindowWatcher -ExcelPid $excelPid -SignalPath $signalFile -TimeoutSeconds 20
            }

            try {
                Write-Host "Compiling VBA Project..."
                if ($null -ne $excel.VBE) {
                    Write-Host "  VBE object found."

                    $missing = [System.Reflection.Missing]::Value
                    $btn = $excel.VBE.CommandBars.Item("Menu Bar").FindControl($missing, 578, $missing, $missing, $true)

                    if ($null -ne $btn) {
                        Write-Host "  Found '$($btn.Caption)' button (Enabled: $($btn.Enabled))."
                        if ($btn.Enabled) {
                            $excel.DisplayAlerts = $false

                            try {
                                Write-Host "  Executing compile..."
                                $btn.Execute()
                            } catch {
                                Write-Host "  Execute() threw an exception: $($_.Exception.Message)"
                            }

                            # Polling loop: Wait for compilation to complete (up to 1.5 seconds)
                            # Fast-fail if any compiler warning/error popups are detected by the window watcher
                            $waitLimit = 30
                            $waitCount = 0
                            while ($btn.Enabled -and $waitCount -lt $waitLimit) {
                                Start-Sleep -Milliseconds 50
                                $waitCount++
                                
                                if ($excelPid -gt 0) {
                                    $scrapedText = ([WindowScraper]).GetField("_scrapedText", [System.Reflection.BindingFlags]::Static -bor [System.Reflection.BindingFlags]::NonPublic).GetValue($null)
                                    if (-not [string]::IsNullOrEmpty($scrapedText)) {
                                        Write-Host "  Compilation error dialog detected. Aborting compile polling loop." -ForegroundColor Red
                                        break
                                    }
                                }
                            }

                            if ($btn.Enabled) {
                                Write-Host "  ERROR: VBA Compilation failed (Button still enabled)." -ForegroundColor Red
                                if ($null -ne $global:BeaverBuildLog) {
                                    $global:BeaverBuildLog.compileResults.status = "failure"
                                }

                                try {
                                    $activePane = $excel.VBE.ActiveCodePane
                                    if ($null -ne $activePane) {
                                        $modName = $activePane.CodeModule.Name
                                        $startLine = 0
                                        $startCol = 0
                                        $endLine = 0
                                        $endCol = 0
                                        $activePane.GetSelection([ref]$startLine, [ref]$startCol, [ref]$endLine, [ref]$endCol)

                                        $errorLineText = $activePane.CodeModule.Lines($startLine, 1).Trim()

                                        $diskFile = $null
                                        if ($modName -eq "ThisWorkbook") {
                                            if (Test-Path $diskThisWorkbookCls) {
                                                $diskFile = Get-Item $diskThisWorkbookCls
                                            }
                                        } else {
                                            $diskFile = Get-ChildItem -Path $modulesDir -Recurse | Where-Object { $_.BaseName -eq $modName -and $_.Extension -match "\.(bas|cls|frm)$" } | Select-Object -First 1
                                        }

                                        if ($null -ne $diskFile) {
                                            $diskLines = Get-Content $diskFile.FullName
                                            $lastAttr = -1
                                            for ($l = 0; $l -lt $diskLines.Count; $l++) {
                                                if ($diskLines[$l] -match "^Attribute\s+") {
                                                    $lastAttr = $l
                                                }
                                            }
                                            $offset = $lastAttr + 1
                                            $diskErrorLine = $startLine + $offset

                                            Write-Host "  [Diagnostics] Source File: $($diskFile.FullName)" -ForegroundColor Yellow
                                            Write-Host "  [Diagnostics] Error at Disk Line $diskErrorLine" -ForegroundColor Yellow

                                            $contextStart = [Math]::Max(1, $diskErrorLine - 3)
                                            $contextEnd = [Math]::Min($diskLines.Count, $diskErrorLine + 3)

                                            Write-Host "  [Diagnostics] --- Code Context ---" -ForegroundColor Yellow
                                            for ($l = $contextStart; $l -le $contextEnd; $l++) {
                                                $prefix = if ($l -eq $diskErrorLine) { ">>> " } else { "    " }
                                                $color = if ($l -eq $diskErrorLine) { "Red" } else { "DarkGray" }
                                                Write-Host ("{0}{1:D3}: {2}" -f $prefix, $l, $diskLines[$l - 1]) -ForegroundColor $color
                                            }
                                            Write-Host "  [Diagnostics] --------------------" -ForegroundColor Yellow

                                            if ($null -ne $global:BeaverBuildLog) {
                                                $global:BeaverBuildLog.compileResults.errorDetails = [ordered]@{
                                                    moduleName = $modName
                                                    errorLine = $diskErrorLine
                                                    errorText = $errorLineText
                                                    file = $diskFile.FullName
                                                }
                                            }
                                            throw "VBA Compilation failed in module '$modName' (Source: $($diskFile.FullName)) at line $($diskErrorLine): '$errorLineText'. Please fix the syntax or missing definitions."
                                        } else {
                                            Write-Host "  [Diagnostics] Module: $modName" -ForegroundColor Yellow
                                            Write-Host "  [Diagnostics] Line $($startLine): $errorLineText" -ForegroundColor Yellow
                                            if ($null -ne $global:BeaverBuildLog) {
                                                $global:BeaverBuildLog.compileResults.errorDetails = [ordered]@{
                                                    moduleName = $modName
                                                    errorLine = $startLine
                                                    errorText = $errorLineText
                                                    file = $null
                                                }
                                            }
                                            throw "VBA Compilation failed in module '$modName' at line $($startLine): '$errorLineText'. Please fix the syntax or missing definitions."
                                        }
                                    }

                                    Write-Host "  [Diagnostics] No ActiveCodePane found after failure." -ForegroundColor Yellow
                                    if ($null -ne $global:BeaverBuildLog) {
                                        $global:BeaverBuildLog.compileResults.errorDetails = "VBA Compilation failed. Check your code for syntax or definition errors."
                                    }
                                    throw "VBA Compilation failed. Check your code for syntax or definition errors."
                                } catch {
                                    if ($_.Exception.Message -match "VBA Compilation failed") {
                                        throw $_.Exception.Message
                                    }

                                    Write-Host "  [Diagnostics] Error retrieving active pane: $($_.Exception.Message)" -ForegroundColor Red
                                    if ($null -ne $global:BeaverBuildLog) {
                                        $global:BeaverBuildLog.compileResults.errorDetails = "VBA Compilation failed: $($_.Exception.Message)"
                                    }
                                    throw "VBA Compilation failed. Check your code for 'Variable not defined' or syntax errors."
                                }
                            } else {
                                Write-Host "  Compilation successful." -ForegroundColor Green
                                if ($null -ne $global:BeaverBuildLog) {
                                    $global:BeaverBuildLog.compileResults.status = "success"
                                }
                            }
                        } else {
                            Write-Host "  Project already compiled." -ForegroundColor Gray
                            if ($null -ne $global:BeaverBuildLog) {
                                $global:BeaverBuildLog.compileResults.status = "success"
                            }
                        }
                    } else {
                        Write-Host "  'Compile Project' button NOT found on VBE Menu Bar." -ForegroundColor Yellow
                    }
                } else {
                    Write-Host "  VBE object NOT found." -ForegroundColor Yellow
                }
            } finally {
                if ($excelPid -gt 0) {
                    $null = New-Item -Path $signalFile -ItemType File -Force
                    $compileError = [WindowScraper]::StopAndGetResult()
                    if ($compileError) {
                        Write-Host "  ERROR: VBE Compilation popup dialog detected." -ForegroundColor Red
                        $cleanError = $compileError -replace "\r\n+", " | " -replace "\s+", " "
                        Write-Host "  [Diagnostics] $cleanError" -ForegroundColor Yellow
                    }
                }
                if (Test-Path $signalFile) {
                    Remove-Item -Path $signalFile -Force -ErrorAction SilentlyContinue
                }
            }

            if ($null -ne $excel.VBE) {
                try {
                    $excel.VBE.MainWindow.Visible = $false
                } catch { }
            }

            if ($forceFullBuild -or $manifestChanged) {
                if ($null -ne $excel) {
                    try {
                        if ($excel.Calculation -ne -4105) {
                            $excel.Calculation = -4105 # xlCalculationAutomatic
                            Write-Host "  Restoring calculation option to Automatic before saving workbook." -ForegroundColor Green
                        }
                    } catch {}
                }
                $workbook.Saved = $false
                $workbook.Save()
                Write-Host "  Closing workbook to release file lock for Ribbon XML injection..." -ForegroundColor Yellow
                $workbook.Close($true)
                Release-ComObjectSafely $workbook
                $workbook = $null
            } else {
                Write-Host "  Deferring workbook save until success confirmation (Transactional Build)..." -ForegroundColor Yellow
            }
            
            Release-ComObjectSafely $activePane
            Release-ComObjectSafely $btn
            Release-ComObjectSafely $cb
            Release-ComObjectSafely $commandBars
            Release-ComObjectSafely $vbaProject
            $activePane = $null
            $btn = $null
            $cb = $null
            $commandBars = $null
            $vbaProject = $null
            $savedStatus = if ($forceFullBuild -or $manifestChanged) { "modules imported and workbook saved" } else { "modules imported (save deferred)" }
            return $savedStatus
        } finally {
            if ($null -ne $excel) {
                try {
                    $excel.ScreenUpdating = $origScreenUpdating
                    $excel.EnableEvents = $origEvents
                    $excel.Calculation = $origCalculation
                } catch {}
            }
            if ($workbook) {
                if ($forceFullBuild -or $manifestChanged) {
                    try { $workbook.Close($false) } catch { }
                }
                Release-ComObjectSafely $workbook
                $workbook = $null
            }
            Release-ComObjectSafely $activePane
            Release-ComObjectSafely $btn
            Release-ComObjectSafely $cb
            Release-ComObjectSafely $commandBars
            Release-ComObjectSafely $vbaProject
            $activePane = $null
            $btn = $null
            $cb = $null
            $commandBars = $null
            $vbaProject = $null
        }
    } | Out-Null

    Invoke-Stage -Stage "ribbon_injection" -Action {
        if ($forceFullBuild -or $manifestChanged) {
            Update-RibbonInWorkbook -WorkbookPath $excelPath -RibbonXmlPath $ribbonXmlPath
            return "customUI14.xml refreshed"
        } else {
            return "skipped (ribbon unchanged)"
        }
    } | Out-Null

    # Track whether workbook save was deferred to orchestrator Save-On-Success
    $saveDeferred = ($global:BeaverOrchestratorActive -and -not $forceFullBuild -and -not $manifestChanged -and ($changedFiles.Count -gt 0 -or $deletedFiles.Count -gt 0))
    $currentFinalHashes = Get-SourceFileHashes -Force
    if ($saveDeferred) {
        # Preserve prior clean hashes for changed files until Beaver.xlsm is actually saved on disk
        $existingState = Get-BuildState
        $committedHashes = @{}
        foreach ($k in $currentFinalHashes.Keys) {
            $committedHashes[$k] = $currentFinalHashes[$k]
        }
        if ($null -ne $existingState -and $null -ne $existingState.Files) {
            foreach ($cf in $changedFiles) {
                if ($existingState.Files.PSObject.Properties.Name -contains $cf) {
                    $committedHashes[$cf] = $existingState.Files.$cf
                } else {
                    $committedHashes.Remove($cf)
                }
            }
        }
        $global:BeaverPendingBuildHashes = $currentFinalHashes
        Save-BuildState -FileHashes $committedHashes -PendingFiles @($changedFiles) -FailedFiles @()
    } else {
        $global:BeaverPendingBuildHashes = $null
        Save-BuildState -FileHashes $currentFinalHashes -PendingFiles @() -FailedFiles @()
    }

    Write-StageSummary
    Save-BuildLog -Status "success"

} catch {
    Stop-Script $_.Exception.Message
} finally {
    if (-not $global:BeaverOrchestratorActive -and $null -ne $sharedExcel) {
        Close-ExcelWorkbookSession -Excel $sharedExcel `
                                   -WasAlreadyOpen $excelWasAlreadyOpen `
                                   -KeepAlive $global:BeaverKeepAliveActive `
                                   -WorkbookPath $excelPath `
                                   -SaveChanges
        $sharedExcel = $null
    }
}
