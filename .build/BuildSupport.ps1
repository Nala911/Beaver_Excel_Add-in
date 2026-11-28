# Script:   BuildSupport.ps1
# Purpose:  Shared helpers, paths, and Excel COM management for Build.ps1 and Test.ps1 (Modular wrapper).
# ==============================================================================

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# --- Default Global Orchestrator Flags (for standalone Build.ps1/Test.ps1 runs under StrictMode) ---
if (-not (Get-Variable -Name "BeaverOrchestratorActive" -Scope Global -ErrorAction SilentlyContinue)) { $global:BeaverOrchestratorActive = $false }
if (-not (Get-Variable -Name "BeaverKeepAliveActive" -Scope Global -ErrorAction SilentlyContinue)) { $global:BeaverKeepAliveActive = $false }
if (-not (Get-Variable -Name "BeaverFormatJson" -Scope Global -ErrorAction SilentlyContinue)) { $global:BeaverFormatJson = $false }
if (-not (Get-Variable -Name "BeaverBuildStateCache" -Scope Global -ErrorAction SilentlyContinue)) { $global:BeaverBuildStateCache = $null }
if (-not (Get-Variable -Name "BeaverSourceHashes" -Scope Global -ErrorAction SilentlyContinue)) { $global:BeaverSourceHashes = $null }
if (-not (Get-Variable -Name "BeaverSharedExcel" -Scope Global -ErrorAction SilentlyContinue)) { $global:BeaverSharedExcel = $null }
if (-not (Get-Variable -Name "BeaverExcelWasAlreadyOpen" -Scope Global -ErrorAction SilentlyContinue)) { $global:BeaverExcelWasAlreadyOpen = $false }
if (-not (Get-Variable -Name "BeaverWorkbookWasAlreadyOpen" -Scope Global -ErrorAction SilentlyContinue)) { $global:BeaverWorkbookWasAlreadyOpen = $false }
if (-not (Get-Variable -Name "BeaverFeatureManifestCache" -Scope Global -ErrorAction SilentlyContinue)) { $global:BeaverFeatureManifestCache = $null }
if (-not (Get-Variable -Name "BeaverFileContentCache" -Scope Global -ErrorAction SilentlyContinue)) { $global:BeaverFileContentCache = $null }

# --- Common Paths ---
$projectRoot = Split-Path $PSScriptRoot -Parent
$excelPath = Join-Path $projectRoot "Beaver.xlsm"
$modulesDir = Join-Path $projectRoot "Modules"
$diskThisWorkbookCls = Join-Path $projectRoot "ThisWorkbook.cls"
$ribbonXmlPath = Join-Path $projectRoot "ribbon.xml"
$featureManifestPath = Join-Path $projectRoot "features.json"
$configPath = Join-Path $projectRoot "config.json"
$testManifestPath = Join-Path $modulesDir "Tests\Test_Manifest.bas"
$commandRegistryPath = Join-Path $modulesDir "Infrastructure\Infra_CommandRegistry.bas"
$configManifestPath = Join-Path $modulesDir "Infrastructure\Infra_ConfigManifest.bas"
$uiRibbonPath = Join-Path $modulesDir "UI\UI_Ribbon.bas"
$uiHotkeysPath = Join-Path $modulesDir "UI\UI_Hotkeys.bas"
$structuredTestResultsPath = Join-Path $env:TEMP "BeaverAddin.TestResults.tsv"
$buildStatePath = Join-Path $PSScriptRoot ".build_state.json"

# --- Dot-source all modular build sub-libraries ---
. (Join-Path $PSScriptRoot "lib\Logging.ps1")
. (Join-Path $PSScriptRoot "lib\HashingState.ps1")
. (Join-Path $PSScriptRoot "lib\AstParser.ps1")
. (Join-Path $PSScriptRoot "lib\ComUtils.ps1")
. (Join-Path $PSScriptRoot "lib\Generators.ps1")
. (Join-Path $PSScriptRoot "lib\RibbonUtils.ps1")

# Run cleanup at load time to purge old logs from previous sessions
Clear-AccumulatedLogs
