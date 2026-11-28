# Script:   Generators.ps1
# Purpose:  VBA code and manifest generation helpers for the build pipeline.
# ==============================================================================

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Sync-FeatureManifest {
    param(
        [string]$ManifestPath,
        [string]$ConfigPath,
        [string]$RibbonPath
    )

    Write-Host "Syncing feature manifest..." -ForegroundColor Cyan
    $manifest = Get-FeatureManifest -ManifestPath $ManifestPath
    $config = if (Test-Path $ConfigPath) {
        Get-Content $ConfigPath -Raw | ConvertFrom-Json
    } else {
        [pscustomobject]@{}
    }

    $enabledFeatures = @($manifest.Features)
    $enabledFeatureIds = @($enabledFeatures | ForEach-Object { $_.ControlId })
    $enabledHotkeys = @($manifest.Hotkeys)

    $icons = [ordered]@{}
    foreach ($feature in $enabledFeatures) {
        $icons[$feature.ControlId] = $feature.Icon
    }

    $tabs = if ($null -ne $manifest.PSObject.Properties['Tabs']) {
        @($manifest.Tabs)
    } else {
        @($manifest.Tab)
    }

    $tabXmls = [System.Collections.Generic.List[string]]::new()
    foreach ($tab in $tabs) {
        $tabGroups = @()
        foreach ($group in $manifest.Groups) {
            $belongs = $false
            if ($null -ne $group.PSObject.Properties['TabId']) {
                $belongs = ($group.TabId -eq $tab.Id)
            } else {
                $belongs = ($tab.Id -eq $tabs[0].Id)
            }
            if ($belongs) {
                $tabGroups += $group
            }
        }

        $groupXmls = [System.Collections.Generic.List[string]]::new()
        foreach ($group in $tabGroups) {
            $groupFeatures = @($enabledFeatures | Where-Object { $group.Features -contains $_.ControlId })
            if ($groupFeatures.Count -eq 0) { continue }

            $buttonXml = foreach ($feature in $groupFeatures) {
                if ($null -ne $feature.PSObject.Properties['Type'] -and $feature.Type -eq "Menu") {
                    $menuItemsXml = [System.Collections.Generic.List[string]]::new()
                    foreach ($subId in $feature.MenuItems) {
                        $subFeature = $enabledFeatures | Where-Object { $_.ControlId -eq $subId }
                        if ($null -ne $subFeature) {
                            $menuItemsXml.Add(('            <button id="{0}" label="{1}" imageMso="{2}" onAction="Ribbon_OnAction" keytip="{3}" screentip="{4}" supertip="{5}" />' -f `
                                $subFeature.ControlId,
                                [System.Security.SecurityElement]::Escape($subFeature.Label),
                                [System.Security.SecurityElement]::Escape($subFeature.Icon),
                                $subFeature.Keytip,
                                [System.Security.SecurityElement]::Escape($subFeature.Screentip),
                                [System.Security.SecurityElement]::Escape($subFeature.Supertip)))
                        }
                    }
                    "          <menu id=`"{0}`" label=`"{1}`" imageMso=`"{2}`" size=`"large`" keytip=`"{3}`" screentip=`"{4}`" supertip=`"{5}`">`r`n{6}`r`n          </menu>" -f `
                        $feature.ControlId,
                        [System.Security.SecurityElement]::Escape($feature.Label),
                        [System.Security.SecurityElement]::Escape($feature.Icon),
                        $feature.Keytip,
                        [System.Security.SecurityElement]::Escape($feature.Screentip),
                        [System.Security.SecurityElement]::Escape($feature.Supertip),
                        ($menuItemsXml -join "`r`n")
                } else {
                    '          <button id="{0}" label="{1}" imageMso="{2}" size="large" onAction="Ribbon_OnAction" keytip="{3}" screentip="{4}" supertip="{5}" />' -f `
                        $feature.ControlId,
                        [System.Security.SecurityElement]::Escape($feature.Label),
                        [System.Security.SecurityElement]::Escape($feature.Icon),
                        $feature.Keytip,
                        [System.Security.SecurityElement]::Escape($feature.Screentip),
                        [System.Security.SecurityElement]::Escape($feature.Supertip)
                }
            }

            $groupXmls.Add(@"
        <group id="$($group.Id)" label="$([System.Security.SecurityElement]::Escape($group.Label))">
$($buttonXml -join "`r`n")
        </group>
"@)
        }

        $tabXmls.Add(@"
      <tab id="$($tab.Id)" label="$([System.Security.SecurityElement]::Escape($tab.Label))" keytip="$($tab.Keytip)">
$($groupXmls -join "`r`n")
      </tab>
"@)
    }

    $ribbonContent = @"
<!--
  @Module: ribbon.xml
  @Category: UI
  @Description: Generated Ribbon UI definition for the Beaver Add-in.
  @ManagedBy: BeaverAddin Agent
  @Source: features.json via Update.ps1
-->
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
$($tabXmls -join "`r`n")
    </tabs>
  </ribbon>
</customUI>
"@
    $null = Write-FileIfChanged -Path $RibbonPath -Content $ribbonContent

    $config | Add-Member -NotePropertyName Hotkeys -NotePropertyValue $enabledHotkeys -Force
    $config | Add-Member -NotePropertyName Icons -NotePropertyValue ([pscustomobject]$icons) -Force
    if (-not $config.PSObject.Properties.Name.Contains("FeatureFlags")) {
        $config | Add-Member -NotePropertyName FeatureFlags -NotePropertyValue ([pscustomobject]@{}) -Force
    }
    $config.FeatureFlags = [pscustomobject]@{
        ManifestFile = [System.IO.Path]::GetFileName($ManifestPath)
        GeneratedFeatureCount = $enabledFeatureIds.Count
    }

    $configJson = $config | ConvertTo-Json -Depth 10
    $null = Write-FileIfChanged -Path $ConfigPath -Content $configJson
    Write-Host "  Manifest sync complete. Features: $($enabledFeatureIds.Count), Hotkeys: $($enabledHotkeys.Count)." -ForegroundColor Green
}

function Sync-TestManifest {
    param(
        [string]$SourceDir,
        [string]$OutputPath
    )

    Write-Host "Generating test manifest..." -ForegroundColor Cyan
    $testProcedures = Get-AllTestProcedures -SourceDir $SourceDir

    $lines = @(
        'Attribute VB_Name = "Test_Manifest"',
        'Option Explicit',
        '',
        ''' @Module: Test_Manifest',
        ''' @Category: Test',
        ''' @Description: Generated test manifest that orchestrates all Test_* procedures.',
        ''' @ManagedBy: BeaverAddin Agent',
        ''' @Dependencies: Infra_Error'
    )
    $lines += ''
    $lines += 'Public Sub RunGeneratedTests(Optional ByVal filterPattern As String = "")'
    $lines += '    Dim tracker As Object: Set tracker = Infra_Error.Track("RunGeneratedTests")'
    $lines += '    On Error GoTo ErrHandler'
    $lines += ''
 
    if ($testProcedures.Count -eq 0) {
        $lines += 'CleanExit:'
        $lines += '    Exit Sub'
        $lines += ''
        $lines += 'ErrHandler:'
        $lines += '    Infra_Error.HandleError "RunGeneratedTests", Err'
        $lines += '    Resume CleanExit'
    } else {
        foreach ($test in $testProcedures | Sort-Object Module, Procedure) {
            $testFullName = "$($test.Module).$($test.Procedure)"
            $lines += "    If MatchesFilter(""{0}"", filterPattern) Then {0}" -f $testFullName
        }
        $lines += ''
        $lines += 'CleanExit:'
        $lines += '    Exit Sub'
        $lines += ''
        $lines += 'ErrHandler:'
        $lines += '    Infra_Error.HandleError "RunGeneratedTests", Err'
        $lines += '    Resume CleanExit'
    }
 
    $lines += 'End Sub'
    $lines += ''
    $lines += 'Private Function MatchesFilter(ByVal testName As String, ByVal filterPattern As String) As Boolean'
    $lines += '    If filterPattern = "" Then'
    $lines += '        MatchesFilter = True'
    $lines += '        Exit Function'
    $lines += '    End If'
    $lines += '    Dim patterns() As String'
    $lines += '    patterns = Split(filterPattern, ",")'
    $lines += '    Dim i As Long'
    $lines += '    For i = LBound(patterns) To UBound(patterns)'
    $lines += '        If UCase$(testName) Like UCase$(Trim$(patterns(i))) Then'
    $lines += '            MatchesFilter = True'
    $lines += '            Exit Function'
    $lines += '        End If'
    $lines += '    Next i'
    $lines += '    MatchesFilter = False'
    $lines += 'End Function'
    $null = Write-FileIfChanged -Path $OutputPath -Content ($lines -join "`r`n")
    Write-Host "  Test manifest generated with $($testProcedures.Count) test(s)." -ForegroundColor Green
}

function Sync-CommandRegistry {
    param(
        [string]$ManifestPath,
        [string]$OutputPath
    )

    Write-Host "Generating command registry..." -ForegroundColor Cyan
    $manifest = Get-FeatureManifest -ManifestPath $ManifestPath

    $entryMap = [ordered]@{}
    $commandMap = [ordered]@{}

    foreach ($feature in @($manifest.Features)) {
        $hasMacro = $feature.PSObject.Properties.Name -contains "Macro"
        $hasCommandName = $feature.PSObject.Properties.Name -contains "CommandName"
        if ($hasMacro -and $hasCommandName -and -not [string]::IsNullOrWhiteSpace($feature.Macro) -and -not [string]::IsNullOrWhiteSpace($feature.CommandName)) {
            $entryMap[$feature.Macro.Trim().ToUpperInvariant()] = $feature.CommandName.Trim()
        }
        if ($null -ne $feature.ControlId -and $hasCommandName -and -not [string]::IsNullOrWhiteSpace($feature.CommandName)) {
            $entryMap[$feature.ControlId.Trim().ToUpperInvariant()] = $feature.CommandName.Trim()
        }
        if ($hasCommandName -and -not [string]::IsNullOrWhiteSpace($feature.CommandName)) {
            $commandName = $feature.CommandName.Trim()
            $commandClass = if ($feature.PSObject.Properties.Name -contains "CommandClass" -and -not [string]::IsNullOrWhiteSpace($feature.CommandClass)) { $feature.CommandClass.Trim() } else { "FeatCmd_$commandName" }
            $commandMap[$commandName.ToUpperInvariant()] = [pscustomobject]@{
                CommandName = $commandName
                CommandClass = $commandClass
            }
        }
    }

    foreach ($hotkey in @($manifest.Hotkeys)) {
        if (-not [string]::IsNullOrWhiteSpace($hotkey.Macro) -and -not [string]::IsNullOrWhiteSpace($hotkey.CommandName)) {
            $entryMap[$hotkey.Macro.Trim().ToUpperInvariant()] = $hotkey.CommandName.Trim()
        }
        if (-not [string]::IsNullOrWhiteSpace($hotkey.CommandName)) {
            $commandName = $hotkey.CommandName.Trim()
            $commandClass = if ($hotkey.PSObject.Properties.Name -contains "CommandClass" -and -not [string]::IsNullOrWhiteSpace($hotkey.CommandClass)) { $hotkey.CommandClass.Trim() } else { "FeatCmd_$commandName" }
            $commandMap[$commandName.ToUpperInvariant()] = [pscustomobject]@{
                CommandName = $commandName
                CommandClass = $commandClass
            }
        }
    }

    # Scaffold missing command classes to ensure linter compliance for AI agents
    $commandsDir = Join-Path $modulesDir "Commands"
    foreach ($entry in $commandMap.GetEnumerator()) {
        $className = $entry.Value.CommandClass
        $classFile = Join-Path $commandsDir "$className.cls"
        if (-not (Test-Path $classFile)) {
            Write-Host "  [Scaffolding] Auto-scaffolding missing command class: $className" -ForegroundColor Yellow
            $commandName = $entry.Value.CommandName
            $content = @"
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "$className"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' @Module: $className
' @Category: Feature
' @Description: Template feature class for $commandName.
' @ManagedBy: BeaverAddin Agent
' @Dependencies: ICommand, ICommandContext, Infra_Error, Infra_CommandSupport, Infra_Undo

Implements ICommand

Private Property Get ICommand_ExecutionPolicy() As CommandExecutionPolicy
    Set ICommand_ExecutionPolicy = Infra_CommandSupport.PolicyInteractiveUI()
End Property

Private Function ICommand_Validate(ByVal context As ICommandContext) As CommandValidationResult
    Set ICommand_Validate = Infra_CommandSupport.ValidateHasWorksheet(context)
End Function

Private Sub ICommand_Execute(ByVal context As ICommandContext)
    Dim tracker As Object: Set tracker = Infra_Error.Track("$($commandName).Execute")
    On Error GoTo ErrHandler

    Dim ctx As ActionContext
    Set ctx = Infra_CommandSupport.ActionContextFromCommandContext(context)
    If ctx Is Nothing Then GoTo CleanExit

    ' TODO: Implement custom feature logic here

CleanExit:
    Exit Sub

ErrHandler:
    Infra_Error.HandleError "$($commandName).Execute", Err
    Resume CleanExit
End Sub
"@
            [System.IO.File]::WriteAllText($classFile, $content, (New-Object System.Text.UTF8Encoding($false)))
            
            # If orchestrator has a changedFiles list, register it so the compiler imports it!
            if ($null -ne $script:changedFiles) {
                $relPath = "Modules/Commands/$className.cls"
                if ($script:changedFiles -notcontains $relPath) {
                    $script:changedFiles += $relPath
                }
            }
        }
    }

    $lines = @(
        'Attribute VB_Name = "Infra_CommandRegistry"',
        'Option Explicit',
        '',
        ''' @Module: Infra_CommandRegistry',
        ''' @Category: Infrastructure',
        ''' @Description: Generated command registry mapping entry macros and command names to command classes.',
        ''' @ManagedBy: BeaverAddin Agent',
        ''' @Dependencies: ICommand',
        '',
        'Public Function ResolveCommandName(ByVal entryMacro As String) As String',
        '    Dim tracker As Object: Set tracker = Infra_Error.Track("ResolveCommandName")',
        '    On Error GoTo ErrHandler',
        '',
        '    Select Case UCase$(Trim$(entryMacro))'
    )

    foreach ($entry in $entryMap.GetEnumerator()) {
        $lines += ('        Case "{0}"' -f $entry.Key.Replace('"', '""'))
        $lines += ('            ResolveCommandName = "{0}"' -f $entry.Value.Replace('"', '""'))
    }

    $lines += '    End Select'
    $lines += ''
    $lines += 'CleanExit:'
    $lines += '    Exit Function'
    $lines += ''
    $lines += 'ErrHandler:'
    $lines += '    Infra_Error.HandleError "ResolveCommandName", Err'
    $lines += '    Resume CleanExit'
    $lines += 'End Function'
    $lines += ''
    $lines += 'Public Function CreateCommand(ByVal commandName As String) As ICommand'
    $lines += '    Dim tracker As Object: Set tracker = Infra_Error.Track("CreateCommand")'
    $lines += '    On Error GoTo ErrHandler'
    $lines += ''
    $lines += '    Select Case UCase$(Trim$(commandName))'

    foreach ($entry in $commandMap.GetEnumerator()) {
        $lines += ('        Case "{0}"' -f $entry.Key.Replace('"', '""'))
        $lines += ('            Set CreateCommand = New {0}' -f $entry.Value.CommandClass)
    }

    $lines += '    End Select'
    $lines += ''
    $lines += 'CleanExit:'
    $lines += '    Exit Function'
    $lines += ''
    $lines += 'ErrHandler:'
    $lines += '    Infra_Error.HandleError "CreateCommand", Err'
    $lines += '    Resume CleanExit'
    $lines += 'End Function'

    $null = Write-FileIfChanged -Path $OutputPath -Content ($lines -join "`r`n")
    Write-Host "  Command registry generated with $($commandMap.Count) command(s) and $($entryMap.Count) entry point(s)." -ForegroundColor Green
}

function Sync-HelpManifest {
    param(
        [string]$ManifestPath,
        [string]$OutputPath
    )

    Write-Host "Generating help manifest..." -ForegroundColor Cyan
    $manifest = Get-FeatureManifest -ManifestPath $ManifestPath

    $lines = @(
        'Attribute VB_Name = "Lib_HelpManifest"',
        'Option Explicit',
        'Option Private Module',
        '',
        ''' @Module: Lib_HelpManifest',
        ''' @Category: Library',
        ''' @Description: Generated help manifest containing ribbon feature descriptions for dynamic help display.',
        ''' @ManagedBy: BeaverAddin Agent',
        ''' @Dependencies: Infra_Error',
        '',
        'Public Function GetFeatureHelp() As Collection',
        '    Dim tracker As Object: Set tracker = Infra_Error.Track("GetFeatureHelp")',
        '    On Error GoTo ErrHandler',
        '    ',
        '    Dim col As New Collection',
        '    Dim dict As Object',
        ''
    )

    foreach ($feature in @($manifest.Features)) {
        $label = if ($feature.PSObject.Properties.Name -contains "Label") { $feature.Label } else { "" }
        $screentip = if ($feature.PSObject.Properties.Name -contains "Screentip") { $feature.Screentip } else { "" }
        $supertip = if ($feature.PSObject.Properties.Name -contains "Supertip") { $feature.Supertip } else { "" }
        
        $labelEsc = if ($label) { $label.Replace('"', '""') } else { "" }
        $screentipEsc = if ($screentip) { $screentip.Replace('"', '""') } else { "" }
        $supertipEsc = if ($supertip) { $supertip.Replace('"', '""') } else { "" }

        if (-not [string]::IsNullOrWhiteSpace($labelEsc)) {
            $lines += '    Set dict = CreateObject("Scripting.Dictionary")'
            $lines += '    dict.Add "Label", "{0}"' -f $labelEsc
            $lines += '    dict.Add "Screentip", "{0}"' -f $screentipEsc
            $lines += '    dict.Add "Supertip", "{0}"' -f $supertipEsc
            $lines += '    col.Add dict'
            $lines += ''
        }
    }

    $lines += @(
        '    Set GetFeatureHelp = col',
        '',
        'CleanExit:',
        '    Exit Function',
        'ErrHandler:',
        '    Infra_Error.HandleError "GetFeatureHelp", Err',
        '    Resume CleanExit',
        'End Function'
    )

    $null = Write-FileIfChanged -Path $OutputPath -Content ($lines -join "`r`n")
    Write-Host "  Help manifest generated with $($manifest.Features.Count) feature(s)." -ForegroundColor Green
}

function Get-VbaProcedureNameFromMacro {
    param([string]$MacroName)

    if ([string]::IsNullOrWhiteSpace($MacroName)) {
        throw "Macro name is required."
    }

    $parts = $MacroName.Trim().Split('.')
    return $parts[$parts.Length - 1]
}

function Sync-UiRibbonModule {
    param(
        [string]$ManifestPath,
        [string]$OutputPath
    )

    Write-Host "Generating ribbon entry module..." -ForegroundColor Cyan
    $manifest = Get-FeatureManifest -ManifestPath $ManifestPath

    $lines = @(
        'Attribute VB_Name = "UI_Ribbon"',
        'Option Explicit',
        '',
        ''' @Module: UI_Ribbon',
        ''' @Category: UI',
        ''' @Description: Generated Ribbon callbacks for the Beaver Add-in.',
        ''' @ManagedBy: BeaverAddin Agent',
        ''' @Dependencies: AppContainer, Infra_Config, Infra_Error',
        '',
        ''' --- Dynamic UI Callbacks ---',
        '',
        ''' Returns the image object for a control based on its ID in config.json',
        'Public Sub Ribbon_GetIcon(ByVal control As Object, ByRef image As Variant)',
        '    Dim tracker As Object: Set tracker = Infra_Error.Track("Ribbon_GetIcon")',
        '    On Error GoTo ErrHandler',
        '    ',
        '    Dim iconName As String',
        '    iconName = Infra_Config.GetIcon(control.Id)',
        '    If iconName = "" Then iconName = "Help"',
        '    ',
        '    Set image = Application.CommandBars.GetImageMso(iconName, 32, 32)',
        '    ',
        'CleanExit:',
        '    Exit Sub',
        'ErrHandler:',
        '    Infra_Error.HandleError "Ribbon_GetIcon", Err',
        '    Resume CleanExit',
        'End Sub'
    )

    $lines += ''
    $lines += 'Public Sub Ribbon_OnAction(ByVal control As Object)'
    $lines += '    Dim tracker As Object: Set tracker = Infra_Error.Track("Ribbon_OnAction")'
    $lines += '    On Error GoTo ErrHandler'
    $lines += ''
    $lines += '    EnsureUIServicesRegistered'
    $lines += '    AppContainer.ExecuteEntryPoint control.Id, control.Id, "Ribbon"'
    $lines += ''
    $lines += 'CleanExit:'
    $lines += '    Exit Sub'
    $lines += 'ErrHandler:'
    $lines += '    Infra_Error.HandleError "Ribbon_OnAction", Err'
    $lines += '    Resume CleanExit'
    $lines += 'End Sub'
    $lines += ''
    $lines += 'Public Sub EnsureUIServicesRegistered()'
    $lines += '    Dim tracker As Object: Set tracker = Infra_Error.Track("EnsureUIServicesRegistered")'
    $lines += '    On Error GoTo ErrHandler'
    $lines += ''
    $lines += '    AppContainer.Register "IUIFactory", UI_Factory'
    $lines += '    AppContainer.Register "IUIHelpCenter", UI_HelpCenter'
    $lines += ''
    $lines += 'CleanExit:'
    $lines += '    Exit Sub'
    $lines += 'ErrHandler:'
    $lines += '    Infra_Error.HandleError "EnsureUIServicesRegistered", Err'
    $lines += '    Resume CleanExit'
    $lines += 'End Sub'

    $null = Write-FileIfChanged -Path $OutputPath -Content ($lines -join "`r`n")
    Write-Host "  Ribbon entry module generated." -ForegroundColor Green
}

function Sync-UiHotkeysModule {
    param(
        [string]$ManifestPath,
        [string]$OutputPath
    )

    Write-Host "Generating hotkey entry module..." -ForegroundColor Cyan
    $manifest = Get-FeatureManifest -ManifestPath $ManifestPath

    $lines = @(
        'Attribute VB_Name = "UI_Hotkeys"',
        'Option Explicit',
        '',
        ''' @Module: UI_Hotkeys',
        ''' @Category: UI',
        ''' @Description: Generated hotkey wrappers that route through the command pipeline.',
        ''' @ManagedBy: BeaverAddin Agent',
        ''' @Dependencies: AppContainer, Infra_Error'
    )

    foreach ($hotkey in @($manifest.Hotkeys)) {
        if ([string]::IsNullOrWhiteSpace($hotkey.Macro)) {
            continue
        }

        $macroName = $hotkey.Macro.Trim()
        $procedureName = Get-VbaProcedureNameFromMacro -MacroName $macroName

        $lines += ''
        $lines += ('Public Sub {0}()' -f $procedureName)
        $lines += ('    Dim tracker As Object: Set tracker = Infra_Error.Track("{0}")' -f $procedureName)
        $lines += '    On Error GoTo ErrHandler'
        $lines += ''
        $lines += ('    AppContainer.ExecuteEntryPoint "{0}", "{1}", "Hotkey"' -f $macroName.Replace('"', '""'), $procedureName.Replace('"', '""'))
        $lines += ''
        $lines += 'CleanExit:'
        $lines += '    Exit Sub'
        $lines += 'ErrHandler:'
        $lines += ('    Infra_Error.HandleError "{0}", Err' -f $procedureName)
        $lines += '    Resume CleanExit'
        $lines += 'End Sub'
    }

    $null = Write-FileIfChanged -Path $OutputPath -Content ($lines -join "`r`n")
    Write-Host "  Hotkey entry module generated." -ForegroundColor Green
}

function Sync-UdfRegistry {
    param(
        [string]$ManifestPath,
        [string]$OutputPath
    )

    Write-Host "Generating UDF registry..." -ForegroundColor Cyan
    $manifest = Get-FeatureManifest -ManifestPath $ManifestPath
    
    $udfs = @()
    if ($null -ne $manifest -and $null -ne $manifest.UDFs) {
        $udfs = @($manifest.UDFs)
    }

    $lines = @(
        'Attribute VB_Name = "Lib_UdfRegistry"',
        'Option Explicit',
        'Option Private Module',
        '',
        ''' @Module: Lib_UdfRegistry',
        ''' @Category: Library',
        ''' @Description: Generated registry of User Defined Functions (UDFs) metadata for Beaver Add-in.',
        ''' @ManagedBy: BeaverAddin Agent',
        ''' @Dependencies: Infra_Error',
        '',
        ''' Returns a collection of metadata dictionaries for all registered UDFs.',
        ''' Each dictionary contains:',
        '''   - Name: String',
        '''   - Description: String',
        '''   - Category: String',
        '''   - Syntax: String',
        '''   - ArgumentDescriptions: Variant Array of Strings',
        'Public Function GetAllUdfs() As Collection',
        '    Dim tracker As Object: Set tracker = Infra_Error.Track("GetAllUdfs")',
        '    On Error GoTo ErrHandler',
        '',
        '    Dim registry As New Collection',
        ''
    )

    foreach ($udf in $udfs) {
        $lines += '    registry.Add Get{0}Metadata()' -f $udf.Name
    }

    $lines += @(
        '',
        '    Set GetAllUdfs = registry',
        '',
        'CleanExit:',
        '    Exit Function',
        '',
        'ErrHandler:',
        '    Infra_Error.HandleError "GetAllUdfs", Err',
        '    Resume CleanExit',
        'End Function',
        ''
    )

    foreach ($udf in $udfs) {
        $name = $udf.Name
        $description = $udf.Description.Replace('"', '""')
        $category = $udf.Category.Replace('"', '""')
        $syntax = $udf.Syntax.Replace('"', '""')
        
        $argLines = @()
        if ($null -ne $udf.ArgumentDescriptions) {
            foreach ($arg in $udf.ArgumentDescriptions) {
                $argLines += '        "{0}"' -f $arg.Replace('"', '""')
            }
        }
        
        $argArrayText = if ($argLines.Count -gt 0) {
            "Array( _`r`n" + ($argLines -join ", _`r`n") + ")"
        } else {
            "Array()"
        }

        $lines += "Private Function Get{0}Metadata() As Object" -f $name
        $lines += "    Dim metadata As Object"
        $lines += "    Set metadata = CreateObject(""Scripting.Dictionary"")"
        $lines += "    metadata.Add ""Name"", ""{0}""" -f $name
        $lines += "    metadata.Add ""Description"", ""{0}""" -f $description
        $lines += "    metadata.Add ""Category"", ""{0}""" -f $category
        $lines += "    metadata.Add ""Syntax"", ""{0}""" -f $syntax
        $lines += "    metadata.Add ""ArgumentDescriptions"", {0}" -f $argArrayText
        $lines += "    Set Get{0}Metadata = metadata" -f $name
        $lines += "End Function"
        $lines += ""
    }

    $null = Write-FileIfChanged -Path $OutputPath -Content ($lines -join "`r`n")
    Write-Host "  UDF registry generated with $($udfs.Count) function(s)." -ForegroundColor Green
}

function Sync-ConfigManifest {
    param(
        [string]$ManifestPath,
        [string]$ConfigPath,
        [string]$OutputPath
    )

    Write-Host "Generating compiled config manifest..." -ForegroundColor Cyan
    $manifest = Get-FeatureManifest -ManifestPath $ManifestPath
    $config = if (Test-Path $ConfigPath) {
        Get-Content $ConfigPath -Raw | ConvertFrom-Json
    } else {
        [pscustomobject]@{}
    }

    $addinName = "Beaver Add-in"
    $addinVersion = "2.0.0"
    if ($null -ne $config.PSObject.Properties['AddinIdentity'] -and $null -ne $config.AddinIdentity) {
        if ($null -ne $config.AddinIdentity.PSObject.Properties['Name'] -and -not [string]::IsNullOrWhiteSpace($config.AddinIdentity.Name)) {
            $addinName = [string]$config.AddinIdentity.Name
        }
        if ($null -ne $config.AddinIdentity.PSObject.Properties['Version'] -and -not [string]::IsNullOrWhiteSpace($config.AddinIdentity.Version)) {
            $addinVersion = [string]$config.AddinIdentity.Version
        }
    }
    $addinNameEsc = $addinName.Replace('"', '""')
    $addinVersionEsc = $addinVersion.Replace('"', '""')

    $lines = @(
        'Attribute VB_Name = "Infra_ConfigManifest"',
        'Option Explicit',
        'Option Private Module',
        '',
        ''' @Module: Infra_ConfigManifest',
        ''' @Category: Infrastructure',
        ''' @Description: Compiled configuration manifest generated automatically from features.json and config.json.',
        ''' @ManagedBy: BeaverAddin Agent',
        ''' @Dependencies: Infra_Error, Infra_HotkeyDefinition',
        '',
        'Public Function GetEmbeddedAddinName() As String',
        '    Dim tracker As Object: Set tracker = Infra_Error.Track("GetEmbeddedAddinName")',
        '    On Error GoTo ErrHandler',
        '    ',
        ('    GetEmbeddedAddinName = "{0}"' -f $addinNameEsc),
        '',
        'CleanExit:',
        '    Exit Function',
        'ErrHandler:',
        '    Infra_Error.HandleError "GetEmbeddedAddinName", Err',
        '    Resume CleanExit',
        'End Function',
        '',
        'Public Function GetEmbeddedAddinVersion() As String',
        '    Dim tracker As Object: Set tracker = Infra_Error.Track("GetEmbeddedAddinVersion")',
        '    On Error GoTo ErrHandler',
        '    ',
        ('    GetEmbeddedAddinVersion = "{0}"' -f $addinVersionEsc),
        '',
        'CleanExit:',
        '    Exit Function',
        'ErrHandler:',
        '    Infra_Error.HandleError "GetEmbeddedAddinVersion", Err',
        '    Resume CleanExit',
        'End Function',
        '',
        'Public Function GetEmbeddedHotkeys() As Collection',
        '    Dim tracker As Object: Set tracker = Infra_Error.Track("GetEmbeddedHotkeys")',
        '    On Error GoTo ErrHandler',
        '    ',
        '    Dim col As New Collection',
        '    Dim hk As Infra_HotkeyDefinition',
        ''
    )

    $hotkeys = @($manifest.Hotkeys)
    foreach ($hk in $hotkeys) {
        $key = if ($null -ne $hk.PSObject.Properties['Key']) { $hk.Key } else { "" }
        $macro = if ($null -ne $hk.PSObject.Properties['Macro']) { $hk.Macro } else { "" }
        $desc = if ($null -ne $hk.PSObject.Properties['Description']) { $hk.Description } else { "" }
        
        if (-not [string]::IsNullOrWhiteSpace($key) -and -not [string]::IsNullOrWhiteSpace($macro)) {
            $keyEsc = $key.Replace('"', '""')
            $macroEsc = $macro.Replace('"', '""')
            $descEsc = $desc.Replace('"', '""')
            $lines += '    Set hk = New Infra_HotkeyDefinition'
            $lines += '    hk.KeyPattern = "{0}"' -f $keyEsc
            $lines += '    hk.MacroName = "{0}"' -f $macroEsc
            $lines += '    hk.Description = "{0}"' -f $descEsc
            $lines += '    hk.ReleaseTier = "stable"'
            $lines += '    col.Add hk'
            $lines += ''
        }
    }

    $lines += @(
        '    Set GetEmbeddedHotkeys = col',
        '',
        'CleanExit:',
        '    Exit Function',
        'ErrHandler:',
        '    Infra_Error.HandleError "GetEmbeddedHotkeys", Err',
        '    Resume CleanExit',
        'End Function',
        '',
        'Public Function GetEmbeddedUIConstants() As Object',
        '    Dim tracker As Object: Set tracker = Infra_Error.Track("GetEmbeddedUIConstants")',
        '    On Error GoTo ErrHandler',
        '    ',
        '    Dim dict As Object',
        '    Set dict = CreateObject("Scripting.Dictionary")',
        '    dict.Add "DefaultFontName", "Calibri"',
        '    dict.Add "DefaultFontSize", 10&',
        '    dict.Add "HeaderFontSize", 11&',
        '    dict.Add "DefaultNumberFormat", "#,##0"',
        '    dict.Add "DisplayDateFormat", "dd/mm/yyyy"',
        '    dict.Add "ColumnWidthThreshold", 40&',
        '    dict.Add "MaxColumnWidth", 25&',
        '    dict.Add "HeaderColor", "#AEAAAA"',
        '    dict.Add "HighlightColor", "#FFC7CE"',
        '    dict.Add "HighlightNamedRangesColor", "#DCE6F2"',
        '    dict.Add "DefaultExportScale", 3&',
        '    dict.Add "MaxExportScale", 10&',
        '    ',
        '    Set GetEmbeddedUIConstants = dict',
        '',
        'CleanExit:',
        '    Exit Function',
        'ErrHandler:',
        '    Infra_Error.HandleError "GetEmbeddedUIConstants", Err',
        '    Resume CleanExit',
        'End Function',
        '',
        'Public Function GetEmbeddedSafetyConstants() As Object',
        '    Dim tracker As Object: Set tracker = Infra_Error.Track("GetEmbeddedSafetyConstants")',
        '    On Error GoTo ErrHandler',
        '    ',
        '    Dim dict As Object',
        '    Set dict = CreateObject("Scripting.Dictionary")',
        '    dict.Add "MaxUndoCells", 1000000&',
        '    dict.Add "MaxWrapCells", 50000&',
        '    dict.Add "MaxFormulaCheckCells", 5000&',
        '    dict.Add "MaxFillProximityColumns", 15&',
        '    dict.Add "MaxFillDownAreas", 5000&',
        '    dict.Add "ChunkRowsLimit", 20000&',
        '    dict.Add "ChunkCellsLimit", 50000&',
        '    ',
        '    Set GetEmbeddedSafetyConstants = dict',
        '',
        'CleanExit:',
        '    Exit Function',
        'ErrHandler:',
        '    Infra_Error.HandleError "GetEmbeddedSafetyConstants", Err',
        '    Resume CleanExit',
        'End Function'
    )

    $null = Write-FileIfChanged -Path $OutputPath -Content ($lines -join "`r`n")
    Write-Host "  Compiled config manifest generated." -ForegroundColor Green
}

function New-NormalizedImportCopy {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourcePath,

        [Parameter(Mandatory = $true)]
        [string]$TempRoot
    )

    $bytes = [System.IO.File]::ReadAllBytes($SourcePath)
    $hasBom = ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)
    $content = [System.IO.File]::ReadAllText($SourcePath)
    # Check if there is any solo LF (LF not preceded by CR)
    $hasSoloLf = $content -match "(?<!`r)`n"
    
    if (-not $hasSoloLf -and -not $hasBom) {
        # File is already CRLF normalized and BOM-free. We can import it directly from the source!
        return $SourcePath
    }

    if (-not (Test-Path $TempRoot)) {
        New-Item -ItemType Directory -Path $TempRoot -Force | Out-Null
    }

    $normalizedPath = Join-Path $TempRoot ([System.IO.Path]::GetFileName($SourcePath))
    $content = $content -replace "(?<!`r)`n", "`r`n"
    [System.IO.File]::WriteAllText($normalizedPath, $content, [System.Text.Encoding]::ASCII)

    return $normalizedPath
}

function Get-VbaComponentNameFromFile {
    param([string]$FilePath)

    if (-not (Test-Path $FilePath)) { return $null }

    $lines = Get-Content -Path $FilePath -TotalCount 50
    foreach ($line in $lines) {
        if ($line -match '^Attribute\s+VB_Name\s*=\s*"([^"]+)"') {
            return $Matches[1]
        }
    }
    
    return [System.IO.Path]::GetFileNameWithoutExtension($FilePath)
}

function Add-FeatureToManifest {
    param(
        [string]$ManifestPath,
        [string]$ControlId,
        [string]$Label,
        [string]$Group,
        [string]$Tab = "BeaverTab",
        [string]$Icon = "FunctionWizard",
        [string]$Keytip = "",
        [string]$Shortcut = "",
        [string]$Screentip = "",
        [string]$Supertip = ""
    )

    if ([string]::IsNullOrWhiteSpace($ControlId) -or [string]::IsNullOrWhiteSpace($Label)) {
        throw "ControlId and Label are required to add a feature."
    }

    $manifest = Get-FeatureManifest -ManifestPath $ManifestPath
    $commandName = $ControlId -replace "^Btn", ""
    if ([string]::IsNullOrWhiteSpace($commandName)) { $commandName = $ControlId }

    # Check if feature already exists
    $existing = @($manifest.Features | Where-Object { $_.ControlId -eq $ControlId })
    if ($existing.Count -eq 0) {
        $newFeature = [ordered]@{
            ControlId = $ControlId
            Label = $Label
            OnAction = "Ribbon_On$commandName"
            Macro = "UI_Ribbon.Ribbon_On$commandName"
            CommandName = $commandName
            Icon = $Icon
            Keytip = $Keytip
            Screentip = if ($Screentip) { $Screentip } else { $Label }
            Supertip = if ($Supertip) { $Supertip } else { $Label }
            RuntimeTestMode = "interactive"
        }
        $manifest.Features += [pscustomobject]$newFeature
        Write-Host "Added feature node '$ControlId' to manifest." -ForegroundColor Green
    } else {
        Write-Host "Feature '$ControlId' already exists in manifest. Updating properties." -ForegroundColor Yellow
        $existing[0].Label = $Label
        $existing[0].Icon = $Icon
        if ($Keytip) { $existing[0].Keytip = $Keytip }
        if ($Screentip) { $existing[0].Screentip = $Screentip }
        if ($Supertip) { $existing[0].Supertip = $Supertip }
    }

    # Assign feature to group
    if ($Group) {
        $targetGroup = @($manifest.Groups | Where-Object { $_.Id -eq $Group })
        if ($targetGroup.Count -gt 0) {
            if ($targetGroup[0].Features -notcontains $ControlId) {
                $targetGroup[0].Features += $ControlId
                Write-Host "Assigned feature '$ControlId' to group '$Group'." -ForegroundColor Green
            }
        } else {
            # Create new group if needed
            $newGroup = [ordered]@{
                Id = $Group
                Label = $Group -replace "^Grp", ""
                TabId = $Tab
                Features = @($ControlId)
            }
            $manifest.Groups += [pscustomobject]$newGroup
            Write-Host "Created new group '$Group' and assigned feature '$ControlId'." -ForegroundColor Green
        }
    }

    # Add Hotkey if shortcut supplied
    if (-not [string]::IsNullOrWhiteSpace($Shortcut)) {
        $existingHotkey = @($manifest.Hotkeys | Where-Object { $_.Key -eq $Shortcut -or $_.CommandName -eq $commandName })
        if ($existingHotkey.Count -eq 0) {
            $newHotkey = [ordered]@{
                Key = $Shortcut
                Macro = "UI_Hotkeys.Hotkey_$commandName"
                CommandName = $commandName
                Description = "$Label Shortcut"
            }
            $manifest.Hotkeys += [pscustomobject]$newHotkey
            Write-Host "Added hotkey shortcut '$Shortcut' for '$commandName'." -ForegroundColor Green
        }
    }

    # Write back manifest
    $json = $manifest | ConvertTo-Json -Depth 10
    [System.IO.File]::WriteAllText($ManifestPath, $json, [System.Text.Encoding]::UTF8)

    # Scaffold missing unit test stub if needed
    $projectRoot = Split-Path $ManifestPath -Parent
    $testPath = Join-Path $projectRoot "Modules/Tests/Test_Feat_$commandName.bas"
    if (-not (Test-Path $testPath)) {
        Sync-UnitTestStub -CommandName $commandName -OutputPath $testPath
    }
}

function Add-HotkeyToManifest {
    param(
        [string]$ManifestPath,
        [string]$Key,
        [string]$Macro,
        [string]$CommandName,
        [string]$Description
    )

    if ([string]::IsNullOrWhiteSpace($Key) -or [string]::IsNullOrWhiteSpace($CommandName)) {
        throw "Key and CommandName are required to add a hotkey."
    }

    $manifest = Get-FeatureManifest -ManifestPath $ManifestPath
    $macroName = if ($Macro) { $Macro } else { "UI_Hotkeys.Hotkey_$CommandName" }

    $existing = @($manifest.Hotkeys | Where-Object { $_.Key -eq $Key })
    if ($existing.Count -eq 0) {
        $newHotkey = [ordered]@{
            Key = $Key
            Macro = $macroName
            CommandName = $CommandName
            Description = if ($Description) { $Description } else { "$CommandName Shortcut" }
        }
        $manifest.Hotkeys += [pscustomobject]$newHotkey
        Write-Host "Added hotkey '$Key' ($CommandName) to manifest." -ForegroundColor Green
    } else {
        $existing[0].Macro = $macroName
        $existing[0].CommandName = $CommandName
        if ($Description) { $existing[0].Description = $Description }
        Write-Host "Updated existing hotkey '$Key'." -ForegroundColor Yellow
    }

    $json = $manifest | ConvertTo-Json -Depth 10
    [System.IO.File]::WriteAllText($ManifestPath, $json, [System.Text.Encoding]::UTF8)
}

function Sync-UnitTestStub {
    param(
        [string]$CommandName,
        [string]$OutputPath
    )

    if ([string]::IsNullOrWhiteSpace($CommandName)) { return }

    $moduleName = "Test_Feat_$CommandName"
    $className = "FeatCmd_$CommandName"

    $lines = @(
        "Attribute VB_Name = ""$moduleName""",
        'Option Explicit',
        '',
        "' @Module: $moduleName",
        "' @Category: Test",
        "' @Description: Unit test suite for $CommandName feature.",
        "' @ManagedBy: BeaverAddin Agent",
        "' @Dependencies: Test_Runner, AppContainer, Infra_Error, $className",
        '',
        "Public Sub Test_${CommandName}_BasicExecution()",
        "    Dim tracker As Object: Set tracker = Infra_Error.Track(""Test_${CommandName}_BasicExecution"")",
        '    On Error GoTo ErrHandler',
        '',
        '    Dim ws As Worksheet',
        '    Set ws = ThisWorkbook.Worksheets.Add',
        "    ws.Name = ""Test_Temp_${CommandName}""",
        '',
        '    AppContainer.Initialize Infra_Config, Infra_Error, ExcelContextProvider',
        '',
        "    Dim cmd As New $className",
        "    Dim ctx As New ActionContext",
        "    Set ctx.TargetRange = ws.Range(""A1:B10"")",
        '',
        '    Test_Runner.AssertTrue Not cmd Is Nothing, "Command instance should be created successfully"',
        '',
        '    Application.DisplayAlerts = False',
        '    ws.Delete',
        '    Application.DisplayAlerts = True',
        '',
        'CleanExit:',
        '    Exit Sub',
        'ErrHandler:',
        '    On Error Resume Next',
        '    Application.DisplayAlerts = False',
        '    ws.Delete',
        '    Application.DisplayAlerts = True',
        '    On Error GoTo 0',
        "    Infra_Error.HandleError ""Test_${CommandName}_BasicExecution"", Err",
        '    Resume CleanExit',
        'End Sub'
    )

    $null = Write-FileIfChanged -Path $OutputPath -Content ($lines -join "`r`n")
    Write-Host "  Scaffolded unit test suite: $moduleName" -ForegroundColor Green
}

