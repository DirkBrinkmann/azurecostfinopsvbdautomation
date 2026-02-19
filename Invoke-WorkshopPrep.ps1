<#
.SYNOPSIS
    End-to-end workshop preparation for Microsoft CSAs delivering Azure Cost & FinOps VBDs.

.DESCRIPTION
    Automates the full presenter workflow by orchestrating Get-ScenarioModules.ps1 and
    SlidePrep.ps1 in a single interactive session:

    Step 1 - Extract module repository from zip file
    Step 2 - Select workshop and scenario, copy relevant module files
    Step 3 - Remove the "Final" flag from all PPTX files
    Step 4 - Discover placeholder variables (<<Variable>>) across all decks
    Step 5 - Prompt the user to fill in each variable value
    Step 6 - Replace variables in all decks
    Step 7 - Export all decks to PDF

    If the output folder already contains an extracted module repository, the script
    offers to skip Step 1 and jump directly to scenario selection (Step 2). This allows
    preparing multiple scenario deliveries from the same module repository without
    re-extracting the zip file each time.

    Prerequisites:
      - PowerShell 5.1+
      - Microsoft PowerPoint installed (for steps 3-7)
      - scenario_modules.csv in the script directory (provided to the CSA)

.PARAMETER ZipFile
    Path to the zip file containing the module repository PPTX files.
    Not required when reusing an existing module repository in the output folder.

.PARAMETER OutputFolder
    Local folder for the prepared workshop delivery. Module files are copied here,
    variables are replaced in-place, and PDFs are generated into a "PDF" subfolder.

.PARAMETER CsvPath
    Path to the scenario_modules.csv file (defaults to scenario_modules.csv in the script directory).

.PARAMETER VariablePrefix
    Opening delimiter for placeholder variables. Defaults to '<<'.

.PARAMETER VariableSuffix
    Closing delimiter for placeholder variables. Defaults to '>>'.

.PARAMETER SkipPDF
    Skip Step 7 (PDF export). Useful when you want to review decks before generating PDFs.

.EXAMPLE
    .\Invoke-WorkshopPrep.ps1 -ZipFile "C:\Downloads\ModuleRepo.zip" -OutputFolder "C:\Delivery\CustomerX"

.EXAMPLE
    .\Invoke-WorkshopPrep.ps1 -ZipFile "C:\Downloads\ModuleRepo.zip" -OutputFolder "C:\Delivery\CustomerX" -SkipPDF

.EXAMPLE
    .\Invoke-WorkshopPrep.ps1 -OutputFolder "C:\Delivery\CustomerX"
    # Reuses an existing module repository in the output folder to prepare another scenario.

.NOTES
    Script Name : Invoke-WorkshopPrep.ps1
    Author      : DirkBri
    Requires    : Windows with Microsoft PowerPoint installed, PowerShell 5.1+
                  Get-ScenarioModules.ps1 and SlidePrep.ps1 in the same directory.

    Version History:
    Version  Date        Author   Change
    -------  ----------  -------  --------------------------------------------------
    1.1.0    2026-02-19  DirkBri  Add-scenario mode: reuse existing module repo for
                                  additional scenario deliveries; ZipFile now optional
    1.0.0    2026-02-19  DirkBri  Initial version - orchestrates full 7-step workflow
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$ZipFile,

    [Parameter(Mandatory = $true)]
    [string]$OutputFolder,

    [string]$CsvPath = (Join-Path $PSScriptRoot "scenario_modules.csv"),

    [string]$VariablePrefix = '<<',

    [string]$VariableSuffix = '>>',

    [switch]$SkipPDF
)

$ScriptVersion = "1.1.0"
$ErrorActionPreference = "Stop"
$scriptStartTime = Get-Date

# ============================================================================
# BANNER
# ============================================================================

Write-Host ""
Write-Host ("=" * 70) -ForegroundColor Cyan
Write-Host "  Azure Cost & FinOps - Workshop Preparation  v$ScriptVersion" -ForegroundColor Cyan
Write-Host ("=" * 70) -ForegroundColor Cyan
Write-Host ""

# ============================================================================
# DETECT EXISTING MODULE REPOSITORY
# ============================================================================

$addScenario = $false
$moduleRepoPath = Join-Path $OutputFolder "Modulerepo"

if (Test-Path $moduleRepoPath) {
    $existingFiles = Get-ChildItem -Path $moduleRepoPath -File -Recurse
    if ($existingFiles.Count -gt 0) {
        Write-Host "Existing module repository found at: $moduleRepoPath" -ForegroundColor Yellow
        Write-Host "  Contains $($existingFiles.Count) file(s).`n" -ForegroundColor Yellow

        do {
            $modeChoice = Read-Host "Prepare another scenario from this repository? [Y] Yes / [N] No, start from scratch"
        } while ($modeChoice -notmatch '^[YyNn]$')

        if ($modeChoice -match '^[Yy]$') {
            $addScenario = $true
            Write-Host "`nContinuing with existing module repository.`n" -ForegroundColor Green
        } else {
            Write-Host "Starting from scratch...`n" -ForegroundColor Cyan
            Remove-Item -Path $moduleRepoPath -Recurse -Force
        }
    }
}

# ============================================================================
# PREREQUISITES
# ============================================================================

$preReqOk = $true

# Zip file (only required when not reusing existing module repo)
if (-not $addScenario) {
    if (-not $ZipFile) {
        Write-Host "[FAIL] -ZipFile is required when no existing module repository is available" -ForegroundColor Red
        $preReqOk = $false
    } elseif (Test-Path $ZipFile) {
        $zipInfo = Get-Item $ZipFile
        Write-Host "[OK]   Zip: $($zipInfo.Name) ($([math]::Round($zipInfo.Length / 1MB, 1)) MB)" -ForegroundColor Green
    } else {
        Write-Host "[FAIL] Zip file not found: $ZipFile" -ForegroundColor Red
        $preReqOk = $false
    }
} else {
    Write-Host "[OK]   Module repository: reusing existing" -ForegroundColor Green
}

# CSV file
if (Test-Path $CsvPath) {
    Write-Host "[OK]   CSV: $(Split-Path $CsvPath -Leaf)" -ForegroundColor Green
} else {
    Write-Host "[FAIL] CSV not found: $CsvPath" -ForegroundColor Red
    $preReqOk = $false
}

# SlidePrep.ps1
$slidePrepPath = Join-Path $PSScriptRoot "SlidePrep.ps1"
if (Test-Path $slidePrepPath) {
    Write-Host "[OK]   SlidePrep.ps1 found" -ForegroundColor Green
} else {
    Write-Host "[FAIL] SlidePrep.ps1 not found in script directory" -ForegroundColor Red
    $preReqOk = $false
}

# PowerPoint
try {
    $testPP = New-Object -ComObject PowerPoint.Application
    $ppVersion = $testPP.Version
    $testPP.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($testPP) | Out-Null
    Write-Host "[OK]   PowerPoint version $ppVersion" -ForegroundColor Green
} catch {
    Write-Host "[FAIL] Microsoft PowerPoint not found or not accessible" -ForegroundColor Red
    $preReqOk = $false
}

Write-Host ""
if (-not $preReqOk) {
    Write-Error "Prerequisites check failed. Please resolve the issues above."
}

# ============================================================================
# STEP 1 - Extract zip (skipped when adding another scenario)
# ============================================================================

if (-not $addScenario) {
    Write-Host ("=" * 70) -ForegroundColor Yellow
    Write-Host "  STEP 1: Extract module repository" -ForegroundColor Yellow
    Write-Host ("=" * 70) -ForegroundColor Yellow
    Write-Host ""

    if (-not (Test-Path $moduleRepoPath)) {
        New-Item -Path $moduleRepoPath -ItemType Directory -Force | Out-Null
    }
    Write-Host "Extracting zip to: $moduleRepoPath ..." -ForegroundColor Cyan
    Expand-Archive -Path $ZipFile -DestinationPath $moduleRepoPath -Force
    $extractedFiles = Get-ChildItem -Path $moduleRepoPath -File -Recurse
    Write-Host "Extracted $($extractedFiles.Count) file(s).`n" -ForegroundColor Green

    # Separate non-PPTX files into Additional Artefacts folder
    $nonPptxFiles = $extractedFiles | Where-Object { $_.Extension -ne '.pptx' }
    if ($nonPptxFiles.Count -gt 0) {
        $artefactsPath = Join-Path $OutputFolder "Additional Artefacts"
        if (-not (Test-Path $artefactsPath)) {
            New-Item -Path $artefactsPath -ItemType Directory -Force | Out-Null
        }
        foreach ($file in $nonPptxFiles) {
            Move-Item -Path $file.FullName -Destination (Join-Path $artefactsPath $file.Name) -Force
        }
        Write-Host "Moved $($nonPptxFiles.Count) non-PPTX file(s) to: $artefactsPath" -ForegroundColor Cyan
        Write-Host ""
    }
}

Write-Host ("=" * 70) -ForegroundColor Yellow
Write-Host "  STEP 2: Select workshop and scenario" -ForegroundColor Yellow
Write-Host ("=" * 70) -ForegroundColor Yellow
Write-Host ""

$repoFiles = Get-ChildItem -Path $moduleRepoPath -File -Recurse

# Load CSV
$allModules = Import-Csv -Path $CsvPath -Encoding UTF8
Write-Host "Loaded $($allModules.Count) module entries from CSV.`n" -ForegroundColor Cyan

# Select VBD
$vbdTitles = $allModules | Select-Object -ExpandProperty "VBD Title" -Unique | Sort-Object

Write-Host "Available Workshops (VBD):" -ForegroundColor Yellow
for ($i = 0; $i -lt $vbdTitles.Count; $i++) {
    Write-Host "  [$($i + 1)] $($vbdTitles[$i])"
}

do {
    $vbdChoice = Read-Host "`nSelect a workshop (1-$($vbdTitles.Count))"
} while (-not ($vbdChoice -match '^\d+$' -and [int]$vbdChoice -ge 1 -and [int]$vbdChoice -le $vbdTitles.Count))

$selectedVBD = $vbdTitles[[int]$vbdChoice - 1]
Write-Host "`n> Selected: $selectedVBD`n" -ForegroundColor Green

# Select Scenario
$scenarios = $allModules |
    Where-Object { $_."VBD Title" -eq $selectedVBD } |
    Select-Object -ExpandProperty "Scenario Title" -Unique |
    Sort-Object

Write-Host "Available Scenarios:" -ForegroundColor Yellow
for ($i = 0; $i -lt $scenarios.Count; $i++) {
    Write-Host "  [$($i + 1)] $($scenarios[$i])"
}

do {
    $scenarioChoice = Read-Host "`nSelect a scenario (1-$($scenarios.Count))"
} while (-not ($scenarioChoice -match '^\d+$' -and [int]$scenarioChoice -ge 1 -and [int]$scenarioChoice -le $scenarios.Count))

$selectedScenario = $scenarios[[int]$scenarioChoice - 1]
Write-Host "`n> Selected: $selectedScenario`n" -ForegroundColor Green

# Build scenario-specific output subfolder
$scenarioFolder = Join-Path $OutputFolder "$selectedVBD-$selectedScenario"
if (-not (Test-Path $scenarioFolder)) {
    New-Item -Path $scenarioFolder -ItemType Directory -Force | Out-Null
}
Write-Host "Scenario folder: $scenarioFolder`n" -ForegroundColor Cyan

# Identify and copy modules
$scenarioModules = $allModules |
    Where-Object { $_."VBD Title" -eq $selectedVBD -and $_."Scenario Title" -eq $selectedScenario } |
    Sort-Object { [int]($_."Suggested Order") }

Write-Host "Modules for this scenario ($($scenarioModules.Count)):" -ForegroundColor Yellow
Write-Host ("-" * 80)
Write-Host ("{0,-10} {1,-8} {2,-14} {3}" -f "Module Id", "Order", "Type", "Title") -ForegroundColor Cyan
Write-Host ("-" * 80)
foreach ($m in $scenarioModules) {
    Write-Host ("{0,-10} {1,-8} {2,-14} {3}" -f $m."Module Id", $m."Suggested Order", $m."Module Type", $m."Module Title")
}
Write-Host ""

# Prepare output folder
if (-not (Test-Path $OutputFolder)) {
    New-Item -Path $OutputFolder -ItemType Directory -Force | Out-Null
}
if (-not (Test-Path $scenarioFolder)) {
    New-Item -Path $scenarioFolder -ItemType Directory -Force | Out-Null
}

# Build metadata lookup and copy files
$moduleMeta = @{}
foreach ($m in $scenarioModules) {
    if (-not $moduleMeta.ContainsKey($m."Module Id")) {
        $moduleMeta[$m."Module Id"] = @{
            Order = $m."Suggested Order".PadLeft(3, '0')
            Type  = $m."Module Type"
        }
    }
}

$moduleIds = $scenarioModules | Select-Object -ExpandProperty "Module Id" -Unique
$copyCount = 0
$skippedModules = @()

foreach ($moduleId in $moduleIds) {
    $matchingFiles = $repoFiles | Where-Object { $_.Name -like "$moduleId*" }
    $meta = $moduleMeta[$moduleId]

    if ($matchingFiles.Count -eq 0) {
        $skippedModules += $moduleId
        Write-Host "  [SKIP] No files found for $moduleId" -ForegroundColor Yellow
        continue
    }

    foreach ($file in $matchingFiles) {
        $baseName  = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
        $extension = [System.IO.Path]::GetExtension($file.Name)
        $newName   = "$($meta.Order)_${baseName} [$($meta.Type)]${extension}"
        $destPath  = Join-Path $scenarioFolder $newName
        Copy-Item -Path $file.FullName -Destination $destPath -Force
        Write-Host "  [COPY] $newName" -ForegroundColor Gray
        $copyCount++
    }
}

Write-Host "`n  Copied $copyCount file(s) to $scenarioFolder" -ForegroundColor Green
if ($skippedModules.Count -gt 0) {
    Write-Host "  Skipped $($skippedModules.Count) module(s) with no matching files." -ForegroundColor Yellow
}
Write-Host ""

# Check if any PPTX files were copied
$pptxFiles = Get-ChildItem -Path $scenarioFolder -Filter "*.pptx" -File
if ($pptxFiles.Count -eq 0) {
    Write-Host "No PPTX files found in output folder. Steps 3-7 will be skipped." -ForegroundColor Yellow
    Write-Host "`nWorkshop preparation complete (modules only).`n" -ForegroundColor Green
    exit 0
}

Write-Host "Found $($pptxFiles.Count) PPTX file(s) for processing.`n" -ForegroundColor Cyan

# ============================================================================
# STEP 3 - Remove Final flag
# ============================================================================

Write-Host ("=" * 70) -ForegroundColor Yellow
Write-Host "  STEP 3: Remove Final flag from PPTX files" -ForegroundColor Yellow
Write-Host ("=" * 70) -ForegroundColor Yellow
Write-Host ""

& $slidePrepPath -RemoveFinal -SourceFolder $scenarioFolder

Write-Host ""

# ============================================================================
# STEP 4 - Discover variables
# ============================================================================

Write-Host ("=" * 70) -ForegroundColor Yellow
Write-Host "  STEP 4: Discover placeholder variables in decks" -ForegroundColor Yellow
Write-Host ("=" * 70) -ForegroundColor Yellow
Write-Host ""

# Run DiscoverVariables and capture the output to also parse the variables
$discoverOutput = & $slidePrepPath -DiscoverVariables -SourceFolder $scenarioFolder -VariablePrefix $VariablePrefix -VariableSuffix $VariableSuffix *>&1

# Display the output
foreach ($line in $discoverOutput) {
    if ($line -is [System.Management.Automation.InformationRecord]) {
        Write-Host $line.ToString()
    } else {
        Write-Host $line
    }
}

# Parse variables from the PPTX files directly (reliable extraction)
$escapedPrefix = [regex]::Escape($VariablePrefix)
$escapedSuffix = [regex]::Escape($VariableSuffix)
$variablePattern = '{0}.+?{1}' -f $escapedPrefix, $escapedSuffix

$discoveredVars = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

$ppAlertsNone = 1
$ppApp = New-Object -ComObject PowerPoint.Application
$ppApp.DisplayAlerts = $ppAlertsNone
try {
    foreach ($file in $pptxFiles) {
        $pres = $ppApp.Presentations.Open($file.FullName, -1, 0, 0)
        try {
            foreach ($slide in $pres.Slides) {
                foreach ($shape in $slide.Shapes) {
                    try {
                        $text = $shape.TextFrame.TextRange.Text
                        if ($text) {
                            foreach ($match in [regex]::Matches($text, $variablePattern)) {
                                [void]$discoveredVars.Add($match.Value)
                            }
                        }
                    } catch { }
                    try {
                        if ($shape.HasTable) {
                            for ($r = 1; $r -le $shape.Table.Rows.Count; $r++) {
                                foreach ($cell in $shape.Table.Rows($r).Cells) {
                                    try {
                                        $cellText = $cell.Shape.TextFrame.TextRange.Text
                                        if ($cellText) {
                                            foreach ($match in [regex]::Matches($cellText, $variablePattern)) {
                                                [void]$discoveredVars.Add($match.Value)
                                            }
                                        }
                                    } catch { }
                                }
                            }
                        }
                    } catch { }
                }
            }
        } finally {
            $pres.Close() | Out-Null
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
        }
    }
} finally {
    $ppApp.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppApp) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

$sortedVars = $discoveredVars | Sort-Object

if ($sortedVars.Count -eq 0) {
    Write-Host "`nNo placeholder variables found. Skipping steps 5 and 6.`n" -ForegroundColor Yellow
} else {

    # ============================================================================
    # STEP 5 - Prompt user for variable values
    # ============================================================================

    Write-Host ""
    Write-Host ("=" * 70) -ForegroundColor Yellow
    Write-Host "  STEP 5: Fill in variable values" -ForegroundColor Yellow
    Write-Host ("=" * 70) -ForegroundColor Yellow
    Write-Host ""
    Write-Host "Please provide a value for each variable." -ForegroundColor Cyan
    Write-Host "Press Enter to leave a variable unchanged.`n" -ForegroundColor Gray

    $slideVariables = @{}
    foreach ($var in $sortedVars) {
        $value = Read-Host "  $var"
        if ($value -ne '') {
            $slideVariables[$var] = $value
        }
    }

    # ============================================================================
    # STEP 6 - Replace variables in decks
    # ============================================================================

    if ($slideVariables.Count -gt 0) {
        Write-Host ""
        Write-Host ("=" * 70) -ForegroundColor Yellow
        Write-Host "  STEP 6: Replace variables in PPTX files" -ForegroundColor Yellow
        Write-Host ("=" * 70) -ForegroundColor Yellow
        Write-Host ""

        Write-Host "Replacing $($slideVariables.Count) variable(s):" -ForegroundColor Cyan
        foreach ($key in ($slideVariables.Keys | Sort-Object)) {
            Write-Host "  $key -> $($slideVariables[$key])" -ForegroundColor Gray
        }
        Write-Host ""

        & $slidePrepPath -SetVariables -SourceFolder $scenarioFolder -SlideVariables $slideVariables
        Write-Host ""
    } else {
        Write-Host "`nNo values provided. Skipping variable replacement.`n" -ForegroundColor Yellow
    }
}

# ============================================================================
# STEP 7 - Convert to PDF
# ============================================================================

if (-not $SkipPDF) {
    Write-Host ("=" * 70) -ForegroundColor Yellow
    Write-Host "  STEP 7: Export PPTX files to PDF" -ForegroundColor Yellow
    Write-Host ("=" * 70) -ForegroundColor Yellow
    Write-Host ""

    $pdfFolder = Join-Path $scenarioFolder "PDF"
    & $slidePrepPath -ConvertToPDF -SourceFolder $scenarioFolder -DestinationFolder $pdfFolder
    Write-Host ""
} else {
    Write-Host "  Step 7 skipped (-SkipPDF). Run manually when ready:" -ForegroundColor Yellow
    Write-Host "  .\SlidePrep.ps1 -ConvertToPDF -SourceFolder '$scenarioFolder' -DestinationFolder '$(Join-Path $scenarioFolder 'PDF')'`n" -ForegroundColor Gray
}

# ============================================================================
# SUMMARY
# ============================================================================

$totalRuntime = (Get-Date) - $scriptStartTime

Write-Host ("=" * 70) -ForegroundColor Green
Write-Host "  Workshop Preparation Complete" -ForegroundColor Green
Write-Host ("=" * 70) -ForegroundColor Green
Write-Host "  Workshop:     $selectedVBD"
Write-Host "  Scenario:     $selectedScenario"
Write-Host "  Modules:      $($moduleIds.Count) ($copyCount files copied)"
Write-Host "  PPTX files:   $($pptxFiles.Count)"
Write-Host "  Output:       $scenarioFolder"
if (-not $SkipPDF) {
    Write-Host "  PDFs:         $pdfFolder"
}
Write-Host "  Total time:   $("{0:mm\:ss}" -f $totalRuntime)"
Write-Host ""
