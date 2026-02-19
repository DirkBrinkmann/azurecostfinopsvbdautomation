<#
.SYNOPSIS
    Copies workshop module files for a selected VBD scenario from a zip-based module repository.

.DESCRIPTION
    Reads scenario_modules.csv to present an interactive selection of VBD Title and Scenario.
    Then identifies the applicable modules and copies all matching files from the module
    repository to the output folder. Files are matched by Module Id prefix (e.g. "M-001*").

    The module repository is provided as a zip file. On first run, the zip is extracted to
    a "Modulerepo" subfolder under the output folder. On subsequent runs, the user can choose
    to reuse the existing extracted content or re-extract from the zip.

    Output files are prefixed with the Suggested Order (zero-padded) and suffixed with
    the Module Type in square brackets for easy identification and sorting.

.PARAMETER ZipFile
    Path to the zip file containing the module repository files.

.PARAMETER CsvPath
    Path to the scenario_modules.csv file (defaults to scenario_modules.csv in the script directory)

.PARAMETER OutputFolder
    Local folder where selected module files will be copied to.

.EXAMPLE
    .\Get-ScenarioModules.ps1 -ZipFile "C:\Downloads\ModuleRepo.zip" -OutputFolder "C:\Delivery\CustomerX"

.EXAMPLE
    .\Get-ScenarioModules.ps1 -ZipFile "\\share\ModuleRepo.zip" -OutputFolder "C:\Delivery\CustomerX"

.NOTES
    Script Name : Get-ScenarioModules.ps1
    Author      : DirkBri

    Version History:
    Version  Date        Author   Change
    -------  ----------  -------  --------------------------------------------------
    1.0.0    2026-02-19  DirkBri  Initial version with SharePoint integration
    1.1.0    2026-02-19  DirkBri  Added sharing link support for SharePoint URLs
    1.2.0    2026-02-19  DirkBri  Added prerequisite validation checks
    2.0.0    2026-02-19  DirkBri  Replaced SharePoint with zip file input
    2.1.0    2026-02-19  DirkBri  Output files prefixed with order, suffixed with type
    2.2.0    2026-02-19  DirkBri  Move non-PPTX files to "Additional Artefacts" folder
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ZipFile,

    [string]$CsvPath = (Join-Path $PSScriptRoot "scenario_modules.csv"),

    [Parameter(Mandatory = $true)]
    [string]$OutputFolder
)

$ScriptVersion = "2.2.0"

$ErrorActionPreference = "Stop"

Write-Host "Get-ScenarioModules v$ScriptVersion`n" -ForegroundColor Cyan

# --------------------------------------------
# 0. Verify prerequisites
# --------------------------------------------

$preReqOk = $true

# Zip file
if (Test-Path $ZipFile) {
    $zipInfo = Get-Item $ZipFile
    Write-Host "[OK]   Zip file: $($zipInfo.Name) ($([math]::Round($zipInfo.Length / 1MB, 1)) MB)" -ForegroundColor Green
} else {
    Write-Host "[FAIL] Zip file not found: $ZipFile" -ForegroundColor Red
    $preReqOk = $false
}

# CSV file
if (Test-Path $CsvPath) {
    $csvInfo = Get-Item $CsvPath
    Write-Host "[OK]   CSV file: $($csvInfo.Name) (last modified: $($csvInfo.LastWriteTime.ToString('yyyy-MM-dd HH:mm')))" -ForegroundColor Green
} else {
    Write-Host "[FAIL] CSV file not found: $CsvPath" -ForegroundColor Red
    Write-Host "       Ensure scenario_modules.csv is in the script directory." -ForegroundColor Yellow
    $preReqOk = $false
}

Write-Host ""
if (-not $preReqOk) {
    Write-Error "Prerequisites check failed. Please resolve the issues above before running this script."
}

# --------------------------------------------
# 1. Prepare module repository (extract zip)
# --------------------------------------------

$moduleRepoPath = Join-Path $OutputFolder "Modulerepo"

if (Test-Path $moduleRepoPath) {
    $existingFiles = Get-ChildItem -Path $moduleRepoPath -File -Recurse
    if ($existingFiles.Count -gt 0) {
        Write-Host "Module repository already exists at: $moduleRepoPath" -ForegroundColor Yellow
        Write-Host "  Contains $($existingFiles.Count) file(s).`n" -ForegroundColor Yellow

        do {
            $reuse = Read-Host "Use existing content? [Y] Yes / [N] No, re-extract from zip"
        } while ($reuse -notmatch '^[YyNn]$')

        if ($reuse -match '^[Nn]$') {
            Write-Host "Removing existing content..." -ForegroundColor Cyan
            Remove-Item -Path $moduleRepoPath -Recurse -Force
        }
    }
}

if (-not (Test-Path $moduleRepoPath)) {
    New-Item -Path $moduleRepoPath -ItemType Directory -Force | Out-Null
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

# Get all files in the module repo (including subfolders)
$repoFiles = Get-ChildItem -Path $moduleRepoPath -File -Recurse

# --------------------------------------------
# 2. Load CSV
# --------------------------------------------

$allModules = Import-Csv -Path $CsvPath -Encoding UTF8
Write-Host "Loaded $($allModules.Count) module entries from CSV.`n" -ForegroundColor Cyan

# --------------------------------------------
# 3. Interactive selection - VBD Title
# --------------------------------------------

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

# --------------------------------------------
# 4. Interactive selection - Scenario
# --------------------------------------------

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

# --------------------------------------------
# 5. Identify modules for the scenario
# --------------------------------------------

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

# --------------------------------------------
# 6. Copy matching files to output folder
# --------------------------------------------

# Build a lookup: Module Id -> (Suggested Order, Module Type)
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
        $destPath  = Join-Path $OutputFolder $newName
        Copy-Item -Path $file.FullName -Destination $destPath -Force
        Write-Host "  [COPY] $newName" -ForegroundColor Gray
        $copyCount++
    }
}

# --------------------------------------------
# 7. Summary
# --------------------------------------------

Write-Host ""
Write-Host ("=" * 60) -ForegroundColor Green
Write-Host "  Complete" -ForegroundColor Green
Write-Host ("=" * 60) -ForegroundColor Green
Write-Host "  Workshop:  $selectedVBD"
Write-Host "  Scenario:  $selectedScenario"
Write-Host "  Modules:   $($moduleIds.Count) requested"
Write-Host "  Files:     $copyCount copied to $OutputFolder"

if ($skippedModules.Count -gt 0) {
    Write-Host "  Skipped:   $($skippedModules.Count) modules with no matching files:" -ForegroundColor Yellow
    foreach ($s in $skippedModules) {
        $title = ($scenarioModules | Where-Object { $_."Module Id" -eq $s } | Select-Object -First 1)."Module Title"
        Write-Host "             $s - $title" -ForegroundColor Yellow
    }
}

Write-Host ""
