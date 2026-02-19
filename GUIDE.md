# Workshop Preparation Guide

> **Version 1.0.0** | Author: DirkBri | Date: 2026-02-19

Step-by-step guide for Microsoft Cloud Solution Architects (CSAs) preparing to deliver
an Azure Cost Management & FinOps workshop.

---

## Prerequisites

| Requirement | Details |
|---|---|
| **Operating System** | Windows 10/11 or Windows Server |
| **PowerShell** | Version 5.1 or later |
| **Microsoft PowerPoint** | Installed locally (required for slide processing) |
| **Module Repository** | Zip file containing the PPTX module decks |
| **scenario_modules.csv** | Module metadata CSV (included in this repo) |

> **Note:** To regenerate `scenario_modules.csv` from the Excel source, you need Python 3.8+ with `openpyxl` installed. Run `python export_scenario_modules.py`.

---

## Quick Start (Single Command)

The `Invoke-WorkshopPrep.ps1` script automates all steps in one interactive session:

```powershell
.\Invoke-WorkshopPrep.ps1 -ZipFile "C:\Downloads\ModuleRepo.zip" -OutputFolder "C:\Delivery\CustomerX"
```

This will walk you through the entire process described below. If you prefer to run steps individually, follow the manual workflow.

---

## Automated Workflow (Invoke-WorkshopPrep.ps1)

### What It Does

| Step | Action | Details |
|---|---|---|
| 1 | **Extract module repository** | Unzips the module repository to `OutputFolder\Modulerepo`. If already extracted, asks whether to reuse or re-extract. |
| 2 | **Select workshop and scenario** | Presents available VBD workshops and scenarios. Copies matching module files to the output folder, prefixed with delivery order and suffixed with module type. |
| 3 | **Remove Final flag** | Removes the "Final" document property from all PPTX files so they can be edited. |
| 4 | **Discover variables** | Scans all PPTX files for `<<Variable>>` placeholders and lists unique variables found. |
| 5 | **Fill in variables** | Prompts you interactively to provide a value for each discovered variable (press Enter to skip). |
| 6 | **Replace variables** | Performs search-and-replace of all provided variable values across all slides and table cells. |
| 7 | **Export to PDF** | Converts all PPTX files to PDF in an `OutputFolder\PDF` subfolder. |

### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-ZipFile` | Yes | - | Path to the module repository zip file |
| `-OutputFolder` | Yes | - | Destination folder for the prepared workshop |
| `-CsvPath` | No | `scenario_modules.csv` | Path to the module metadata CSV |
| `-VariablePrefix` | No | `<<` | Opening delimiter for variables |
| `-VariableSuffix` | No | `>>` | Closing delimiter for variables |
| `-SkipPDF` | No | `$false` | Skip PDF export (useful for reviewing decks first) |

### Example Output Folder Structure

```
C:\Delivery\CustomerX\
    Modulerepo\                          <-- Extracted zip (full module repo)
    030_M-001 FinOps Introduction [recommended].pptx
    040_M-002 Tool Chain Overview [mandatory].pptx
    050_M-003 Azure Billing [recommended].pptx
    ...
    PDF\                                 <-- Generated PDFs
        030_M-001 FinOps Introduction [recommended].pdf
        040_M-002 Tool Chain Overview [mandatory].pdf
        ...
```

### File Naming Convention

Output files follow this pattern:

```
{Order}_{ModuleId} {Title} [{Type}].pptx
```

- **Order**: Zero-padded suggested delivery sequence (e.g. `030`, `100`)
- **ModuleId + Title**: Original filename from the module repository
- **Type**: `mandatory`, `recommended`, or `optional`

Files sort naturally in the correct delivery order in any file explorer.

---

## Manual Workflow (Step-by-Step)

If you prefer to run each step individually, use the standalone scripts:

### Step 1-2: Select and Copy Modules

```powershell
.\Get-ScenarioModules.ps1 -ZipFile "C:\Downloads\ModuleRepo.zip" -OutputFolder "C:\Delivery\CustomerX"
```

### Step 3: Remove Final Flag

```powershell
.\SlidePrep.ps1 -RemoveFinal -SourceFolder "C:\Delivery\CustomerX"
```

### Step 4: Discover Variables

```powershell
.\SlidePrep.ps1 -DiscoverVariables -SourceFolder "C:\Delivery\CustomerX"
```

This outputs all unique `<<Variable>>` placeholders found in the decks.

### Step 5-6: Set Variables

Build a hashtable with your values and run:

```powershell
$vars = @{
    '<<Presenter>>'  = 'Jane Doe'
    '<<Company>>'    = 'Contoso Ltd.'
    '<<Date>>'       = '2026-03-15'
    '<<CSA>>'        = 'John Smith'
}
.\SlidePrep.ps1 -SetVariables -SourceFolder "C:\Delivery\CustomerX" -SlideVariables $vars
```

### Step 7: Export to PDF

```powershell
.\SlidePrep.ps1 -ConvertToPDF -SourceFolder "C:\Delivery\CustomerX" -DestinationFolder "C:\Delivery\CustomerX\PDF"
```

---

## Troubleshooting

### PowerPoint COM errors

The scripts use PowerPoint COM automation, which can occasionally produce transient errors. If you encounter issues:

1. **Close all PowerPoint instances** before running the scripts
2. **Start a fresh PowerShell session**
3. **As a last resort**, reboot and retry

### "No files found for module M-XXX"

This means the zip file does not contain a file with the expected Module Id prefix. Verify that the zip contains files named like `M-001 FinOps Introduction.pptx`.

### Variables not replaced

- Ensure the variable text in the slide is contiguous (not split across multiple text runs by PowerPoint formatting). If `<<Presenter>>` was typed character-by-character with different formatting, PowerPoint may store it as separate runs.
- Check that your delimiter matches: default is `<<` and `>>`. Use `-VariablePrefix` and `-VariableSuffix` if your templates use different delimiters.

### Regenerating scenario_modules.csv

If the Excel source (`FinOpsCost-Module-Repository.xlsx`) has been updated:

```powershell
python export_scenario_modules.py
```

This reads the Excel and regenerates the CSV. The Excel file must be in the same directory as the script.

---

## Additional SlidePrep Modes

SlidePrep.ps1 has additional modes beyond what the orchestrator uses. These are useful for **workshop content creators**:

| Mode | Switch | Description |
|---|---|---|
| 1 | `-CleanPPTX` | Strip notes, comments, metadata from decks |
| 2 | `-MarkFinal` | Set the "Final" document property |
| 3 | `-SetLanguage` | Set proofing language on all text shapes |
| 7 | `-AddLogo` | Insert a customer logo on title slides |

See `Get-Help .\SlidePrep.ps1 -Full` for details.
