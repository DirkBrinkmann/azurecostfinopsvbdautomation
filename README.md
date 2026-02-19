# Azure Cost & FinOps VBD Automation

> **Version 1.0.0** | Author: DirkBri | Date: 2026-02-19

Automation toolkit for Microsoft Cloud Solution Architects (CSAs) delivering Azure Cost Management & FinOps workshops (VBDs). Automates module selection, slide customization, and PDF export in a single interactive session.

## Contents

| File | Description |
|---|---|
| `Invoke-WorkshopPrep.ps1` | **Main script** - orchestrates the full 7-step preparation workflow |
| `Get-ScenarioModules.ps1` | Standalone: extracts and selects modules from the zip-based repository |
| `SlidePrep.ps1` | Standalone: PowerPoint batch operations (final flag, variables, PDF, etc.) |
| `export_scenario_modules.py` | Python utility to regenerate `scenario_modules.csv` from Excel source |
| `scenario_modules.csv` | Module metadata (VBD, scenario, module mappings) |
| `GUIDE.md` | Detailed step-by-step guide for workshop preparation |

## Quick Start

```powershell
.\Invoke-WorkshopPrep.ps1 -ZipFile "C:\Downloads\ModuleRepo.zip" -OutputFolder "C:\Delivery\CustomerX"
```

The script walks you through:

1. Extract module repository from zip
2. Select workshop and scenario, copy relevant modules
3. Remove "Final" flag from all PPTX files
4. Discover `<<Variable>>` placeholders across all decks
5. Prompt you to fill in each variable value
6. Replace variables in all decks
7. Export all decks to PDF

## Prerequisites

- Windows 10/11 with **Microsoft PowerPoint** installed
- **PowerShell 5.1+**
- Module repository as a **zip file** (PPTX decks prefixed with Module Id)

Optional (for regenerating CSV from Excel):
- Python 3.8+ with `openpyxl` (`pip install openpyxl`)

## Documentation

See [GUIDE.md](GUIDE.md) for the complete step-by-step guide including manual workflow, troubleshooting, and additional SlidePrep modes.

## Version History

| Version | Date | Author | Change |
|---|---|---|---|
| 1.0.0 | 2026-02-19 | DirkBri | Initial release |
