# BeIndian Excel Add-in Manifest

- Add-in name: BeIndian Excel Audit Tool
- Add-in version: `1.0.0`
- Target file: `dist/BeIndian_Excel_Addin_v1.0.0.xlam`
- Source workbook: `dist/BeIndian_Excel_Addin_Source_v1.0.0.xlsm`
- Help workbook: `dist/BeIndian_Excel_Addin_Help_v1.0.0.xlsx`
- Ribbon tab: `BeIndian`
- Minimum Excel version: Excel 2019 for Windows.
- VBA project modules:
  - `modBI_Core`
  - `modBI_Validators`
  - `modBI_TextDate`
  - `modBI_Forensics`
  - `modBI_Benford`
  - `modBI_Financial`
  - `modBI_Ribbon`
- Initial Ribbon callbacks:
  - `BI_Tool_ValidatePAN`
  - `BI_Tool_BenfordFirstDigit`
  - `BI_Tool_AltmanZScore`
  - `BI_Tool_EMISchedule`
  - `BI_Tool_NotYetPorted`
  - `BI_ShowAbout`

## Installation

1. Download `dist/BeIndian_Excel_Addin_v1.0.0.xlam`.
2. If Windows shows an Unblock option in file Properties, select Unblock before opening Excel.
3. In Excel, go to File > Options > Add-ins > Manage Excel Add-ins > Go.
4. Browse to the `.xlam` file and enable it.
