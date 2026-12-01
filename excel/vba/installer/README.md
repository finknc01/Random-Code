# RackScan one-time full workbook installer

Runs on Windows with desktop Excel. It creates a new macro-enabled Excel workbook, not an in-place edit. The revised sample `.xlsx` includes eight visible, color-coded **preview cells**; these are not executable until the installer overlays native ActiveX controls in the new `.xlsm`.

## Instructions

1. Keep both installer files together in the same folder.
2. Make a backup of your current RackScan workbook. Confirm it contains worksheets Rack Lookup, Server Inventory, Rack Info and tables tblInventory and tblRacks, including Height (U) in inventory.
3. If your organization's policy allows it, enable **Trust access to the VBA project object model** under Excel > File > Options > Trust Center > Trust Center Settings > Macro Settings. Ask IT if this is managed. Do not bypass managed controls.
4. Close Excel, double-click **Run-RackScan-Installer.cmd**, and choose your existing .xlsx or .xlsm.
5. The installer downloads only VBA source from pinned GitHub commit 1a19bb5e1353404924990bad758cae2259590099 over HTTPS, then opens the workbook with macros disabled.
6. Excel assembles all four permanent designer-editable forms, all sixteen standard VBA modules, the eight ActiveX worksheet buttons, and the three worksheet change handlers. Existing E3 formulas are preserved.
7. The separate output file is named ORIGINAL_RackScan_Installed.xlsm. Original workbook remains unchanged. An existing output is never overwritten.
8. In the new .xlsm use **Alt+F11 > Debug > Compile VBAProject**. Test on fictitious inventory before production. Turn the VBA-project access setting off again if it was temporarily enabled.

## Automated forms

frmAddServer, frmEditServer, frmDecomServer, frmRackAudit are genuine Excel-created UserForms. Textboxes, dropdowns, labels, and buttons remain visible and editable in Excel's UserForm designer.

## Eight worksheet buttons

Add Server, Edit Server, Decom Server, Clear Search, Refresh, Audit Racks, Print Search, Print Racks. They are positioned in a two-column 4-row action panel at **Rack Lookup!B13:C16**, aligned over the visible preview controls in the revised sample `.xlsx`. The installer replaces the preview appearance with working ActiveX controls in the new `.xlsm`.

## Security and limitations

Windows Excel and VBA-project automation must be allowed. Excel policy may block ActiveX controls and PowerShell scripts; do not circumvent organizational policy. Internet access to raw.githubusercontent.com is required. The installer does not upload any workbook data. No source workbook data or identifiers are committed to GitHub.

This installer has been structurally reviewed, but **has not been executed or VBA-compiled in Windows Excel here**. Its generated .xlsm should not be used as production inventory until it passes a compile and the regression checklist. The repo supplies source code, not a precompiled .xlsm.

Source: https://github.com/finknc01/Random-Code/tree/main/excel/vba