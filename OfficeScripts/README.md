# Office Scripts

This folder contains Office Scripts written in TypeScript (.ts), organized by application.

## Structure
- Excel/  Scripts for Excel on the web
- Forms/  Scripts triggered by Microsoft Forms responses

## Current Excel Scripts
- `Excel/Copy_DFDebugInfo_to_Corrections.ts`
	- Normalizes `HRIS_XML` and `HRIS_DFDebugInfo`, parses employee job messages, and appends output rows to `Corrections`.
- `Excel/Clear_Contents_Row3Onward_ActiveSheet.ts`
	- Clears all used cells from row 3 onward on the active worksheet.

## How to Use
1. Open Excel on the web (office.com).
2. Go to the Automate tab.
3. Click New Script, paste the contents of a .ts file, and click Save.
4. Run the script directly or connect it to a Power Automate flow.

> Note: Saving `.ts` files in this repo does not auto-import them into Excel. Paste each script into Excel on the web.

## Prerequisites
- Microsoft 365 subscription with Office Scripts enabled
- Excel on the web (Office Scripts do NOT run in the desktop app)
- Office Scripts must be enabled by your Microsoft 365 admin
