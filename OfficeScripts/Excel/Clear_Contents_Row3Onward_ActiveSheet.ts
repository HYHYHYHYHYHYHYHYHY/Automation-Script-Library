// @ts-nocheck
function main(workbook: ExcelScript.Workbook) {
	const sheet = workbook.getActiveWorksheet();
	const usedRange = sheet.getUsedRange();

	if (!usedRange) return;

	const totalRows = usedRange.getRowCount();
	const totalCols = usedRange.getColumnCount();

	if (totalRows > 2) {
		sheet.getRangeByIndexes(2, 0, totalRows - 2, totalCols).clear(ExcelScript.ClearApplyTo.all);
	}
}
