"use strict";
function mergeSelectedRangeVertically() {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const range = sheet.getActiveRange();
    if (!range) {
        SpreadsheetApp.getUi().alert("Please select a range first.");
        return;
    }
    const values = range.getValues();
    if (values.length === 0) {
        return;
    }
    const merges = [];
    const totalRows = values.length;
    const totalCols = values[0].length;
    // Remove existing merges only in the selected range
    range.breakApart();
    for (let col = 0; col < totalCols; col++) {
        let start = 0;
        for (let row = 1; row <= totalRows; row++) {
            const current = row < totalRows ? values[row][col] : undefined;
            const previous = values[start][col];
            if (current !== previous) {
                const length = row - start;
                if (length > 1 && previous !== "" && previous != null) {
                    merges.push({
                        row: range.getRow() + start,
                        column: range.getColumn() + col,
                        numRows: length,
                    });
                }
                start = row;
            }
        }
    }
    // Perform all merges
    for (const merge of merges) {
        sheet
            .getRange(merge.row, merge.column, merge.numRows, 1)
            .mergeVertically();
    }
}
