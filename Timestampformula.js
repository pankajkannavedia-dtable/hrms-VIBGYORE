function onEdit(e) {
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  const configs = {
    "Naukri": 1910,
    "LinkedIn": 53,
    "Indeed Data": 433
  };

  const startRow = configs[sheet.getName()];
  if (!startRow) return;

  // Trigger only when Column B is edited
  if (col === 2 && row >= startRow) {
    const cellA = sheet.getRange(row, 1);
    const value = e.range.getValue();

    // Set timestamp only if Column A is empty and Column B has value
    if (cellA.isBlank() && value !== "") {
      cellA.setValue(new Date());
    }
  }
}


function updateTimestamps() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const configs = [
    { sheetName: "Naukri", startRow: 1910 },
    { sheetName: "LinkedIn", startRow: 53 },
    { sheetName: "Indeed Data", startRow: 433 }
  ];

  configs.forEach(config => {
    const sheet = ss.getSheetByName(config.sheetName);
    if (!sheet) return;

    const lastRow = sheet.getLastRow();
    if (lastRow < config.startRow) return;

    const range = sheet.getRange(config.startRow, 1, lastRow - config.startRow + 1, 2);
    const values = range.getValues();

    for (let i = 0; i < values.length; i++) {
      const colA = values[i][0];
      const colB = values[i][1];

      // If timestamp (A) is empty but B has data
      if (!colA && colB) {
        values[i][0] = new Date();
      }
    }

    range.setValues(values);
  });
}