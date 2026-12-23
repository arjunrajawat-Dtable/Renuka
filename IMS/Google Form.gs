function updateAllFormsDropdown() {

  const configs = [

    {
      formId: "1HqpJXYXPcMRyR099V5-naGDYom7R0eGaBJhijoevNzc",
      sheetName: "Inventory RM",
      questionTitle: "Item name"
    },

    {
      formId: "1kweMkZhx9WHaEnu6I2dJPzoyunHH9sM4WO7EUZb5H-o",
      sheetName: "Inventory FG",
      questionTitle: "Item name"
    },

    {
      formId: "1_70i0Xoq5A8hWKLpBjAv3XxOV8BX2FIOQ0onPA7UbAo",
      sheetName: "WIP Inventory",
      questionTitle: "Item name"
    }

  ];

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  configs.forEach(config => {

    try {

      const sheet = ss.getSheetByName(config.sheetName);

      if (!sheet) return;

      const lastRow = sheet.getLastRow();

      if (lastRow < 3) return;

      const values = sheet.getRange("B3:B" + lastRow)
        .getValues()
        .flat();

      const uniqueMap = new Map();

      values.forEach(v => {

        const original = String(v).trim();

        if (!original || original.toUpperCase() === "NA") return;

        const clean = original
          .replace(/\s+/g, " ")
          .toLowerCase();

        if (!uniqueMap.has(clean)) {
          uniqueMap.set(clean, original);
        }

      });

      const uniqueData = [...uniqueMap.values()].sort();

      const form = FormApp.openById(config.formId);

      const item = form.getItems(FormApp.ItemType.LIST)
        .find(i => i.getTitle().trim() === config.questionTitle);

      if (!item) return;

      item.asListItem().setChoiceValues(uniqueData);

      Logger.log(config.sheetName + " Updated Successfully");

    } catch (err) {

      Logger.log("Error in " + config.sheetName + ": " + err);

    }

  });

  Logger.log("All Forms Updated");

}