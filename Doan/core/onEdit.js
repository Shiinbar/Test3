/**
 * OnEdit Handler Module
 * Xử lý logic onEdit enforcement, validation FK/Enum và auto-generate ID
 */

/**
 * Hàm xử lý sự kiện onEdit chính - PHIÊN BẢN CẢI TIẾN
 * Validates FK, Enum values và tự động generate ID cho multiple rows
 * @param {Object} e - Edit event object
 */
function onEdit(e) {
  try {
    const ss = e.source;
    const sh = e.range.getSheet();
    const sheetName = sh.getName();

    // Lấy schema definition cho sheet hiện tại
    const sheetDef = getSchemaFor(sheetName);
    if (!sheetDef) return; // Không có schema cho sheet này

    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const colIdx = e.range.getColumn();
    const headerTitle = headers[colIdx - 1];
    const h = sheetDef.headers.find((x) => x.title === headerTitle);

    // Auto-generate ID trước tiên (cho tất cả rows)
    autoGenerateId(e, sheetName, sheetDef);

    // Sau đó mới validate (nếu có header definition)
    if (h) {
      // Validate FK
      if (h.type === "FK") {
        validateForeignKey(e, h);
      }

      // Validate Enum
      if (h.type === "Enum" && h.enumValues && h.enumValues.length) {
        validateEnumValue(e, h);
      }
    }

    // Đảm bảo không có row nào thiếu ID
    ensureAllRowsHaveIds(sheetName, sheetDef);
  } catch (err) {
    // Không làm gián đoạn UI
    Logger.log("onEdit error: " + err.toString());
  }
}

/**
 * Validate Foreign Key values
 * @param {Object} e - Edit event object
 * @param {Object} h - Header definition object
 */
function validateForeignKey(e, h) {
  try {
    const newVal = e.range.getValue();

    if (newVal === "" || newVal === null || newVal === undefined) {
      return; // Allow empty values
    }

    if (!fkExists(h.refSheet, h.refKey, newVal)) {
      // Revert invalid value
      e.range.setValue("");
      SpreadsheetApp.getUi().alert(
        `Giá trị FK không tồn tại trong ${h.refSheet}.${h.refKey}: ${newVal}`
      );
    }
  } catch (error) {
    Logger.log("Error in validateForeignKey: " + error.toString());
  }
}

/**
 * Validate Enum values
 * @param {Object} e - Edit event object
 * @param {Object} h - Header definition object
 */
function validateEnumValue(e, h) {
  try {
    const newVal = e.range.getValue();

    if (newVal === "" || newVal === null || newVal === undefined) {
      return; // Allow empty values
    }

    if (h.enumValues.indexOf(newVal) === -1) {
      // Revert invalid value
      e.range.setValue("");
      SpreadsheetApp.getUi().alert(
        `Giá trị không hợp lệ cho ${h.title}. Cho phép: ${h.enumValues.join(
          ", "
        )}`
      );
    }
  } catch (error) {
    Logger.log("Error in validateEnumValue: " + error.toString());
  }
}

/**
 * Auto-generate ID with prefix for new records - PHIÊN BẢN CẢI TIẾN
 * Xử lý cả single row và multiple rows (copy/paste)
 * @param {Object} e - Edit event object
 * @param {string} sheetName - Name of the sheet
 * @param {Object} sheetDef - Schema definition of the sheet
 */
function autoGenerateId(e, sheetName, sheetDef) {
  try {
    const sheet = e.range.getSheet();
    const startRow = e.range.getRow();
    const numRows = e.range.getNumRows();

    // Skip nếu edit header row
    if (startRow === 1) return;

    // Tìm cột PK
    const pkHeader = sheetDef.headers.find((h) => h.type === "PK");
    if (!pkHeader) {
      Logger.log(`No PK defined for sheet: ${sheetName}`);
      return;
    }

    const headers = sheet
      .getRange(1, 1, 1, sheet.getLastColumn())
      .getValues()[0];
    const pkColIndex = headers.indexOf(pkHeader.title) + 1;

    if (pkColIndex === 0) {
      Logger.log(
        `PK column "${pkHeader.title}" not found in sheet: ${sheetName}`
      );
      return;
    }

    // Xử lý tất cả rows trong range (cho trường hợp copy/paste nhiều rows)
    for (let i = 0; i < numRows; i++) {
      const currentRow = startRow + i;

      // Skip header row
      if (currentRow === 1) continue;

      const idCell = sheet.getRange(currentRow, pkColIndex);
      const currentId = idCell.getValue();

      // Generate ID nếu cell trống hoặc chưa có
      if (!currentId || currentId === "" || currentId === null) {
        const newId = getNextAutoId(sheetName);
        idCell.setValue(newId);
        Logger.log(
          `Auto-generated ID for ${sheetName} row ${currentRow}: ${newId}`
        );
      }
    }
  } catch (error) {
    Logger.log("Error in autoGenerateId: " + error.toString());
  }
}

/**
 * Alternative onEdit handler với tiền tố ID tùy chỉnh
 * Phiên bản này sử dụng tiền tố để tạo ID có format đặc biệt
 */
function onEditWithCustomIdPrefix(e) {
  try {
    const sheet = e.source.getActiveSheet();
    const sheetName = sheet.getName();

    // Danh sách bảng có ID tự động với tiền tố
    const autoIdSheets = {
      Games: "G", // tiền tố G cho GameID
      Topics: "T", // tiền tố T cho TopicID
      Users: "U", // tiền tố U cho UserID
      Tasks: "TSK", // tiền tố TSK cho TaskID
      Scenarios: "SC", // tiền tố SC cho ScenarioID
      BotQuestions: "BQ", // tiền tố BQ cho BotQID
      Badges: "BDG", // tiền tố BDG cho BadgeID
      Rewards: "RW", // tiền tố RW cho RewardID
      Logs: "LOG", // tiền tố LOG cho LogID
    };

    if (!autoIdSheets[sheetName]) return;

    const row = e.range.getRow();
    if (row === 1) return; // bỏ qua hàng tiêu đề

    const idCell = sheet.getRange(row, 1);
    const currentId = idCell.getValue();

    // Nếu chưa có ID thì tự động sinh
    if (!currentId || currentId === "") {
      const prefix = autoIdSheets[sheetName];
      const data = sheet
        .getRange(2, 1, Math.max(1, sheet.getLastRow() - 1))
        .getValues()
        .flat()
        .filter((v) => v && v !== "");

      // Tìm ID cuối cùng có tiền tố đó
      const ids = data.filter((v) => String(v).startsWith(prefix));
      let nextNumber = 1;

      if (ids.length > 0) {
        const numbers = ids.map((v) => {
          const numStr = String(v).replace(prefix, "");
          return parseInt(numStr) || 0;
        });
        nextNumber = Math.max(...numbers) + 1;
      }

      // Định dạng ID: G01, G02, T01, TSK001, etc.
      const paddingLength = prefix.length <= 2 ? 2 : 3;
      const newId = prefix + String(nextNumber).padStart(paddingLength, "0");
      idCell.setValue(newId);
    }
  } catch (error) {
    Logger.log("Error in onEditWithCustomIdPrefix: " + error.toString());
  }
}

/**
 * Validate toàn bộ sheet data
 * Kiểm tra tất cả FK và Enum values trong sheet
 * @param {string} sheetName - Tên sheet cần validate
 * @returns {Object} Kết quả validation
 */
function validateSheetData(sheetName) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(sheetName);

    if (!sh) {
      return { status: "ERROR", message: "Sheet không tồn tại: " + sheetName };
    }

    const sheetDef = getSchemaFor(sheetName);
    if (!sheetDef) {
      return {
        status: "ERROR",
        message: "Không có schema cho sheet: " + sheetName,
      };
    }

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const errors = [];

    for (let i = 1; i < data.length; i++) {
      for (let j = 0; j < headers.length; j++) {
        const headerTitle = headers[j];
        const h = sheetDef.headers.find((x) => x.title === headerTitle);

        if (!h) continue;

        const cellValue = data[i][j];

        // Validate FK
        if (h.type === "FK" && cellValue !== "" && cellValue !== null) {
          if (!fkExists(h.refSheet, h.refKey, cellValue)) {
            errors.push({
              row: i + 1,
              column: j + 1,
              header: headerTitle,
              value: cellValue,
              error: `FK không tồn tại trong ${h.refSheet}.${h.refKey}`,
            });
          }
        }

        // Validate Enum
        if (
          h.type === "Enum" &&
          h.enumValues &&
          cellValue !== "" &&
          cellValue !== null
        ) {
          if (h.enumValues.indexOf(cellValue) === -1) {
            errors.push({
              row: i + 1,
              column: j + 1,
              header: headerTitle,
              value: cellValue,
              error: `Enum không hợp lệ. Cho phép: ${h.enumValues.join(", ")}`,
            });
          }
        }
      }
    }

    return {
      status: "OK",
      sheetName: sheetName,
      totalRows: data.length - 1,
      errors: errors,
      hasErrors: errors.length > 0,
    };
  } catch (error) {
    Logger.log("Error in validateSheetData: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Validate tất cả sheets trong workbook
 * @returns {Object} Kết quả validation tổng hợp
 */
function validateAllSheets() {
  try {
    const schema = getAllSchema();
    const results = [];
    let totalErrors = 0;

    schema.forEach((sheetDef) => {
      const result = validateSheetData(sheetDef.name);
      results.push(result);
      if (result.errors) {
        totalErrors += result.errors.length;
      }
    });

    return {
      status: "OK",
      totalSheets: results.length,
      totalErrors: totalErrors,
      results: results,
    };
  } catch (error) {
    Logger.log("Error in validateAllSheets: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Fix các lỗi FK bằng cách xóa giá trị không hợp lệ
 * @param {string} sheetName - Tên sheet cần fix
 * @returns {Object} Kết quả fix
 */
function fixInvalidFKValues(sheetName) {
  try {
    const validationResult = validateSheetData(sheetName);

    if (validationResult.status !== "OK") {
      return validationResult;
    }

    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(sheetName);
    let fixedCount = 0;

    validationResult.errors.forEach((error) => {
      if (error.error.includes("FK không tồn tại")) {
        sh.getRange(error.row, error.column).setValue("");
        fixedCount++;
      }
    });

    return {
      status: "OK",
      message: `Đã fix ${fixedCount} lỗi FK trong sheet ${sheetName}`,
      fixedCount: fixedCount,
    };
  } catch (error) {
    Logger.log("Error in fixInvalidFKValues: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Validate và auto-generate ID cho tất cả rows trống trong sheet
 * @param {string} sheetName - Tên sheet
 * @returns {Object} Kết quả xử lý
 */
function generateMissingIdsForSheet(sheetName) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) {
      return { status: "ERROR", message: `Sheet not found: ${sheetName}` };
    }

    const schema = getSchemaFor(sheetName);
    if (!schema) {
      return { status: "ERROR", message: `Schema not found for: ${sheetName}` };
    }

    const pkHeader = schema.headers.find((h) => h.type === "PK");
    if (!pkHeader) {
      return { status: "OK", message: `No PK defined for: ${sheetName}` };
    }

    const lastRow = sh.getLastRow();
    if (lastRow <= 1) {
      return { status: "OK", message: "No data rows to process" };
    }

    // Lấy headers để tìm cột PK
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const pkColIndex = headers.indexOf(pkHeader.title) + 1;

    if (pkColIndex === 0) {
      return {
        status: "ERROR",
        message: `PK column "${pkHeader.title}" not found`,
      };
    }

    // Lấy dữ liệu cột PK
    const idRange = sh.getRange(2, pkColIndex, lastRow - 1, 1);
    const ids = idRange.getValues().flat();

    let generatedCount = 0;

    // Duyệt qua từng row và generate ID cho những cell trống
    for (let i = 0; i < ids.length; i++) {
      if (!ids[i] || ids[i] === "" || ids[i] === null) {
        const newId = getNextAutoId(sheetName);
        sh.getRange(i + 2, pkColIndex).setValue(newId);
        generatedCount++;
        Logger.log(`Generated ID for ${sheetName} row ${i + 2}: ${newId}`);
      }
    }

    return {
      status: "OK",
      message: `Generated ${generatedCount} missing IDs for ${sheetName}`,
      sheetName: sheetName,
      generatedCount: generatedCount,
      totalRows: lastRow - 1,
    };
  } catch (error) {
    Logger.log(`Error in generateMissingIdsForSheet: ${error.toString()}`);
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Đảm bảo tất cả rows trong sheet đều có ID - THÊM MỚI
 * Hàm này được gọi từ onEdit để check và fill missing IDs
 * @param {string} sheetName - Tên sheet
 * @param {Object} sheetDef - Schema definition
 */
function ensureAllRowsHaveIds(sheetName, sheetDef) {
  try {
    // Chỉ chạy cho sheets có prefix config
    if (!getPrefixConfig(sheetName)) return;

    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return;

    const pkHeader = sheetDef.headers.find((h) => h.type === "PK");
    if (!pkHeader) return;

    const lastRow = sh.getLastRow();
    if (lastRow <= 1) return; // Chỉ có header

    // Lấy headers để tìm cột PK
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const pkColIndex = headers.indexOf(pkHeader.title) + 1;
    if (pkColIndex === 0) return;

    // Lấy tất cả IDs
    const idRange = sh.getRange(2, pkColIndex, lastRow - 1, 1);
    const ids = idRange.getValues().flat();

    // Check và generate ID cho cells trống
    let hasChanges = false;
    for (let i = 0; i < ids.length; i++) {
      if (!ids[i] || ids[i] === "" || ids[i] === null) {
        const newId = getNextAutoId(sheetName);
        sh.getRange(i + 2, pkColIndex).setValue(newId);
        hasChanges = true;
        Logger.log(
          `Auto-filled missing ID for ${sheetName} row ${i + 2}: ${newId}`
        );
      }
    }

    if (hasChanges) {
      Logger.log(`Ensured all rows have IDs in ${sheetName}`);
    }
  } catch (error) {
    Logger.log(`Error in ensureAllRowsHaveIds: ${error.toString()}`);
  }
}
