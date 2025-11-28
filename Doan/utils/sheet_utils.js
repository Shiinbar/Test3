/**
 * Sheet Utils - Quản lý Google Sheets, Schema và các tiện ích
 * Chứa SCHEMA, các hàm helper cho sheets, validation, và thêm bản ghi
 */

/* ====== CẤU HÌNH BẢNG ======
  Mỗi entry: {name: "SheetName", headers: [{key:"FieldKey", title:"Header", type:"PK|FK|Text|Enum|Number|Date|Duration|Image", enumValues:[...], refSheet:"OtherSheet", refKey:"PKHeader"}]}
*/
const SCHEMA = [
  {
    name: "Users",
    headers: [
      { key: "UserID", title: "UserID", type: "PK" },
      { key: "FullName", title: "FullName", type: "Text" },
      { key: "Email", title: "Email", type: "Text" },
      { key: "Password", title: "Password", type: "Text" },
      {
        key: "Role",
        title: "Role",
        type: "Enum",
        enumValues: ["Student", "Admin"],
      },
      { key: "Level", title: "Level", type: "Number" },
      { key: "TotalPoints", title: "TotalPoints", type: "Number" },
      {
        key: "Status",
        title: "Status",
        type: "Enum",
        enumValues: ["Active", "Inactive"],
      },
    ],
  },
  {
    name: "Topics",
    headers: [
      { key: "TopicID", title: "TopicID", type: "PK" },
      { key: "TopicName", title: "TopicName", type: "Text" },
      { key: "Description", title: "Description", type: "Text" },
    ],
  },
  {
    name: "Games",
    headers: [
      { key: "GameID", title: "GameID", type: "PK" },
      {
        key: "TopicID",
        title: "TopicID",
        type: "FK",
        refSheet: "Topics",
        refKey: "TopicID",
      },
      {
        key: "GameType",
        title: "GameType",
        type: "Enum",
        enumValues: ["MCQ", "Puzzle", "Matching"],
      },
      { key: "Content", title: "Content", type: "Text" },
      { key: "OptionA", title: "OptionA", type: "Text" },
      { key: "OptionB", title: "OptionB", type: "Text" },
      { key: "OptionC", title: "OptionC", type: "Text" },
      { key: "OptionD", title: "OptionD", type: "Text" },
      { key: "Answer", title: "Answer", type: "Text" },
      { key: "Hint", title: "Hint", type: "Text" },
      {
        key: "Difficulty",
        title: "Difficulty",
        type: "Enum",
        enumValues: ["Easy", "Medium", "Hard"],
      },
    ],
  },
  {
    name: "UserGameProgress",
    headers: [
      {
        key: "UserID",
        title: "UserID",
        type: "FK",
        refSheet: "Users",
        refKey: "UserID",
      },
      {
        key: "GameID",
        title: "GameID",
        type: "FK",
        refSheet: "Games",
        refKey: "GameID",
      },
      { key: "Answer", title: "Answer", type: "Text" },
      {
        key: "Result",
        title: "Result",
        type: "Enum",
        enumValues: ["Correct", "Wrong", "%"],
      },
      { key: "Attempts", title: "Attempts", type: "Number" },
      { key: "TimeSpent", title: "TimeSpent", type: "Duration" },
      { key: "DateTime", title: "DateTime", type: "Date" },
    ],
  },
  {
    name: "Tasks",
    headers: [
      { key: "TaskID", title: "TaskID", type: "PK" },
      { key: "TaskContent", title: "TaskContent", type: "Text" },
      { key: "SolutionSteps", title: "SolutionSteps", type: "Text" },
      {
        key: "TopicID",
        title: "TopicID",
        type: "FK",
        refSheet: "Topics",
        refKey: "TopicID",
      },
      {
        key: "Difficulty",
        title: "Difficulty",
        type: "Enum",
        enumValues: ["Easy", "Medium", "Hard"],
      },
      { key: "ReferenceAnswer", title: "ReferenceAnswer", type: "Text" },
    ],
  },
  {
    name: "UserSteps",
    headers: [
      {
        key: "UserID",
        title: "UserID",
        type: "FK",
        refSheet: "Users",
        refKey: "UserID",
      },
      {
        key: "TaskID",
        title: "TaskID",
        type: "FK",
        refSheet: "Tasks",
        refKey: "TaskID",
      },
      { key: "UserSteps", title: "UserSteps", type: "Text" },
      {
        key: "Completed",
        title: "Completed",
        type: "Enum",
        enumValues: ["Yes", "No"],
      },
      { key: "Accuracy", title: "Accuracy", type: "Number" },
      { key: "TimeSpent", title: "TimeSpent", type: "Duration" },
    ],
  },
  {
    name: "Scenarios",
    headers: [
      { key: "ScenarioID", title: "ScenarioID", type: "PK" },
      { key: "Content", title: "Content", type: "Text" },
      { key: "ChoiceA", title: "ChoiceA", type: "Text" },
      { key: "ChoiceB", title: "ChoiceB", type: "Text" },
      { key: "ChoiceC", title: "ChoiceC", type: "Text" },
      { key: "ResultA", title: "ResultA", type: "Text" },
      { key: "ResultB", title: "ResultB", type: "Text" },
      { key: "ResultC", title: "ResultC", type: "Text" },
      {
        key: "TopicID",
        title: "TopicID",
        type: "FK",
        refSheet: "Topics",
        refKey: "TopicID",
      },
      {
        key: "Difficulty",
        title: "Difficulty",
        type: "Enum",
        enumValues: ["Easy", "Medium", "Hard"],
      },
    ],
  },
  {
    name: "UserPaths",
    headers: [
      {
        key: "UserID",
        title: "UserID",
        type: "FK",
        refSheet: "Users",
        refKey: "UserID",
      },
      {
        key: "ScenarioID",
        title: "ScenarioID",
        type: "FK",
        refSheet: "Scenarios",
        refKey: "ScenarioID",
      },
      { key: "Choice", title: "Choice", type: "Text" },
      { key: "Result", title: "Result", type: "Text" },
      { key: "DateTime", title: "DateTime", type: "Date" },
    ],
  },
  {
    name: "BotQuestions",
    headers: [
      { key: "BotQID", title: "BotQID", type: "PK" },
      { key: "Question", title: "Question", type: "Text" },
      { key: "Type", title: "Type", type: "Enum", enumValues: ["MCQ", "Open"] },
      { key: "Answer", title: "Answer", type: "Text" },
      { key: "Hint", title: "Hint", type: "Text" },
      {
        key: "TopicID",
        title: "TopicID",
        type: "FK",
        refSheet: "Topics",
        refKey: "TopicID",
      },
      {
        key: "Difficulty",
        title: "Difficulty",
        type: "Enum",
        enumValues: ["Easy", "Medium", "Hard"],
      },
    ],
  },
  {
    name: "UserBotLog",
    headers: [
      {
        key: "UserID",
        title: "UserID",
        type: "FK",
        refSheet: "Users",
        refKey: "UserID",
      },
      {
        key: "BotQID",
        title: "BotQID",
        type: "FK",
        refSheet: "BotQuestions",
        refKey: "BotQID",
      },
      { key: "Answer", title: "Answer", type: "Text" },
      { key: "Rating", title: "Rating", type: "Number" },
      { key: "Points", title: "Points", type: "Number" },
      {
        key: "UpdateLevel",
        title: "UpdateLevel",
        type: "Enum",
        enumValues: ["Yes", "No"],
      },
      { key: "DateTime", title: "DateTime", type: "Date" },
    ],
  },
  {
    name: "Leaderboard",
    headers: [
      {
        key: "UserID",
        title: "UserID",
        type: "FK",
        refSheet: "Users",
        refKey: "UserID",
      },
      { key: "TotalPoints", title: "TotalPoints", type: "Number" },
      { key: "CompletedTasks", title: "CompletedTasks", type: "Number" },
      { key: "Badges", title: "Badges", type: "Text" },
      { key: "Rank", title: "Rank", type: "Number" },
    ],
  },
  {
    name: "Badges",
    headers: [
      { key: "BadgeID", title: "BadgeID", type: "PK" },
      { key: "BadgeName", title: "BadgeName", type: "Text" },
      { key: "Condition", title: "Condition", type: "Text" },
      { key: "Icon", title: "Icon", type: "Text" },
    ],
  },
  {
    name: "Rewards",
    headers: [
      { key: "RewardID", title: "RewardID", type: "PK" },
      { key: "RewardName", title: "RewardName", type: "Text" },
      {
        key: "Type",
        title: "Type",
        type: "Enum",
        enumValues: ["XP", "Badge", "Item"],
      },
      { key: "Description", title: "Description", type: "Text" },
      { key: "Icon", title: "Icon", type: "Text" },
    ],
  },
  {
    name: "RewardsLog",
    headers: [
      {
        key: "UserID",
        title: "UserID",
        type: "FK",
        refSheet: "Users",
        refKey: "UserID",
      },
      {
        key: "RewardID",
        title: "RewardID",
        type: "FK",
        refSheet: "Rewards",
        refKey: "RewardID",
      },
      {
        key: "Type",
        title: "Type",
        type: "Enum",
        enumValues: ["XP", "Badge", "Item"],
      },
      { key: "DateReceived", title: "DateReceived", type: "Date" },
    ],
  },
  {
    name: "Logs",
    headers: [
      { key: "LogID", title: "LogID", type: "PK" },
      {
        key: "UserID",
        title: "UserID",
        type: "FK",
        refSheet: "Users",
        refKey: "UserID",
      },
      { key: "Activity", title: "Activity", type: "Text" },
      {
        key: "GameType",
        title: "GameType",
        type: "Enum",
        enumValues: [
          "MCQ",
          "Puzzle",
          "Matching",
          "Scenario",
          "Task",
          "Chatbot",
        ],
      },
      { key: "Device", title: "Device", type: "Text" },
      { key: "DateTime", title: "DateTime", type: "Date" },
      { key: "Points", title: "Points", type: "Number" },
    ],
  },
];

/* ====== HELPERS ====== */

/**
 * Lấy hoặc tạo sheet theo tên
 * @param {string} name - Tên sheet
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} Sheet object
 */
function getSheetByNameOrCreate(name) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

/**
 * Lấy danh sách header titles từ schema sheet
 * @param {Object} schemaSheet - Schema definition của sheet
 * @returns {Array<string>} Mảng các header titles
 */
function headerTitlesFor(schemaSheet) {
  return schemaSheet.headers.map((h) => h.title);
}

/**
 * Chuyển đổi số cột sang chữ cái (1->A, 26->Z, 27->AA)
 * @param {number} col - Số cột
 * @returns {string} Chữ cái tương ứng
 */
function columnToLetter(col) {
  let letter = "";
  while (col > 0) {
    let mod = (col - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    col = Math.floor((col - mod) / 26);
  }
  return letter;
}

/**
 * Lấy ID tiếp theo cho Primary Key tự động tăng
 * @param {string} sheetName - Tên sheet
 * @param {string} idHeader - Tên header của ID column
 * @returns {number} ID tiếp theo
 */
function getNextId(sheetName, idHeader) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(sheetName);
  if (!sh) throw new Error("Sheet not found: " + sheetName);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const colIndex = headers.indexOf(idHeader) + 1;
  if (!colIndex)
    throw new Error("ID header not found in " + sheetName + ": " + idHeader);
  const data = sh
    .getRange(2, colIndex, Math.max(1, sh.getLastRow() - 1))
    .getValues()
    .flat()
    .filter((v) => v !== "" && v !== null && !isNaN(v))
    .map(Number);
  const max = data.length ? Math.max.apply(null, data) : 0;
  return max + 1;
}

/**
 * Kiểm tra Foreign Key có tồn tại không
 * @param {string} refSheet - Tên sheet tham chiếu
 * @param {string} refKey - Tên field tham chiếu
 * @param {any} value - Giá trị cần kiểm tra
 * @returns {boolean} True nếu tồn tại
 */
function fkExists(refSheet, refKey, value) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(refSheet);
  if (!sh) return false;
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const colIndex = headers.indexOf(refKey) + 1;
  if (!colIndex) return false;
  const values = sh
    .getRange(2, colIndex, Math.max(1, sh.getLastRow() - 1))
    .getValues()
    .flat();
  return values.indexOf(value) !== -1;
}

/* ====== CREATE SHEETS + HEADERS + FORMATTING ====== */

/**
 * Tạo và thiết lập tất cả sheets theo SCHEMA
 */
function createAndSetup() {
  SCHEMA.forEach((sheetDef) => {
    const sh = getSheetByNameOrCreate(sheetDef.name);
    sh.clear();
    sh.getRange(1, 1, 1, sheetDef.headers.length).setValues([
      headerTitlesFor(sheetDef),
    ]);
    sh.setFrozenRows(1);
    // set column widths small default
    for (let c = 1; c <= sheetDef.headers.length; c++)
      sh.setColumnWidth(c, 140);
  });
  SpreadsheetApp.flush();
  // thiết lập validations sau khi sheets được tạo
  setupValidations();
  Logger.log("Create and setup finished.");
}

/* ====== VALIDATIONS: ENUM lists và FK dropdowns ====== */

/**
 * Thiết lập data validation cho tất cả sheets (Enum và FK)
 */
function setupValidations() {
  const ss = SpreadsheetApp.getActive();
  // ENUM validations
  SCHEMA.forEach((sheetDef) => {
    const sh = ss.getSheetByName(sheetDef.name);
    sheetDef.headers.forEach((h, idx) => {
      const col = idx + 1;
      const range = sh.getRange(2, col, sh.getMaxRows() - 1);
      // clear existing validation
      range.clearDataValidations();
      if (h.type === "Enum" && h.enumValues && h.enumValues.length) {
        const rule = SpreadsheetApp.newDataValidation()
          .requireValueInList(h.enumValues, true)
          .setAllowInvalid(false)
          .build();
        range.setDataValidation(rule);
      }
      if (h.type === "FK" && h.refSheet && h.refKey) {
        // build range reference in refSheet at column of refKey (assume first row header exists)
        const refSh = ss.getSheetByName(h.refSheet);
        if (refSh) {
          const refHeaders = refSh
            .getRange(1, 1, 1, refSh.getLastColumn())
            .getValues()[0];
          const colIndex = refHeaders.indexOf(h.refKey) + 1;
          if (colIndex > 0) {
            // dynamic range: whole column from row2 to bottom
            const lastRow = Math.max(refSh.getLastRow(), 2);
            const refRangeA1 = `${h.refSheet}!$${columnToLetter(
              colIndex
            )}$2:$${columnToLetter(colIndex)}`;
            // Use indirect + named range? Simpler: copy values to a hidden validation sheet. But Apps Script allows setDataValidation with a range object.
            const listRange = refSh.getRange(
              2,
              colIndex,
              Math.max(1, lastRow - 1)
            );
            const rule = SpreadsheetApp.newDataValidation()
              .requireValueInRange(listRange, true)
              .setAllowInvalid(false)
              .build();
            range.setDataValidation(rule);
          }
        }
      }
    });
  });
}

/* ====== GENERIC: addRecord(tableName, obj) - đảm bảo PK auto, FK tồn tại ====== */

/**
 * Thêm bản ghi mới với auto-generate ID có prefix - PHIÊN BẢN CẢI TIẾN
 * @param {string} tableName - Tên sheet/table
 * @param {Object} obj - Object chứa dữ liệu cần thêm
 * @returns {Object} Kết quả thêm bản ghi
 */
function addRecord(tableName, obj) {
  try {
    const ss = SpreadsheetApp.getActive();
    const schema = SCHEMA.find((s) => s.name === tableName);
    if (!schema) {
      throw new Error(`Schema not defined for table: ${tableName}`);
    }

    const sh = ss.getSheetByName(tableName);
    if (!sh) {
      throw new Error(`Sheet not found: ${tableName}`);
    }

    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const row = new Array(headers.length).fill("");

    // Xử lý từng field theo schema
    schema.headers.forEach((h, idx) => {
      const colIndex = idx; // zero-based

      if (h.type === "PK") {
        // AUTO-GENERATE PRIMARY KEY với PREFIX
        const newId = getNextAutoId(tableName);
        row[colIndex] = newId;
        Logger.log(`Auto-generated PK for ${tableName}: ${newId}`);
      } else if (h.type === "FK") {
        // FOREIGN KEY validation
        const val = obj[h.key];
        if (val === undefined || val === null || val === "") {
          throw new Error(
            `Missing FK value for ${h.key} when inserting into ${tableName}`
          );
        }

        // Kiểm tra FK có tồn tại không
        if (!fkExists(h.refSheet, h.refKey, val)) {
          throw new Error(
            `FK check failed: value "${val}" not found in ${h.refSheet}.${h.refKey}`
          );
        }
        row[colIndex] = val;
      } else if (h.type === "Enum") {
        // ENUM validation
        const val = obj[h.key];
        if (val !== undefined && val !== null && val !== "") {
          if (
            h.enumValues &&
            h.enumValues.length &&
            h.enumValues.indexOf(val) === -1
          ) {
            throw new Error(
              `Invalid enum value for ${
                h.key
              }: "${val}". Allowed: ${h.enumValues.join(", ")}`
            );
          }
          row[colIndex] = val;
        } else {
          row[colIndex] = "";
        }
      } else {
        // Text, Number, Date, Duration, Image
        const val = obj[h.key];
        row[colIndex] = val === undefined ? "" : val;
      }
    });

    // Thêm dòng mới vào sheet
    sh.appendRow(row);

    Logger.log(
      `Successfully added record to ${tableName}: ${JSON.stringify(row)}`
    );

    return {
      status: "OK",
      inserted: row,
      id: row[0], // Return the generated ID
      tableName: tableName,
    };
  } catch (error) {
    Logger.log(`Error in addRecord for ${tableName}: ${error.toString()}`);
    return {
      status: "ERROR",
      message: error.toString(),
      tableName: tableName,
    };
  }
}
/**
 * Lấy schema definition cho một table
 * @param {string} tableName - Tên table
 * @returns {Object|null} Schema object hoặc null nếu không tìm thấy
 */
function getSchemaFor(tableName) {
  return SCHEMA.find((s) => s.name === tableName) || null;
}

/**
 * Lấy toàn bộ SCHEMA
 * @returns {Array<Object>} Mảng schema definitions
 */
function getAllSchema() {
  return SCHEMA;
}

/* ====== HỆ THỐNG PREFIX ID ====== */

/**
 * CẤU HÌNH PREFIX ID CHO TẤT CẢ BẢNG
 * Mỗi bảng có prefix riêng biệt, không trùng lặp
 * Format: PREFIX + số (có padding)
 */
const SHEET_PREFIX_CONFIG = {
  // Quản lý người dùng
  Users: { prefix: "U", padding: 3 }, // U001, U002, U003...

  // Nội dung học tập
  Topics: { prefix: "T", padding: 2 }, // T01, T02, T03...
  Tasks: { prefix: "TA", padding: 2 }, // TA01, TA02, TA03...
  Scenarios: { prefix: "SC", padding: 2 }, // SC01, SC02, SC03...

  // Trò chơi và tiến trình
  Games: { prefix: "G", padding: 3 }, // G001, G002, G003...
  UserGameProgress: { prefix: "UGP", padding: 3 }, // UGP001, UGP002...
  UserSteps: { prefix: "US", padding: 3 }, // US001, US002, US003...
  UserPaths: { prefix: "UP", padding: 3 }, // UP001, UP002, UP003...

  // Chatbot và tương tác
  BotQuestions: { prefix: "BQ", padding: 2 }, // BQ01, BQ02, BQ03...
  UserBotLog: { prefix: "UBL", padding: 3 }, // UBL001, UBL002...

  // Bảng xếp hạng và phần thưởng
  Leaderboard: { prefix: "LB", padding: 3 }, // LB001, LB002, LB003...
  Badges: { prefix: "BD", padding: 2 }, // BD01, BD02, BD03...
  Rewards: { prefix: "RW", padding: 2 }, // RW01, RW02, RW03...
  RewardsLog: { prefix: "RL", padding: 3 }, // RL001, RL002, RL003...

  // Hệ thống
  Logs: { prefix: "LOG", padding: 4 }, // LOG0001, LOG0002...
};

/**
 * Kiểm tra xem có prefix nào bị trùng không
 * @returns {Object} Kết quả kiểm tra
 */
function validatePrefixUniqueness() {
  const prefixes = Object.values(SHEET_PREFIX_CONFIG).map(
    (config) => config.prefix
  );
  const uniquePrefixes = [...new Set(prefixes)];

  if (prefixes.length !== uniquePrefixes.length) {
    const duplicates = prefixes.filter(
      (prefix, index) => prefixes.indexOf(prefix) !== index
    );
    return {
      status: "ERROR",
      message: "Có prefix bị trùng lặp",
      duplicates: duplicates,
    };
  }

  return {
    status: "OK",
    message: "Tất cả prefix đều độc đáo",
    totalPrefixes: prefixes.length,
    prefixes: prefixes,
  };
}

/**
 * Lấy ID tiếp theo với tiền tố tùy chỉnh - PHIÊN BẢN CẢI TIẾN
 * @param {string} sheetName - Tên sheet
 * @param {string} prefix - Tiền tố (ví dụ: "G", "T", "TA")
 * @param {number} paddingLength - Độ dài số (2 = 01, 3 = 001)
 * @returns {string} ID mới với format prefix + số
 */
function getNextIdWithPrefix(sheetName, prefix, paddingLength = 2) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(sheetName);
    if (!sh) {
      Logger.log(
        `Warning: Sheet "${sheetName}" not found, returning default ID`
      );
      return prefix + "1".padStart(paddingLength, "0");
    }

    const lastRow = sh.getLastRow();
    if (lastRow <= 1) {
      // Không có dữ liệu, bắt đầu từ 1
      return prefix + "1".padStart(paddingLength, "0");
    }

    // Lấy tất cả IDs hiện có từ cột đầu tiên
    const data = sh
      .getRange(2, 1, lastRow - 1)
      .getValues()
      .flat();

    // Lọc và extract số từ các ID có prefix phù hợp
    const existingNumbers = data
      .filter((id) => id && String(id).startsWith(prefix))
      .map((id) => {
        const numStr = String(id).replace(prefix, "");
        const num = parseInt(numStr);
        return isNaN(num) ? 0 : num;
      })
      .filter((num) => num > 0); // Loại bỏ các số không hợp lệ

    // Tìm số lớn nhất và tăng lên 1
    const maxNumber =
      existingNumbers.length > 0 ? Math.max(...existingNumbers) : 0;
    const nextNumber = maxNumber + 1;

    // Format với padding
    const formattedNumber = String(nextNumber).padStart(paddingLength, "0");
    const newId = prefix + formattedNumber;

    Logger.log(
      `Generated new ID for ${sheetName}: ${newId} (max was ${maxNumber})`
    );
    return newId;
  } catch (error) {
    Logger.log("Error in getNextIdWithPrefix: " + error.toString());
    // Fallback ID
    return prefix + "1".padStart(paddingLength, "0");
  }
}

/**
 * Lấy ID tiếp theo cho sheet cụ thể dựa trên cấu hình
 * @param {string} sheetName - Tên sheet
 * @returns {string} ID mới
 */
function getNextAutoId(sheetName) {
  const config = SHEET_PREFIX_CONFIG[sheetName];
  if (!config) {
    Logger.log(`Warning: No prefix config for sheet "${sheetName}"`);
    return "ID001"; // fallback
  }

  return getNextIdWithPrefix(sheetName, config.prefix, config.padding);
}

/**
 * Lấy cấu hình prefix cho sheet
 * @param {string} sheetName - Tên sheet
 * @returns {Object|null} Cấu hình prefix hoặc null
 */
function getPrefixConfig(sheetName) {
  return SHEET_PREFIX_CONFIG[sheetName] || null;
}
