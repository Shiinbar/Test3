/**
 * Test Functions Module
 * Kiểm tra hoạt động của Apps Script và Google Sheets
 */

/**
 * Kiểm tra kết nối cơ bản với Google Sheets
 * @returns {Object} Kết quả kiểm tra
 */
function testConnection() {
  try {
    const ss = SpreadsheetApp.getActive();
    const sheetUrl = ss.getUrl();
    const sheetId = ss.getId();
    const sheetName = ss.getName();
    const totalSheets = ss.getSheets().length;

    return {
      status: "OK",
      message: "Kết nối Google Sheets thành công",
      details: {
        sheetName: sheetName,
        sheetId: sheetId,
        sheetUrl: sheetUrl,
        totalSheets: totalSheets,
        timestamp: new Date(),
      },
    };
  } catch (error) {
    return {
      status: "ERROR",
      message: "Lỗi kết nối Google Sheets: " + error.toString(),
    };
  }
}

/**
 * Kiểm tra tất cả modules đã được import đúng
 * @returns {Object} Kết quả kiểm tra modules
 */
function testModulesImport() {
  const results = {};

  try {
    // Test sheet_utils functions
    results.sheet_utils = {
      getAllSchema: typeof getAllSchema === "function",
      getSchemaFor: typeof getSchemaFor === "function",
      addRecord: typeof addRecord === "function",
      createAndSetup: typeof createAndSetup === "function",
    };

    // Test users module
    results.users = {
      addUser: typeof addUser === "function",
      getUserById: typeof getUserById === "function",
      updateUserPoints: typeof updateUserPoints === "function",
    };

    // Test games module
    results.games = {
      addGame: typeof addGame === "function",
      getGameById: typeof getGameById === "function",
      getRandomGame: typeof getRandomGame === "function",
    };

    // Test tasks module
    results.tasks = {
      addTopic: typeof addTopic === "function",
      addTask: typeof addTask === "function",
      getAllTopics: typeof getAllTopics === "function",
    };

    // Test leaderboard module
    results.leaderboard = {
      recomputeLeaderboard: typeof recomputeLeaderboard === "function",
      getTopUsers: typeof getTopUsers === "function",
    };

    // Test onEdit module
    results.onEdit = {
      onEdit: typeof onEdit === "function",
      validateSheetData: typeof validateSheetData === "function",
    };

    return {
      status: "OK",
      message: "Kiểm tra modules thành công",
      results: results,
    };
  } catch (error) {
    return {
      status: "ERROR",
      message: "Lỗi kiểm tra modules: " + error.toString(),
      results: results,
    };
  }
}

/**
 * Test tạo sheets và schema
 * @returns {Object} Kết quả test
 */
function testSchemaAndSheets() {
  try {
    const ss = SpreadsheetApp.getActive();
    const schema = getAllSchema();

    if (!schema || schema.length === 0) {
      throw new Error("Schema không được load");
    }

    const results = {
      schemaLoaded: true,
      totalTables: schema.length,
      tables: schema.map((s) => s.name),
      existingSheets: ss.getSheets().map((sh) => sh.getName()),
    };

    return {
      status: "OK",
      message: "Schema và sheets hoạt động tốt",
      results: results,
    };
  } catch (error) {
    return {
      status: "ERROR",
      message: "Lỗi kiểm tra schema: " + error.toString(),
    };
  }
}

/**
 * Test đầy đủ hệ thống
 * @returns {Object} Kết quả test toàn bộ
 */
function runFullSystemTest() {
  try {
    Logger.log("=== BẮT ĐẦU KIỂM TRA TOÀN BỘ HỆ THỐNG ===");

    const results = {};

    // 1. Test connection
    results.connection = testConnection();
    Logger.log("Connection test: " + results.connection.status);

    // 2. Test modules import
    results.modules = testModulesImport();
    Logger.log("Modules test: " + results.modules.status);

    // 3. Test schema
    results.schema = testSchemaAndSheets();
    Logger.log("Schema test: " + results.schema.status);

    // 4. Test basic operations
    try {
      // Test tạo sheet nếu chưa có
      const testSheetName = "TestSheet_" + Date.now();
      const testSheet = SpreadsheetApp.getActive().insertSheet(testSheetName);
      testSheet.getRange("A1").setValue("Test Value");
      const testValue = testSheet.getRange("A1").getValue();

      SpreadsheetApp.getActive().deleteSheet(testSheet); // Cleanup

      results.basicOperations = {
        status: "OK",
        canCreateSheet: true,
        canWriteRead: testValue === "Test Value",
      };
    } catch (error) {
      results.basicOperations = {
        status: "ERROR",
        message: error.toString(),
      };
    }

    // 5. Test onEdit trigger (simulation)
    try {
      const triggerExists = ScriptApp.getProjectTriggers().some(
        (trigger) => trigger.getHandlerFunction() === "onEdit"
      );

      results.triggers = {
        status: "OK",
        onEditTriggerExists: triggerExists,
      };
    } catch (error) {
      results.triggers = {
        status: "ERROR",
        message: error.toString(),
      };
    }

    Logger.log("=== HOÀN THÀNH KIỂM TRA ===");
    Logger.log(JSON.stringify(results, null, 2));

    return {
      status: "OK",
      message: "Kiểm tra toàn bộ hệ thống hoàn thành",
      timestamp: new Date(),
      results: results,
    };
  } catch (error) {
    Logger.log("Error in runFullSystemTest: " + error.toString());
    return {
      status: "ERROR",
      message: error.toString(),
    };
  }
}

/**
 * Test và setup trigger cho onEdit
 * @returns {Object} Kết quả setup trigger
 */
function setupOnEditTrigger() {
  try {
    // Xóa trigger cũ nếu có
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach((trigger) => {
      if (trigger.getHandlerFunction() === "onEdit") {
        ScriptApp.deleteTrigger(trigger);
      }
    });

    // Tạo trigger mới
    const ss = SpreadsheetApp.getActive();
    ScriptApp.newTrigger("onEdit").onEdit().create();

    return {
      status: "OK",
      message: "Đã setup onEdit trigger thành công",
    };
  } catch (error) {
    return {
      status: "ERROR",
      message: "Lỗi setup trigger: " + error.toString(),
    };
  }
}

/**
 * Test nhanh chỉ các chức năng cơ bản
 * @returns {Object} Kết quả test nhanh
 */
function quickTest() {
  try {
    const results = [];

    // Test 1: SpreadsheetApp
    try {
      const ss = SpreadsheetApp.getActive();
      results.push({
        test: "SpreadsheetApp",
        status: "OK",
        result: ss.getName(),
      });
    } catch (e) {
      results.push({
        test: "SpreadsheetApp",
        status: "ERROR",
        error: e.toString(),
      });
    }

    // Test 2: getAllSchema
    try {
      const schema = getAllSchema();
      results.push({
        test: "getAllSchema",
        status: "OK",
        result: schema.length + " tables",
      });
    } catch (e) {
      results.push({
        test: "getAllSchema",
        status: "ERROR",
        error: e.toString(),
      });
    }

    // Test 3: Logger
    try {
      Logger.log("Test log message");
      results.push({ test: "Logger", status: "OK" });
    } catch (e) {
      results.push({ test: "Logger", status: "ERROR", error: e.toString() });
    }

    return {
      status: "OK",
      message: "Quick test hoàn thành",
      results: results,
    };
  } catch (error) {
    return {
      status: "ERROR",
      message: error.toString(),
    };
  }
}

/**
 * Test hệ thống prefix ID đầy đủ - PHIÊN BẢN CẢI TIẾN
 * @returns {Object} Kết quả test chi tiết
 */
function testPrefixIdSystem() {
  try {
    Logger.log("=== BẮT ĐẦU TEST PREFIX ID SYSTEM ===");

    // 1. Kiểm tra tính duy nhất của prefix
    const uniquenessCheck = validatePrefixUniqueness();
    Logger.log("Uniqueness check: " + JSON.stringify(uniquenessCheck));

    if (uniquenessCheck.status !== "OK") {
      return uniquenessCheck;
    }

    // 2. Test generate ID cho từng sheet
    const testResults = {};
    const sheetsToTest = Object.keys(
      getPrefixConfig("Users") ? SHEET_PREFIX_CONFIG : {}
    );

    sheetsToTest.forEach((sheetName) => {
      const config = getPrefixConfig(sheetName);
      if (config) {
        const testId = getNextIdWithPrefix(
          sheetName,
          config.prefix,
          config.padding
        );

        testResults[sheetName] = {
          config: config,
          generatedId: testId,
          isValidFormat: testId.startsWith(config.prefix),
          expectedPattern: `${config.prefix}${"1".padStart(
            config.padding,
            "0"
          )}`,
        };

        Logger.log(
          `${sheetName}: ${testId} (expected pattern: ${testResults[sheetName].expectedPattern})`
        );
      }
    });

    // 3. Test thêm dữ liệu mẫu với prefix ID
    const sampleDataResults = {};

    try {
      // Test add Topic
      const topicResult = addTopic({
        TopicName: "Test Topic với Prefix ID",
        Description: "Testing auto prefix ID generation",
      });
      sampleDataResults.topic = topicResult;

      // Test add User
      const userResult = addUser({
        FullName: "Test User Prefix",
        Email: "testprefix@example.com",
        Role: "Student",
      });
      sampleDataResults.user = userResult;
    } catch (error) {
      Logger.log("Error testing sample data: " + error.toString());
      sampleDataResults.error = error.toString();
    }

    Logger.log("=== HOÀN THÀNH TEST PREFIX ID SYSTEM ===");

    return {
      status: "OK",
      message: "Prefix ID system test completed",
      uniquenessCheck: uniquenessCheck,
      testResults: testResults,
      sampleDataResults: sampleDataResults,
      totalSheetsWithPrefix: sheetsToTest.length,
    };
  } catch (error) {
    Logger.log("Error in testPrefixIdSystem: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Kiểm tra và hiển thị tất cả prefix đã cấu hình
 * @returns {Object} Danh sách prefix
 */
function showAllPrefixConfigs() {
  try {
    const configs = {};

    // Lấy tất cả sheet có config prefix
    const allSheets = [
      "Users",
      "Topics",
      "Tasks",
      "Games",
      "UserGameProgress",
      "UserSteps",
      "Scenarios",
      "UserPaths",
      "BotQuestions",
      "UserBotLog",
      "Leaderboard",
      "Badges",
      "Rewards",
      "RewardsLog",
      "Logs",
    ];

    allSheets.forEach((sheetName) => {
      const config = getPrefixConfig(sheetName);
      if (config) {
        configs[sheetName] = {
          prefix: config.prefix,
          padding: config.padding,
          example: config.prefix + "1".padStart(config.padding, "0"),
          pattern: `${config.prefix}${Array(config.padding)
            .fill("0")
            .join("")}`,
        };
      }
    });

    Logger.log("=== ALL PREFIX CONFIGURATIONS ===");
    Logger.log(JSON.stringify(configs, null, 2));

    return {
      status: "OK",
      totalSheets: Object.keys(configs).length,
      configurations: configs,
    };
  } catch (error) {
    Logger.log("Error in showAllPrefixConfigs: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Test tính năng auto-generate ID với copy/paste multiple rows - THÊM MỚI
 * @returns {Object} Kết quả test
 */
function testMultipleRowsIdGeneration() {
  try {
    Logger.log("=== TEST MULTIPLE ROWS ID GENERATION ===");

    const results = {};

    // Test với Users sheet
    const ss = SpreadsheetApp.getActive();
    const userSheet = ss.getSheetByName("Users");

    if (!userSheet) {
      return { status: "ERROR", message: "Users sheet not found" };
    }

    // Đếm số rows hiện tại
    const initialRows = userSheet.getLastRow();
    Logger.log(`Initial rows in Users sheet: ${initialRows}`);

    // Test generateMissingIdsForSheet
    const generateResult = generateMissingIdsForSheet("Users");
    Logger.log(
      `Generate missing IDs result: ${JSON.stringify(generateResult)}`
    );

    // Test ensureAllRowsHaveIds
    const schema = getSchemaFor("Users");
    if (schema) {
      ensureAllRowsHaveIds("Users", schema);
      Logger.log("Ensured all rows have IDs in Users sheet");
    }

    // Kiểm tra tất cả rows có ID không
    const finalRows = userSheet.getLastRow();
    if (finalRows > 1) {
      const idRange = userSheet.getRange(2, 1, finalRows - 1, 1);
      const ids = idRange.getValues().flat();

      let emptyCount = 0;
      let validCount = 0;

      ids.forEach((id, index) => {
        if (!id || id === "" || id === null) {
          emptyCount++;
          Logger.log(`Row ${index + 2}: Missing ID`);
        } else {
          validCount++;
        }
      });

      results.Users = {
        totalDataRows: finalRows - 1,
        validIds: validCount,
        emptyIds: emptyCount,
        allHaveIds: emptyCount === 0,
      };

      Logger.log(
        `Users sheet - Total data rows: ${
          finalRows - 1
        }, Valid IDs: ${validCount}, Empty IDs: ${emptyCount}`
      );
    }

    Logger.log("=== END MULTIPLE ROWS TEST ===");

    return {
      status: "OK",
      message: "Multiple rows ID generation test completed",
      results: results,
      generateResult: generateResult,
    };
  } catch (error) {
    Logger.log(`Error in testMultipleRowsIdGeneration: ${error.toString()}`);
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Test toàn diện hệ thống ID tự động - PHIÊN BẢN CẢI TIẾN
 * @returns {Object} Kết quả test chi tiết
 */
function testCompleteAutoIdSystem() {
  try {
    Logger.log("=== TEST COMPLETE AUTO ID SYSTEM ===");

    const results = {
      prefixValidation: null,
      multipleRowsTest: null,
      allSheetsCheck: {},
    };

    // 1. Test prefix validation
    results.prefixValidation = validatePrefixUniqueness();
    Logger.log(
      `Prefix validation: ${JSON.stringify(results.prefixValidation)}`
    );

    // 2. Test multiple rows generation
    results.multipleRowsTest = testMultipleRowsIdGeneration();
    Logger.log(
      `Multiple rows test: ${JSON.stringify(results.multipleRowsTest)}`
    );

    // 3. Check tất cả sheets
    const allSheets = [
      "Users",
      "Topics",
      "Tasks",
      "Games",
      "UserGameProgress",
      "UserSteps",
      "Scenarios",
      "UserPaths",
      "BotQuestions",
      "UserBotLog",
      "Leaderboard",
      "Badges",
      "Rewards",
      "RewardsLog",
      "Logs",
    ];

    allSheets.forEach((sheetName) => {
      const config = getPrefixConfig(sheetName);
      if (config) {
        const checkResult = generateMissingIdsForSheet(sheetName);
        results.allSheetsCheck[sheetName] = checkResult;
        Logger.log(`${sheetName}: ${JSON.stringify(checkResult)}`);
      }
    });

    Logger.log("=== END COMPLETE AUTO ID SYSTEM TEST ===");

    return {
      status: "OK",
      message: "Complete auto ID system test completed",
      results: results,
    };
  } catch (error) {
    Logger.log(`Error in testCompleteAutoIdSystem: ${error.toString()}`);
    return { status: "ERROR", message: error.toString() };
  }
}
