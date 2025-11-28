/**
 * Main Entry Point Module
 * Điểm vào chính của ứng dụng, chứa các hàm wrapper và setup chính
 */

/**
 * Hàm wrapper để tạo và thiết lập toàn bộ system
 * Chạy hàm này lần đầu tiên để khởi tạo
 */
function createAndSetupWrapper() {
  try {
    Logger.log("Bắt đầu tạo và thiết lập system...");

    // Tạo sheets và setup validation
    const setupResult = createAndSetup();

    Logger.log("Hoàn thành tạo và thiết lập system");

    return {
      status: "OK",
      message: "System đã được tạo và thiết lập thành công",
      timestamp: new Date(),
    };
  } catch (error) {
    Logger.log("Error in createAndSetupWrapper: " + error.toString());
    return {
      status: "ERROR",
      message: error.toString(),
      timestamp: new Date(),
    };
  }
}

/**
 * Hàm demo để thêm dữ liệu mẫu
 * Chạy sau khi đã setup system
 */
function addSampleData() {
  try {
    Logger.log("Bắt đầu thêm dữ liệu mẫu...");

    // Thêm topics mẫu
    const topic1 = addTopic({
      TopicName: "Toán học cơ bản",
      Description: "Các khái niệm toán học cơ bản cho học sinh",
    });

    const topic2 = addTopic({
      TopicName: "Khoa học tự nhiên",
      Description: "Các kiến thức khoa học tự nhiên",
    });

    Logger.log("Topics added: " + JSON.stringify([topic1, topic2]));

    // Thêm users mẫu
    const user1 = addUser({
      FullName: "Nguyễn Văn A",
      Email: "nva@example.com",
      Password: "123456",
      Role: "Student",
      Level: 1,
      TotalPoints: 0,
      Status: "Active",
    });

    const user2 = addUser({
      FullName: "Trần Thị B",
      Email: "ttb@example.com",
      Password: "123456",
      Role: "Admin",
      Level: 5,
      TotalPoints: 500,
      Status: "Active",
    });

    Logger.log("Users added: " + JSON.stringify([user1, user2]));

    // Thêm games mẫu (cần có TopicID từ topic1)
    if (topic1.status === "OK") {
      const game1 = addGame({
        TopicID: 1, // Giả sử topic1 có ID = 1
        GameType: "MCQ",
        Content: "2 + 2 = ?",
        OptionA: "3",
        OptionB: "4",
        OptionC: "5",
        OptionD: "6",
        Answer: "B",
        Hint: "Phép cộng đơn giản",
        Difficulty: "Easy",
      });

      Logger.log("Game added: " + JSON.stringify(game1));
    }

    // Cập nhật leaderboard
    const leaderboardResult = recomputeLeaderboard();
    Logger.log("Leaderboard updated: " + JSON.stringify(leaderboardResult));

    return {
      status: "OK",
      message: "Dữ liệu mẫu đã được thêm thành công",
      results: {
        topics: [topic1, topic2],
        users: [user1, user2],
        leaderboard: leaderboardResult,
      },
    };
  } catch (error) {
    Logger.log("Error in addSampleData: " + error.toString());
    return {
      status: "ERROR",
      message: error.toString(),
    };
  }
}

/**
 * Hàm test các chức năng chính
 */
function testMainFunctions() {
  try {
    Logger.log("Bắt đầu test các chức năng chính...");

    const results = {};

    // Test get functions
    results.allTopics = getAllTopics();
    results.allUsers = getAllUsers();
    results.topUsers = getTopUsers(5);

    // Test random functions
    results.randomGame = getRandomGame({ difficulty: "Easy" });
    results.randomTask = getRandomTask({ difficulty: "Easy" });

    // Test validation
    results.validation = validateAllSheets();

    // Test leaderboard stats
    results.leaderboardStats = getLeaderboardStats();

    Logger.log("Test results: " + JSON.stringify(results, null, 2));

    return {
      status: "OK",
      message: "Test hoàn thành",
      results: results,
    };
  } catch (error) {
    Logger.log("Error in testMainFunctions: " + error.toString());
    return {
      status: "ERROR",
      message: error.toString(),
    };
  }
}

/**
 * Hàm utility để reset toàn bộ data (cẩn thận!)
 */
function resetAllData() {
  try {
    const ss = SpreadsheetApp.getActive();
    const schema = getAllSchema();

    // Xóa data nhưng giữ headers
    schema.forEach((sheetDef) => {
      const sh = ss.getSheetByName(sheetDef.name);
      if (sh && sh.getLastRow() > 1) {
        sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clear();
      }
    });

    return {
      status: "OK",
      message: "Đã reset toàn bộ data (giữ lại headers)",
      sheetsReset: schema.map((s) => s.name),
    };
  } catch (error) {
    Logger.log("Error in resetAllData: " + error.toString());
    return {
      status: "ERROR",
      message: error.toString(),
    };
  }
}

/**
 * Hàm backup data sang sheet riêng
 */
function backupData() {
  try {
    const ss = SpreadsheetApp.getActive();
    const schema = getAllSchema();
    const timestamp = Utilities.formatDate(
      new Date(),
      "GMT+7",
      "yyyy-MM-dd_HH-mm-ss"
    );

    // Tạo sheet backup
    const backupSheetName = `Backup_${timestamp}`;
    const backupSheet = ss.insertSheet(backupSheetName);

    let currentRow = 1;

    schema.forEach((sheetDef) => {
      const sh = ss.getSheetByName(sheetDef.name);
      if (sh && sh.getLastRow() > 0) {
        // Thêm tên sheet
        backupSheet
          .getRange(currentRow, 1)
          .setValue(`=== ${sheetDef.name} ===`);
        currentRow += 1;

        // Copy data
        const data = sh.getDataRange().getValues();
        if (data.length > 0) {
          backupSheet
            .getRange(currentRow, 1, data.length, data[0].length)
            .setValues(data);
          currentRow += data.length + 1; // +1 for spacing
        }
      }
    });

    return {
      status: "OK",
      message: "Backup thành công",
      backupSheetName: backupSheetName,
      timestamp: timestamp,
    };
  } catch (error) {
    Logger.log("Error in backupData: " + error.toString());
    return {
      status: "ERROR",
      message: error.toString(),
    };
  }
}

/**
 * Hàm để export schema thành JSON format
 */
function exportSchemaAsJSON() {
  try {
    const schema = getAllSchema();
    const jsonSchema = JSON.stringify(schema, null, 2);

    Logger.log("Schema JSON:");
    Logger.log(jsonSchema);

    return {
      status: "OK",
      schema: schema,
      jsonString: jsonSchema,
    };
  } catch (error) {
    Logger.log("Error in exportSchemaAsJSON: " + error.toString());
    return {
      status: "ERROR",
      message: error.toString(),
    };
  }
}

/**
 * Hàm chính để chạy toàn bộ quy trình setup
 * Bao gồm: setup system + thêm data mẫu + test
 */
function fullSetup() {
  try {
    Logger.log("=== BẮT ĐẦU FULL SETUP ===");

    // 1. Tạo system
    const setupResult = createAndSetupWrapper();
    if (setupResult.status !== "OK") {
      throw new Error("Setup failed: " + setupResult.message);
    }

    // 2. Thêm dữ liệu mẫu
    const sampleDataResult = addSampleData();
    if (sampleDataResult.status !== "OK") {
      Logger.log("Warning: Sample data failed: " + sampleDataResult.message);
    }

    // 3. Test functions
    const testResult = testMainFunctions();

    // 4. Backup
    const backupResult = backupData();

    Logger.log("=== HOÀN THÀNH FULL SETUP ===");

    return {
      status: "OK",
      message: "Full setup hoàn thành thành công",
      results: {
        setup: setupResult,
        sampleData: sampleDataResult,
        test: testResult,
        backup: backupResult,
      },
    };
  } catch (error) {
    Logger.log("Error in fullSetup: " + error.toString());
    return {
      status: "ERROR",
      message: error.toString(),
    };
  }
}

/**
 * Hàm tiện ích để show info về project
 */
function showProjectInfo() {
  const info = {
    projectName: "Education Gamification System",
    version: "1.0.0",
    description: "Hệ thống gamification cho giáo dục với Google Sheets backend",
    modules: [
      "utils/sheet_utils.js - Schema và tiện ích sheets",
      "modules/users.js - Quản lý người dùng",
      "modules/games.js - Quản lý games",
      "modules/tasks.js - Quản lý tasks và topics",
      "modules/leaderboard.js - Quản lý bảng xếp hạng",
      "core/onEdit.js - Xử lý validation và auto-ID",
      "core/main.js - Entry point chính",
    ],
    sheets: getAllSchema().map((s) => s.name),
    usage: {
      setup: "Chạy fullSetup() để khởi tạo toàn bộ system",
      addData: "Sử dụng addUser(), addGame(), addTopic(), etc.",
      validation: "Chạy validateAllSheets() để kiểm tra data",
      leaderboard: "Chạy recomputeLeaderboard() để cập nhật ranking",
    },
  };

  Logger.log("=== PROJECT INFO ===");
  Logger.log(JSON.stringify(info, null, 2));

  return info;
}

/**
 * Khởi tạo toàn bộ hệ thống với prefix ID - PHIÊN BẢN HOÀN CHỈNH
 */
function fullSetupWithPrefixIds() {
  try {
    Logger.log("=== BẮT ĐẦU FULL SETUP VỚI PREFIX IDs ===");

    // 1. Kiểm tra prefix uniqueness trước
    const uniquenessCheck = validatePrefixUniqueness();
    if (uniquenessCheck.status !== "OK") {
      Logger.log("ERROR: " + uniquenessCheck.message);
      return uniquenessCheck;
    }
    Logger.log("✓ Prefix uniqueness validated");

    // 2. Tạo và setup sheets
    const setupResult = createAndSetup();
    Logger.log("✓ Sheets created and setup: " + JSON.stringify(setupResult));

    // 3. Generate missing IDs cho tất cả sheets
    const generateResults = {};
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
      if (getPrefixConfig(sheetName)) {
        const result = generateMissingIdsForSheet(sheetName);
        generateResults[sheetName] = result;
        Logger.log(
          `✓ Generated IDs for ${sheetName}: ${JSON.stringify(result)}`
        );
      }
    });

    // 4. Thêm dữ liệu mẫu
    const sampleDataResult = addSampleDataWithPrefixIds();
    Logger.log("✓ Sample data added: " + JSON.stringify(sampleDataResult));

    // 5. Test hệ thống
    const testResult = testPrefixIdSystem();
    Logger.log("✓ System tested: " + JSON.stringify(testResult));

    // 6. Setup onEdit trigger
    try {
      const triggerResult = setupOnEditTrigger();
      Logger.log("✓ OnEdit trigger setup: " + JSON.stringify(triggerResult));
    } catch (triggerError) {
      Logger.log("⚠ Trigger setup warning: " + triggerError.toString());
    }

    Logger.log("=== HOÀN THÀNH FULL SETUP VỚI PREFIX IDs ===");

    return {
      status: "OK",
      message: "Full setup with prefix IDs completed successfully",
      results: {
        uniquenessCheck: uniquenessCheck,
        setupResult: setupResult,
        generateResults: generateResults,
        sampleDataResult: sampleDataResult,
        testResult: testResult,
      },
    };
  } catch (error) {
    Logger.log("Error in fullSetupWithPrefixIds: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Convert toàn bộ IDs hiện tại sang prefix format
 * CẢNH BÁO: Backup trước khi chạy!
 */
function convertAllExistingIdsToPrefix() {
  try {
    Logger.log("=== BẮT ĐẦU CONVERT EXISTING IDs ===");

    // Backup trước khi convert
    Logger.log("Creating backup...");
    const backupResult = backupData();
    if (backupResult.status !== "OK") {
      throw new Error("Backup failed: " + backupResult.message);
    }
    Logger.log("✓ Backup completed");

    // Convert từng sheet
    const convertResults = {};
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
      if (getPrefixConfig(sheetName)) {
        Logger.log(`Converting ${sheetName}...`);
        const result = generateMissingIdsForSheet(sheetName);
        convertResults[sheetName] = result;
        Logger.log(`✓ ${sheetName}: ${JSON.stringify(result)}`);
      }
    });

    Logger.log("=== HOÀN THÀNH CONVERT EXISTING IDs ===");

    return {
      status: "OK",
      message: "Convert existing IDs to prefix format completed",
      backup: backupResult,
      convertResults: convertResults,
    };
  } catch (error) {
    Logger.log("Error in convertAllExistingIdsToPrefix: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Thêm dữ liệu mẫu với prefix IDs
 */
function addSampleDataWithPrefixIds() {
  try {
    Logger.log("=== THÊM SAMPLE DATA VỚI PREFIX IDs ===");

    const results = {};

    // 1. Thêm Topics
    Logger.log("Adding sample topics...");
    const topics = [
      {
        TopicName: "Toán học cơ bản",
        Description: "Học toán từ cơ bản đến nâng cao",
      },
      {
        TopicName: "Khoa học tự nhiên",
        Description: "Khám phá thế giới tự nhiên",
      },
      {
        TopicName: "Lịch sử Việt Nam",
        Description: "Tìm hiểu lịch sử dân tộc",
      },
    ];

    results.topics = topics.map((topic) => addTopic(topic));
    Logger.log("✓ Topics added");

    // 2. Thêm Users
    Logger.log("Adding sample users...");
    const users = [
      {
        FullName: "Nguyễn Văn A",
        Email: "nguyenvana@example.com",
        Role: "Student",
      },
      {
        FullName: "Trần Thị B",
        Email: "tranthib@example.com",
        Role: "Student",
      },
      { FullName: "Lê Văn C", Email: "levanc@example.com", Role: "Teacher" },
    ];

    results.users = users.map((user) => addUser(user));
    Logger.log("✓ Users added");

    // 3. Thêm Games (nếu topics thành công)
    Logger.log("Adding sample games...");
    if (results.topics.length > 0 && results.topics[0].status === "OK") {
      const topicId = results.topics[0].id || results.topics[0].inserted[0];

      const games = [
        {
          TopicID: topicId,
          GameType: "MCQ",
          Content: "2 + 2 = ?",
          Answer: "4",
          Difficulty: "Easy",
        },
        {
          TopicID: topicId,
          GameType: "TrueFalse",
          Content: "Trái đất quay quanh mặt trời",
          Answer: "True",
          Difficulty: "Easy",
        },
      ];

      results.games = games.map((game) => addGame(game));
      Logger.log("✓ Games added");
    }

    // 4. Thêm Tasks
    Logger.log("Adding sample tasks...");
    if (results.topics.length > 0 && results.topics[0].status === "OK") {
      const topicId = results.topics[0].id || results.topics[0].inserted[0];

      const tasks = [
        {
          TaskContent: "Giải phương trình bậc nhất",
          TopicID: topicId,
          Difficulty: "Medium",
        },
        {
          TaskContent: "Tính diện tích hình vuông",
          TopicID: topicId,
          Difficulty: "Easy",
        },
      ];

      results.tasks = tasks.map((task) => addTask(task));
      Logger.log("✓ Tasks added");
    }

    Logger.log("=== HOÀN THÀNH THÊM SAMPLE DATA ===");

    return {
      status: "OK",
      message: "Sample data with prefix IDs added successfully",
      results: results,
    };
  } catch (error) {
    Logger.log("Error in addSampleDataWithPrefixIds: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Thêm cột Tips vào bảng Games hiện có mà không làm mất dữ liệu
 * AN TOÀN - chỉ thêm cột mới
 */
function addTipsColumnToGames() {
  try {
    const ss = SpreadsheetApp.getActive();
    const sheet = ss.getSheetByName("Games");

    if (!sheet) {
      return { status: "ERROR", message: "Bảng Games không tồn tại" };
    }

    // Lấy headers hiện tại
    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

    // Kiểm tra xem cột Tips đã tồn tại chưa
    if (headers.includes("Tips")) {
      return { status: "INFO", message: "Cột Tips đã tồn tại" };
    }

    // Tìm vị trí để chèn cột Tips (sau cột Hint)
    const hintIndex = headers.indexOf("Hint");
    const difficultyIndex = headers.indexOf("Difficulty");

    let insertPosition;
    if (hintIndex !== -1) {
      insertPosition = hintIndex + 2; // Sau cột Hint (index + 1 + 1 cho column number)
    } else if (difficultyIndex !== -1) {
      insertPosition = difficultyIndex + 1; // Trước cột Difficulty
    } else {
      insertPosition = lastCol + 1; // Cuối bảng
    }

    // Chèn cột mới
    sheet.insertColumnAfter(insertPosition - 1);

    // Đặt tên header cho cột mới
    sheet.getRange(1, insertPosition).setValue("Tips");

    // Format header giống như các cột khác
    const headerRange = sheet.getRange(1, insertPosition);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#f0f0f0");

    Logger.log(`Đã thêm cột Tips vào vị trí ${insertPosition}`);
    return {
      status: "SUCCESS",
      message: `Đã thêm cột Tips thành công vào vị trí ${insertPosition}`,
      position: insertPosition,
    };
  } catch (error) {
    Logger.log("Error in addTipsColumnToGames: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Cập nhật dữ liệu mẫu Tips cho các game hiện có
 * KHÔNG BAO GIỜ ghi đè dữ liệu có sẵn
 */
function fillSampleTipsData() {
  try {
    const ss = SpreadsheetApp.getActive();
    const sheet = ss.getSheetByName("Games");

    if (!sheet) {
      return { status: "ERROR", message: "Bảng Games không tồn tại" };
    }

    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { status: "INFO", message: "Không có dữ liệu để cập nhật" };
    }

    // Lấy headers và tìm vị trí các cột
    const headers = sheet
      .getRange(1, 1, 1, sheet.getLastColumn())
      .getValues()[0];
    const tipsCol = headers.indexOf("Tips") + 1;
    const contentCol = headers.indexOf("Content") + 1;
    const gameTypeCol = headers.indexOf("GameType") + 1;

    if (tipsCol === 0) {
      return { status: "ERROR", message: "Cột Tips không tồn tại" };
    }

    // Lấy toàn bộ data
    const data = sheet
      .getRange(2, 1, lastRow - 1, sheet.getLastColumn())
      .getValues();

    let updatedCount = 0;

    // Tạo tips mẫu dựa trên GameType và Content
    for (let i = 0; i < data.length; i++) {
      const rowIndex = i + 2; // +2 vì bắt đầu từ row 2
      const currentTips = data[i][tipsCol - 1];

      // Chỉ cập nhật nếu Tips đang trống
      if (!currentTips || currentTips.toString().trim() === "") {
        const gameType = data[i][gameTypeCol - 1];
        const content = data[i][contentCol - 1];

        let sampleTip = "";

        // Tạo tips dựa trên GameType
        switch (gameType) {
          case "MCQ":
            sampleTip =
              "💡 Đọc kỹ đề bài, loại trừ các đáp án sai rõ ràng trước khi chọn đáp án đúng";
            break;
          case "Puzzle":
            sampleTip =
              "🧩 Phân tích từng bước một cách logic, vẽ sơ đồ nếu cần thiết";
            break;
          case "Matching":
            sampleTip =
              "🔗 Tìm mối liên hệ giữa các yếu tố, nhóm những đặc điểm tương tự";
            break;
          default:
            sampleTip = "📚 Đọc hiểu kỹ câu hỏi và áp dụng kiến thức đã học";
        }

        // Thêm tip cụ thể dựa trên content nếu có từ khóa
        if (content && content.toString().toLowerCase().includes("công thức")) {
          sampleTip += ". Ghi nhớ công thức bằng cách làm nhiều bài tập.";
        } else if (
          content &&
          content.toString().toLowerCase().includes("tính")
        ) {
          sampleTip += ". Kiểm tra lại phép tính để tránh sai sót.";
        }

        // Cập nhật vào sheet
        sheet.getRange(rowIndex, tipsCol).setValue(sampleTip);
        updatedCount++;
      }
    }

    return {
      status: "SUCCESS",
      message: `Đã cập nhật Tips cho ${updatedCount} games`,
      updatedCount: updatedCount,
    };
  } catch (error) {
    Logger.log("Error in fillSampleTipsData: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}
