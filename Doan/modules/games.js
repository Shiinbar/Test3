/**
 * Games Management Module
 * Quản lý games, thêm game mới, và các chức năng liên quan
 */

/**
 * Thêm game mới
 * @param {Object} gameObj - Object chứa thông tin game
 * @param {number|string} gameObj.TopicID - ID của topic
 * @param {string} gameObj.GameType - Loại game: "MCQ", "Puzzle", "Matching"
 * @param {string} gameObj.Content - Nội dung câu hỏi
 * @param {string} gameObj.OptionA - Lựa chọn A
 * @param {string} gameObj.OptionB - Lựa chọn B
 * @param {string} gameObj.OptionC - Lựa chọn C
 * @param {string} gameObj.OptionD - Lựa chọn D
 * @param {string} gameObj.Answer - Đáp án đúng
 * @param {string} gameObj.Hint - Gợi ý
 * @param {string} gameObj.Difficulty - Độ khó: "Easy", "Medium", "Hard"
 * @returns {Object} Kết quả thêm game
 */
function addGame(gameObj) {
  try {
    // Validate required fields
    if (!gameObj.TopicID || !gameObj.GameType || !gameObj.Content) {
      throw new Error("TopicID, GameType và Content là bắt buộc");
    }

    // Set default values
    const gameData = {
      TopicID: gameObj.TopicID,
      GameType: gameObj.GameType,
      Content: gameObj.Content,
      OptionA: gameObj.OptionA || "",
      OptionB: gameObj.OptionB || "",
      OptionC: gameObj.OptionC || "",
      OptionD: gameObj.OptionD || "",
      Answer: gameObj.Answer || "",
      Hint: gameObj.Hint || "",
      Difficulty: gameObj.Difficulty || "Easy",
    };

    return addRecord("Games", gameData);
  } catch (error) {
    Logger.log("Error in addGame: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Lấy thông tin game theo GameID
 * @param {number|string} gameId - ID của game
 * @returns {Object|null} Thông tin game hoặc null nếu không tìm thấy
 */
function getGameById(gameId) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Games");
    if (!sh) return null;

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const gameIdCol = headers.indexOf("GameID");

    if (gameIdCol === -1) return null;

    for (let i = 1; i < data.length; i++) {
      if (data[i][gameIdCol] == gameId) {
        const game = {};
        headers.forEach((header, idx) => {
          game[header] = data[i][idx];
        });
        return game;
      }
    }

    return null;
  } catch (error) {
    Logger.log("Error in getGameById: " + error.toString());
    return null;
  }
}

/**
 * Lấy danh sách games theo TopicID
 * @param {number|string} topicId - ID của topic
 * @param {string} difficulty - Lọc theo độ khó (optional): "Easy", "Medium", "Hard"
 * @returns {Array<Object>} Danh sách games
 */
function getGamesByTopicId(topicId, difficulty = null) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Games");
    if (!sh) return [];

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const topicIdCol = headers.indexOf("TopicID");
    const difficultyCol = difficulty ? headers.indexOf("Difficulty") : -1;

    if (topicIdCol === -1) return [];

    const games = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][topicIdCol] == topicId) {
        // Filter by difficulty if specified
        if (
          !difficulty ||
          (difficultyCol !== -1 && data[i][difficultyCol] === difficulty)
        ) {
          const game = {};
          headers.forEach((header, idx) => {
            game[header] = data[i][idx];
          });
          games.push(game);
        }
      }
    }

    return games;
  } catch (error) {
    Logger.log("Error in getGamesByTopicId: " + error.toString());
    return [];
  }
}

/**
 * Lấy danh sách games theo GameType
 * @param {string} gameType - Loại game: "MCQ", "Puzzle", "Matching"
 * @param {string} difficulty - Lọc theo độ khó (optional): "Easy", "Medium", "Hard"
 * @returns {Array<Object>} Danh sách games
 */
function getGamesByType(gameType, difficulty = null) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Games");
    if (!sh) return [];

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const gameTypeCol = headers.indexOf("GameType");
    const difficultyCol = difficulty ? headers.indexOf("Difficulty") : -1;

    if (gameTypeCol === -1) return [];

    const games = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][gameTypeCol] === gameType) {
        // Filter by difficulty if specified
        if (
          !difficulty ||
          (difficultyCol !== -1 && data[i][difficultyCol] === difficulty)
        ) {
          const game = {};
          headers.forEach((header, idx) => {
            game[header] = data[i][idx];
          });
          games.push(game);
        }
      }
    }

    return games;
  } catch (error) {
    Logger.log("Error in getGamesByType: " + error.toString());
    return [];
  }
}

/**
 * Lấy game ngẫu nhiên theo criteria
 * @param {Object} criteria - Tiêu chí lọc
 * @param {number|string} criteria.topicId - ID của topic (optional)
 * @param {string} criteria.gameType - Loại game (optional)
 * @param {string} criteria.difficulty - Độ khó (optional)
 * @returns {Object|null} Game ngẫu nhiên hoặc null nếu không tìm thấy
 */
function getRandomGame(criteria = {}) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Games");
    if (!sh) return null;

    const data = sh.getDataRange().getValues();
    const headers = data[0];

    const topicIdCol = headers.indexOf("TopicID");
    const gameTypeCol = headers.indexOf("GameType");
    const difficultyCol = headers.indexOf("Difficulty");

    const eligibleGames = [];

    for (let i = 1; i < data.length; i++) {
      let matches = true;

      // Check TopicID criteria
      if (criteria.topicId && topicIdCol !== -1) {
        if (data[i][topicIdCol] != criteria.topicId) {
          matches = false;
        }
      }

      // Check GameType criteria
      if (criteria.gameType && gameTypeCol !== -1) {
        if (data[i][gameTypeCol] !== criteria.gameType) {
          matches = false;
        }
      }

      // Check Difficulty criteria
      if (criteria.difficulty && difficultyCol !== -1) {
        if (data[i][difficultyCol] !== criteria.difficulty) {
          matches = false;
        }
      }

      if (matches) {
        const game = {};
        headers.forEach((header, idx) => {
          game[header] = data[i][idx];
        });
        eligibleGames.push(game);
      }
    }

    if (eligibleGames.length === 0) return null;

    // Return random game
    const randomIndex = Math.floor(Math.random() * eligibleGames.length);
    return eligibleGames[randomIndex];
  } catch (error) {
    Logger.log("Error in getRandomGame: " + error.toString());
    return null;
  }
}

/**
 * Lưu progress của user cho game
 * @param {Object} progressObj - Object chứa thông tin progress
 * @param {number|string} progressObj.UserID - ID của user
 * @param {number|string} progressObj.GameID - ID của game
 * @param {string} progressObj.Answer - Câu trả lời của user
 * @param {string} progressObj.Result - Kết quả: "Correct", "Wrong", "%"
 * @param {number} progressObj.Attempts - Số lần thử
 * @param {string} progressObj.TimeSpent - Thời gian spent (duration)
 * @returns {Object} Kết quả lưu progress
 */
function saveUserGameProgress(progressObj) {
  try {
    // Validate required fields
    if (!progressObj.UserID || !progressObj.GameID) {
      throw new Error("UserID và GameID là bắt buộc");
    }

    // Set default values and current timestamp
    const progressData = {
      UserID: progressObj.UserID,
      GameID: progressObj.GameID,
      Answer: progressObj.Answer || "",
      Result: progressObj.Result || "Wrong",
      Attempts: progressObj.Attempts || 1,
      TimeSpent: progressObj.TimeSpent || "00:00:00",
      DateTime: new Date(),
    };

    return addRecord("UserGameProgress", progressData);
  } catch (error) {
    Logger.log("Error in saveUserGameProgress: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Lấy progress của user cho một game cụ thể
 * @param {number|string} userId - ID của user
 * @param {number|string} gameId - ID của game
 * @returns {Array<Object>} Danh sách progress records
 */
function getUserGameProgress(userId, gameId) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("UserGameProgress");
    if (!sh) return [];

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const userIdCol = headers.indexOf("UserID");
    const gameIdCol = headers.indexOf("GameID");

    if (userIdCol === -1 || gameIdCol === -1) return [];

    const progressList = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][userIdCol] == userId && data[i][gameIdCol] == gameId) {
        const progress = {};
        headers.forEach((header, idx) => {
          progress[header] = data[i][idx];
        });
        progressList.push(progress);
      }
    }

    return progressList;
  } catch (error) {
    Logger.log("Error in getUserGameProgress: " + error.toString());
    return [];
  }
}

/**
 * Kiểm tra đáp án của game
 * @param {number|string} gameId - ID của game
 * @param {string} userAnswer - Đáp án của user
 * @returns {Object} Kết quả kiểm tra
 */
function checkGameAnswer(gameId, userAnswer) {
  try {
    const game = getGameById(gameId);
    if (!game) {
      return { status: "ERROR", message: "Game không tồn tại" };
    }

    const correctAnswer = game.Answer;
    const isCorrect =
      userAnswer.toLowerCase().trim() === correctAnswer.toLowerCase().trim();

    return {
      status: "OK",
      isCorrect: isCorrect,
      correctAnswer: correctAnswer,
      userAnswer: userAnswer,
      result: isCorrect ? "Correct" : "Wrong",
    };
  } catch (error) {
    Logger.log("Error in checkGameAnswer: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}
