/**
 * Leaderboard Management Module
 * Quản lý bảng xếp hạng và tính toán điểm số
 */

/**
 * Tính toán lại bảng xếp hạng từ dữ liệu Users
 * @returns {Object} Kết quả cập nhật leaderboard
 */
function recomputeLeaderboard() {
  try {
    const ss = SpreadsheetApp.getActive();
    const usersSh = ss.getSheetByName("Users");
    const leaderboardSh = ss.getSheetByName("Leaderboard");

    if (!usersSh || !leaderboardSh) {
      throw new Error("Users hoặc Leaderboard sheet không tồn tại");
    }

    const users = usersSh
      .getRange(
        2,
        1,
        Math.max(0, usersSh.getLastRow() - 1),
        usersSh.getLastColumn()
      )
      .getValues();
    const headers = usersSh
      .getRange(1, 1, 1, usersSh.getLastColumn())
      .getValues()[0];

    const idCol = headers.indexOf("UserID");
    const pointsCol = headers.indexOf("TotalPoints");

    if (idCol === -1 || pointsCol === -1) {
      throw new Error("Không tìm thấy cột UserID hoặc TotalPoints");
    }

    const data = users
      .map((r) => {
        return {
          UserID: r[idCol],
          TotalPoints: Number(r[pointsCol] || 0),
          FullName: r[headers.indexOf("FullName")] || "",
        };
      })
      .filter(
        (x) => x.UserID !== "" && x.UserID !== null && x.UserID !== undefined
      );

    // Sort desc by points
    data.sort((a, b) => b.TotalPoints - a.TotalPoints);

    // Clear and write to Leaderboard
    leaderboardSh.clearContents();

    // Write headers
    const lbSchema = getSchemaFor("Leaderboard");
    if (lbSchema) {
      leaderboardSh
        .getRange(1, 1, 1, lbSchema.headers.length)
        .setValues([headerTitlesFor(lbSchema)]);
    }

    // Calculate completed tasks for each user
    const completedTasksData = calculateCompletedTasks();
    const badgesData = calculateUserBadges();

    const rows = data.map((d, i) => [
      d.UserID,
      d.TotalPoints,
      completedTasksData[d.UserID] || 0,
      badgesData[d.UserID] || "",
      i + 1, // Rank
    ]);

    if (rows.length > 0) {
      leaderboardSh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    }

    return { status: "OK", rowsWritten: rows.length };
  } catch (error) {
    Logger.log("Error in recomputeLeaderboard: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Tính số task đã hoàn thành cho mỗi user
 * @returns {Object} Object với UserID là key, số task completed là value
 */
function calculateCompletedTasks() {
  try {
    const ss = SpreadsheetApp.getActive();
    const userStepsSh = ss.getSheetByName("UserSteps");

    if (!userStepsSh) return {};

    const data = userStepsSh.getDataRange().getValues();
    const headers = data[0];

    const userIdCol = headers.indexOf("UserID");
    const completedCol = headers.indexOf("Completed");

    if (userIdCol === -1 || completedCol === -1) return {};

    const completedTasks = {};

    for (let i = 1; i < data.length; i++) {
      const userId = data[i][userIdCol];
      const completed = data[i][completedCol];

      if (completed === "Yes") {
        completedTasks[userId] = (completedTasks[userId] || 0) + 1;
      }
    }

    return completedTasks;
  } catch (error) {
    Logger.log("Error in calculateCompletedTasks: " + error.toString());
    return {};
  }
}

/**
 * Tính badges cho mỗi user
 * @returns {Object} Object với UserID là key, badges string là value
 */
function calculateUserBadges() {
  try {
    const ss = SpreadsheetApp.getActive();
    const rewardsLogSh = ss.getSheetByName("RewardsLog");

    if (!rewardsLogSh) return {};

    const data = rewardsLogSh.getDataRange().getValues();
    const headers = data[0];

    const userIdCol = headers.indexOf("UserID");
    const typeCol = headers.indexOf("Type");

    if (userIdCol === -1 || typeCol === -1) return {};

    const userBadges = {};

    for (let i = 1; i < data.length; i++) {
      const userId = data[i][userIdCol];
      const type = data[i][typeCol];

      if (type === "Badge") {
        if (!userBadges[userId]) {
          userBadges[userId] = [];
        }
        userBadges[userId].push("🏆");
      }
    }

    // Convert to string format
    const result = {};
    Object.keys(userBadges).forEach((userId) => {
      result[userId] = userBadges[userId].join(" ");
    });

    return result;
  } catch (error) {
    Logger.log("Error in calculateUserBadges: " + error.toString());
    return {};
  }
}

/**
 * Lấy top N users từ leaderboard
 * @param {number} topN - Số lượng user cần lấy (default: 10)
 * @returns {Array<Object>} Danh sách top users
 */
function getTopUsers(topN = 10) {
  try {
    const ss = SpreadsheetApp.getActive();
    const leaderboardSh = ss.getSheetByName("Leaderboard");

    if (!leaderboardSh) return [];

    const data = leaderboardSh.getDataRange().getValues();
    const headers = data[0];

    const topUsers = [];
    const limit = Math.min(topN + 1, data.length); // +1 for header

    for (let i = 1; i < limit; i++) {
      const user = {};
      headers.forEach((header, idx) => {
        user[header] = data[i][idx];
      });
      topUsers.push(user);
    }

    return topUsers;
  } catch (error) {
    Logger.log("Error in getTopUsers: " + error.toString());
    return [];
  }
}

/**
 * Lấy rank của một user cụ thể
 * @param {number|string} userId - ID của user
 * @returns {Object} Thông tin rank của user
 */
function getUserRank(userId) {
  try {
    const ss = SpreadsheetApp.getActive();
    const leaderboardSh = ss.getSheetByName("Leaderboard");

    if (!leaderboardSh) return null;

    const data = leaderboardSh.getDataRange().getValues();
    const headers = data[0];
    const userIdCol = headers.indexOf("UserID");

    if (userIdCol === -1) return null;

    for (let i = 1; i < data.length; i++) {
      if (data[i][userIdCol] == userId) {
        const userRankInfo = {};
        headers.forEach((header, idx) => {
          userRankInfo[header] = data[i][idx];
        });
        return userRankInfo;
      }
    }

    return null;
  } catch (error) {
    Logger.log("Error in getUserRank: " + error.toString());
    return null;
  }
}

/**
 * Cập nhật điểm và rank cho user sau khi hoàn thành activity
 * @param {number|string} userId - ID của user
 * @param {number} points - Điểm cần cộng thêm
 * @param {string} activity - Loại activity
 * @returns {Object} Kết quả cập nhật
 */
function updateUserRankAfterActivity(userId, points, activity) {
  try {
    // Cập nhật điểm trong bảng Users
    const updateResult = updateUserPoints(userId, points);

    if (updateResult.status !== "OK") {
      return updateResult;
    }

    // Log activity
    const logResult = addRecord("Logs", {
      UserID: userId,
      Activity: activity,
      GameType: activity,
      Device: "Web",
      DateTime: new Date(),
      Points: points,
    });

    // Tính toán lại leaderboard
    const leaderboardResult = recomputeLeaderboard();

    // Kiểm tra xem có đạt được reward mới không
    const rewardResult = checkAndAwardRewards(userId);

    return {
      status: "OK",
      message: "Cập nhật rank thành công",
      pointsAdded: points,
      newTotalPoints: updateResult.newPoints,
      logResult: logResult,
      leaderboardResult: leaderboardResult,
      rewardResult: rewardResult,
    };
  } catch (error) {
    Logger.log("Error in updateUserRankAfterActivity: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Kiểm tra và trao rewards cho user
 * @param {number|string} userId - ID của user
 * @returns {Object} Kết quả check và award rewards
 */
function checkAndAwardRewards(userId) {
  try {
    const user = getUserById(userId);
    if (!user) return { status: "ERROR", message: "User không tồn tại" };

    const rewards = [];

    // Badge cho milestone điểm
    if (user.TotalPoints >= 100 && user.TotalPoints < 200) {
      rewards.push({
        RewardID: "BADGE_100_POINTS",
        Type: "Badge",
        message: "Đạt 100 điểm!",
      });
    } else if (user.TotalPoints >= 500) {
      rewards.push({
        RewardID: "BADGE_500_POINTS",
        Type: "Badge",
        message: "Đạt 500 điểm!",
      });
    }

    // Level up reward
    const completedTasks = calculateCompletedTasks()[userId] || 0;
    const expectedLevel = Math.floor(completedTasks / 5) + 1; // Level up every 5 completed tasks

    if (expectedLevel > user.Level) {
      updateUserLevel(userId, expectedLevel);
      rewards.push({
        RewardID: "LEVEL_UP",
        Type: "XP",
        message: `Level up! Bạn đã đạt Level ${expectedLevel}`,
      });
    }

    // Award rewards
    rewards.forEach((reward) => {
      addRecord("RewardsLog", {
        UserID: userId,
        RewardID: reward.RewardID,
        Type: reward.Type,
        DateReceived: new Date(),
      });
    });

    return {
      status: "OK",
      rewards: rewards,
      newLevel: expectedLevel > user.Level ? expectedLevel : user.Level,
    };
  } catch (error) {
    Logger.log("Error in checkAndAwardRewards: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Lấy thống kê tổng quan của leaderboard
 * @returns {Object} Thống kê tổng quan
 */
function getLeaderboardStats() {
  try {
    const ss = SpreadsheetApp.getActive();
    const leaderboardSh = ss.getSheetByName("Leaderboard");

    if (!leaderboardSh) return null;

    const data = leaderboardSh.getDataRange().getValues();
    const headers = data[0];

    const pointsCol = headers.indexOf("TotalPoints");
    const completedTasksCol = headers.indexOf("CompletedTasks");

    if (pointsCol === -1 || completedTasksCol === -1) return null;

    let totalUsers = data.length - 1;
    let totalPoints = 0;
    let totalCompletedTasks = 0;
    let maxPoints = 0;

    for (let i = 1; i < data.length; i++) {
      const points = Number(data[i][pointsCol]) || 0;
      const completedTasks = Number(data[i][completedTasksCol]) || 0;

      totalPoints += points;
      totalCompletedTasks += completedTasks;
      maxPoints = Math.max(maxPoints, points);
    }

    return {
      totalUsers: totalUsers,
      totalPoints: totalPoints,
      totalCompletedTasks: totalCompletedTasks,
      averagePoints: totalUsers > 0 ? Math.round(totalPoints / totalUsers) : 0,
      averageCompletedTasks:
        totalUsers > 0 ? Math.round(totalCompletedTasks / totalUsers) : 0,
      maxPoints: maxPoints,
    };
  } catch (error) {
    Logger.log("Error in getLeaderboardStats: " + error.toString());
    return null;
  }
}
