/**
 * User Management Module
 * Quản lý người dùng, thêm user mới, và các chức năng liên quan
 */

/**
 * Thêm người dùng mới
 * @param {Object} userObj - Object chứa thông tin user
 * @param {string} userObj.FullName - Tên đầy đủ
 * @param {string} userObj.Email - Email
 * @param {string} userObj.Password - Mật khẩu
 * @param {string} userObj.Role - Vai trò: "Student" hoặc "Admin"
 * @param {number} userObj.Level - Level hiện tại
 * @param {number} userObj.TotalPoints - Tổng điểm
 * @param {string} userObj.Status - Trạng thái: "Active" hoặc "Inactive"
 * @returns {Object} Kết quả thêm user
 */
function addUser(userObj) {
  try {
    // Validate required fields
    if (!userObj.FullName || !userObj.Email) {
      throw new Error("FullName và Email là bắt buộc");
    }

    // Set default values
    const userData = {
      FullName: userObj.FullName,
      Email: userObj.Email,
      Password: userObj.Password || "",
      Role: userObj.Role || "Student",
      Level: userObj.Level || 1,
      TotalPoints: userObj.TotalPoints || 0,
      Status: userObj.Status || "Active",
    };

    return addRecord("Users", userData);
  } catch (error) {
    Logger.log("Error in addUser: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Lấy thông tin user theo UserID
 * @param {number|string} userId - ID của user
 * @returns {Object|null} Thông tin user hoặc null nếu không tìm thấy
 */
function getUserById(userId) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Users");
    if (!sh) return null;

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const userIdCol = headers.indexOf("UserID");

    if (userIdCol === -1) return null;

    for (let i = 1; i < data.length; i++) {
      if (data[i][userIdCol] == userId) {
        const user = {};
        headers.forEach((header, idx) => {
          user[header] = data[i][idx];
        });
        return user;
      }
    }

    return null;
  } catch (error) {
    Logger.log("Error in getUserById: " + error.toString());
    return null;
  }
}

/**
 * Lấy thông tin user theo Email
 * @param {string} email - Email của user
 * @returns {Object|null} Thông tin user hoặc null nếu không tìm thấy
 */
function getUserByEmail(email) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Users");
    if (!sh) return null;

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const emailCol = headers.indexOf("Email");

    if (emailCol === -1) return null;

    for (let i = 1; i < data.length; i++) {
      if (data[i][emailCol] === email) {
        const user = {};
        headers.forEach((header, idx) => {
          user[header] = data[i][idx];
        });
        return user;
      }
    }

    return null;
  } catch (error) {
    Logger.log("Error in getUserByEmail: " + error.toString());
    return null;
  }
}

/**
 * Cập nhật điểm của user
 * @param {number|string} userId - ID của user
 * @param {number} points - Số điểm cần cộng thêm
 * @returns {Object} Kết quả cập nhật
 */
function updateUserPoints(userId, points) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Users");
    if (!sh) throw new Error("Users sheet not found");

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const userIdCol = headers.indexOf("UserID");
    const pointsCol = headers.indexOf("TotalPoints");

    if (userIdCol === -1 || pointsCol === -1) {
      throw new Error("Required columns not found");
    }

    for (let i = 1; i < data.length; i++) {
      if (data[i][userIdCol] == userId) {
        const currentPoints = Number(data[i][pointsCol]) || 0;
        const newPoints = currentPoints + points;

        sh.getRange(i + 1, pointsCol + 1).setValue(newPoints);

        return {
          status: "OK",
          message: `Updated points for user ${userId}: ${currentPoints} -> ${newPoints}`,
          oldPoints: currentPoints,
          newPoints: newPoints,
        };
      }
    }

    throw new Error(`User with ID ${userId} not found`);
  } catch (error) {
    Logger.log("Error in updateUserPoints: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Cập nhật level của user
 * @param {number|string} userId - ID của user
 * @param {number} newLevel - Level mới
 * @returns {Object} Kết quả cập nhật
 */
function updateUserLevel(userId, newLevel) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Users");
    if (!sh) throw new Error("Users sheet not found");

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const userIdCol = headers.indexOf("UserID");
    const levelCol = headers.indexOf("Level");

    if (userIdCol === -1 || levelCol === -1) {
      throw new Error("Required columns not found");
    }

    for (let i = 1; i < data.length; i++) {
      if (data[i][userIdCol] == userId) {
        const oldLevel = data[i][levelCol];
        sh.getRange(i + 1, levelCol + 1).setValue(newLevel);

        return {
          status: "OK",
          message: `Updated level for user ${userId}: ${oldLevel} -> ${newLevel}`,
          oldLevel: oldLevel,
          newLevel: newLevel,
        };
      }
    }

    throw new Error(`User with ID ${userId} not found`);
  } catch (error) {
    Logger.log("Error in updateUserLevel: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Lấy danh sách tất cả users
 * @param {string} status - Lọc theo status (optional): "Active", "Inactive"
 * @returns {Array<Object>} Danh sách users
 */
function getAllUsers(status = null) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Users");
    if (!sh) return [];

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const statusCol = status ? headers.indexOf("Status") : -1;

    const users = [];
    for (let i = 1; i < data.length; i++) {
      const user = {};
      headers.forEach((header, idx) => {
        user[header] = data[i][idx];
      });

      // Filter by status if specified
      if (!status || (statusCol !== -1 && data[i][statusCol] === status)) {
        users.push(user);
      }
    }

    return users;
  } catch (error) {
    Logger.log("Error in getAllUsers: " + error.toString());
    return [];
  }
}

/**
 * Kiểm tra đăng nhập user
 * @param {string} email - Email
 * @param {string} password - Mật khẩu
 * @returns {Object} Kết quả đăng nhập
 */
function authenticateUser(email, password) {
  try {
    const user = getUserByEmail(email);

    if (!user) {
      return { status: "ERROR", message: "Email không tồn tại" };
    }

    if (user.Status !== "Active") {
      return { status: "ERROR", message: "Tài khoản đã bị vô hiệu hóa" };
    }

    if (user.Password !== password) {
      return { status: "ERROR", message: "Mật khẩu không đúng" };
    }

    return {
      status: "OK",
      message: "Đăng nhập thành công",
      user: {
        UserID: user.UserID,
        FullName: user.FullName,
        Email: user.Email,
        Role: user.Role,
        Level: user.Level,
        TotalPoints: user.TotalPoints,
      },
    };
  } catch (error) {
    Logger.log("Error in authenticateUser: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}
