/**
 * Tasks and Topics Management Module
 * Quản lý tasks, topics, và các chức năng liên quan
 */

/**
 * Thêm topic mới
 * @param {Object} topicObj - Object chứa thông tin topic
 * @param {string} topicObj.TopicName - Tên topic
 * @param {string} topicObj.Description - Mô tả topic
 * @returns {Object} Kết quả thêm topic
 */
function addTopic(topicObj) {
  try {
    // Validate required fields
    if (!topicObj.TopicName) {
      throw new Error("TopicName là bắt buộc");
    }

    // Set default values
    const topicData = {
      TopicName: topicObj.TopicName,
      Description: topicObj.Description || "",
    };

    return addRecord("Topics", topicData);
  } catch (error) {
    Logger.log("Error in addTopic: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Lấy thông tin topic theo TopicID
 * @param {number|string} topicId - ID của topic
 * @returns {Object|null} Thông tin topic hoặc null nếu không tìm thấy
 */
function getTopicById(topicId) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Topics");
    if (!sh) return null;

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const topicIdCol = headers.indexOf("TopicID");

    if (topicIdCol === -1) return null;

    for (let i = 1; i < data.length; i++) {
      if (data[i][topicIdCol] == topicId) {
        const topic = {};
        headers.forEach((header, idx) => {
          topic[header] = data[i][idx];
        });
        return topic;
      }
    }

    return null;
  } catch (error) {
    Logger.log("Error in getTopicById: " + error.toString());
    return null;
  }
}

/**
 * Lấy danh sách tất cả topics
 * @returns {Array<Object>} Danh sách topics
 */
function getAllTopics() {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Topics");
    if (!sh) return [];

    const data = sh.getDataRange().getValues();
    const headers = data[0];

    const topics = [];
    for (let i = 1; i < data.length; i++) {
      const topic = {};
      headers.forEach((header, idx) => {
        topic[header] = data[i][idx];
      });
      topics.push(topic);
    }

    return topics;
  } catch (error) {
    Logger.log("Error in getAllTopics: " + error.toString());
    return [];
  }
}

/**
 * Thêm task mới
 * @param {Object} taskObj - Object chứa thông tin task
 * @param {string} taskObj.TaskContent - Nội dung task
 * @param {string} taskObj.SolutionSteps - Các bước giải
 * @param {number|string} taskObj.TopicID - ID của topic
 * @param {string} taskObj.Difficulty - Độ khó: "Easy", "Medium", "Hard"
 * @param {string} taskObj.ReferenceAnswer - Đáp án tham khảo
 * @returns {Object} Kết quả thêm task
 */
function addTask(taskObj) {
  try {
    // Validate required fields
    if (!taskObj.TaskContent || !taskObj.TopicID) {
      throw new Error("TaskContent và TopicID là bắt buộc");
    }

    // Set default values
    const taskData = {
      TaskContent: taskObj.TaskContent,
      SolutionSteps: taskObj.SolutionSteps || "",
      TopicID: taskObj.TopicID,
      Difficulty: taskObj.Difficulty || "Easy",
      ReferenceAnswer: taskObj.ReferenceAnswer || "",
    };

    return addRecord("Tasks", taskData);
  } catch (error) {
    Logger.log("Error in addTask: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Lấy thông tin task theo TaskID
 * @param {number|string} taskId - ID của task
 * @returns {Object|null} Thông tin task hoặc null nếu không tìm thấy
 */
function getTaskById(taskId) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Tasks");
    if (!sh) return null;

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const taskIdCol = headers.indexOf("TaskID");

    if (taskIdCol === -1) return null;

    for (let i = 1; i < data.length; i++) {
      if (data[i][taskIdCol] == taskId) {
        const task = {};
        headers.forEach((header, idx) => {
          task[header] = data[i][idx];
        });
        return task;
      }
    }

    return null;
  } catch (error) {
    Logger.log("Error in getTaskById: " + error.toString());
    return null;
  }
}

/**
 * Lấy danh sách tasks theo TopicID
 * @param {number|string} topicId - ID của topic
 * @param {string} difficulty - Lọc theo độ khó (optional): "Easy", "Medium", "Hard"
 * @returns {Array<Object>} Danh sách tasks
 */
function getTasksByTopicId(topicId, difficulty = null) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Tasks");
    if (!sh) return [];

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const topicIdCol = headers.indexOf("TopicID");
    const difficultyCol = difficulty ? headers.indexOf("Difficulty") : -1;

    if (topicIdCol === -1) return [];

    const tasks = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][topicIdCol] == topicId) {
        // Filter by difficulty if specified
        if (
          !difficulty ||
          (difficultyCol !== -1 && data[i][difficultyCol] === difficulty)
        ) {
          const task = {};
          headers.forEach((header, idx) => {
            task[header] = data[i][idx];
          });
          tasks.push(task);
        }
      }
    }

    return tasks;
  } catch (error) {
    Logger.log("Error in getTasksByTopicId: " + error.toString());
    return [];
  }
}

/**
 * Lưu user steps cho task
 * @param {Object} stepsObj - Object chứa thông tin user steps
 * @param {number|string} stepsObj.UserID - ID của user
 * @param {number|string} stepsObj.TaskID - ID của task
 * @param {string} stepsObj.UserSteps - Các bước của user
 * @param {string} stepsObj.Completed - "Yes" hoặc "No"
 * @param {number} stepsObj.Accuracy - Độ chính xác (0-100)
 * @param {string} stepsObj.TimeSpent - Thời gian spent (duration)
 * @returns {Object} Kết quả lưu user steps
 */
function saveUserSteps(stepsObj) {
  try {
    // Validate required fields
    if (!stepsObj.UserID || !stepsObj.TaskID) {
      throw new Error("UserID và TaskID là bắt buộc");
    }

    // Set default values
    const stepsData = {
      UserID: stepsObj.UserID,
      TaskID: stepsObj.TaskID,
      UserSteps: stepsObj.UserSteps || "",
      Completed: stepsObj.Completed || "No",
      Accuracy: stepsObj.Accuracy || 0,
      TimeSpent: stepsObj.TimeSpent || "00:00:00",
    };

    return addRecord("UserSteps", stepsData);
  } catch (error) {
    Logger.log("Error in saveUserSteps: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}

/**
 * Lấy user steps cho một task cụ thể
 * @param {number|string} userId - ID của user
 * @param {number|string} taskId - ID của task
 * @returns {Array<Object>} Danh sách user steps records
 */
function getUserSteps(userId, taskId) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("UserSteps");
    if (!sh) return [];

    const data = sh.getDataRange().getValues();
    const headers = data[0];
    const userIdCol = headers.indexOf("UserID");
    const taskIdCol = headers.indexOf("TaskID");

    if (userIdCol === -1 || taskIdCol === -1) return [];

    const stepsList = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][userIdCol] == userId && data[i][taskIdCol] == taskId) {
        const steps = {};
        headers.forEach((header, idx) => {
          steps[header] = data[i][idx];
        });
        stepsList.push(steps);
      }
    }

    return stepsList;
  } catch (error) {
    Logger.log("Error in getUserSteps: " + error.toString());
    return [];
  }
}

/**
 * Lấy task ngẫu nhiên theo criteria
 * @param {Object} criteria - Tiêu chí lọc
 * @param {number|string} criteria.topicId - ID của topic (optional)
 * @param {string} criteria.difficulty - Độ khó (optional)
 * @returns {Object|null} Task ngẫu nhiên hoặc null nếu không tìm thấy
 */
function getRandomTask(criteria = {}) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName("Tasks");
    if (!sh) return null;

    const data = sh.getDataRange().getValues();
    const headers = data[0];

    const topicIdCol = headers.indexOf("TopicID");
    const difficultyCol = headers.indexOf("Difficulty");

    const eligibleTasks = [];

    for (let i = 1; i < data.length; i++) {
      let matches = true;

      // Check TopicID criteria
      if (criteria.topicId && topicIdCol !== -1) {
        if (data[i][topicIdCol] != criteria.topicId) {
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
        const task = {};
        headers.forEach((header, idx) => {
          task[header] = data[i][idx];
        });
        eligibleTasks.push(task);
      }
    }

    if (eligibleTasks.length === 0) return null;

    // Return random task
    const randomIndex = Math.floor(Math.random() * eligibleTasks.length);
    return eligibleTasks[randomIndex];
  } catch (error) {
    Logger.log("Error in getRandomTask: " + error.toString());
    return null;
  }
}

/**
 * Đánh giá độ chính xác của user steps
 * @param {number|string} taskId - ID của task
 * @param {string} userSteps - Các bước của user
 * @returns {Object} Kết quả đánh giá
 */
function evaluateUserSteps(taskId, userSteps) {
  try {
    const task = getTaskById(taskId);
    if (!task) {
      return { status: "ERROR", message: "Task không tồn tại" };
    }

    const referenceSolution = task.SolutionSteps;
    const referenceAnswer = task.ReferenceAnswer;

    // Simple accuracy calculation (có thể cải thiện bằng AI)
    let accuracy = 0;
    if (userSteps && referenceSolution) {
      const userStepsLower = userSteps.toLowerCase();
      const refStepsLower = referenceSolution.toLowerCase();

      // Count matching keywords
      const refWords = refStepsLower.split(/\s+/);
      const userWords = userStepsLower.split(/\s+/);

      let matchCount = 0;
      refWords.forEach((word) => {
        if (word.length > 3 && userWords.includes(word)) {
          matchCount++;
        }
      });

      accuracy = Math.min(
        100,
        Math.round((matchCount / Math.max(refWords.length, 1)) * 100)
      );
    }

    return {
      status: "OK",
      accuracy: accuracy,
      userSteps: userSteps,
      referenceSolution: referenceSolution,
      referenceAnswer: referenceAnswer,
      completed: accuracy >= 70 ? "Yes" : "No",
    };
  } catch (error) {
    Logger.log("Error in evaluateUserSteps: " + error.toString());
    return { status: "ERROR", message: error.toString() };
  }
}
