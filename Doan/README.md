# Education Gamification System

Hệ thống gamification cho giáo dục sử dụng Google Sheets làm backend và Google Apps Script.

## 🚀 Cấu trúc dự án

```
├── core/
│   ├── config.js          # Cấu hình hệ thống
│   ├── logs.js            # Quản lý logs
│   ├── main.js            # Entry point chính
│   ├── onEdit.js          # Xử lý sự kiện onEdit
│   ├── scheduler.js       # Lập lịch tác vụ
│   └── test.js            # Kiểm tra hệ thống
├── modules/
│   ├── ai_integration.js  # Tích hợp AI
│   ├── auth.js            # Xác thực
│   ├── bot.js             # Chatbot
│   ├── games.js           # Quản lý games
│   ├── leaderboard.js     # Bảng xếp hạng
│   ├── rewards.js         # Hệ thống thưởng
│   ├── scenarios.js       # Quản lý scenarios
│   ├── tasks.js           # Quản lý tasks & topics
│   └── users.js           # Quản lý người dùng
└── utils/
    ├── format_utils.js    # Tiện ích format
    ├── notify_utils.js    # Thông báo
    └── sheet_utils.js     # Tiện ích Google Sheets
```

## 🆔 **HỆ THỐNG PREFIX ID TỰ ĐỘNG**

Hệ thống hiện đã được nâng cấp với **PREFIX ID tự động** cho tất cả bảng:

### **Danh sách Prefix ID:**

| Bảng                 | Prefix | Format     | Ví dụ            |
| -------------------- | ------ | ---------- | ---------------- |
| **Users**            | U      | U + 3 số   | U001, U002, U003 |
| **Topics**           | T      | T + 2 số   | T01, T02, T03    |
| **Tasks**            | TA     | TA + 2 số  | TA01, TA02, TA03 |
| **Games**            | G      | G + 3 số   | G001, G002, G003 |
| **UserGameProgress** | UGP    | UGP + 3 số | UGP001, UGP002   |
| **UserSteps**        | US     | US + 3 số  | US001, US002     |
| **UserPaths**        | UP     | UP + 3 số  | UP001, UP002     |
| **Scenarios**        | SC     | SC + 2 số  | SC01, SC02       |
| **BotQuestions**     | BQ     | BQ + 2 số  | BQ01, BQ02       |
| **UserBotLog**       | UBL    | UBL + 3 số | UBL001, UBL002   |
| **Leaderboard**      | LB     | LB + 3 số  | LB001, LB002     |
| **Badges**           | BD     | BD + 2 số  | BD01, BD02       |
| **Rewards**          | RW     | RW + 2 số  | RW01, RW02       |
| **RewardsLog**       | RL     | RL + 3 số  | RL001, RL002     |
| **Logs**             | LOG    | LOG + 4 số | LOG0001, LOG0002 |

### **Đặc điểm:**

- ✅ **Tự động tăng**: ID được tạo tự động khi thêm record mới
- ✅ **Không trùng lặp**: Mỗi bảng có prefix độc đáo
- ✅ **Dễ nhận biết**: Prefix thể hiện loại dữ liệu
- ✅ **Theo thứ tự**: Số tăng dần theo thời gian tạo

## 🔧 Kiểm tra sau khi setup

### 1. **Kiểm tra hệ thống Prefix ID**

```javascript
// Kiểm tra cấu hình prefix
showAllPrefixConfigs();

// Validate tính duy nhất
validatePrefixUniqueness();

// Test toàn bộ hệ thống prefix
testPrefixIdSystem();
```

### 2. **Kiểm tra kết nối cơ bản**

```javascript
// Test nhanh
quickTest();

// Test đầy đủ hệ thống
runFullSystemTest();
```

## 🛠️ Setup lần đầu

### **Phương án 1: Setup mới hoàn toàn với Prefix ID**

```javascript
// Khởi tạo toàn bộ hệ thống mới với prefix ID
fullSetupWithPrefixIds();
```

### **Phương án 2: Convert hệ thống hiện tại**

```javascript
// CẢNH BÁO: Backup trước khi chạy!
// Convert IDs hiện có sang prefix format
convertAllExistingIdsToPrefix();
```

### **Phương án 3: Setup truyền thống (không prefix)**

```javascript
// Setup theo cách cũ (số nguyên)
fullSetup();
```

## 🎯 Cách sử dụng với Prefix ID

### **Thêm dữ liệu (ID tự động)**

```javascript
// Thêm user - ID sẽ là U001, U002, U003...
addUser({
  FullName: "Nguyễn Văn A",
  Email: "nva@email.com",
  Role: "Student",
});

// Thêm topic - ID sẽ là T01, T02, T03...
addTopic({
  TopicName: "Toán học",
  Description: "Môn toán cơ bản",
});

// Thêm game - ID sẽ là G001, G002, G003...
addGame({
  TopicID: "T01", // Sử dụng prefix ID
  GameType: "MCQ",
  Content: "2 + 2 = ?",
  Answer: "4",
});
```

### **Truy vấn với Prefix ID**

```javascript
// Lấy thông tin bằng prefix ID
const user = getUserById("U001");
const topic = getTopicById("T01");
const game = getGameById("G001");

// FK relationships sử dụng prefix ID
const gamesOfTopic = getGamesByTopicId("T01");
const userProgress = getUserGameProgress("U001", "G001");
```

### **Thêm dữ liệu mẫu với Prefix**

```javascript
// Thêm dữ liệu demo với prefix ID
addSampleDataWithPrefixIds();
```

## 📊 Schema Database

Hệ thống bao gồm 15 bảng chính với prefix ID tự động:

- **Users** (U001+): Quản lý người dùng
- **Topics** (T01+): Chủ đề học tập
- **Games** (G001+): Trò chơi (MCQ, Puzzle, Matching)
- **Tasks** (TA01+): Bài tập và câu hỏi
- **UserGameProgress** (UGP001+): Tiến độ chơi game
- **UserSteps** (US001+): Các bước giải bài
- **Scenarios** (SC01+): Tình huống thực tế
- **UserPaths** (UP001+): Đường đi của user trong scenario
- **BotQuestions** (BQ01+): Câu hỏi chatbot
- **UserBotLog** (UBL001+): Lịch sử chat
- **Leaderboard** (LB001+): Bảng xếp hạng
- **Badges** (BD01+): Huy hiệu
- **Rewards** (RW01+): Phần thưởng
- **RewardsLog** (RL001+): Lịch sử nhận thưởng
- **Logs** (LOG0001+): Nhật ký hoạt động

## 🔍 Validation và Kiểm tra

### **Kiểm tra Prefix ID**

```javascript
// Generate ID cho sheet cụ thể
generateMissingIdsForSheet("Users");

// Validate tất cả sheets
validateAllSheets();

// Fix lỗi FK tự động
fixInvalidFKValues("UserGameProgress");
```

### **Kiểm tra cấu hình**

```javascript
// Xem tất cả cấu hình prefix
showAllPrefixConfigs();

// Kiểm tra prefix có trùng không
validatePrefixUniqueness();
```

## ⚡ Auto-Generate ID

### **Khi nào ID được tự động tạo:**

1. **Thêm record mới**: Qua `addUser()`, `addGame()`, etc.
2. **Nhập dữ liệu thủ công**: Khi để trống cột ID trong Google Sheets
3. **OnEdit trigger**: Tự động sinh ID khi edit sheet
4. **Bulk generation**: Chạy `generateMissingIdsForSheet()`

### **Cơ chế hoạt động:**

1. **Phát hiện cell ID trống**
2. **Tìm số lớn nhất** có cùng prefix
3. **Tăng lên 1** và format với padding
4. **Ghi vào cell** tự động

## 📝 Logs và Debug

- Tất cả hoạt động được log vào `Logger.log()`
- Kiểm tra logs trong Apps Script Editor > View > Logs
- Sử dụng `showProjectInfo()` để xem thông tin project
- Prefix ID được log chi tiết khi generate

## ⚠️ Lưu ý quan trọng

### **Về Prefix ID:**

1. **Không thay đổi prefix** sau khi đã sử dụng
2. **Backup trước** khi convert ID hiện có
3. **FK relationships** sử dụng prefix ID format
4. **Tính duy nhất** được đảm bảo trong từng prefix

### **Về hệ thống:**

1. **Trigger onEdit**: Phải setup để validation hoạt động
2. **Foreign Keys**: Phải tạo parent record trước child record
3. **Auto ID**: ID sẽ tự động tăng khi thêm record mới
4. **Backup**: Sử dụng `backupData()` trước khi thay đổi lớn

## 🚨 Troubleshooting

### **Nếu Prefix ID không hoạt động:**

1. Kiểm tra `validatePrefixUniqueness()`
2. Chạy `testPrefixIdSystem()` để debug
3. Xem logs để tìm lỗi cụ thể
4. Đảm bảo `SHEET_PREFIX_CONFIG` đã được load

### **Nếu hàm không hoạt động:**

1. Kiểm tra `quickTest()` trước
2. Xem logs trong Apps Script Editor
3. Đảm bảo Apps Script đã được deploy
4. Kiểm tra quyền truy cập Google Sheets

### **Nếu onEdit không hoạt động:**

1. Chạy `setupOnEditTrigger()`
2. Kiểm tra trigger trong Apps Script Editor > Triggers
3. Đảm bảo hàm `onEdit` tồn tại và syntax đúng

### **Nếu validation lỗi:**

1. Chạy `validateAllSheets()` để xem lỗi cụ thể
2. Sử dụng `fixInvalidFKValues()` để tự động fix
3. Kiểm tra schema definition trong `sheet_utils.js`

## 🎊 **HƯỚNG DẪN SỬ DỤNG NHANH**

```javascript
// 1. Setup hệ thống mới
fullSetupWithPrefixIds();

// 2. Thêm dữ liệu mẫu
addSampleDataWithPrefixIds();

// 3. Test hệ thống
testPrefixIdSystem();

// 4. Kiểm tra kết quả
showAllPrefixConfigs();
getAllTopics(); // Sẽ thấy T01, T02...
getAllUsers(); // Sẽ thấy U001, U002...
```

🎯 **Hệ thống giờ đây đã hoàn toàn tự động với Prefix ID đẹp mắt và dễ quản lý!**
});

// Thêm game
addGame({
TopicID: 1,
GameType: "MCQ",
Content: "2 + 2 = ?",
Answer: "4",
});

````

### Truy vấn dữ liệu

```javascript
// Lấy thông tin user
const user = getUserById(1);
const userByEmail = getUserByEmail("nva@email.com");

// Lấy games theo topic
const games = getGamesByTopicId(1);

// Lấy game ngẫu nhiên
const randomGame = getRandomGame({ difficulty: "Easy" });

// Lấy top users
const topUsers = getTopUsers(10);
````

### Cập nhật điểm và ranking

```javascript
// Cập nhật điểm cho user
updateUserPoints(1, 50);

// Cập nhật rank sau hoạt động
updateUserRankAfterActivity(1, 50, "MCQ");

// Tính lại leaderboard
recomputeLeaderboard();
```

## 🔍 Validation và Kiểm tra

### Kiểm tra dữ liệu

```javascript
// Validate tất cả sheets
validateAllSheets();

// Validate một sheet cụ thể
validateSheetData("Users");

// Fix lỗi FK tự động
fixInvalidFKValues("UserGameProgress");
```

## 📝 Logs và Debug

- Tất cả hoạt động được log vào `Logger.log()`
- Kiểm tra logs trong Apps Script Editor > View > Logs
- Sử dụng `showProjectInfo()` để xem thông tin project

## ⚠️ Lưu ý quan trọng

1. **Trigger onEdit**: Phải setup trigger để validation hoạt động
2. **Foreign Keys**: Phải tạo parent record trước child record
3. **Auto ID**: ID sẽ tự động tăng khi thêm record mới
4. **Backup**: Sử dụng `backupData()` trước khi thay đổi lớn

## 🚨 Troubleshooting

### Nếu hàm không hoạt động:

1. Kiểm tra `quickTest()` trước
2. Xem logs trong Apps Script Editor
3. Đảm bảo Apps Script đã được deploy
4. Kiểm tra quyền truy cập Google Sheets

### Nếu onEdit không hoạt động:

1. Chạy `setupOnEditTrigger()`
2. Kiểm tra trigger trong Apps Script Editor > Triggers
3. Đảm bảo hàm `onEdit` tồn tại và syntax đúng

### Nếu validation lỗi:

1. Chạy `validateAllSheets()` để xem lỗi cụ thể
2. Sử dụng `fixInvalidFKValues()` để tự động fix
3. Kiểm tra schema definition trong `sheet_utils.js`
