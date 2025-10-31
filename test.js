/**
 * 【已修正版本】
 * 這是一個專門用於「測試」的函式。
 * 它會掃描工作表，並根據三道關卡檢查哪些人「符合」寄信資格，
 * 但它「不會」真的寄出任何郵件，只會將結果顯示在執行紀錄中。
 * 修正點：現在日誌中的「使用者」會正確顯示 G 欄的內容。
 */
function testScanResults() {
  try {
    const sheetName = "工作表1";
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);

    if (!sheet) {
      Logger.log(`錯誤：找不到名為 "${sheetName}" 的工作表。`);
      return;
    }

    // 修正：將讀取範圍改回 G 欄到 J 欄，更精確有效率。
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      Logger.log("工作表中沒有資料可供處理。");
      return;
    }
    // 只讀取 G, H, I, J 四欄的資料
    const dataRange = sheet.getRange(2, 7, lastRow - 1, 4); 
    const data = dataRange.getValues();

    let successLogs = []; // 存放成功通過檢查的紀錄
    let failureLogs = []; // 存放未通過檢查的紀錄

    Logger.log("--- 開始掃描測試 (修正版) ---");

    // 遍歷每一行資料進行檢查
    data.forEach(function(row, index) {
      const currentRow = index + 2; // 目前實際的工作表列數

      // 在 G:J 的範圍內，G 是第 0 欄，J 是第 3 欄
      // 修正：現在「使用者」和「觸發標記」都來自 G 欄 (row[0])
      const userInG = row[0];       // G 欄的值，既是使用者也是觸發條件
      const studentEmail = row[3];  // J 欄的值

      // --- 三道關卡檢查 ---
      if (userInG && studentEmail && validateEmail(studentEmail)) {
        // 如果三關都通過
        const logMessage = `[第 ${currentRow} 列] ✓ 符合資格 | 使用者: ${userInG}, Email: ${studentEmail}`;
        successLogs.push(logMessage);
      } else {
        // 如果有任何一關失敗，找出原因
        let reason = "";
        if (!userInG) {
          reason = "G 欄為空";
        } else if (!studentEmail) {
          reason = "J 欄為空";
        } else {
          reason = "J 欄 Email 格式錯誤";
        }
        // 在日誌中顯示 G 欄的使用者，如果 G 欄為空，則顯示提示文字
        const logMessage = `[第 ${currentRow} 列] ✗ 不符合資格 | 使用者: ${userInG || '[G欄空白]'}, Email: ${studentEmail} (原因: ${reason})`;
        failureLogs.push(logMessage);
      }
    });

    // --- 在日誌中顯示最終結果 ---
    Logger.log(`掃描完成！總共 ${data.length} 筆資料。`);
    Logger.log("-----------------------------------------");

    if (successLogs.length > 0) {
      Logger.log(`找到 ${successLogs.length} 位符合寄信條件的使用者：`);
      Logger.log(successLogs.join('\n'));
    } else {
      Logger.log("沒有找到任何符合寄信條件的使用者。");
    }

    Logger.log("-----------------------------------------");

    if (failureLogs.length > 0) {
      Logger.log(`${failureLogs.length} 位不符合條件的使用者：`);
      Logger.log(failureLogs.join('\n'));
    }

  } catch (err) {
    Logger.log(`腳本執行時發生未預期錯誤：${err.toString()}`);
  }
}

/**
 * 【增強版】輔助功能：驗證 Email 格式是否正確
 * 新增了 .trim() 功能，可以在驗證前自動移除 email 地址前後多餘的空格，
 * 讓驗證結果更準確、更可靠。
 */
function validateEmail(email) {
  // 檢查 email 是否為空或非字串，若是則直接返回 false
  if (!email || typeof email !== 'string') {
    return false;
  }
  
  // *** 核心修正：使用 .trim() 清除前後的空白字元 ***
  const trimmedEmail = email.trim();

  const re = /^(([^<>()\[\]\\.,;:\s@"]+(\.[^<>()\[\]\\.,;:\s@"]+)*)|(".+"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/;
  
  // 使用清理過的 email 進行測試
  return re.test(trimmedEmail.toLowerCase());
}

/**
 * =================================================================
 * 【全新！詳細偵錯函式】
 * 執行此函式，可以一步步查看程式如何從「統計表」查找對應的主管。
 * =================================================================
 */
function debugManagerLookup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const orgSheet = ss.getSheetByName(ORG_SHEET_NAME);
  const taskSheet = ss.getSheetByName(TASK_SHEET_NAME);

  if (!orgSheet || !taskSheet) {
    Logger.log(`錯誤：找不到工作表。`);
    return;
  }
  Logger.log("--- 開始執行主管查找偵錯 ---");

  // 1. 像正式程式一樣，建立員工資料庫
  const employeeDB = buildEmployeeDatabase(orgSheet);
  Logger.log(`步驟 1: 員工資料庫已建立，共 ${employeeDB.size} 筆資料。`);
  Logger.log("------------------------------\n");

  // 2. 像正式程式一樣，讀取「統計表」的 G:J 欄
  const lastRow = taskSheet.getLastRow();
  if (lastRow < 2) {
    Logger.log("「統計表」中沒有資料，偵錯結束。");
    return;
  }
  const taskData = taskSheet.getRange(2, 7, lastRow - 1, 4).getValues();

  // 3. 逐一檢查「統計表」中的每一筆待辦人員
  Logger.log("步驟 2: 開始逐筆檢查「統計表」中的待辦人員...");
  taskData.forEach((row, index) => {
    const userName = row[0];
    const userEmail = row[3];

    Logger.log(`\n===== 正在處理第 ${index + 2} 列: "${userName}" =====`);

    if (!userName || !userEmail || !validateEmail(userEmail)) {
      Logger.log(` -> 跳過：G欄無效或J欄Email格式錯誤。`);
      return;
    }

    // 4. 模擬正式程式的第一步查找：用員工姓名查資料庫
    const userInfo = employeeDB.get(userName);
    if (!userInfo) {
      Logger.log(` -> 失敗：在「組織成員表」的A欄中，找不到名為 "${userName}" 的員工資料。`);
      return;
    }
    Logger.log(` -> 成功在資料庫中找到 "${userName}" 的資料。`);

    // 5. 模擬查找【駐站管理員】的完整過程
    const smName = userInfo.siteManager; // 從資料庫取得管理員姓名
    Logger.log(`   - 嘗試查找【駐站管理員】...`);
    Logger.log(`     - 從 "${userName}" 的資料中，讀取到管理員姓名為: "${smName}"`);
    
    if (!smName) {
      Logger.log(`     - 結果：失敗，因為管理員姓名為空。`);
    } else {
      // 6. 模擬正式程式的第二步查找：用管理員姓名查他自己的資料
      const smInfo = employeeDB.get(smName);
      if (!smInfo || !smInfo.email) {
        Logger.log(`     - 結果：失敗！雖然找到了管理員姓名 "${smName}"，但在資料庫中找不到這位管理員自己的個人資料或Email。`);
        Logger.log(`       (請檢查「組織成員表」的A欄是否有 "${smName}"，且其B欄Email是否填寫)`);
      } else {
        Logger.log(`     - 結果：成功！找到了管理員 "${smName}" 的Email為 ${smInfo.email}，可以寄送通知。`);
      }
    }
     // 7. 模擬查找【組長】的完整過程 (邏輯同上)
    const tlName = userInfo.teamLead;
    Logger.log(`   - 嘗試查找【組長】...`);
    Logger.log(`     - 從 "${userName}" 的資料中，讀取到組長姓名為: "${tlName}"`);
    if (!tlName) {
       Logger.log(`     - 結果：失敗，因為組長姓名為空。`);
    } else {
      const tlInfo = employeeDB.get(tlName);
      if (!tlInfo || !tlInfo.email) {
         Logger.log(`     - 結果：失敗！雖然找到了組長姓名 "${tlName}"，但在資料庫中找不到這位組長自己的個人資料或Email。`);
      } else {
         Logger.log(`     - 結果：成功！找到了組長 "${tlName}" 的Email為 ${tlInfo.email}，可以寄送通知。`);
      }
    }
  });
  Logger.log("\n--- 偵錯結束 ---");
}