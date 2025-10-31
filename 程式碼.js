// --- 全域設定 ---
// 請在此處確認您的工作表名稱與欄位索引是否正確

/** 工作表名稱 */
const ORG_SHEET_NAME = "組織成員表";
const TASK_SHEET_NAME = "統計表";

/** * 「組織成員表」的欄位索引 (A欄為0, B欄為1, 以此類推)
 * - 請根據您的實際欄位位置修改數字
 */
const ORG_NAME_COL = 0;         // 姓名 (A欄)
const ORG_EMAIL_COL = 1;        // 信箱 (B欄)
const ORG_STATION_COL = 2;      // 駐站 (C欄)
const ORG_SITE_MANAGER_COL = 3; // 駐站管理員 (D欄)
const ORG_TEAM_LEAD_COL = 5;    // 組長 (F欄)


/**
 * =================================================================
 * 【主執行函式】
 * 執行此函式將會一次性完成所有三種類型的提醒郵件發送。
 * =================================================================
 */
function sendAllReminderEmails() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const orgSheet = ss.getSheetByName(ORG_SHEET_NAME);
  const taskSheet = ss.getSheetByName(TASK_SHEET_NAME);

  if (!orgSheet || !taskSheet) {
    Logger.log(`錯誤：找不到工作表 "${ORG_SHEET_NAME}" 或 "${TASK_SHEET_NAME}"。`);
    return;
  }

  // --- 步驟 1: 從 Google Sheet 讀取所有設定與郵件範本 ---
  const templatesRange = taskSheet.getRange("M3:R3");
  const templates = templatesRange.getValues()[0];
  const userTemplate = { subject: templates[0], body: templates[1] };
  const smTemplate = { subject: templates[2], body: templates[3] };
  const tlTemplate = { subject: templates[4], body: templates[5] };

  if (!userTemplate.subject || !smTemplate.subject || !tlTemplate.subject) {
      Logger.log("錯誤：請檢查 K3, M3, O3 的主旨範本是否都已填寫。");
      return;
  }
  const senderName = taskSheet.getRange("S2").getValue();
  Logger.log(`寄件人名稱設定為：「${senderName || '預設帳戶名稱'}」`);

  // --- 步驟 2: 建立員工資料庫並掃描待辦事項 ---
  const employeeDB = buildEmployeeDatabase(orgSheet);
  const { usersToNotify, siteManagersToNotify, teamLeadsToNotify } = 
    processTaskSheet(taskSheet, employeeDB);
  Logger.log("資料庫建立與待辦事項掃描完成。");

  // --- 步驟 3: 根據範本分類寄送郵件 ---
  sendToUsers(usersToNotify, userTemplate, senderName);
  sendToSiteManagers(siteManagersToNotify, smTemplate, senderName);
  sendToTeamLeads(teamLeadsToNotify, tlTemplate, senderName);
  
  Logger.log("--- 所有郵件任務執行完畢 ---");
}


/**
 * =================================================================
 * 【安全測試函式】
 * 執行此函式只會在日誌中「預覽」將要寄出的信件內容，
 * 「不會」真的寄出任何郵件，強烈建議在正式執行前使用。
 * =================================================================
 */
function testAllNotifications() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const orgSheet = ss.getSheetByName(ORG_SHEET_NAME);
  const taskSheet = ss.getSheetByName(TASK_SHEET_NAME);

  if (!orgSheet || !taskSheet) {
    Logger.log(`錯誤：找不到工作表。`);
    return;
  }
  Logger.log("--- 開始安全測試（不會真的寄信） ---");

  const senderName = taskSheet.getRange("S2").getValue();
  Logger.log(`寄件人名稱設定為：「${senderName || '預設帳戶名稱'}」`);

  const templates = taskSheet.getRange("M3:R3").getValues()[0];
  const userTemplate = { subject: templates[0], body: templates[1] };
  const smTemplate = { subject: templates[2], body: templates[3] };
  const tlTemplate = { subject: templates[4], body: templates[5] };

  const employeeDB = buildEmployeeDatabase(orgSheet);
  const { usersToNotify, siteManagersToNotify, teamLeadsToNotify } = 
    processTaskSheet(taskSheet, employeeDB);
    
  Logger.log("\n▼▼▼ 預計通知【駐站人員】 ▼▼▼");
  usersToNotify.forEach(u => {
    Logger.log(`------------------------------`);
    Logger.log(`收件人: ${u.email}`);
    Logger.log(`主旨: ${userTemplate.subject}`);
    const bodyPreview = userTemplate.body.replace(/{{使用者姓名}}/g, u.name);
    Logger.log(`內容預覽:\n${bodyPreview}\n`);
  });

  Logger.log("\n▼▼▼ 預計通知【駐站管理員】 ▼▼▼");
  for (const email in siteManagersToNotify) {
    const m = siteManagersToNotify[email];
    const membersList = m.members.map(member => `- [${member.station}] ${member.name}`).join('<br>');
    Logger.log(`------------------------------`);
    Logger.log(`收件人: ${email}`);
    const subjectPreview = smTemplate.subject.replace(/{{駐站管理員姓名}}/g, m.name);
    Logger.log(`主旨: ${subjectPreview}`);
    let bodyPreview = smTemplate.body.replace(/{{駐站管理員姓名}}/g, m.name);
    bodyPreview = bodyPreview.replace(/{{成員名單}}/g, membersList);
    Logger.log(`內容預覽:\n${bodyPreview}\n`);
  }
  
  Logger.log("\n▼▼▼ 預計通知【組長】 ▼▼▼");
  for (const email in teamLeadsToNotify) {
    const l = teamLeadsToNotify[email];
    const membersList = l.members.map(member => `- [${member.station}] ${member.name} (駐管: ${member.siteManager || '無'})`).join('<br>');
    Logger.log(`------------------------------`);
    Logger.log(`收件人: ${email}`);
    const subjectPreview = tlTemplate.subject.replace(/{{組長姓名}}/g, l.name);
    Logger.log(`主旨: ${subjectPreview}`);
    let bodyPreview = tlTemplate.body.replace(/{{組長姓名}}/g, l.name);
    bodyPreview = bodyPreview.replace(/{{成員名單}}/g, membersList);
    Logger.log(`內容預覽:\n${bodyPreview}\n`);
  }
  Logger.log("\n--- 測試結束 ---");
}


// =================================================================
//                      輔助函式庫 (Helper Functions)
// =================================================================

/**
 * 建立一個高效的員工資料庫 (Map)，方便快速查詢。
 */
function buildEmployeeDatabase(orgSheet) {
  const db = new Map();
  const orgData = orgSheet.getDataRange().getValues();
  for (let i = 1; i < orgData.length; i++) {
    const row = orgData[i];
    const name = row[ORG_NAME_COL];
    if (name && name.trim() !== "") {
      db.set(name, {
        email: row[ORG_EMAIL_COL],
        station: row[ORG_STATION_COL],
        siteManager: row[ORG_SITE_MANAGER_COL],
        teamLead: row[ORG_TEAM_LEAD_COL]
      });
    }
  }
  return db;
}

/**
 * 處理「統計表」，找出所有待辦人員，並將他們分派到三個不同的通知列表中。
 */
function processTaskSheet(taskSheet, employeeDB) {
  const usersToNotify = [];
  const siteManagersToNotify = {};
  const teamLeadsToNotify = {};

  const lastRow = taskSheet.getLastRow();
  if (lastRow < 2) {
      Logger.log("「統計表」中沒有資料可處理。");
      return { usersToNotify, siteManagersToNotify, teamLeadsToNotify };
  }
  
  const taskData = taskSheet.getRange(2, 7, lastRow - 1, 4).getValues();

  taskData.forEach(row => {
    const userName = row[0];
    const userEmail = row[3];

    if (userName && userEmail && validateEmail(userEmail)) {
      usersToNotify.push({ name: userName, email: userEmail });
      const userInfo = employeeDB.get(userName);
      if (userInfo) {
        // 【修改】為組長通知準備更完整的資訊包
        const memberInfoForSiteManager = { name: userName, station: userInfo.station };
        const memberInfoForTeamLead = { name: userName, station: userInfo.station, siteManager: userInfo.siteManager };

        // 處理駐站管理員
        const smName = userInfo.siteManager;
        const smInfo = employeeDB.get(smName);
        if (smInfo && smInfo.email) {
          if (!siteManagersToNotify[smInfo.email]) {
            siteManagersToNotify[smInfo.email] = { name: smName, members: [] };
          }
          siteManagersToNotify[smInfo.email].members.push(memberInfoForSiteManager);
        }
      
        // 處理組長
        const tlName = userInfo.teamLead;
        const tlInfo = employeeDB.get(tlName);
        if (tlInfo && tlInfo.email) {
          if (!teamLeadsToNotify[tlInfo.email]) {
            teamLeadsToNotify[tlInfo.email] = { name: tlName, members: [] };
          }
          teamLeadsToNotify[tlInfo.email].members.push(memberInfoForTeamLead);
        }
      }
    }
  });
  return { usersToNotify, siteManagersToNotify, teamLeadsToNotify };
}

/**
 * 寄送個人化郵件給【駐站人員】。
 */
function sendToUsers(users, template, senderName) {
  Logger.log(`\n--- 開始寄送 ${users.length} 封【駐站人員】郵件 ---`);
  users.forEach(user => {
    const subject = template.subject;
    const body = template.body.replace(/{{使用者姓名}}/g, user.name);
    const mailOptions = { to: user.email, subject: subject, htmlBody: body };
    if (senderName) mailOptions.name = senderName;
    try {
      MailApp.sendEmail(mailOptions);
      Logger.log(`  ✓ 已寄送給 ${user.name} (${user.email})`);
    } catch (e) {
      Logger.log(`  ✗ 寄送給 ${user.name} 失敗: ${e.toString()}`);
    }
  });
}

/**
 * 寄送彙總郵件給【駐站管理員】。
 */
function sendToSiteManagers(managers, template, senderName) {
  Logger.log(`\n--- 開始寄送彙總郵件給【駐站管理員】 ---`);
  for (const email in managers) {
    const info = managers[email];
    const membersList = info.members.map(member => `- [${member.station}] ${member.name}`).join('<br>');
    const subject = template.subject.replace(/{{駐站管理員姓名}}/g, info.name);
    let body = template.body.replace(/{{駐站管理員姓名}}/g, info.name);
    body = body.replace(/{{成員名單}}/g, membersList);
    const mailOptions = { to: email, subject: subject, htmlBody: body };
    if (senderName) mailOptions.name = senderName;
    try {
      MailApp.sendEmail(mailOptions);
      Logger.log(`  ✓ 已寄送給 ${info.name} (${email})`);
    } catch (e) {
      Logger.log(`  ✗ 寄送給 ${info.name} 失敗: ${e.toString()}`);
    }
  }
}

/**
 * 寄送彙總郵件給【組長】。
 */
function sendToTeamLeads(managers, template, senderName) {
  Logger.log(`\n--- 開始寄送彙總郵件給【組長】 ---`);
  for (const email in managers) {
    const info = managers[email];
    // 【修改】產生包含駐站與管理員資訊的成員名單
    const membersList = info.members.map(member => `- [${member.station}] ${member.name} (駐管: ${member.siteManager || '無'})`).join('<br>');
    const subject = template.subject.replace(/{{組長姓名}}/g, info.name);
    let body = template.body.replace(/{{組長姓名}}/g, info.name);
    body = body.replace(/{{成員名單}}/g, membersList);
    const mailOptions = { to: email, subject: subject, htmlBody: body };
    if (senderName) mailOptions.name = senderName;
    try {
      MailApp.sendEmail(mailOptions);
      Logger.log(`  ✓ 已寄送給 ${info.name} (${email})`);
    } catch (e) {
      Logger.log(`  ✗ 寄送給 ${info.name} 失敗: ${e.toString()}`);
    }
  }
}

/**
 * 【增強版】驗證 Email 格式是否正確，並自動移除前後多餘的空格。
 */
function validateEmail(email) {
  if (!email || typeof email !== 'string') {
    return false;
  }
  const trimmedEmail = email.trim();
  const re = /^(([^<>()\[\]\\.,;:\s@"]+(\.[^<>()\[\]\\.,;:\s@"]+)*)|(".+"))@((\[[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}\.[0-9]{1,3}])|(([a-zA-Z\-0-9]+\.)+[a-zA-Z]{2,}))$/;
  return re.test(trimmedEmail.toLowerCase());
}