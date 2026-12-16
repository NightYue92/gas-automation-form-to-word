// =========================================================================
// 【新增】對外的表單提交進入點
// 這個函式是實際掛在「觸發器」上的函式。
// 它只負責一件事：把真正的處理邏輯包在 try/catch 裡，
// 確保「任何」例外（包括 LockService 排隊過多）都一定會被記錄下來，
// 不會再有「悄悄失敗、系統錯誤紀錄裡卻查不到」的情況。
// =========================================================================
function onFormSubmitTrigger(e) {
  try {
    onFormSubmitTrigger_(e);
  } catch (err) {
    handleFormSubmitError_(e, err);
  }
}

// =========================================================================
// 【新增】統一的失敗處理：記錄到「系統錯誤紀錄」分頁 + 寄警示信
// 因為錯誤有可能發生在「連姓名、公司都還沒讀出來」的最早期階段
// （例如這次遇到的 LockService 排隊過多），所以這裡要用自己的一層
// try/catch 盡量安全地把能拿到的欄位撈出來，拿不到就用預設值代替。
// =========================================================================
function handleFormSubmitError_(e, err) {
  var cleanCompanyName = "未知企業（讀取失敗）";
  var name = "";
  var formattedPhone = "未知";
  var consultTime = "未知";

  try {
    var sheet = e.range.getSheet();
    var sheetName = sheet.getName();
    cleanCompanyName = sheetName.replace(/^\d+\.\s*/, "");

    var values = e.namedValues || {};
    name = values["姓名"] ? values["姓名"][0] : "";
    formattedPhone = values["聯絡電話(手機)"]
      ? values["聯絡電話(手機)"][0]
      : "未知";
    consultTime = values["第一次諮商時間"]
      ? values["第一次諮商時間"][0]
      : "未知";
  } catch (innerErr) {
    // 連基本欄位都讀不到時，維持上面的預設值即可，不讓記錄本身再出錯
  }

  var errMsg = err && err.message ? err.message : String(err);

  logStatus(
    cleanCompanyName,
    name,
    "失敗",
    "系統發生未預期錯誤：" + errMsg,
    formattedPhone,
    consultTime,
    "尚未建立",
  );

  try {
    var alertEmail =
      PropertiesService.getScriptProperties().getProperty("ALERT_EMAIL");
    if (alertEmail) {
      MailApp.sendEmail(
        alertEmail,
        "【自動化系統嚴重錯誤】個案資料製作失敗，請盡快人工確認",
        "您好：\n\n系統在處理表單提交時發生未預期錯誤，此筆個案的 Word 表格「尚未」自動製作，請盡快人工確認並補做。\n\n" +
          "━━━━━━━━━━━━━━━━━━━━━━\n" +
          "• 企業名稱：" +
          cleanCompanyName +
          "\n" +
          "• 個案姓名：" +
          (name || "（未讀取到）") +
          "\n" +
          "• 手機號碼：" +
          formattedPhone +
          "\n" +
          "• 諮商時間：" +
          consultTime +
          "\n" +
          "• 錯誤訊息：" +
          errMsg +
          "\n" +
          "━━━━━━━━━━━━━━━━━━━━━━\n\n" +
          "本信件由系統自動發送。",
      );
    }
  } catch (mailErr) {
    // 連警示信都寄不出去的話，至少「系統錯誤紀錄」分頁裡還有這筆紀錄
    Logger.log("[handleFormSubmitError_] 寄送警示信失敗：" + mailErr.message);
  }
}

// =========================================================================
// 原本的主要處理邏輯（改名加上底線 _，代表這是內部函式，
// 不要直接把它掛在觸發器上；觸發器要掛的是上面新增的 onFormSubmitTrigger）
// =========================================================================
function onFormSubmitTrigger_(e) {
  var sheet = e.range.getSheet();
  var sheetName = sheet.getName(); // 抓取工作表名稱（含編號，例如 "1. 中信"）
  var range = e.range;
  var row = range.getRow();
  var values = e.namedValues;

  if (sheetName === "系統錯誤紀錄") return;

  var name = values["姓名"] ? values["姓名"][0] : "";

  // 核心欄位
  var gender = values["生理性別"] ? values["生理性別"][0] : "";
  var idNumber = values["身份證字號"] ? values["身份證字號"][0] : "";
  var birth = values["出生年月日"] ? values["出生年月日"][0] : "";
  var edu = values["教育狀況"] ? values["教育狀況"][0].trim() : "";
  var marriage = values["婚姻狀況"] ? values["婚姻狀況"][0].trim() : "";
  var phone = values["聯絡電話(手機)"] ? values["聯絡電話(手機)"][0] : "";
  var address = values["聯絡地址"] ? values["聯絡地址"][0] : "";
  var emName = values["緊急聯絡人姓名"] ? values["緊急聯絡人姓名"][0] : "";
  var emPhone = values["緊急聯絡人電話"] ? values["緊急聯絡人電話"][0] : "";
  var emRelation = values["緊急聯絡人關係"] ? values["緊急聯絡人關係"][0] : "";
  var qSelect = values["問題陳述(可複選)"] ? values["問題陳述(可複選)"][0] : "";
  var sourceSelect = values["資訊來源(可複選)"]
    ? values["資訊來源(可複選)"][0]
    : "";
  var consultTime = values["第一次諮商時間"] ? values["第一次諮商時間"][0] : "";

  // 彈性欄位
  var empId = values["員工編號"] ? values["員工編號"][0] : "無";
  var subCompany = values["隸屬子公司"] ? values["隸屬子公司"][0] : "無";
  var city = values["工作縣市"] ? values["工作縣市"][0] : "無";
  var factoryArea = values["所屬廠區"] ? values["所屬廠區"][0] : "無";
  var identityStatus = values["身分別"] ? values["身分別"][0] : "無";
  var moaSubCompany = values["隸屬機構"] ? values["隸屬機構"][0] : "無";

  // 自動剔除工作表名稱前方的數字與點，用於存檔名
  var cleanCompanyName = sheetName.replace(/^\d+\.\s*/, "");

  // ==========================================
  // 1. 【智慧日期格式化】處理 出生年月日 與 諮商時間
  // ==========================================

  // (A) 處理出生年月日：轉成乾淨的 yyyy/m/d
  var formattedBirth = "";
  if (birth) {
    var bDate = new Date(birth);
    if (!isNaN(bDate.getTime()) && birth.toString().indexOf("GMT") !== -1) {
      formattedBirth =
        bDate.getFullYear() +
        "/" +
        (bDate.getMonth() + 1) +
        "/" +
        bDate.getDate();
    } else {
      formattedBirth = birth; // 原本就是字串的話就維持原樣
    }
  }

  // (B) 處理諮商時間：轉成 m/d(星期) hh:mm (24小時制)
  var formattedConsultTime = "未提供時間";
  if (consultTime) {
    var cDate = null;

    var twTimeMatch = consultTime
      .toString()
      .match(/(\d{4})\/(\d{1,2})\/(\d{1,2})\s*(上午|下午)\s*(\d{1,2}):(\d{2})/);
    if (twTimeMatch) {
      var year = parseInt(twTimeMatch[1], 10);
      var month = parseInt(twTimeMatch[2], 10) - 1;
      var day = parseInt(twTimeMatch[3], 10);
      var ampm = twTimeMatch[4];
      var hour = parseInt(twTimeMatch[5], 10);
      var minute = parseInt(twTimeMatch[6], 10);
      if (ampm === "下午" && hour !== 12) hour += 12;
      if (ampm === "上午" && hour === 12) hour = 0;
      cDate = new Date(year, month, day, hour, minute, 0);
    } else {
      cDate = consultTime instanceof Date ? consultTime : new Date(consultTime);
    }

    if (cDate && !isNaN(cDate.getTime())) {
      var month = cDate.getMonth() + 1;
      var date = cDate.getDate();
      var hours = ("0" + cDate.getHours()).slice(-2);
      var minutes = ("0" + cDate.getMinutes()).slice(-2);
      var weekdays = ["日", "一", "二", "三", "四", "五", "六"];
      var dayOfWeek = weekdays[cDate.getDay()];
      formattedConsultTime =
        month + "/" + date + "(" + dayOfWeek + ")" + hours + ":" + minutes;
    } else {
      formattedConsultTime = consultTime;
    }
  }

  // (C) 手機號碼格式化為 09XX-XXX-XXX
  var formattedPhone = "格式錯誤";
  if (phone) {
    var cleanPhone = String(phone).replace(/['\D]/g, "");
    if (cleanPhone.length === 10 && cleanPhone.indexOf("09") === 0) {
      formattedPhone =
        cleanPhone.slice(0, 4) +
        "-" +
        cleanPhone.slice(4, 7) +
        "-" +
        cleanPhone.slice(7);
    } else {
      formattedPhone = phone;
    }
  }
  // 【新增】每日自動流程沿用舊表單資料時，改用 EAP 總表「下次約的日期」
  // 作為諮商時間（連帶影響存放的日期子資料夾）
  if (e.overrideConsultTime) {
    consultTime = e.overrideConsultTime;
    formattedConsultTime = e.overrideConsultTime;
  }

  // ==========================================
  // 3. 利用「時間戳記」自動計算【跨年自動歸零】的流水號
  // 【修改】加入 LockService 自動重試機制：
  // 遇到「排隊過多（too many LockService operations）」這種瞬間性錯誤時，
  // 先短暫等待再重試，最多重試 3 次，仍失敗才真正拋出例外
  // （交由最外層的 onFormSubmitTrigger 統一記錄與寄信）。
  // ==========================================
  var formattedSeq;
  var lock = LockService.getScriptLock();
  var lockAcquired = false;
  var maxLockRetries = 3;

  for (var lockAttempt = 1; lockAttempt <= maxLockRetries; lockAttempt++) {
    try {
      lock.waitLock(15000); // 等待最多 15 秒，超時會拋出例外
      lockAcquired = true;
      break;
    } catch (lockErr) {
      var isQueueOverflow =
        lockErr.message &&
        lockErr.message.indexOf("too many LockService operations") !== -1;

      if (isQueueOverflow && lockAttempt < maxLockRetries) {
        // 瞬間排隊過多：短暫等待後重試（3秒、6秒漸進式）
        Logger.log(
          "[LockService] 排隊過多，第 " +
            lockAttempt +
            " 次重試前先等待 " +
            3 * lockAttempt +
            " 秒",
        );
        Utilities.sleep(3000 * lockAttempt);
      } else {
        // 非排隊過多的其他錯誤，或已重試到上限，直接往外拋出
        throw lockErr;
      }
    }
  }

  try {
    var timestampStr = values["時間戳記"] ? values["時間戳記"][0] : "";
    var currentYear = new Date().getFullYear();

    if (timestampStr) {
      var dateParts = timestampStr.split(" ")[0].split("/");
      if (dateParts.length === 3) {
        currentYear = parseInt(dateParts[0], 10);
      }
    }
    var twYear = currentYear - 1911;

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var timestampColIndex = headers.indexOf("時間戳記") + 1;

    var yearlyCount = 1;
    if (timestampColIndex > 0 && row > 2) {
      var allTimestamps = sheet
        .getRange(2, timestampColIndex, row - 2, 1)
        .getValues();
      for (var i = allTimestamps.length - 1; i >= 0; i--) {
        if (allTimestamps[i][0]) {
          var checkStr = allTimestamps[i][0].toString();
          var checkYear = currentYear;
          var parts = checkStr.split(" ")[0].split("/");
          if (parts.length === 3) {
            checkYear = parseInt(parts[0], 10);
          }
          if (checkYear === currentYear) {
            yearlyCount++;
          }
        }
      }
    }

    var formattedNum = ("000" + yearlyCount).slice(-3);
    formattedSeq = twYear.toString() + formattedNum;
  } finally {
    if (lockAcquired) {
      lock.releaseLock();
    }
  }

  // ==========================================
  // 5. 設定您的雲端資料夾 ID
  // ==========================================
  var scriptProperties = PropertiesService.getScriptProperties();
  var templateFolderId = scriptProperties.getProperty("TEMPLATE_FOLDER_ID");
  var targetFolderId = scriptProperties.getProperty("TARGET_FOLDER_ID");

  var templateFolder, targetFolder;
  try {
    templateFolder = DriveApp.getFolderById(templateFolderId);
    targetFolder = DriveApp.getFolderById(targetFolderId);
  } catch (err) {
    logStatus(
      cleanCompanyName,
      name,
      "失敗",
      "資料夾 ID 設定錯誤或權限不足",
      formattedPhone,
      formattedConsultTime,
      "尚未建立",
    );
    return { ok: false, msg: "資料夾 ID 設定錯誤或權限不足" };
  }

  // ==========================================
  // 6. 尋找範本與錯誤紀錄功能
  // ==========================================
  var files = templateFolder.getFilesByName(sheetName);
  if (!files.hasNext()) {
    logStatus(
      cleanCompanyName,
      name,
      "失敗",
      "在範本資料夾中找不到名為【" + sheetName + "】的範本文件",
      formattedPhone,
      formattedConsultTime,
      "尚未建立",
    );
    return {
      ok: false,
      msg: "在範本資料夾中找不到名為【" + sheetName + "】的範本文件",
    };
  }
  var templateFile = files.next();

  // ==========================================
  // 7. 從 EAP聯絡 總表讀取NCL與諮商所資訊
  // ==========================================
  var nclText = ""; // 預設無 NCL 字眼
  var firmText = ""; // 預設無諮商所後綴

  try {
    var eapSS = SpreadsheetApp.openById(
      PropertiesService.getScriptProperties().getProperty("EAP_SHEET_ID"),
    );
    var cleanTargetPhone = String(phone).replace(/['\D]/g, "");
    var eapMatched = false;

    // 先查當年度，找不到再查下一年度
    for (var yOff = 0; yOff <= 1 && !eapMatched; yOff++) {
      var eapInfo = _loadEapYearInfo(eapSS, twYear + yOff);
      if (!eapInfo || eapInfo.data.length === 0) continue;

      var colPhone = _findPhoneCol(eapInfo.headers);
      var colNcl = eapInfo.headers.indexOf("個案");
      var colFirm = eapInfo.headers.indexOf("地點");

      if (colPhone === -1 || colNcl === -1 || colFirm === -1) {
        throw new Error(
          "EAP總表【" +
            eapInfo.sheetName +
            "】找不到必要欄位（手機／個案／地點），請確認標題列",
        );
      }

      for (var ei = eapInfo.data.length - 1; ei >= 0; ei--) {
        var eapPhoneStr = eapInfo.data[ei][colPhone]
          .toString()
          .replace(/['\D]/g, "");
        if (eapPhoneStr === cleanTargetPhone) {
          if (eapInfo.data[ei][colNcl].toString().indexOf("NCL") !== -1) {
            nclText = "NCL";
          }
          if (eapInfo.data[ei][colFirm]) {
            firmText = eapInfo.data[ei][colFirm].toString().trim();
          }
          eapMatched = true;
          break;
        }
      }
    }
  } catch (err) {
    // 防錯機制：維持不加字，不讓主流程崩潰
  }

  // 依諮商日期建立子資料夾
  var finalTargetFolder = targetFolder; // 預設：直接放在目標資料夾
  var folderCreationWarning = false;

  // 嘗試從 formattedConsultTime 解析日期，格式為 "m/d(星期)HH:mm"
  var consultDateLabel = "";
  if (
    formattedConsultTime &&
    formattedConsultTime !== "未提供時間" &&
    consultTime
  ) {
    try {
      // 直接從已解析成功的 formattedConsultTime（格式為 "m/d(星期)HH:mm"）擷取日期
      var folderDateMatch = formattedConsultTime.match(/^(\d{1,2})\/(\d{1,2})/);
      if (folderDateMatch) {
        consultDateLabel = folderDateMatch[1] + "/" + folderDateMatch[2];
      }
    } catch (err) {
      consultDateLabel = "";
    }
  }

  if (consultDateLabel) {
    // 在目標資料夾中尋找是否已存在同名子資料夾
    var subFolders = targetFolder.getFoldersByName(consultDateLabel);
    if (subFolders.hasNext()) {
      finalTargetFolder = subFolders.next(); // 已存在，直接使用
    } else {
      finalTargetFolder = targetFolder.createFolder(consultDateLabel); // 不存在，新建立
    }
  } else {
    // 讀取不到諮商日期，維持放在原目標資料夾，並寄信通知
    folderCreationWarning = true;
    logStatus(
      cleanCompanyName,
      name,
      "失敗",
      "諮商時間欄位無法讀取或格式錯誤，檔案已存放於根資料夾",
      formattedPhone,
      consultTime || "（空白）",
      "根資料夾（未分類）",
    );
    var alertEmail =
      PropertiesService.getScriptProperties().getProperty("ALERT_EMAIL");
    if (alertEmail) {
      MailApp.sendEmail(
        alertEmail,
        "【自動化系統通知】個案諮商表格無法歸入日期資料夾",
        "您好：\n\n系統在製作以下個案的諮商表格時，無法讀取諮商日期，檔案已直接存放於目標根資料夾，請人工確認歸檔位置。\n\n" +
          "━━━━━━━━━━━━━━━━━━━━━━\n" +
          "• 企業名稱：" +
          cleanCompanyName +
          "\n" +
          "• 個案姓名：" +
          name +
          "\n" +
          "• 手機號碼：" +
          formattedPhone +
          "\n" +
          "• 諮商時間欄位原始值：" +
          (consultTime || "（空白）") +
          "\n" +
          "━━━━━━━━━━━━━━━━━━━━━━\n\n" +
          "本信件由系統自動發送。",
      );
    }
  }

  var folderLabelForLog = consultDateLabel
    ? consultDateLabel
    : "（根資料夾-未分類，缺諮商日期）";

  // 若有 NCL 會變 (NCL王大明)，若有諮商所會直接黏在檔名最後面
  var newFileName =
    formattedSeq +
    cleanCompanyName +
    "諮商表格(" +
    nclText +
    name +
    ")" +
    firmText;
  var newFile = templateFile.makeCopy(newFileName, finalTargetFolder);
  var doc = DocumentApp.openById(newFile.getId());
  var body = doc.getBody();

  // ==========================================
  // 8. 進行「一般與彈性欄位」文字代換
  // ==========================================
  body.replaceText("{{姓名}}", name);
  body.replaceText("{{身份證字號}}", idNumber);
  body.replaceText("{{出生年月日}}", formattedBirth);
  body.replaceText("{{聯絡電話\\(手機\\)}}", formattedPhone);
  body.replaceText("{{聯絡地址}}", address);
  body.replaceText("{{諮商時間}}", formattedConsultTime);
  body.replaceText("{{員工編號}}", empId);
  body.replaceText("{{子公司}}", subCompany);
  body.replaceText("{{隸屬機構}}", moaSubCompany);
  body.replaceText("{{工作縣市}}", city);
  body.replaceText("{{所屬廠區}}", factoryArea);
  body.replaceText("{{身分別}}", identityStatus);
  body.replaceText("{{緊急聯絡人姓名}}", emName);
  body.replaceText("{{緊急聯絡人電話}}", emPhone);
  body.replaceText("{{緊急聯絡人關係}}", emRelation);

  // ==========================================
  // 9. 【核取方塊代換邏輯】
  // ==========================================

  // (1) 生理性別
  body.replaceText("{{性別_男}}", gender === "男" ? "■" : "□");
  body.replaceText("{{性別_女}}", gender === "女" ? "■" : "□");

  // (2) 教育狀況 (單選、含自填其他)
  var eduList = [
    "國（初）中以下",
    "高中（職）",
    "五專（二專/三專/五專）",
    "大學/二技/四技",
    "碩士",
    "博士",
  ];
  body.replaceText("{{教育_國中}}", edu === "國（初）中以下" ? "■" : "□");
  body.replaceText("{{教育_高中}}", edu === "高中（職）" ? "■" : "□");
  body.replaceText(
    "{{教育_五專}}",
    edu === "五專（二專/三專/五專）" ? "■" : "□",
  );
  body.replaceText("{{教育_大學}}", edu === "大學/二技/四技" ? "■" : "□");
  body.replaceText("{{教育_碩士}}", edu === "碩士" ? "■" : "□");
  body.replaceText("{{教育_博士}}", edu === "博士" ? "■" : "□");
  if (edu && eduList.indexOf(edu) === -1) {
    body.replaceText("{{教育_其他}}", "■ 其他：" + edu);
  } else {
    body.replaceText("{{教育_其他}}", "□ 其他：");
  }

  // (3) 婚姻狀況 (單選、含自填其他)
  var marriageList = ["未婚", "已婚", "離婚", "同居", "分居"];
  body.replaceText("{{婚姻_未婚}}", marriage === "未婚" ? "■" : "□");
  body.replaceText("{{婚姻_已婚}}", marriage === "已婚" ? "■" : "□");
  body.replaceText("{{婚姻_離婚}}", marriage === "離婚" ? "■" : "□");
  body.replaceText("{{婚姻_同居}}", marriage === "同居" ? "■" : "□");
  body.replaceText("{{婚姻_分居}}", marriage === "分居" ? "■" : "□");
  if (marriage && marriageList.indexOf(marriage) === -1) {
    body.replaceText("{{婚姻_其他}}", "■ 其他：" + marriage);
  } else {
    body.replaceText("{{婚姻_其他}}", "□ 其他：");
  }

  // (4) 問題陳述 (複選、含自填其他)
  var qList = [
    "壓力與情緒",
    "情感與關係",
    "伴侶與家族",
    "嬰幼兒問題",
    "親子議題",
    "青少年議題",
    "自我成長",
    "職涯或轉職",
    "身心疾病",
    "失落與創傷",
    "性或性別議題",
    "失眠困擾",
  ];
  var qOther = [];
  body.replaceText(
    "{{問_壓力}}",
    qSelect.indexOf("壓力與情緒") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_情感}}",
    qSelect.indexOf("情感與關係") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_伴侶}}",
    qSelect.indexOf("伴侶與家族") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_嬰幼}}",
    qSelect.indexOf("嬰幼兒問題") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_親子}}",
    qSelect.indexOf("親子議題") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_青少}}",
    qSelect.indexOf("青少年議題") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_自我}}",
    qSelect.indexOf("自我成長") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_職涯}}",
    qSelect.indexOf("職涯或轉職") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_身心}}",
    qSelect.indexOf("身心疾病") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_失落}}",
    qSelect.indexOf("失落與創傷") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_性別}}",
    qSelect.indexOf("性或性別議題") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{問_失眠}}",
    qSelect.indexOf("失眠困擾") !== -1 ? "■" : "□",
  );
  if (qSelect) {
    var userQItems = qSelect.split(", ");
    for (var i = 0; i < userQItems.length; i++) {
      if (qList.indexOf(userQItems[i]) === -1) qOther.push(userQItems[i]);
    }
  }
  if (qOther.length > 0) {
    body.replaceText("{{問_其他}}", "■ 其他問題：" + qOther.join(", "));
  } else {
    body.replaceText("{{問_其他}}", "□ 其他問題：");
  }

  // (5) 資訊來源 (複選、含自填其他)
  var sList = ["講座", "隨身小卡", "同事推薦", "HR或主管轉介"];
  var sOther = [];
  body.replaceText(
    "{{來源_講座}}",
    sourceSelect.indexOf("講座") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{來源_小卡}}",
    sourceSelect.indexOf("隨身小卡") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{來源_同事}}",
    sourceSelect.indexOf("同事推薦") !== -1 ? "■" : "□",
  );
  body.replaceText(
    "{{來源_HR}}",
    sourceSelect.indexOf("HR或主管轉介") !== -1 ? "■" : "□",
  );
  if (sourceSelect) {
    var userSItems = sourceSelect.split(", ");
    for (var i = 0; i < userSItems.length; i++) {
      if (sList.indexOf(userSItems[i]) === -1) sOther.push(userSItems[i]);
    }
  }
  if (sOther.length > 0) {
    body.replaceText("{{來源_其它}}", "■ 其它：" + sOther.join(", "));
  } else {
    body.replaceText("{{來源_其它}}", "□ 其它：");
  }

  doc.saveAndClose();

  // ==========================================
  // 10. 成功完成後，自動將 Google Sheet 的「已提供」欄位勾選起來或整列反灰
  // ==========================================
  var providedColIndex = headers.indexOf("已提供") + 1;
  if (providedColIndex > 0) {
    // 條件一：如果這家企業有「已提供」欄位，就自動打勾
    sheet.getRange(row, providedColIndex).setValue(true);
  } else {
    // 條件二：如果沒有該欄位，就將該列（從第 1 欄到最後一欄）整列刷成淺灰色 1
    sheet.getRange(row, 1, 1, sheet.getLastColumn()).setBackground("#f3f3f3");
  }

  updateYearlyChecklist(
    cleanCompanyName,
    formattedPhone,
    twYear,
    name,
    formattedConsultTime,
    folderLabelForLog,
  );
  updateCaseNameInEapSheet(formattedPhone, name, twYear, gender);

  logStatus(
    cleanCompanyName,
    name,
    "成功",
    "已成功自動生成 Word 表格檔案",
    formattedPhone,
    formattedConsultTime,
    folderLabelForLog,
  );
  return { ok: true };
}

function logStatus(company, name, status, msg, phone, time, folder) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var errorSheet = ss.getSheetByName("系統錯誤紀錄");
  if (errorSheet) {
    var p = typeof phone !== "undefined" ? phone : "";
    var t = typeof time !== "undefined" ? time : "";
    errorSheet.appendRow([
      new Date(),
      company,
      name,
      status,
      msg,
      p,
      t,
      folder || "",
    ]);
    SpreadsheetApp.flush();
  }
}

// =========================================================================
// 功能 B：定時發送【今日自動化工作日報表】（設定每天 17:00 執行一次）
// =========================================================================
function sendDailyErrorSummaryEmail() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var errorSheet = ss.getSheetByName("系統錯誤紀錄");
  if (!errorSheet) return;

  var lastRow = errorSheet.getLastRow();
  if (lastRow < 1) return;

  var recordData = errorSheet.getRange(1, 1, lastRow, 8).getValues();

  var successList = [];
  var failureList = [];

  for (var i = 0; i < recordData.length; i++) {
    var execTime = recordData[i][0];
    var company = recordData[i][1];
    var name = recordData[i][2];
    var status = recordData[i][3];
    var msg = recordData[i][4];
    var phone = recordData[i][5];
    var time = recordData[i][6];
    var folder = recordData[i][7] || "";

    // 1. 處理【諮商時間】的整形手術
    var formattedTime =
      time && time.toString().trim() ? time.toString().trim() : "未提供";

    // 2. 處理【系統製作時間】的整形手術
    var formattedExecTime = "";
    if (execTime instanceof Date) {
      formattedExecTime = Utilities.formatDate(
        execTime,
        Session.getScriptTimeZone(),
        "MM/dd HH:mm",
      );
    } else {
      formattedExecTime = execTime ? execTime.toString() : "未知時間";
    }

    if (status === "成功") {
      successList.push(
        "• [" +
          formattedExecTime +
          " 成功]\n" +
          company +
          " " +
          name +
          " | 手機：" +
          phone +
          " | 來談時間：" +
          formattedTime,
      );
    } else if (status === "失敗") {
      failureList.push(
        "• [" +
          formattedExecTime +
          " 失敗]\n" +
          company +
          " " +
          name +
          " | 手機：" +
          phone +
          " | 來談時間：" +
          formattedTime +
          "\n" +
          "失敗原因：" +
          msg +
          (folder ? "\n預計存放資料夾：" + folder : ""),
      );
    }
  }

  var emailBody =
    "您好：\n\n以下是今日自動化系統的【個案資料製作執行日報表】\n";
  emailBody += "========================================\n\n";

  emailBody +=
    "✅【今日成功自動製作清單】(共 " + successList.length + " 筆)：\n";
  if (successList.length > 0) {
    emailBody += successList.join("\n") + "\n";
  } else {
    emailBody += "（今日無成功製作之檔案）\n";
  }

  emailBody += "\n----------------------------------------\n\n";

  emailBody +=
    "❌【今日系統遭遇錯誤清單】(共 " + failureList.length + " 筆)：\n";
  if (failureList.length > 0) {
    emailBody +=
      failureList.join("\n") + "\n\n請儘速檢查您的雲端範本名稱或權限設定。\n";
  } else {
    emailBody += "（今日系統無任何錯誤紀錄）\n";
  }

  emailBody += "\n========================================\n";
  emailBody +=
    "本信件由系統每日 17:00 自動彙總發送，本日紀錄已在發信後自動重設。";

  var recipients =
    PropertiesService.getScriptProperties().getProperty("SUMMARY_EMAILS");
  MailApp.sendEmail(
    recipients,
    "【自動化系統】今日個案資料製作執行日報表",
    emailBody,
  );

  if (lastRow > 1) {
    errorSheet.getRange(2, 1, lastRow - 1, 8).clearContent();
  }
}

// =========================================================================
// 第二模組：個案資料批發查詢與再製模組
// =========================================================================
function batchSearchAndGenerateWord() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var searchSheet = ss.getSheetByName("批量製作資料");
  if (!searchSheet) {
    SpreadsheetApp.getUi().alert(
      "系統找不到名為【批量製作資料】的工作表，請先建立分頁。",
    );
    return;
  }

  var lastRow = searchSheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert("請先在 A 欄輸入想要查詢的手機號碼！");
    return;
  }

  var searchPhones = searchSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var sheets = ss.getSheets();
  var twYear = new Date().getFullYear() - 1911;

  var sheetDataCache = {};
  for (var k = 0; k < sheets.length; k++) {
    var sName = sheets[k].getName();
    if (sName === "系統錯誤紀錄" || sName === "批量製作資料") continue;
    sheetDataCache[sName] = sheets[k].getDataRange().getValues();
  }

  for (var s = 0; s < searchPhones.length; s++) {
    var rawSearchPhone = searchPhones[s][0].toString().trim();
    if (!rawSearchPhone) continue;

    var cleanSearchPhone = rawSearchPhone.replace(/['\D]/g, "");
    var found = false;
    var rowResult = "";
    var showTimeResult = "—";

    // 新增：跨企業時間的紀錄
    var targetSheetToMake = null;
    var targetRowToMake = 0;

    var hit = _findLatestFormRowByPhoneAndYear(
      ss,
      cleanSearchPhone,
      twYear,
      sheetDataCache,
    );
    if (hit) {
      found = true;
      targetSheetToMake = hit.sheet;
      targetRowToMake = hit.row;
    }

    // ==========================================
    // 3. 當所有公司都看完了，才在最外面進行「唯一一次」的最新資料撈取與 Word 製作
    // ==========================================
    if (found && targetSheetToMake !== null) {
      var finalHeaders = targetSheetToMake
        .getRange(1, 1, 1, targetSheetToMake.getLastColumn())
        .getValues()[0];

      // (A) 撈取最新這家公司的個案姓名
      var finalNameCol = finalHeaders.indexOf("姓名") + 1;
      var caseName =
        finalNameCol > 0
          ? targetSheetToMake.getRange(targetRowToMake, finalNameCol).getValue()
          : "未知";

      // (B) 撈取最新這家公司的諮商時間（用來呈現在查詢分頁的 D 欄）
      var timeColIndex = finalHeaders.indexOf("第一次諮商時間") + 1;
      var rawConsultTime =
        timeColIndex > 0
          ? targetSheetToMake.getRange(targetRowToMake, timeColIndex).getValue()
          : "";
      showTimeResult = "未提供時間";

      if (rawConsultTime) {
        var cDate = new Date(rawConsultTime);
        if (!isNaN(cDate.getTime())) {
          var month = cDate.getMonth() + 1;
          var date = cDate.getDate();
          var hours = ("0" + cDate.getHours()).slice(-2);
          var minutes = ("0" + cDate.getMinutes()).slice(-2);
          var weekdays = ["日", "一", "二", "三", "四", "五", "六"];
          var dayOfWeek = weekdays[cDate.getDay()];
          showTimeResult =
            month + "/" + date + "(" + dayOfWeek + ")" + hours + ":" + minutes;
        } else {
          showTimeResult = rawConsultTime.toString();
        }
      }

      // (C) 真正動工製作唯一一份最準確的 Word 檔案
      // 【修改】這裡改成呼叫 onFormSubmitTrigger_（不含外層 try/catch 的原始版本），
      // 讓錯誤能繼續往外拋，維持原本「⚠️ 找到：...但製作Word失敗」的顯示邏輯，
      // 不會被外層的 onFormSubmitTrigger 吃掉錯誤訊息。
      try {
        var mockEvent = createMockEvent(
          targetSheetToMake,
          targetRowToMake,
          finalHeaders,
        );
        var res = onFormSubmitTrigger_(mockEvent);
        if (!res || !res.ok) {
          throw new Error(res && res.msg ? res.msg : "未知原因");
        }
        rowResult =
          "✅ 已製作：" +
          targetSheetToMake.getName().replace(/^\d+\.\s*/, "") +
          " " +
          caseName;
      } catch (err) {
        rowResult =
          "⚠️ 找到：" +
          targetSheetToMake.getName() +
          " " +
          caseName +
          " 但製作Word失敗: " +
          err.message;
      }
    }

    if (!found) {
      rowResult = "❌ 查無 " + twYear + " 年度表單資料";
      showTimeResult = "—";
    }

    var currentRow = s + 2;
    searchSheet.getRange(currentRow, 2).setValue(rowResult);
    searchSheet.getRange(currentRow, 3).setValue(showTimeResult);
    searchSheet.getRange(currentRow, 4).setValue(new Date());
  }

  SpreadsheetApp.getUi().alert("🎉 個案資料製作已執行完畢！");
}

function createMockEvent(sheet, row, headers) {
  var rowValues = sheet
    .getRange(row, 1, 1, sheet.getLastColumn())
    .getValues()[0];
  var namedValues = {};
  for (var i = 0; i < headers.length; i++) {
    var headerName = headers[i].toString().trim();
    if (headerName) {
      if (rowValues[i] instanceof Date) {
        if (headerName === "時間戳記") {
          var d = rowValues[i];
          namedValues[headerName] = [
            d.getFullYear() +
              "/" +
              (d.getMonth() + 1) +
              "/" +
              d.getDate() +
              " 上午 00:00:00",
          ];
        } else {
          if (rowValues[i] instanceof Date && !isNaN(rowValues[i].getTime())) {
            var d = rowValues[i];
            // 輸出本地時間，讓 new Date(...) 能正確解析
            namedValues[headerName] = [
              d.getFullYear() +
                "/" +
                (d.getMonth() + 1) +
                "/" +
                d.getDate() +
                " " +
                ("0" + d.getHours()).slice(-2) +
                ":" +
                ("0" + d.getMinutes()).slice(-2) +
                ":00",
            ];
          } else {
            namedValues[headerName] = [
              rowValues[i] !== null && rowValues[i] !== undefined
                ? rowValues[i].toString()
                : "",
            ];
          }
        }
      } else {
        if (rowValues[i] instanceof Date) {
          namedValues[headerName] = isNaN(rowValues[i].getTime())
            ? [""]
            : [rowValues[i]];
        } else {
          namedValues[headerName] = [
            rowValues[i] !== null && rowValues[i] !== undefined
              ? rowValues[i].toString()
              : "",
          ];
        }
      }
    }
  }

  return {
    range: sheet.getRange(row, 1),
    namedValues: namedValues,
  };
}

// =========================================================================
// 擴充功能：在 Google Sheet 上方建立一鍵點擊的實用按鈕選單
// =========================================================================
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu("🛠️ 批量製作資料")
    .addItem("有資料才製作", "batchSearchAndGenerateWord")
    .addItem("全部製作（無資料產空白版）", "batchSearchAndGenerateAllWord")
    .addItem("純空白表格", "showCompanySelector")
    .addToUi();
}

// =========================================================================
// 第三模組：新試算表年度總表自動註記工具（由主功能自動調用）
// =========================================================================
function updateYearlyChecklist(
  company,
  phone,
  twYear,
  name,
  consultTimeDisplay,
  folderLabel,
) {
  var props = PropertiesService.getScriptProperties();
  var myEmail = props.getProperty("ALERT_EMAIL");
  var targetSS = SpreadsheetApp.openById(props.getProperty("EAP_SHEET_ID"));

  var cleanTargetPhone = phone.toString().replace(/['\D]/g, "");
  var foundAndMarked = false;
  var searchNotes = [];

  // 先查當年度，找不到再查下一年度（僅限下一年）
  for (var yOff = 0; yOff <= 1 && !foundAndMarked; yOff++) {
    var yr = twYear + yOff;
    var sheetName = yr + "年";
    var info = _loadEapYearInfo(targetSS, yr);

    if (!info) {
      searchNotes.push("【" + sheetName + "】工作表不存在");
      continue;
    }
    if (info.data.length === 0) {
      searchNotes.push("【" + sheetName + "】工作表尚無資料");
      continue;
    }

    var headers = info.headers;
    var targetSheet = info.sheet;
    var dataRange = info.data;

    var colDone = headers.indexOf("已完成");
    var colPhone = _findPhoneCol(headers);
    var colFilled = headers.indexOf("表格已填");

    if (colDone === -1 || colPhone === -1 || colFilled === -1) {
      searchNotes.push(
        "【" + sheetName + "】找不到「已完成」、「手機」或「表格已填」欄位",
      );
      continue;
    }

    // ── 第一輪：手機相符且「已完成」未勾選 ──
    for (var i = dataRange.length - 1; i >= 0; i--) {
      var currentPhoneStr = dataRange[i][colPhone]
        .toString()
        .replace(/['\D]/g, "");
      var isCheckboxTrue = dataRange[i][colDone];

      if (currentPhoneStr === cleanTargetPhone && isCheckboxTrue === false) {
        var targetRow = i + 2;
        targetSheet.getRange(targetRow, colFilled + 1).setValue("V(系統)");
        foundAndMarked = true;
        break;
      }
    }

    // ── 第二輪：找最新一筆含「給空白」且手機相符的資料 ──
    if (!foundAndMarked) {
      for (var j = dataRange.length - 1; j >= 0; j--) {
        var phoneStr2 = dataRange[j][colPhone].toString().replace(/['\D]/g, "");
        var filledVal = dataRange[j][colFilled]
          ? dataRange[j][colFilled].toString().trim()
          : "";

        if (
          phoneStr2 === cleanTargetPhone &&
          filledVal.indexOf("給空白") !== -1
        ) {
          var targetRow2 = j + 2;
          targetSheet
            .getRange(targetRow2, colFilled + 1)
            .setValue("已補交(系統)");
          foundAndMarked = true;
          Logger.log(
            "[updateYearlyChecklist] 個案補交：手機=" +
              phone +
              " 【" +
              sheetName +
              "】第" +
              targetRow2 +
              "列 原表格已填=" +
              filledVal,
          );
          break;
        }
      }
    }

    if (foundAndMarked) {
      if (yOff === 1) {
        Logger.log(
          "[updateYearlyChecklist] 當年度查無，已於下一年度【" +
            sheetName +
            "】完成註記：手機=" +
            phone,
        );
      }
    } else {
      searchNotes.push("【" + sheetName + "】查無手機相符的可註記登記紀錄");
    }
  }

  // 兩年都找不到 → 記錄 + 寄信
  if (!foundAndMarked) {
    var searchedYears = "【" + twYear + "年】、【" + (twYear + 1) + "年】";
    var detail = searchNotes.join("；");

    logStatus(
      company,
      name,
      "失敗",
      "找不到EAP聯絡總表中對應之登記紀錄（已查 " +
        searchedYears +
        "：" +
        detail +
        "）",
      phone,
      consultTimeDisplay,
      folderLabel,
    );

    MailApp.sendEmail(
      myEmail,
      "【自動化系統通知】EAP聯絡總表查無可註記之個案",
      "個案姓名：" +
        name +
        "\n" +
        "個案手機號碼：" +
        phone +
        "\n" +
        "來談時間：" +
        consultTimeDisplay +
        "\n" +
        "系統存放資料夾：" +
        folderLabel +
        "\n\n" +
        "已成功製作 Word 檔，但已查詢 " +
        searchedYears +
        " 工作表，仍找不到手機相符且「已完成」未勾選的登記紀錄，" +
        "亦找不到含「給空白」的補交記錄，無法自動註記，請人工核對。\n\n" +
        "查詢明細：" +
        detail,
    );
  }
}

// =========================================================================
// 完成製作後，將 EAP 總表的「個案」欄補全為全名+稱呼
// =========================================================================
function updateCaseNameInEapSheet(phone, fullName, twYear, gender) {
  try {
    var targetSS = SpreadsheetApp.openById(
      PropertiesService.getScriptProperties().getProperty("EAP_SHEET_ID"),
    );
    var cleanTargetPhone = phone.toString().replace(/['\D]/g, "");

    // 先查當年度，找不到再查下一年度
    for (var yOff = 0; yOff <= 1; yOff++) {
      var info = _loadEapYearInfo(targetSS, twYear + yOff);
      if (!info) {
        Logger.log("[updateCase] 找不到工作表：" + (twYear + yOff) + "年");
        continue;
      }
      if (info.data.length === 0) {
        Logger.log("[updateCase] 【" + info.sheetName + "】無資料");
        continue;
      }

      var colPhone = _findPhoneCol(info.headers);
      var colCase = info.headers.indexOf("個案");
      if (colPhone === -1 || colCase === -1) {
        Logger.log(
          "[updateCase] 【" +
            info.sheetName +
            "】找不到必要欄位，headers=" +
            JSON.stringify(info.headers),
        );
        continue;
      }

      var data = info.data;
      var targetSheet = info.sheet;

      for (var i = data.length - 1; i >= 0; i--) {
        var rowPhone = data[i][colPhone].toString().replace(/['\D]/g, "");
        if (rowPhone !== cleanTargetPhone) continue;

        // ── 在此年度找到對應列，處理完即結束整個函式 ──
        var original = data[i][colCase].toString().trim();
        Logger.log(
          "[updateCase] 【" +
            info.sheetName +
            "】找到！第" +
            (i + 2) +
            "列 原始個案欄=" +
            original,
        );

        var hasNcl = original.indexOf("NCL") !== -1;
        var prefix = hasNcl ? "NCL" : "";
        var hasSir = original.indexOf("先生") !== -1;
        var hasMiss = original.indexOf("小姐") !== -1;

        if (!hasSir && !hasMiss) {
          if (hasNcl) {
            var suffix1 = gender === "男" ? "先生" : "小姐";
            var newValue1 = prefix + fullName + suffix1;
            if (newValue1 !== original) {
              targetSheet.getRange(i + 2, colCase + 1).setValue(newValue1);
              Logger.log(
                "[updateCase] NCL無稱呼，依性別補上並寫入：" + newValue1,
              );
            }
          } else {
            Logger.log("[updateCase] 無稱呼且無NCL，略過不處理");
          }
          return;
        }

        var suffix = hasSir ? "先生" : "小姐";
        var newValue = prefix + fullName + suffix;

        if (newValue === original) {
          Logger.log("[updateCase] 新舊相同，不寫入");
          return;
        }

        targetSheet.getRange(i + 2, colCase + 1).setValue(newValue);
        Logger.log(
          "[updateCase] 已寫入第" +
            (i + 2) +
            "列：" +
            original +
            " → " +
            newValue,
        );
        return;
      }

      Logger.log(
        "[updateCase] 【" + info.sheetName + "】查無此手機，改查下一年度",
      );
    }

    Logger.log(
      "[updateCase] 已查 " +
        twYear +
        "年、" +
        (twYear + 1) +
        "年，皆查無手機=" +
        cleanTargetPhone,
    );
  } catch (err) {
    Logger.log("[updateCase] 發生錯誤：" + err.message);
  }
}

// =========================================================================
// 新功能 A：每天 17:00 自動為「明日有諮商預約」但尚未填表的個案，產生一份空白 Word 諮商表格
// =========================================================================

/**
 * 主函式：由時間觸發器在每日 17:00 呼叫
 * 設定方式：Apps Script > 觸發器 > 新增觸發器
 *   函式：sendDailyUpcomingCaseReminder
 *   事件來源：時間驅動 > 日計時器 > 下午 5 點到 6 點
 *
 * 日期邏輯：
 *   - 平日（一～四）→ 製作「明天」1 天
 *   - 週五           → 製作「明天(六)、後天(日)、大後天(一)」共 3 天
 *   - 週六、週日     → 不執行
 *
 * 國定假日說明：
 *   國定假日請使用批量製作選單手動處理，不在此自動觸發版中判斷。
 */
function sendDailyUpcomingCaseReminder() {
  var scriptProperties = PropertiesService.getScriptProperties();
  var eapSheetId = scriptProperties.getProperty("EAP_SHEET_ID");
  var templateFolderId = scriptProperties.getProperty("TEMPLATE_FOLDER_ID");
  var targetFolderId = scriptProperties.getProperty("TARGET_FOLDER_ID");
  var alertEmail = scriptProperties.getProperty("ALERT_EMAIL");
  var summaryEmails = scriptProperties.getProperty("SUMMARY_EMAILS");

  // ── 0. 決定要製作哪幾天 ──────────────────────────────────────────────
  var today = new Date();
  var todayDow = today.getDay(); // 0=日,1=一,...,6=六

  if (todayDow === 0 || todayDow === 6) return; // 週末不執行

  var targetDates = [];
  if (todayDow === 5) {
    // 週五：製作明天(六)、後天(日)、大後天(一)
    for (var offset = 1; offset <= 3; offset++) {
      var d = new Date(today);
      d.setDate(today.getDate() + offset);
      targetDates.push(d);
    }
  } else {
    // 週一～週四：只製作明天
    var d = new Date(today);
    d.setDate(today.getDate() + 1);
    targetDates.push(d);
  }

  // ── 1. 開啟 EAP 總表 ─────────────────────────────────────────────────
  var eapSS = SpreadsheetApp.openById(eapSheetId);
  var twYear = today.getFullYear() - 1911;
  var sheetName = twYear + "年";
  var eapSheet = eapSS.getSheetByName(sheetName);
  var caseSS = SpreadsheetApp.getActiveSpreadsheet();
  var formCache = {};
  var reuseList = [];

  if (!eapSheet) {
    _remind(
      alertEmail,
      "【自動化系統警告】找不到年度工作表",
      "sendDailyUpcomingCaseReminder 找不到【" +
        sheetName +
        "】，請確認工作表名稱。",
    );
    return;
  }

  var lastRow = eapSheet.getLastRow();
  if (lastRow < 2) return;

  // ── 2. 動態定位欄位 ──────────────────────────────────────────────────
  var headers = eapSheet
    .getRange(1, 1, 1, eapSheet.getLastColumn())
    .getValues()[0];

  var colNextDate = _findCol(headers, "下次約的日期");
  var colDone = _findCol(headers, "已完成");
  var colFilled = _findCol(headers, "表格已填");
  var colCompany = _findCol(headers, "公司");
  var colCase = _findCol(headers, "個案");
  var colFirm = _findCol(headers, "地點");
  var colPhone = _findPhoneCol(headers);

  if (
    colNextDate === -1 ||
    colDone === -1 ||
    colFilled === -1 ||
    colCompany === -1
  ) {
    _remind(
      alertEmail,
      "【自動化系統警告】EAP總表缺少必要欄位",
      "找不到：下次約的日期／已完成／表格已填／公司。請確認標題列。",
    );
    return;
  }

  var maxCol =
    Math.max(
      colNextDate,
      colDone,
      colFilled,
      colCompany,
      colCase !== -1 ? colCase : 0,
      colFirm !== -1 ? colFirm : 0,
      colPhone !== -1 ? colPhone : 0,
    ) + 1;
  var data = eapSheet.getRange(2, 1, lastRow - 1, maxCol).getValues();

  // ── 3. 準備資料夾 ────────────────────────────────────────────────────
  var templateFolder, targetFolder;
  try {
    templateFolder = DriveApp.getFolderById(templateFolderId);
    targetFolder = DriveApp.getFolderById(targetFolderId);
  } catch (err) {
    _remind(
      alertEmail,
      "【自動化系統警告】資料夾 ID 錯誤或權限不足",
      err.message,
    );
    return;
  }

  // ── 4. 逐日、逐列掃描製作 ────────────────────────────────────────────
  var successList = [];
  var failList = [];

  for (var d = 0; d < targetDates.length; d++) {
    var targetDate = targetDates[d];
    var targetMonth = targetDate.getMonth() + 1;
    var targetDay = targetDate.getDate();

    for (var i = 0; i < data.length; i++) {
      var row = data[i];

      // (A) 日期符合
      var rawNextDate = row[colNextDate]
        ? row[colNextDate].toString().trim()
        : "";
      if (!rawNextDate || !_matchDate(rawNextDate, targetMonth, targetDay))
        continue;

      // (B) 已完成 = TRUE → 跳過
      var isDone = row[colDone];
      if (isDone === true || isDone === "TRUE" || isDone === "true") continue;

      // (C) 表格已填含「V」或「給空白」→ 跳過
      var filledVal = row[colFilled] ? row[colFilled].toString().trim() : "";
      if (filledVal.indexOf("V") !== -1 || filledVal.indexOf("v") !== -1)
        continue;
      if (filledVal.indexOf("給空白") !== -1) continue;

      // (D) 公司名稱
      var rawCompany =
        colCompany !== -1 ? row[colCompany].toString().trim() : "";
      var companyName = rawCompany.replace(/親屬/g, "").trim();
      if (!companyName) {
        failList.push(
          "第 " +
            (i + 2) +
            " 列（" +
            targetMonth +
            "/" +
            targetDay +
            "）：公司欄空白或僅含「親屬」",
        );
        continue;
      }

      // (E) 個案欄（完整格式，如「NCL王小姐」）
      var caseRaw = colCase !== -1 ? row[colCase].toString().trim() : "";
      var caseName = caseRaw || "未知個案";

      // (F) 諮商所名稱
      var firmText = colFirm !== -1 ? row[colFirm].toString().trim() : "";

      // (F2) 【新增】先找今年度表單資料（無視反灰/已完成），有就做完整版
      var rowPhone =
        colPhone !== -1 ? row[colPhone].toString().replace(/['\D]/g, "") : "";
      var formHit = rowPhone
        ? _findLatestFormRowByPhoneAndYear(caseSS, rowPhone, twYear, formCache)
        : null;

      if (formHit) {
        try {
          var mock = createMockEvent(
            formHit.sheet,
            formHit.row,
            formHit.headers,
          );
          mock.overrideConsultTime = rawNextDate;
          var res = onFormSubmitTrigger_(mock);
          if (!res || !res.ok) {
            throw new Error(res && res.msg ? res.msg : "未知原因");
          }
          eapSheet.getRange(i + 2, colFilled + 1).setValue("V(請留意次數)");
          reuseList.push(
            targetMonth +
              "/" +
              targetDay +
              " " +
              caseName +
              "（" +
              companyName +
              "）：已用 " +
              formHit.sheet.getName() +
              " 第 " +
              formHit.row +
              " 列舊資料製作完整版",
          );
        } catch (err) {
          failList.push(
            caseName +
              "（" +
              companyName +
              "）：以舊表單資料製作失敗 - " +
              err.message,
          );
        }
        continue; // 已處理，不再做空白版
      }

      // (G) 尋找範本
      var templateFile = _findTemplateByCompany(templateFolder, companyName);
      if (!templateFile) {
        failList.push(caseName + "（" + companyName + "）：找不到對應範本");
        continue;
      }

      // (H) 子資料夾（依諮商日期）
      var dateLabel = targetMonth + "/" + targetDay;
      var finalTargetFolder = _getOrCreateSubFolder(targetFolder, dateLabel);

      // (I) 檔名
      var newFileName =
        twYear + companyName + "諮商表格(" + caseName + ")" + firmText + "-空";

      // (J) 複製、空白代換、儲存
      try {
        var newFile = templateFile.makeCopy(newFileName, finalTargetFolder);
        var doc = DocumentApp.openById(newFile.getId());
        _replaceAllPlaceholdersWithBlank(doc.getBody());
        doc.saveAndClose();

        eapSheet.getRange(i + 2, colFilled + 1).setValue("給空白(系統)");
        successList.push(
          dateLabel +
            " " +
            caseName +
            "（" +
            companyName +
            "）→ " +
            newFileName,
        );
        // 錯誤報告：查無今年度表單資料，已改做空白版
        failList.push(
          caseName +
            "（" +
            companyName +
            "）：查無 " +
            twYear +
            " 年度表單資料，已改製作空白版",
        );
      } catch (err) {
        failList.push(
          caseName + "（" + companyName + "）：製作失敗 - " + err.message,
        );
      }
    }
  }

  // ── 5. 通知信 ────────────────────────────────────────────────────────
  if (
    successList.length === 0 &&
    failList.length === 0 &&
    reuseList.length === 0
  )
    return;

  var rangeLabel = targetDates
    .map(function (dt) {
      return dt.getMonth() + 1 + "/" + dt.getDate();
    })
    .join("、");

  var emailBody =
    "您好，以下是今日自動製作【" +
    rangeLabel +
    "】預約個案之諮商表格製作結果：\n\n" +
    "━━━━━━━━━━━━━━━━━━━━━━\n" +
    "🔁 以舊表單資料製作完整版，請留意次數（共 " +
    reuseList.length +
    " 筆）：\n" +
    (reuseList.length > 0
      ? reuseList
          .map(function (s) {
            return "• " + s;
          })
          .join("\n")
      : "（無）") +
    "\n\n" +
    "━━━━━━━━━━━━━━━━━━━━━━\n" +
    "✅ 成功製作（共 " +
    successList.length +
    " 筆）：\n" +
    (successList.length > 0
      ? successList
          .map(function (s) {
            return "• " + s;
          })
          .join("\n")
      : "（無）") +
    "\n\n" +
    "━━━━━━━━━━━━━━━━━━━━━━\n" +
    "⚠️ 製作失敗或略過（共 " +
    failList.length +
    " 筆）：\n" +
    (failList.length > 0
      ? failList
          .map(function (f) {
            return "• " + f;
          })
          .join("\n")
      : "（無）") +
    "\n\n" +
    "本信件由系統自動發送。";

  if (summaryEmails) {
    MailApp.sendEmail(
      summaryEmails,
      "【自動化系統】諮商空白表格製作完畢（" + rangeLabel + "）",
      emailBody,
    );
  }
}

// =========================================================================
// 新功能 B-1：批量製作 ─「有資料才製作」
//   找到表單資料 → 產完整版（呼叫現有 onFormSubmitTrigger_）
//   找不到資料   → 跳過，B 欄顯示「❌ 查無資料」
// 新功能 B-2：批量製作 ─「全部製作（無資料產空白版）」
//   找到表單資料 → 產完整版（同 batchSearchAndGenerateWord）
//   找不到資料   → 從 EAP 總表讀個案欄 + 地點欄，產空白版 + 回寫「給空白(系統)」
// =========================================================================
function batchSearchAndGenerateAllWord() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var searchSheet = ss.getSheetByName("批量製作資料");
  if (!searchSheet) {
    SpreadsheetApp.getUi().alert(
      "系統找不到名為【批量製作資料】的工作表，請先建立分頁。",
    );
    return;
  }

  var lastRow = searchSheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert("請先在 A 欄輸入想要查詢的手機號碼！");
    return;
  }

  var scriptProperties = PropertiesService.getScriptProperties();
  var templateFolderId = scriptProperties.getProperty("TEMPLATE_FOLDER_ID");
  var targetFolderId = scriptProperties.getProperty("TARGET_FOLDER_ID");
  var eapSheetId = scriptProperties.getProperty("EAP_SHEET_ID");

  var templateFolder = DriveApp.getFolderById(templateFolderId);
  var targetFolder = DriveApp.getFolderById(targetFolderId);

  var today = new Date();
  var twYear = today.getFullYear() - 1911;

  // ── 開啟 EAP 總表（依年度快取，當表單找不到資料時使用）──
  var eapSS = SpreadsheetApp.openById(eapSheetId);
  var eapYearCache = {};

  // ── 建立各表單工作表快取 ──
  var sheets = ss.getSheets();
  var sheetDataCache = {};
  for (var k = 0; k < sheets.length; k++) {
    var sName = sheets[k].getName();
    if (sName === "系統錯誤紀錄" || sName === "批量製作資料") continue;
    sheetDataCache[sName] = sheets[k].getDataRange().getValues();
  }

  var searchPhones = searchSheet.getRange(2, 1, lastRow - 1, 1).getValues();

  for (var s = 0; s < searchPhones.length; s++) {
    var rawSearchPhone = searchPhones[s][0].toString().trim();
    if (!rawSearchPhone) continue;
    var cleanSearchPhone = rawSearchPhone.replace(/['\D]/g, "");

    var found = false;
    var targetSheetToMake = null;
    var targetRowToMake = 0;
    var showTimeResult = "—";
    var rowResult = "";

    // ── 跨工作表找最新一筆表單資料 ──
    var hit = _findLatestFormRowByPhoneAndYear(
      ss,
      cleanSearchPhone,
      twYear,
      sheetDataCache,
    );
    if (hit) {
      found = true;
      targetSheetToMake = hit.sheet;
      targetRowToMake = hit.row;
    }

    // ════════════════════════════════════════════════════════════════════
    // 情況一：找到表單資料 → 產完整版
    // ════════════════════════════════════════════════════════════════════
    if (found && targetSheetToMake !== null) {
      var finalHeaders = targetSheetToMake
        .getRange(1, 1, 1, targetSheetToMake.getLastColumn())
        .getValues()[0];

      var cachedHeaders = sheetDataCache[targetSheetToMake.getName()][0];
      var cachedRows = sheetDataCache[targetSheetToMake.getName()];
      var timeColInCache = cachedHeaders.indexOf("第一次諮商時間");
      var rawConsultTime =
        timeColInCache !== -1 && targetRowToMake - 1 < cachedRows.length
          ? cachedRows[targetRowToMake - 1][timeColInCache]
          : "";
      showTimeResult = "未提供時間";
      if (rawConsultTime) {
        var cDate = new Date(rawConsultTime);
        if (!isNaN(cDate.getTime())) {
          var weekdays = ["日", "一", "二", "三", "四", "五", "六"];
          showTimeResult =
            cDate.getMonth() +
            1 +
            "/" +
            cDate.getDate() +
            "(" +
            weekdays[cDate.getDay()] +
            ")" +
            ("0" + cDate.getHours()).slice(-2) +
            ":" +
            ("0" + cDate.getMinutes()).slice(-2);
        } else {
          showTimeResult = rawConsultTime.toString();
        }
      }

      try {
        var mockEvent = createMockEvent(
          targetSheetToMake,
          targetRowToMake,
          finalHeaders,
        );
        var res = onFormSubmitTrigger_(mockEvent);
        if (!res || !res.ok) {
          throw new Error(res && res.msg ? res.msg : "未知原因");
        }
        var caseName = "";
        var nameColIdx = finalHeaders.indexOf("姓名") + 1;
        if (nameColIdx > 0)
          caseName = targetSheetToMake
            .getRange(targetRowToMake, nameColIdx)
            .getValue();
        rowResult =
          "✅ 已製作：" +
          targetSheetToMake.getName().replace(/^\d+\.\s*/, "") +
          " " +
          caseName;
      } catch (err) {
        rowResult = "⚠️ 找到資料但製作失敗：" + err.message;
      }

      searchSheet.getRange(s + 2, 2).setValue(rowResult);
      searchSheet.getRange(s + 2, 3).setValue(new Date());
      searchSheet.getRange(s + 2, 4).setValue(showTimeResult);
      continue;
    }

    // ════════════════════════════════════════════════════════════════════
    // 情況二：找不到表單資料 → 從 EAP 總表讀資料（當年度→下一年度），產空白版
    // ════════════════════════════════════════════════════════════════════
    var caseName = "未知個案";
    var firmText = "";
    var companyName = "";
    var eapInfo = null;
    var eapRowIndex = -1;

    for (var yOff = 0; yOff <= 1 && eapRowIndex === -1; yOff++) {
      var info = _getEapInfoCached(eapSS, twYear + yOff, eapYearCache);
      if (!info || info.data.length === 0) continue;

      var cPhone = _findPhoneCol(info.headers);
      if (cPhone === -1) continue;
      var cCase = _findCol(info.headers, "個案");
      var cFirm = _findCol(info.headers, "地點");
      var cCompany = _findCol(info.headers, "公司");

      for (var ei = info.data.length - 1; ei >= 0; ei--) {
        var eapPhoneStr = info.data[ei][cPhone]
          .toString()
          .replace(/['\D]/g, "");
        if (eapPhoneStr !== cleanSearchPhone) continue;

        if (cCase !== -1)
          caseName = info.data[ei][cCase].toString().trim() || "未知個案";
        if (cFirm !== -1) firmText = info.data[ei][cFirm].toString().trim();
        if (cCompany !== -1)
          companyName = info.data[ei][cCompany]
            .toString()
            .trim()
            .replace(/親屬/g, "")
            .trim();
        eapInfo = info;
        eapRowIndex = ei + 2;
        break;
      }
    }

    var searchedYearsDesc = "【" + twYear + "年】、【" + (twYear + 1) + "年】";

    if (eapRowIndex === -1) {
      rowResult =
        "❌ 查無資料（表單查無，且EAP總表 " +
        searchedYearsDesc +
        " 皆無此手機號碼）";
      searchSheet.getRange(s + 2, 2).setValue(rowResult);
      searchSheet.getRange(s + 2, 3).setValue(new Date());
      continue;
    }

    if (!companyName) {
      rowResult =
        "❌ 查無資料（EAP總表【" +
        eapInfo.sheetName +
        "】找到此手機，但公司欄空白）";
      searchSheet.getRange(s + 2, 2).setValue(rowResult);
      searchSheet.getRange(s + 2, 3).setValue(new Date());
      continue;
    }

    var templateFile = _findTemplateByCompany(templateFolder, companyName);
    if (!templateFile) {
      rowResult = "❌ 查無表單資料，且找不到【" + companyName + "】對應範本";
      searchSheet.getRange(s + 2, 2).setValue(rowResult);
      searchSheet.getRange(s + 2, 3).setValue(new Date());
      continue;
    }

    // 子資料夾依 EAP 總表「下次約的日期」命名
    var colEapNextDate = _findCol(eapInfo.headers, "下次約的日期");
    var rawEapNextDate =
      colEapNextDate !== -1
        ? eapInfo.data[eapRowIndex - 2][colEapNextDate].toString().trim()
        : "";
    var folderLabel = "";
    if (rawEapNextDate) {
      var normalized = rawEapNextDate
        .replace(/　/g, " ")
        .replace(/\s+/g, "")
        .replace(/（/g, "(")
        .replace(/）/g, ")");
      var matchLabel = normalized.match(/^(\d{1,2})\/(\d{1,2})/);
      if (matchLabel) folderLabel = matchLabel[1] + "/" + matchLabel[2];
    }
    if (!folderLabel)
      folderLabel = today.getMonth() + 1 + "/" + today.getDate();
    var finalTargetFolder = _getOrCreateSubFolder(targetFolder, folderLabel);

    // 檔名年度：使用實際找到登記紀錄的那一年
    var newFileName =
      eapInfo.year +
      companyName +
      "諮商表格(" +
      caseName +
      ")" +
      firmText +
      "-空";

    try {
      var newFile = templateFile.makeCopy(newFileName, finalTargetFolder);
      var doc = DocumentApp.openById(newFile.getId());
      _replaceAllPlaceholdersWithBlank(doc.getBody());
      doc.saveAndClose();

      var colEapFilled = _findCol(eapInfo.headers, "表格已填");
      if (colEapFilled !== -1) {
        eapInfo.sheet
          .getRange(eapRowIndex, colEapFilled + 1)
          .setValue("給空白(系統)");
      }

      rowResult =
        "✅ 已製作空白版：" +
        companyName +
        " " +
        caseName +
        (eapInfo.year !== twYear ? "（取自" + eapInfo.sheetName + "）" : "");
    } catch (err) {
      rowResult = "⚠️ 空白版製作失敗：" + err.message;
    }

    searchSheet.getRange(s + 2, 2).setValue(rowResult);
    searchSheet.getRange(s + 2, 3).setValue(new Date());
  }

  SpreadsheetApp.getUi().alert("🎉 全部製作已執行完畢！");
}

// =========================================================================
// 共用輔助函式
// =========================================================================

function _findCol(headers, name) {
  return headers.indexOf(name);
}

function _matchDate(raw, targetMonth, targetDay) {
  var normalized = raw
    .replace(/　/g, " ")
    .replace(/\s+/g, "")
    .replace(/（/g, "(")
    .replace(/）/g, ")");
  var match = normalized.match(/^(\d{1,2})\/(\d{1,2})/);
  if (!match) return false;
  return (
    parseInt(match[1], 10) === targetMonth &&
    parseInt(match[2], 10) === targetDay
  );
}

function _findTemplateByCompany(folder, companyName) {
  var files = folder.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    var cleanFileName = file
      .getName()
      .replace(/^\d+\.\s*/, "")
      .trim();
    if (
      cleanFileName.indexOf(companyName) !== -1 ||
      companyName.indexOf(cleanFileName) !== -1
    ) {
      return file;
    }
  }
  return null;
}

// 讀取指定民國年的 EAP 工作表（標題列＋全部資料列）；工作表不存在則回傳 null
function _loadEapYearInfo(eapSS, twYear) {
  var sheetName = twYear + "年";
  var sheet = eapSS.getSheetByName(sheetName);
  if (!sheet) return null;

  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  var headers =
    lastCol >= 1 ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  var data =
    lastRow >= 2 && lastCol >= 1
      ? sheet.getRange(2, 1, lastRow - 1, lastCol).getValues()
      : [];

  return {
    year: twYear,
    sheetName: sheetName,
    sheet: sheet,
    headers: headers,
    data: data,
  };
}

// 找「手機」欄，找不到就找「電話」欄
function _findPhoneCol(headers) {
  var c = headers.indexOf("手機");
  return c !== -1 ? c : headers.indexOf("電話");
}

// 批量製作用：同一次執行內，每個年度只讀一次
function _getEapInfoCached(eapSS, year, cache) {
  if (!(year in cache)) cache[year] = _loadEapYearInfo(eapSS, year);
  return cache[year];
}

function _getOrCreateSubFolder(parentFolder, folderName) {
  var sub = parentFolder.getFoldersByName(folderName);
  return sub.hasNext() ? sub.next() : parentFolder.createFolder(folderName);
}

function _replaceAllPlaceholdersWithBlank(body) {
  // (1) 「其他」類核取方塊：保留文字
  body.replaceText("\\{\\{教育_其他\\}\\}", "□ 其他：");
  body.replaceText("\\{\\{婚姻_其他\\}\\}", "□ 其他：");
  body.replaceText("\\{\\{問_其他\\}\\}", "□ 其他問題：");
  body.replaceText("\\{\\{來源_其它\\}\\}", "□ 其它：");

  // (2) 緊急聯絡人欄位：保留手寫空間
  body.replaceText("\\{\\{緊急聯絡人姓名\\}\\}", "　　　　　");
  body.replaceText("\\{\\{緊急聯絡人電話\\}\\}", "　　　　　");
  body.replaceText("\\{\\{緊急聯絡人關係\\}\\}", "　　　");

  // (3) 剩餘含底線的佔位符（一般核取方塊）→ □
  body.replaceText("\\{\\{[^}]*_[^}]*\\}\\}", "□");

  // (4) 剩餘不含底線的佔位符（文字欄）→ 空字串
  body.replaceText("\\{\\{[^}_]*\\}\\}", "");
}

function _remind(email, subject, message) {
  if (email) MailApp.sendEmail(email, subject, message);
  Logger.log(subject + "\n" + message);
}

function showCompanySelector() {
  var scriptProperties = PropertiesService.getScriptProperties();
  var templateFolderId = scriptProperties.getProperty("TEMPLATE_FOLDER_ID");

  // 從範本資料夾讀取所有企業名稱
  var templateFolder = DriveApp.getFolderById(templateFolderId);
  var files = templateFolder.getFiles();
  var companyNames = [];
  while (files.hasNext()) {
    var fileName = files
      .next()
      .getName()
      .replace(/^\d+\.\s*/, "")
      .trim();
    companyNames.push(fileName);
  }
  companyNames.sort();

  // 建立下拉選單 HTML
  var html = HtmlService.createHtmlOutput(
    "<style>body{font-family:Arial,sans-serif;padding:20px;}" +
      "select{width:100%;padding:8px;margin:10px 0;font-size:14px;}" +
      "button{padding:10px 20px;font-size:14px;cursor:pointer;background:#4CAF50;color:white;border:none;border-radius:4px;}" +
      "</style>" +
      "<p>請選擇企業：</p>" +
      '<select id="company">' +
      companyNames
        .map(function (n) {
          return '<option value="' + n + '">' + n + "</option>";
        })
        .join("") +
      "</select><br>" +
      '<button onclick="run()">製作空白表格</button>' +
      "<script>" +
      "function run(){" +
      '  var val = document.getElementById("company").value;' +
      "  google.script.run.withSuccessHandler(function(msg){" +
      "    document.body.innerHTML = msg;" +
      "  }).withFailureHandler(function(err){" +
      '    document.body.innerHTML = "❌ 錯誤：" + err.message;' +
      "  }).generateBlankTemplateByCompany(val);" +
      "}" +
      "</script>",
  )
    .setWidth(350)
    .setHeight(160);

  SpreadsheetApp.getUi().showModalDialog(html, "製作空白表格");
}

function generateBlankTemplateByCompany(companyName) {
  var scriptProperties = PropertiesService.getScriptProperties();
  var templateFolderId = scriptProperties.getProperty("TEMPLATE_FOLDER_ID");
  var targetFolderId = scriptProperties.getProperty("TARGET_FOLDER_ID");

  var templateFolder = DriveApp.getFolderById(templateFolderId);
  var targetFolder = DriveApp.getFolderById(targetFolderId);

  var templateFile = _findTemplateByCompany(templateFolder, companyName);
  if (!templateFile) {
    return "❌ 找不到【" + companyName + "】的範本，請確認範本資料夾。";
  }

  var newFileName = companyName + "諮商表格(空白)";

  try {
    var newFile = templateFile.makeCopy(newFileName, targetFolder);
    var doc = DocumentApp.openById(newFile.getId());
    _replaceAllPlaceholdersWithBlank(doc.getBody());
    doc.saveAndClose();
    return "✅ 已成功製作：" + newFileName;
  } catch (err) {
    return "❌ 製作失敗：" + err.message;
  }
}

// 跨所有企業工作表，以手機找「第一次諮商時間」年份＝指定民國年的最新一筆
// 不看反灰、不看已完成。找不到回傳 null
function _findLatestFormRowByPhoneAndYear(ss, cleanPhone, twYear, cache) {
  var sheets = ss.getSheets();
  var best = null;
  var bestTs = -1;

  for (var k = 0; k < sheets.length; k++) {
    var name = sheets[k].getName();
    if (name === "系統錯誤紀錄" || name === "批量製作資料") continue;

    if (!cache[name]) cache[name] = sheets[k].getDataRange().getValues();
    var data = cache[name];
    if (data.length < 2) continue;

    var hdr = data[0];
    var pc = hdr.indexOf("聯絡電話(手機)");
    var tc = hdr.indexOf("第一次諮商時間");
    var tsc = hdr.indexOf("時間戳記");
    if (pc === -1 || tc === -1) continue;

    for (var r = data.length - 1; r >= 1; r--) {
      var p = String(data[r][pc]).replace(/['\D]/g, "");
      if (p !== cleanPhone) continue;

      var yr = _extractYear(data[r][tc]);
      if (isNaN(yr) || yr - 1911 !== twYear) continue;

      var ts = 0;
      if (tsc !== -1) {
        var tv = data[r][tsc];
        ts = tv instanceof Date ? tv.getTime() : new Date(tv).getTime() || 0;
      }
      if (ts > bestTs) {
        bestTs = ts;
        best = { sheet: sheets[k], row: r + 1, headers: hdr };
      }
      break; // 此工作表由下往上的第一筆即最新，換下一家
    }
  }
  return best;
}

function _extractYear(v) {
  if (v instanceof Date) return v.getFullYear();
  var m = String(v).match(/(\d{4})/);
  return m ? parseInt(m[1], 10) : NaN;
}
