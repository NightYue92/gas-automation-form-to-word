// =========================================================================
// 表單提交進入點（「表單提交」觸發器掛這個函式）
// 任何例外都會記錄到「系統錯誤紀錄」並寄警示信
// =========================================================================
function onFormSubmitTrigger(e) {
  try {
    onFormSubmitTrigger_(e);
  } catch (err) {
    handleFormSubmitError_(e, err);
  }
}

// 失敗處理：欄位盡量讀取，讀不到就用預設值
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
    // 維持預設值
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
    Logger.log("[handleFormSubmitError_] 寄送警示信失敗：" + mailErr.message);
  }
}

// =========================================================================
// 主要製作邏輯（內部函式，不要直接掛在觸發器上）
// =========================================================================
function onFormSubmitTrigger_(e) {
  var sheet = e.range.getSheet();
  var sheetName = sheet.getName(); // 含編號，例如 "1. 中信"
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

  // 去掉工作表名稱前的編號，用於檔名
  var cleanCompanyName = sheetName.replace(/^\d+\.\s*/, "");

  // ==========================================
  // 1. 日期與電話格式化
  // ==========================================

  // (A) 出生年月日 → yyyy/m/d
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
      formattedBirth = birth;
    }
  }

  // (B) 諮商時間 → m/d(星期)HH:mm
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

  // (C) 手機 → 09XX-XXX-XXX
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

  // 沿用舊表單資料時，改用 EAP 總表「下次約的日期」作為諮商時間
  if (e.overrideConsultTime) {
    consultTime = e.overrideConsultTime;
    formattedConsultTime = e.overrideConsultTime;
  }

  // ==========================================
  // 2. 流水號：依「第一次諮商時間」的年度，每年從 001 開始
  //    LockService 排隊過多時自動重試，最多 3 次
  // ==========================================
  var formattedSeq;
  var lock = LockService.getScriptLock();
  var lockAcquired = false;
  var maxLockRetries = 3;

  for (var lockAttempt = 1; lockAttempt <= maxLockRetries; lockAttempt++) {
    try {
      lock.waitLock(15000);
      lockAcquired = true;
      break;
    } catch (lockErr) {
      var isQueueOverflow =
        lockErr.message &&
        lockErr.message.indexOf("too many LockService operations") !== -1;

      if (isQueueOverflow && lockAttempt < maxLockRetries) {
        Logger.log(
          "[LockService] 排隊過多，第 " +
            lockAttempt +
            " 次重試前先等待 " +
            3 * lockAttempt +
            " 秒",
        );
        Utilities.sleep(3000 * lockAttempt);
      } else {
        throw lockErr;
      }
    }
  }

  try {
    // 讀不到諮商年份時，才用時間戳記的年份
    var timestampStr = values["時間戳記"] ? values["時間戳記"][0] : "";
    var currentYear = new Date().getFullYear();
    if (timestampStr) {
      var dateParts = timestampStr.split(" ")[0].split("/");
      if (dateParts.length === 3) {
        currentYear = parseInt(dateParts[0], 10);
      }
    }

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];

    var formConsult = values["第一次諮商時間"]
      ? values["第一次諮商時間"][0]
      : "";
    var seqYear = _extractYear(formConsult) || currentYear;

    // 本列之前、同一諮商年度的筆數 + 1
    var consultColIndex = headers.indexOf("第一次諮商時間") + 1;
    var yearlyCount = 1;
    if (consultColIndex > 0 && row > 2) {
      var allConsults = sheet
        .getRange(2, consultColIndex, row - 2, 1)
        .getValues();
      for (var i = 0; i < allConsults.length; i++) {
        if (_extractYear(allConsults[i][0]) === seqYear) yearlyCount++;
      }
    }

    formattedSeq =
      (seqYear - 1911).toString() + ("000" + yearlyCount).slice(-3);
  } finally {
    if (lockAcquired) {
      lock.releaseLock();
    }
  }

  // 後面查 EAP 總表一律用諮商年度（民國）
  var twYear = seqYear - 1911;

  // ==========================================
  // 3. 雲端資料夾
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
  // 4. 尋找範本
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
  // 5. 從 EAP 總表讀取 NCL 與諮商所
  // ==========================================
  var nclText = "";
  var firmText = "";

  try {
    var eapSS = SpreadsheetApp.openById(
      PropertiesService.getScriptProperties().getProperty("EAP_SHEET_ID"),
    );
    var cleanTargetPhone = String(phone).replace(/['\D]/g, "");
    var eapMatched = false;

    // 先查諮商年度，找不到再查前一年度
    for (var yOff = 0; yOff <= 1 && !eapMatched; yOff++) {
      var eapInfo = _loadEapYearInfo(eapSS, twYear - yOff);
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
    // 讀取失敗時不加字，主流程繼續
  }

  // ==========================================
  // 6. 依諮商日期建立子資料夾
  // ==========================================
  var finalTargetFolder = targetFolder;
  var consultDateLabel = "";
  if (
    formattedConsultTime &&
    formattedConsultTime !== "未提供時間" &&
    consultTime
  ) {
    try {
      var folderDateMatch = formattedConsultTime.match(/^(\d{1,2})\/(\d{1,2})/);
      if (folderDateMatch) {
        consultDateLabel = folderDateMatch[1] + "/" + folderDateMatch[2];
      }
    } catch (err) {
      consultDateLabel = "";
    }
  }

  if (consultDateLabel) {
    finalTargetFolder = _getOrCreateSubFolder(targetFolder, consultDateLabel);
  } else {
    // 讀不到諮商日期：放根資料夾並通知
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

  // 檔名：流水號 + 公司 + (NCL姓名) + 諮商所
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
  // 7. 文字欄位代換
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
  // 8. 核取方塊代換
  // ==========================================

  // (1) 生理性別
  body.replaceText("{{性別_男}}", gender === "男" ? "■" : "□");
  body.replaceText("{{性別_女}}", gender === "女" ? "■" : "□");

  // (2) 教育狀況（單選、含其他）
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

  // (3) 婚姻狀況（單選、含其他）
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

  // (4) 問題陳述（複選、含其他）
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

  // (5) 資訊來源（複選、含其他）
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
  // 9. 標記表單列（勾「已提供」，沒有該欄就整列反灰）
  // ==========================================
  var providedColIndex = headers.indexOf("已提供") + 1;
  if (providedColIndex > 0) {
    sheet.getRange(row, providedColIndex).setValue(true);
  } else {
    sheet.getRange(row, 1, 1, sheet.getLastColumn()).setBackground("#f3f3f3");
  }

  // ==========================================
  // 10. 註記 EAP 總表與寫入紀錄
  // ==========================================
  // 每日自動／批量製作會自行註記指定列，這裡就略過
  if (!e.skipChecklist) {
    updateYearlyChecklist(
      cleanCompanyName,
      formattedPhone,
      twYear,
      name,
      formattedConsultTime,
      folderLabelForLog,
    );
  }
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
// 每日工作日報表（觸發器：每天 17:00）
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

    var formattedTime =
      time && time.toString().trim() ? time.toString().trim() : "未提供";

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
// 把表單的某一列轉成模擬的提交事件（供每日自動與批量製作使用）
// =========================================================================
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
        namedValues[headerName] = [
          rowValues[i] !== null && rowValues[i] !== undefined
            ? rowValues[i].toString()
            : "",
        ];
      }
    }
  }

  return {
    range: sheet.getRange(row, 1),
    namedValues: namedValues,
  };
}

// =========================================================================
// 試算表上方選單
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
// 將 EAP 總表的「個案」欄補全為全名+稱呼
// =========================================================================
function updateCaseNameInEapSheet(phone, fullName, twYear, gender) {
  try {
    var targetSS = SpreadsheetApp.openById(
      PropertiesService.getScriptProperties().getProperty("EAP_SHEET_ID"),
    );
    var cleanTargetPhone = phone.toString().replace(/['\D]/g, "");

    // 先查諮商年度，找不到再查前一年度
    for (var yOff = 0; yOff <= 1; yOff++) {
      var info = _loadEapYearInfo(targetSS, twYear - yOff);
      if (!info) {
        Logger.log("[updateCase] 找不到工作表：" + (twYear - yOff) + "年");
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
    }

    Logger.log(
      "[updateCase] 已查 " +
        twYear +
        "年、" +
        (twYear - 1) +
        "年，皆查無手機=" +
        cleanTargetPhone,
    );
  } catch (err) {
    Logger.log("[updateCase] 發生錯誤：" + err.message);
  }
}

// =========================================================================
// 共用輔助函式
// =========================================================================

function _findCol(headers, name) {
  return headers.indexOf(name);
}

// 比對「月/日」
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

// 讀取指定民國年的 EAP 分頁；不存在回傳 null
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

// 同一次執行內，每個年度只讀一次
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

  // (2) 緊急聯絡人：保留手寫空間
  body.replaceText("\\{\\{緊急聯絡人姓名\\}\\}", "　　　　　");
  body.replaceText("\\{\\{緊急聯絡人電話\\}\\}", "　　　　　");
  body.replaceText("\\{\\{緊急聯絡人關係\\}\\}", "　　　");

  // (3) 其餘含底線的佔位符（核取方塊）→ □
  body.replaceText("\\{\\{[^}]*_[^}]*\\}\\}", "□");

  // (4) 其餘不含底線的佔位符（文字欄）→ 空字串
  body.replaceText("\\{\\{[^}_]*\\}\\}", "");
}

function _remind(email, subject, message) {
  if (email) MailApp.sendEmail(email, subject, message);
  Logger.log(subject + "\n" + message);
}

// =========================================================================
// 純空白表格
// =========================================================================
function showCompanySelector() {
  var scriptProperties = PropertiesService.getScriptProperties();
  var templateFolderId = scriptProperties.getProperty("TEMPLATE_FOLDER_ID");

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

// 跨公司分頁，找「第一次諮商時間」在指定民國年的最新一筆（不看反灰與已完成）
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
      break; // 本分頁最下面符合的一筆即最新
    }
  }
  return best;
}

function _extractYear(v) {
  if (v instanceof Date) return v.getFullYear();
  var m = String(v).match(/(\d{4})/);
  return m ? parseInt(m[1], 10) : NaN;
}
