// =========================================================================
// 每日自動製作：平日做隔天、週五做六日一、12/31 做到隔年第一個上班日
// =========================================================================
function sendDailyUpcomingCaseReminder() {
  var today = new Date();
  var dow = today.getDay();
  if (dow === 0 || dow === 6) return;

  var yearEnd = today.getMonth() === 11 && today.getDate() === 31;
  var last = yearEnd ? 2 : dow === 5 ? 3 : 1;
  // 12/31：若 1/2 落在週末，一路做到週一
  while (yearEnd && [0, 6].indexOf(_addDays(today, last).getDay()) !== -1)
    last++;

  var ctx = _openContext();
  var successList = [],
    reuseList = [],
    failList = [],
    labels = [];

  for (var offset = 1; offset <= last; offset++) {
    var target = _addDays(today, offset);
    var month = target.getMonth() + 1;
    var day = target.getDate();
    var dateLabel = month + "/" + day;
    var targetYear = target.getFullYear() - 1911;
    labels.push(dateLabel);

    // 依預約日期的年度找分頁；一月的預約也查前一年度分頁
    var years = month === 1 ? [targetYear, targetYear - 1] : [targetYear];

    for (var y = 0; y < years.length; y++) {
      var info = _getEapInfoCached(ctx.eapSS, years[y], ctx.eapCache);
      if (!info) {
        if (y === 0)
          failList.push(dateLabel + "：找不到【" + years[y] + "年】分頁");
        continue;
      }
      var c = _eapCols(info.headers);
      if (
        c.next === -1 ||
        c.done === -1 ||
        c.filled === -1 ||
        c.company === -1
      ) {
        failList.push("【" + info.sheetName + "】缺少必要欄位");
        continue;
      }

      for (var i = 0; i < info.data.length; i++) {
        var row = info.data[i];
        var raw = String(row[c.next]).trim();
        if (!raw || !_matchDate(raw, month, day) || _isDone(row[c.done]))
          continue;

        var filled = String(row[c.filled]);
        if (/v|給空白|已補交/i.test(filled)) continue;

        var label =
          dateLabel + " 【" + info.sheetName + "】第 " + (i + 2) + " 列";
        try {
          var phone =
            c.phone === -1 ? "" : String(row[c.phone]).replace(/['\D]/g, "");
          var hit = phone
            ? _findLatestFormRowByPhoneAndYear(
                ctx.caseSS,
                phone,
                targetYear,
                ctx.formCache,
              )
            : null;
          if (hit) {
            _makeFull(hit, raw, true);
            info.sheet.getRange(i + 2, c.filled + 1).setValue("V(請留意次數)");
            reuseList.push(
              label + "：" + hit.sheet.getName() + " 第 " + hit.row + " 列資料",
            );
          } else {
            var made = _makeBlank(ctx, row, c, targetYear, dateLabel);
            info.sheet.getRange(i + 2, c.filled + 1).setValue("給空白(系統)");
            successList.push(label + " → " + made);
          }
        } catch (err) {
          failList.push(label + "：製作失敗 - " + err.message);
        }
      }
    }
  }

  var section = function (title, list) {
    return (
      title +
      "（共 " +
      list.length +
      " 筆）：\n" +
      (list.length ? "• " + list.join("\n• ") : "（無）") +
      "\n\n"
    );
  };
  var props = PropertiesService.getScriptProperties();
  _remind(
    props.getProperty("SUMMARY_EMAILS") || props.getProperty("ALERT_EMAIL"),
    "【自動化系統】諮商表格製作結果（" + labels.join("、") + "）",
    section("🔁 完整版（請留意次數）", reuseList) +
      section("✅ 空白版（查無該年度表單資料）", successList) +
      section("⚠️ 失敗事項", failList),
  );
}

// =========================================================================
// 批量製作：依「預約日期的年度」找表單資料，不是依執行當天
// =========================================================================
function batchSearchAndGenerateWord() {
  _runBatch(false);
}

function batchSearchAndGenerateAllWord() {
  _runBatch(true);
}

function _runBatch(allowBlank) {
  var ui = SpreadsheetApp.getUi();
  var ctx = _openContext();
  var sheet = ctx.caseSS.getSheetByName("批量製作資料");
  if (!sheet || sheet.getLastRow() < 2) {
    ui.alert("請先建立【批量製作資料】分頁，並在 A 欄輸入手機號碼。");
    return;
  }

  var today = new Date();
  var thisYear = today.getFullYear() - 1911;
  var phones = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();

  for (var s = 0; s < phones.length; s++) {
    var phone = String(phones[s][0]).replace(/['\D]/g, "");
    if (!phone) continue;
    var result = "";
    var shown = "—";

    try {
      var appt = _findAppointment(ctx, phone, today);
      var dated = appt && appt.date;
      var year = dated ? appt.date.getFullYear() - 1911 : thisYear;
      var hit = null;
      // 查不到預約日期且現在是 12 月：先看有沒有隔年度的表單
      if (!dated && today.getMonth() === 11) {
        hit = _findLatestFormRowByPhoneAndYear(
          ctx.caseSS,
          phone,
          thisYear + 1,
          ctx.formCache,
        );
      }
      if (!hit)
        hit = _findLatestFormRowByPhoneAndYear(
          ctx.caseSS,
          phone,
          year,
          ctx.formCache,
        );

      if (hit) {
        _makeFull(hit, dated ? appt.raw : "", !!dated);
        if (dated && appt.cols.filled !== -1) {
          var cell = appt.info.sheet.getRange(
            appt.rowIndex,
            appt.cols.filled + 1,
          );
          cell.setValue(
            String(cell.getValue()).indexOf("給空白") !== -1
              ? "已補交(系統)"
              : "V(系統)",
          );
        }
        var nameCol = hit.headers.indexOf("姓名");
        result =
          "✅ 已製作：" +
          hit.sheet.getName() +
          " " +
          (nameCol === -1
            ? ""
            : hit.sheet.getRange(hit.row, nameCol + 1).getValue());
        shown = dated
          ? appt.raw
          : hit.sheet
              .getRange(hit.row, hit.headers.indexOf("第一次諮商時間") + 1)
              .getValue();
      } else if (allowBlank && appt) {
        var folder = dated
          ? appt.date.getMonth() + 1 + "/" + appt.date.getDate()
          : today.getMonth() + 1 + "/" + today.getDate();
        result =
          "✅ 已製作空白版：" +
          _makeBlank(ctx, appt.row, appt.cols, year, folder);
        if (appt.cols.filled !== -1) {
          appt.info.sheet
            .getRange(appt.rowIndex, appt.cols.filled + 1)
            .setValue("給空白(系統)");
        }
        shown = appt.raw || "—";
      } else {
        result = "❌ 查無 " + year + " 年度表單資料";
      }
    } catch (err) {
      result = "⚠️ 製作失敗：" + err.message;
    }

    sheet.getRange(s + 2, 2, 1, 3).setValues([[result, new Date(), shown]]);
  }
  ui.alert("🎉 批量製作已執行完畢！");
}

// =========================================================================
// 製作完成後註記 EAP 總表（諮商年度分頁；一月再查前一年度）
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
  var ss = SpreadsheetApp.openById(props.getProperty("EAP_SHEET_ID"));
  var clean = String(phone).replace(/['\D]/g, "");
  var years = /^1\//.test(String(consultTimeDisplay))
    ? [twYear, twYear - 1]
    : [twYear];

  for (var y = 0; y < years.length; y++) {
    var info = _loadEapYearInfo(ss, years[y]);
    if (!info) continue;
    var c = _eapCols(info.headers);
    if (c.done === -1 || c.phone === -1 || c.filled === -1) continue;

    // 第一輪找「已完成」未勾選；第二輪找「給空白」
    for (var round = 1; round <= 2; round++) {
      for (var i = info.data.length - 1; i >= 0; i--) {
        var row = info.data[i];
        if (String(row[c.phone]).replace(/['\D]/g, "") !== clean) continue;
        var ok =
          round === 1
            ? row[c.done] === false
            : String(row[c.filled]).indexOf("給空白") !== -1;
        if (!ok) continue;
        info.sheet
          .getRange(i + 2, c.filled + 1)
          .setValue(round === 1 ? "V(系統)" : "已補交(系統)");
        return;
      }
    }
  }

  var msg =
    "找不到EAP聯絡總表中對應之登記紀錄（已查 " + years.join("、") + " 年分頁）";
  logStatus(company, name, "失敗", msg, phone, consultTimeDisplay, folderLabel);
  _remind(
    props.getProperty("ALERT_EMAIL"),
    "【自動化系統通知】EAP聯絡總表查無可註記之個案",
    msg +
      "\n個案：" +
      name +
      "\n手機：" +
      phone +
      "\n來談時間：" +
      consultTimeDisplay +
      "\n資料夾：" +
      folderLabel +
      "\nWord 檔已製作，請人工核對。",
  );
}

// =========================================================================
// 輔助函式
// =========================================================================
function _addDays(date, n) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate() + n);
}

function _isDone(v) {
  return v === true || String(v).toLowerCase() === "true";
}

function _eapCols(h) {
  return {
    next: h.indexOf("下次約的日期"),
    done: h.indexOf("已完成"),
    filled: h.indexOf("表格已填"),
    company: h.indexOf("公司"),
    caseName: h.indexOf("個案"),
    firm: h.indexOf("地點"),
    phone: _findPhoneCol(h),
  };
}

function _openContext() {
  var props = PropertiesService.getScriptProperties();
  return {
    eapSS: SpreadsheetApp.openById(props.getProperty("EAP_SHEET_ID")),
    caseSS: SpreadsheetApp.getActiveSpreadsheet(),
    templates: DriveApp.getFolderById(props.getProperty("TEMPLATE_FOLDER_ID")),
    target: DriveApp.getFolderById(props.getProperty("TARGET_FOLDER_ID")),
    eapCache: {},
    formCache: {},
  };
}

function _makeFull(hit, overrideTime, skipChecklist) {
  var mock = createMockEvent(hit.sheet, hit.row, hit.headers);
  if (overrideTime) mock.overrideConsultTime = overrideTime;
  mock.skipChecklist = skipChecklist; // 由呼叫端註記正確的那一列
  var res = onFormSubmitTrigger_(mock);
  if (!res || !res.ok) throw new Error(res && res.msg ? res.msg : "未知原因");
}

function _makeBlank(ctx, row, c, twYear, folderName) {
  var company =
    c.company === -1 ? "" : String(row[c.company]).replace(/親屬/g, "").trim();
  if (!company) throw new Error("公司欄空白");
  var template = _findTemplateByCompany(ctx.templates, company);
  if (!template) throw new Error("找不到【" + company + "】範本");

  var caseName =
    (c.caseName === -1 ? "" : String(row[c.caseName]).trim()) || "未知個案";
  var firm = c.firm === -1 ? "" : String(row[c.firm]).trim();
  var fileName = twYear + company + "諮商表格(" + caseName + ")" + firm + "-空";

  var file = template.makeCopy(
    fileName,
    _getOrCreateSubFolder(ctx.target, folderName),
  );
  var doc = DocumentApp.openById(file.getId());
  _replaceAllPlaceholdersWithBlank(doc.getBody());
  doc.saveAndClose();
  return fileName;
}

// 「月/日」沒有年份：取離今天最近的那一年
function _inferDate(raw, today) {
  var m = String(raw)
    .replace(/\s+/g, "")
    .match(/^(\d{1,2})\/(\d{1,2})/);
  if (!m) return null;
  var best = null;
  for (var d = -1; d <= 1; d++) {
    var x = new Date(today.getFullYear() + d, m[1] - 1, Number(m[2]));
    if (!best || Math.abs(x - today) < Math.abs(best - today)) best = x;
  }
  return best;
}

// 找該手機「未完成」的最近預約：優先今天以後最早的一筆，否則最近過去的一筆
function _findAppointment(ctx, phone, today) {
  var thisYear = today.getFullYear() - 1911;
  var years = [thisYear, thisYear + 1];
  if (today.getMonth() === 0) years.unshift(thisYear - 1);
  var start = _addDays(today, 0);
  var future = null,
    past = null,
    fallback = null;

  years.forEach(function (year) {
    var info = _getEapInfoCached(ctx.eapSS, year, ctx.eapCache);
    if (!info) return;
    var c = _eapCols(info.headers);
    if (c.phone === -1) return;

    info.data.forEach(function (row, i) {
      if (String(row[c.phone]).replace(/['\D]/g, "") !== phone) return;
      var raw = c.next === -1 ? "" : String(row[c.next]).trim();
      var item = {
        info: info,
        cols: c,
        row: row,
        rowIndex: i + 2,
        raw: raw,
        date: null,
      };
      fallback = item;
      if (c.done !== -1 && _isDone(row[c.done])) return;

      var date = _inferDate(raw, today);
      if (!date) return;
      if (year > thisYear) date.setFullYear(year + 1911);
      item.date = date;
      if (date >= start) {
        if (!future || date < future.date) future = item;
      } else if (!past || date > past.date) {
        past = item;
      }
    });
  });
  return future || past || fallback;
}
