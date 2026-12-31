// 只讀取、不寫入：列出「假設今天是某日」時，每日自動流程會處理哪些列
function previewDaily() {
  var today = new Date(2026, 11, 31); // 可改日期；月份從 0 起算（11 = 12月）

  var dow = today.getDay();
  if (dow === 0 || dow === 6) return Logger.log("週末不執行");
  var yearEnd = today.getMonth() === 11 && today.getDate() === 31;
  var last = yearEnd ? 2 : dow === 5 ? 3 : 1;
  while (yearEnd && [0, 6].indexOf(_addDays(today, last).getDay()) !== -1)
    last++;

  var ctx = _openContext();
  for (var offset = 1; offset <= last; offset++) {
    var target = _addDays(today, offset);
    var month = target.getMonth() + 1;
    var day = target.getDate();
    var targetYear = target.getFullYear() - 1911;
    var years = month === 1 ? [targetYear, targetYear - 1] : [targetYear];
    Logger.log(
      "== " + month + "/" + day + "（查分頁：" + years.join("、") + " 年）",
    );

    years.forEach(function (year) {
      var info = _getEapInfoCached(ctx.eapSS, year, ctx.eapCache);
      if (!info) return Logger.log("找不到【" + year + "年】分頁");
      var c = _eapCols(info.headers);
      if (
        c.next === -1 ||
        c.done === -1 ||
        c.filled === -1 ||
        c.company === -1
      ) {
        return Logger.log("【" + info.sheetName + "】缺少必要欄位");
      }
      info.data.forEach(function (row, i) {
        var raw = String(row[c.next]).trim();
        if (!raw || !_matchDate(raw, month, day) || _isDone(row[c.done]))
          return;
        if (/v|給空白|已補交/i.test(String(row[c.filled]))) return;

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
        Logger.log(
          info.sheetName +
            " 第 " +
            (i + 2) +
            " 列 → " +
            (hit
              ? "完整版（" + hit.sheet.getName() + " 第 " + hit.row + " 列）"
              : "空白版"),
        );
      });
    });
  }
}
