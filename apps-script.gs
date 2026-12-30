/**
 * パース精算 - 支払い追加用 Apps Script
 *
 * 使い方（デプロイ手順の詳細は SETUP.md）:
 *   スプレッドシートの「拡張機能 → Apps Script」にこのコードを貼り付け、
 *   「デプロイ → 新しいデプロイ → ウェブアプリ」で
 *   実行ユーザー: 自分 / アクセスできるユーザー: 全員 としてデプロイし、
 *   表示されたウェブアプリURLをアプリ側（index.html の APPS_SCRIPT_URL）に設定する。
 *
 * 動作:
 *   - doPost で JSON {date, desc, amount, payer, split[], note} を受け取る
 *   - シート1のデータ行（日付行）の直後、集計ブロックの前に1行挿入して書き込む
 *   - 集計ブロック（立て替え/負担/差額/誰が誰に払うか）を全データから再構築する
 *     （既存の集計の重複行や固定範囲の数式もこれで正しくなる）
 *
 * 乱用防止:
 *   - 家族名・金額・日付・文字数を厳密に検証する
 *   - LockService で同時書き込みを直列化する
 *   - 公開コードに秘密トークンは置けないため、URLを知る人は誰でも追加できる。
 *     URLは家族内だけで共有すること。荒らされたらデプロイを削除すれば止まる。
 */

var FAMILIES = ["渡辺家", "千葉家", "長谷川家", "田中家"];
var MAX_AMOUNT = 10000; // AUD。これを超える入力は弾く

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var data = JSON.parse(e.postData.contents);
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (data.action === "delete" || data.action === "update") {
      var ov = validate_(data.original);
      if (ov.error) return json_({ ok: false, error: "元のレコードが不正です" });
      var row = findRecordRow_(sheet, ov);
      if (row < 0) return json_({ ok: false, error: "対象レコードが見つかりません（シートが更新された可能性があります）" });
      if (data.action === "delete") {
        sheet.deleteRow(row);
      } else {
        var nv = validate_(data.record);
        if (nv.error) return json_({ ok: false, error: nv.error });
        sheet.getRange(row, 1, 1, 7).setValues([[
          nv.date, nv.desc, nv.amount, nv.payer, nv.split.join(","),
          nv.amount / nv.split.length, nv.note
        ]]);
        sheet.getRange(row, 1).setNumberFormat("yyyy-mm-dd");
        sheet.getRange(row, 3).setNumberFormat("0.00");
        sheet.getRange(row, 6).setNumberFormat("0.00");
      }
      rebuildSummary_(sheet);
      return json_({ ok: true });
    }
    var v = validate_(data);
    if (v.error) return json_({ ok: false, error: v.error });

    var insertRow = findInsertRow_(sheet);
    sheet.insertRowsBefore(insertRow, 1);
    sheet.getRange(insertRow, 1, 1, 7).setValues([[
      v.date, v.desc, v.amount, v.payer, v.split.join(","),
      v.amount / v.split.length, v.note
    ]]);
    sheet.getRange(insertRow, 1).setNumberFormat("yyyy-mm-dd");
    sheet.getRange(insertRow, 3).setNumberFormat("0.00");
    sheet.getRange(insertRow, 6).setNumberFormat("0.00");

    rebuildSummary_(sheet);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}


// 元レコードと一致するデータ行を探す（日付・内容・金額・支払い・割り勘・備考で照合）
function findRecordRow_(sheet, ov) {
  var end = findInsertRow_(sheet) - 1;
  if (end < 2) return -1;
  var rows = sheet.getRange(2, 1, end - 1, 7).getValues();
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var d = r[0];
    if (!(d instanceof Date)) continue;
    if (d.getFullYear() !== ov.date.getFullYear() || d.getMonth() !== ov.date.getMonth() ||
        d.getDate() !== ov.date.getDate()) continue;
    if (String(r[1]).trim() !== ov.desc) continue;
    if (Math.round(Number(r[2]) * 100) !== Math.round(ov.amount * 100)) continue;
    if (String(r[3]).trim() !== ov.payer) continue;
    var split = String(r[4]).split(",").map(function (x) { return x.trim(); }).sort().join(",");
    if (split !== ov.split.slice().sort().join(",")) continue;
    if (String(r[6] || "").trim() !== ov.note) continue;
    return i + 2;
  }
  return -1;
}

// 動作確認用（ブラウザでURLを開くと表示される）
function doGet() {
  return json_({ ok: true, message: "パース精算 Apps Script は動作中です" });
}

function validate_(d) {
  if (!d || typeof d !== "object") return { error: "不正なデータです" };
  var dateStr = String(d.date || "");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) return { error: "日付が不正です" };
  var parts = dateStr.split("-").map(Number);
  var date = new Date(parts[0], parts[1] - 1, parts[2]);
  if (isNaN(date.getTime()) || date.getFullYear() !== parts[0] ||
      date.getMonth() !== parts[1] - 1 || date.getDate() !== parts[2]) {
    return { error: "日付が不正です" };
  }
  var desc = String(d.desc || "").trim();
  if (!desc || desc.length > 100) return { error: "内容を入力してください（100文字以内）" };
  var amount = Number(d.amount);
  if (!isFinite(amount) || amount <= 0 || amount > MAX_AMOUNT) {
    return { error: "金額が不正です（0より大きく " + MAX_AMOUNT + " AUD以下）" };
  }
  amount = Math.round(amount * 100) / 100;
  if (FAMILIES.indexOf(d.payer) < 0) return { error: "支払った家族が不正です" };
  if (!Array.isArray(d.split) || d.split.length === 0) {
    return { error: "割り勘に参加する家族を選んでください" };
  }
  var split = [];
  for (var i = 0; i < d.split.length; i++) {
    if (FAMILIES.indexOf(d.split[i]) < 0) return { error: "割り勘家族が不正です" };
    if (split.indexOf(d.split[i]) < 0) split.push(d.split[i]);
  }
  var note = String(d.note || "").trim();
  if (note.length > 200) return { error: "備考は200文字以内にしてください" };
  return { date: date, desc: desc, amount: amount, payer: d.payer, split: split, note: note };
}

// データ行（A列が日付）の最後の次の行 = 集計ブロックの前に挿入する位置
function findInsertRow_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return 2;
  var colA = sheet.getRange(2, 1, last - 1, 1).getValues();
  var row = 2;
  for (var i = 0; i < colA.length; i++) {
    var v = colA[i][0];
    if (v instanceof Date && !isNaN(v.getTime())) {
      row = i + 3; // この日付行の次
    } else if (String(v).trim() !== "") {
      break; // 集計ブロック等に到達
    }
  }
  return row;
}

// 集計ブロックをデータ行の下に作り直す
function rebuildSummary_(sheet) {
  var dataEnd = findInsertRow_(sheet) - 1; // 最後のデータ行
  // 既存の集計ブロック（データ行より下）を消す
  var last = sheet.getLastRow();
  if (last > dataEnd) {
    sheet.getRange(dataEnd + 1, 1, last - dataEnd, 7).clearContent();
  }
  var rows = sheet.getRange(2, 1, Math.max(dataEnd - 1, 0), 7).getValues();
  var paid = {}, burden = {};
  FAMILIES.forEach(function (f) { paid[f] = 0; burden[f] = 0; });
  rows.forEach(function (r) {
    var amount = Number(r[2]);
    var payer = String(r[3]).trim();
    var split = String(r[4]).split(",").map(function (s) { return s.trim(); })
      .filter(function (s) { return FAMILIES.indexOf(s) >= 0; });
    if (!isFinite(amount) || amount <= 0 || FAMILIES.indexOf(payer) < 0 || !split.length) return;
    paid[payer] += amount;
    split.forEach(function (f) { burden[f] += amount / split.length; });
  });

  var out = [[], ["精算サマリー（誰が誰にいくら払うか）"],
             ["家族", "立て替え合計 (AUD)", "負担合計 (AUD)", "差額 (AUD)"]];
  FAMILIES.forEach(function (f) {
    out.push([f, round2_(paid[f]), round2_(burden[f]), round2_(paid[f] - burden[f])]);
  });
  // 送金最小化
  var debtors = FAMILIES.filter(function (f) { return paid[f] - burden[f] < -0.005; })
    .map(function (f) { return { n: f, v: burden[f] - paid[f] }; });
  var creditors = FAMILIES.filter(function (f) { return paid[f] - burden[f] > 0.005; })
    .map(function (f) { return { n: f, v: paid[f] - burden[f] }; });
  var i = 0, j = 0;
  while (i < debtors.length && j < creditors.length) {
    var pay = Math.min(debtors[i].v, creditors[j].v);
    if (pay > 0.005) out.push([debtors[i].n + " → " + creditors[j].n, round2_(pay)]);
    debtors[i].v -= pay; creditors[j].v -= pay;
    if (debtors[i].v <= 0.005) i++;
    if (creditors[j].v <= 0.005) j++;
  }
  sheet.getRange(dataEnd + 1, 1, out.length, 4).setValues(
    out.map(function (r) { while (r.length < 4) r.push(""); return r; }));
}

function round2_(v) { return Math.round(v * 100) / 100; }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
