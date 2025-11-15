/**
 * Unified Google Apps Script entry point.
 * - Form slot management + CRM sync (original: Vetty LP フォーム回答内容・日時候補リスト - slots.gs)
 * - Calendar availability generator (original: 日程調整スクリプト.gs)
 */

// ===== Form slot management & CRM sync =====

function updateFormSlots() { 
  // === 参照元シート ===
  const sheetName = 'slots';  // ←従来どおり
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) {
    console.error('指定したシート名が見つかりません。');
    return;
  }

  // 表示形式のまま取得（従来どおり）
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length < 2) {
    console.warn('データ行が存在しません。');
    return;
  }

  // === 選択肢生成（1回だけ） ===
  const options30 = [];
  const options60 = [];
  for (let i = 1; i < values.length; i++) {
    const date = values[i][0];    // 「日付」列
    const time = values[i][1];    // 「時間帯」列
    const label = values[i][2];   // 「枠」列 (30 または 60)
    if (!date || !time || !label) continue;

    if (label === '30' || label === '30分') {
      options30.push(`${date} ${time}`);
    }
    if (label === '60' || label === '60分') {
      options60.push(`${date} ${time}`);
    }
  }

  // === 反映対象フォーム ===
  const formIds = (CONFIG.FORM_IDS && CONFIG.FORM_IDS.length)
    ? CONFIG.FORM_IDS.slice()
    : [CONFIG.FORM_ID];

  // === 各フォームへ同じ選択肢を反映 ===
  formIds.forEach(formId => {
    try {
      const form = FormApp.openById(formId);
      const items = form.getItems();  // 従来ロジックを踏襲
      items.forEach(item => {
        if (item.getType() !== FormApp.ItemType.MULTIPLE_CHOICE) return;
        const title = item.getTitle();
        if (title.indexOf('30分') !== -1) {
          item.asMultipleChoiceItem().setChoiceValues(options30);
        }
        if (title.indexOf('60分') !== -1) {
          item.asMultipleChoiceItem().setChoiceValues(options60);
        }
      });
    } catch (err) {
      console.error(`フォーム更新に失敗しました: ${formId}`, err);
    }
  });
}


/** ====== 設定 ====== **/
const CONFIG = {
  // ▼追加：複数フォーム対応（先頭は既存の FORM_ID と同じでもOK）
  FORM_IDS: [
    '1oMj5m419zQrfvyiiQOwakm8zTSdfbffUgmyE9kHZNB8', // form1
    '1tPc5noM6998lPHGLxbkXo9bMSL0iwqehbT2GkLQfvc4'  // form2
  ],

  // 既存：互換目的で残しておきます（コード内では FORM_IDS を優先使用）
  FORM_ID: '1oMj5m419zQrfvyiiQOwakm8zTSdfbffUgmyE9kHZNB8',

  SHEET_ID: '1zUKuEMYHwDmJbpkUNAWsJM52Vr8BYLR33gFd0ijO0OM',
  SHEET_NAME: 'slots',
  DURATION_TITLE: 'オンラインデモ時間のご希望をお選びください。',
  DATETIME_Q30_TITLE: '希望日時（30分枠）',
  DATETIME_Q60_TITLE: '希望日時（60分枠）',
  DELETE_ROW_ON_BOOK: true,
  STATUS_HEADER: '状態',
  STATUS_BOOKED_VALUE: '予約済'
};

/**
 * （初回だけ）この関数を実行してトリガーを作成
 * - 5分おきの選択肢更新
 * - フォーム送信時トリガー
 */
function installTriggers() {
  // 既存の同名トリガーを削除（重複防止）
  ScriptApp.getProjectTriggers().forEach(t => {
    const f = t.getHandlerFunction();
    if (f === 'handleFormSubmit' || f === 'refreshFormChoices' || f === 'runDailySlotsUpdate') {
      ScriptApp.deleteTrigger(t);
    }
  });

  // 5分おきに選択肢を再生成（従来どおり）
  ScriptApp.newTrigger('refreshFormChoices')
    .timeBased()
    .everyMinutes(5)
    .create();

  // 毎日21:00に枠生成→フォーム更新を実行
  ScriptApp.newTrigger('runDailySlotsUpdate')
    .timeBased()
    .atHour(21)
    .everyDays(1)
    .create();

  // ▼複数フォーム対応：回答先スプレッドシートIDを一意セットで集約
  const formIds = (CONFIG.FORM_IDS && CONFIG.FORM_IDS.length)
    ? CONFIG.FORM_IDS.slice()
    : [CONFIG.FORM_ID];

  const destSheetIdSet = new Set();
  formIds.forEach(fid => {
    const form = FormApp.openById(fid);
    const respSheetId = form.getDestinationId();
    if (!respSheetId) {
      throw new Error(`フォーム(${fid})が回答先スプレッドシートにリンクされていません。フォーム編集画面「回答」→「スプレッドシートにリンク」を実施してください。`);
    }
    destSheetIdSet.add(respSheetId);
  });

  // 回答先ごとに1つだけ onFormSubmit トリガーを作成（重複防止）
  destSheetIdSet.forEach(respSheetId => {
    ScriptApp.newTrigger('handleFormSubmit')
      .forSpreadsheet(respSheetId) // ← フォームではなく「回答先シート」に紐づける
      .onFormSubmit()
      .create();
  });
}



/** 既存の updateFormSlots() を呼ぶだけのラッパー（無ければ中身を自分の更新処理に置換） */
function refreshFormChoices() {
  if (typeof updateFormSlots === 'function') {
    updateFormSlots();
  }
}

/** 空き枠生成→フォーム再読込を日次で実行 */
function runDailySlotsUpdate() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30 * 1000);
  try {
    const count = generateAvailabilitySlots();
    refreshFormChoices();
    console.log(`runDailySlotsUpdate: generated ${count} slots and refreshed form choices.`);
  } finally {
    lock.releaseLock();
  }
}

/** フォーム送信時：選ばれた枠をスプシから除去/予約済みにして、フォーム選択肢を更新 */
function handleFormSubmit(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30 * 1000); // 同時送信の競合回避

  try {
    // 回答の取り出し
    const durationAns = getAns_(e, CONFIG.DURATION_TITLE);              // "30分" or "60分" など
    const durationMin = toMinutes_(durationAns);                         // 30 or 60（数字化）
    const is60 = durationMin === 60;
    const dtTitle = is60 ? CONFIG.DATETIME_Q60_TITLE : CONFIG.DATETIME_Q30_TITLE;
    const picked = getAns_(e, dtTitle);                                  // 例: "2025/09/02 14:00-14:30"

    if (!durationMin || !picked) {
      console.warn('必須回答が取得できませんでした:', { durationAns, picked });
      // 最低限、選択肢更新は走らせておく
      refreshFormChoices();
      return;
    }

    // スロット除去（または予約済みに変更）
    const ok = bookAndRemoveSlot_(picked, durationMin);
    if (!ok) {
      console.warn('対象スロットが見つからない/既に処理済み:', picked, durationMin);
      // ここで管理者宛てメール通知など入れてもOK
    }

    // 直後にフォーム選択肢を再生成
    refreshFormChoices();
  } finally {
    lock.releaseLock();
  }
}

/** e.namedValues から単一回答を安全に取り出す */
function getAns_(e, title) {
  const v = e && e.namedValues && e.namedValues[title];
  if (!v || !v.length) return '';
  return (v[0] || '').toString().trim();
}

/** "30分"や"60"などから数値(30/60)を抽出 */
function toMinutes_(s) {
  if (!s) return 0;
  const m = String(s).match(/\d+/);
  return m ? parseInt(m[0], 10) : 0;
}

/**
 * pickedLabel: "YYYY/MM/DD HH:MM-HH:MM" の想定（updateFormSlots()が「日付 + 空白 + 時間帯」で作った表示）
 * durationMin: 30 or 60
 *   シートの「日付」「時間帯」「枠(30/60)」で一致する行を 1件だけ処理
 */
function bookAndRemoveSlot_(pickedLabel, durationMin) {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  const sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  const vals = sh.getDataRange().getDisplayValues();
  if (vals.length < 2) return false;

  const header = vals[0];
  const idxDate = findCol_(header, ['日付','date','Date']);
  const idxTime = findCol_(header, ['時間帯','時間','time','Time']);
  const idxDur  = findCol_(header, ['枠','枠（分）','duration','分']);

  if (idxDate < 0 || idxTime < 0 || idxDur < 0) {
    console.error('ヘッダが見つかりません（期待: 日付/時間帯/枠）');
    return false;
  }

  for (let r = 1; r < vals.length; r++) {
    const label = `${vals[r][idxDate]} ${vals[r][idxTime]}`.trim();
    const dur = toMinutes_(vals[r][idxDur]);
    if (label === pickedLabel && dur === durationMin) {
      if (CONFIG.DELETE_ROW_ON_BOOK) {
        sh.deleteRow(r + 1); // +1 はヘッダ分
      } else {
        // ステータス運用（列が無ければ作る）
        let idxStatus = header.indexOf(CONFIG.STATUS_HEADER);
        if (idxStatus < 0) {
          sh.insertColumnAfter(header.length);
          sh.getRange(1, header.length + 1).setValue(CONFIG.STATUS_HEADER);
          idxStatus = header.length; // 0-based
        }
        sh.getRange(r + 1, idxStatus + 1).setValue(CONFIG.STATUS_BOOKED_VALUE);
      }
      return true;
    }
  }
  return false;
}

/** 見出し配列から候補名のいずれかに一致する列インデックス(0-based)を返す */
function findCol_(headerRow, candidates) {
  const lc = headerRow.map(h => String(h).trim().toLowerCase());
  for (const c of candidates) {
    const i = lc.indexOf(String(c).toLowerCase());
    if (i >= 0) return i;
  }
  return -1;
}

/** 過去日の枠を自動削除 */
function deletePastDates() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("slots");
  const lastRow = sheet.getLastRow();
  const today = new Date();
  today.setHours(0,0,0,0); // 時間をリセット（比較用）

  // データ範囲を取得（ヘッダー除く）
  const values = sheet.getRange(2, 1, lastRow - 1, 3).getValues();

  let rowsToDelete = [];
  values.forEach((row, i) => {
    const dateCell = row[0];
    if (dateCell instanceof Date) {
      let cellDate = new Date(dateCell);
      cellDate.setHours(0,0,0,0);
      if (cellDate < today) {
        rowsToDelete.push(i + 2); // 実際のシート上の行番号（2行目以降）
      }
    }
  });

  // 後ろから削除しないと行がずれるので逆順で削除
  rowsToDelete.reverse().forEach(r => {
    sheet.deleteRow(r);
  });
}

/** フォーム送信時にメールを送る */ 
function sendEmailOnFormSubmit(e) {
  var recipients = "motokiaoki@motocle.com, motocle11@gmail.com, mtk.aoki@gmail.com";
  var subject = "【Vetty】 ✨LPからお問い合わせ！";

  var body = "新しい回答があります。\n\n";
  for (var key in e.namedValues) {
    body += e.namedValues[key].join(", ") + "\n";
  }

  // GmailApp → MailApp に変更
  MailApp.sendEmail(recipients, subject, body);
}

/** 動物病院検索 */
function searchAnimalHospital() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const values = sheet.getRange('A4:A8').getValues()
    .flat()
    .filter(v => v !== '');
  const query = encodeURIComponent(values.join(' '));
  const url = 'https://www.google.com/search?q=' + query;

  const html = HtmlService.createHtmlOutput(
    `<script>window.open("${url}", "_blank");google.script.host.close();</script>`
  ).setWidth(100).setHeight(50);
  SpreadsheetApp.getUi().showModalDialog(html, '検索を実行中…');
}

/** メールテンプレートカスタマイズ */
function fillEmailTemplate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const emailSheet = ss.getSheetByName("email");
  const templateSheet = ss.getSheetByName("email-template");

  // email シートの選択値（B2にあるケース名）
  const selectedCase = emailSheet.getRange("B2").getValue();
  if (!selectedCase) return;

  // テンプレートシートからタイトルと本文を取得
  const templates = templateSheet.getRange("A2:C").getValues();
  let title = "";
  let body = "";
  for (let i = 0; i < templates.length; i++) {
    if (templates[i][0] == selectedCase) {
      title = templates[i][1];
      body = templates[i][2];
      break;
    }
  }

  // emailシートのA列の値をマッピング
  const lastRow = emailSheet.getLastRow();
  const valuesA = emailSheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();

  // タイトルと本文内の {A3}, {A4} などを置換
  valuesA.forEach((val, idx) => {
    const placeholder = `{A${idx + 2}}`; // A列2行目が {A2}
    title = title.replaceAll(placeholder, val);
    body = body.replaceAll(placeholder, val);
  });

  // 出力
  emailSheet.getRange("B3").setValue(title);
  emailSheet.getRange("B4").setValue(body);
}

/** クリア */
function clearEmailSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("email"); // シート名は実際のものに合わせてください

  // まず対象セルをクリア
  const targets = ["A1", "B2", "B3", "B4"];
  targets.forEach(cell => {
    sheet.getRange(cell).clearContent();
  });

  // B3セルに文字列を再設定
  sheet.getRange("B2").setValue("メールテンプレを選択");
}


/*** =========================
 *  📦 ConfigList（ここだけ編集）
 *  ========================= */
const ConfigList = {
  targetSheet: 'List',     // 転記先シート名
  headerRow: 1,            // ヘッダー行番号（List）
  keyField: '日時',         // List 側で重複判定に使う列ヘッダー名（必ず LIST_LAYOUT に含める）
  // List の列順とヘッダー名（ここで List のレイアウトを決める）
  LIST_LAYOUT: ['日時', '病院名', '担当者', 'メール', '電話', '打合せ希望日時 60' , '打合せ希望日時 30' , 'Info 1' , 'Info 2' , 'Info 3' , 'Info 4' , 'Info 5' , 'Info 6' , 'Info 7' , 'Info 8' , 'Info 9' , 'Info 10' , 'Info 11' , 'Info 12' , 'Info 13' , 'Info 14' , 'Info 15' , 'Info 16' , 'Info 17' , 'Info 18' , 'Info 19' ],

  // 元シートごとの設定
  SOURCES: {
    LP: {
      sheetName: 'LP',
      startRow: 2,         // データ開始行（LP）
      keyCol: 'A',         // LP 側のキー列（日時）
      // 「List のヘッダー名」: 「LPの列記号」 を対応付け
      columns: {
        '日時': 'A',       // ★必須（keyField と一致推奨）
        '病院名': 'C',
        '担当者': 'D',
        'メール': 'B',
        '電話': 'F',
        '打合せ希望日時 60': 'T',
        '打合せ希望日時 30': 'S',
        'Info 1': 'E',
        'Info 2': 'G',
        'Info 3': 'H',
        'Info 4': 'I',
        'Info 5': 'J',
        'Info 6': 'K',
        'Info 7': 'L',
        'Info 8': 'M',
        'Info 9': 'N',
        'Info 10': 'O',
        'Info 11': 'P',
        'Info 12': 'Q',
        'Info 13': 'R',
        'Info 14': 'U',
        'Info 15': 'V',
        'Info 16': 'W',
        'Info 17': 'X',
        'Info 18': 'Y',
        'Info 19': 'Z',
        'Info 20': 'AA',
        'Info 21': 'AB',
        'Info 22': 'AC',
        'Info 23': 'AD',
        'Info 24': 'AE',
        'Info 25': 'AF',
        'Info 26': 'AG'
      }
    },
    cygni: {
      sheetName: 'cygni',
      startRow: 4,         // データ開始行（cygni）
      keyCol: 'C',         // cygni 側のキー列（日時）
      // 「List のヘッダー名」: 「cygniの列記号」 を対応付け
      columns: {
        '日時': 'C',       // ★必須（keyField と一致推奨）
        '病院名': 'I',
        '担当者': 'M',
        'メール': 'L',
        '電話': 'K',
        '打合せ希望日時 60': 'U',
        'Info 1': 'J',
        'Info 2': 'E',
        'Info 3': 'F',
        'Info 4': 'G',
        'Info 5': 'O',
        'Info 6': 'Q',
        'Info 7': 'R'
      }
    },
    meeting: {
      sheetName: 'meeting',
      startRow: 2,         // データ開始行
      keyCol: 'A',         // キー列（日時）
      columns: {
        '日時': 'A',       // ★必須（keyField と一致推奨）
        '病院名': 'C',
        '担当者': 'D',
        'メール': 'B',
        '打合せ希望日時 60': 'E',
        'Info 1': 'F',
        'Info 2': 'G'
      }
    }
  },

  // 上級者向けオプション
  ensureHeader: true,           // true: List のヘッダーを LIST_LAYOUT に揃える（存在しない場合は作成）
  scopedKeyBySource: false,     // true にするとキーを「シート名:日時」で管理（衝突保険）
  logSheetName: null            // ログを別シートに書きたければシート名を指定（nullで無効）
};

/*** =========================
 * 実行関数
 * ========================= */

// 増分同期（トリガーはこれを定期実行）
function sync() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const list = ensureListSheet_(ss);
  validateMapping_();

  const keyColIndexInList = ConfigList.LIST_LAYOUT.indexOf(ConfigList.keyField) + 1;
  if (keyColIndexInList <= 0) throw new Error('ConfigList.keyField が LIST_LAYOUT に含まれていません。');

  // 既存キーを読み込み（List）
  const existingKeySet = loadExistingKeys_(list, keyColIndexInList);

  const ctx = createSyncContext_();

  // 各ソースを処理
  let appendTotal = 0;
  for (const sourceName of Object.keys(ConfigList.SOURCES)) {
    const appended = appendFromSource_(ss, list, sourceName, existingKeySet, keyColIndexInList, {}, ctx);
    appendTotal += appended;
  }

  persistSyncContext_(ctx);

  if (ConfigList.logSheetName) {
    log_(ss, `sync done: appended ${appendTotal} rows`);
  }
}

// フル再構築（List のデータ部をクリアして全量再投入）
function rebuildList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const list = ensureListSheet_(ss, { resetBody: true });

  // 進捗ポインタをリセット
  const props = PropertiesService.getScriptProperties();
  Object.keys(ConfigList.SOURCES).forEach(name => props.deleteProperty(propKey_(name)));

  // 既存キー（空のはず）を用意
  const keyColIndexInList = ConfigList.LIST_LAYOUT.indexOf(ConfigList.keyField) + 1;
  const existingKeySet = loadExistingKeys_(list, keyColIndexInList);

  const ctx = createSyncContext_({ resetPreferred: true });

  let appendTotal = 0;
  for (const sourceName of Object.keys(ConfigList.SOURCES)) {
    const appended = appendFromSource_(ss, list, sourceName, existingKeySet, keyColIndexInList, { fullScan: true }, ctx);
    appendTotal += appended;
  }
  persistSyncContext_(ctx);
  if (ConfigList.logSheetName) log_(ss, `rebuild done: appended ${appendTotal} rows`);
}

/*** =========================
 * 内部ロジック
 * ========================= */

function appendFromSource_(ss, list, sourceName, existingKeySet, listKeyColIndex, opt={}, ctx) {
  const srcCfg = ConfigList.SOURCES[sourceName];
  const src = ss.getSheetByName(srcCfg.sheetName);
  if (!src) {
    if (ConfigList.logSheetName) log_(ss, `source not found: ${sourceName}`);
    return 0;
  }

  const lastRow = src.getLastRow();
  const lastCol = src.getLastColumn();
  if (lastRow < srcCfg.startRow) {
    updatePointer_(sourceName, lastRow);
    return 0;
  }

  const props = PropertiesService.getScriptProperties();
  const pointer = opt.fullScan
    ? (srcCfg.startRow - 1)
    : parseInt(props.getProperty(propKey_(sourceName)) || (srcCfg.startRow - 1), 10);

  const fromRow = Math.max(pointer + 1, srcCfg.startRow);
  if (fromRow > lastRow) {
    updatePointer_(sourceName, lastRow);
    return 0;
  }

  // 一括読み取り
  const values = src.getRange(fromRow, 1, lastRow - fromRow + 1, lastCol).getValues();

  // 列記号→インデックス表
  const letterToIdx = (letter) => colLetterToIndex_(letter);
  const keyIdx = letterToIdx(srcCfg.keyCol) - 1;

  // 転記キュー
  const pending = [];
  const listHeaders = ConfigList.LIST_LAYOUT;

  // List への1行テンプレート作成
  const idxMap = {}; // Listヘッダー -> src列index
  for (const h of listHeaders) {
    const srcLetter = srcCfg.columns[h];
    idxMap[h] = srcLetter ? (letterToIdx(srcLetter) - 1) : -1;
  }

  const context = ctx || { preferredHospitals: new Set(), preferredDirty: false };
  if (!context.preferredHospitals) context.preferredHospitals = new Set();
  const preferredHospitals = context.preferredHospitals;
  context.skipCalendar = context.skipCalendar || !!opt.fullScan;
  context.skipNotification = context.skipNotification || !!opt.fullScan;
  const hospitalHeader = '病院名';
  const hospitalSrcIdx = idxMap.hasOwnProperty(hospitalHeader) ? idxMap[hospitalHeader] : -1;

  // 行処理
  for (let r = 0; r < values.length; r++) {
    const row = values[r];

    // キー取得＆正規化（日時）
    const rawKey = row[keyIdx];
    const normalizedKey = makeKey_(sourceName, rawKey);
    if (!normalizedKey) continue; // 空・不正はスキップ

    // 既存重複チェック
    if (existingKeySet.has(normalizedKey)) continue;

    const hospitalRaw = hospitalSrcIdx >= 0 ? row[hospitalSrcIdx] : '';
    const hospitalKey = normalizeHospitalName_(hospitalRaw);
    if (sourceName !== 'LP' && hospitalKey && preferredHospitals.has(hospitalKey)) {
      continue;
    }

    // List 行を組み立て
    const out = new Array(listHeaders.length).fill('');
    for (let i = 0; i < listHeaders.length; i++) {
      const header = listHeaders[i];
      const srcColIdx = idxMap[header];
      if (srcColIdx >= 0) {
        out[i] = values[r][srcColIdx];
        // keyField は正規化値で上書き（文字列統一）
        if (header === ConfigList.keyField) {
          out[i] = keyToDisplay_(normalizedKey);
        }
      } else if (header === ConfigList.keyField) {
        // マッピング未指定でも keyField は必ず書く
        out[i] = keyToDisplay_(normalizedKey);
      }
    }
    pending.push(out);

    if (sourceName === 'LP' && hospitalKey && !preferredHospitals.has(hospitalKey)) {
      preferredHospitals.add(hospitalKey);
      context.preferredDirty = true;
    }

    if (!context.skipCalendar) {
      maybeCreateCalendarEvent_(sourceName, row, srcCfg, letterToIdx, idxMap, context);
    }

    if (!context.skipNotification && (sourceName === 'LP' || sourceName === 'meeting')) {
      notifyNewLead_(sourceName, row, letterToIdx);
    }

    // 同一 sync 内での重複防止
    existingKeySet.add(normalizedKey);
  }

  // 追記
  if (pending.length) {
    const start = Math.max(list.getLastRow(), ConfigList.headerRow) + 1;
    list.getRange(start, 1, pending.length, listHeaders.length).setValues(pending);
  }

  updatePointer_(sourceName, lastRow);
  if (ConfigList.logSheetName) log_(ss, `from ${sourceName}: appended ${pending.length} rows`);
  return pending.length;
}

/*** =========================
 * ユーティリティ
 * ========================= */

function ensureListSheet_(ss, opt={}) {
  let sh = ss.getSheetByName(ConfigList.targetSheet);
  if (!sh) sh = ss.insertSheet(ConfigList.targetSheet);

  if (ConfigList.ensureHeader) {
    const header = ConfigList.LIST_LAYOUT.slice();
    const current = sh.getRange(ConfigList.headerRow, 1, 1, Math.max(sh.getLastColumn(), header.length)).getValues()[0];
    const same = arraysEqualTrim_(current.slice(0, header.length), header);
    if (!same) {
      sh.getRange(ConfigList.headerRow, 1, 1, header.length).setValues([header]);
      sh.setFrozenRows(ConfigList.headerRow);
    }
  }

  if (opt.resetBody) {
    const lastRow = sh.getLastRow();
    const lastCol = Math.max(sh.getLastColumn(), ConfigList.LIST_LAYOUT.length);
    if (lastRow > ConfigList.headerRow) {
      sh.getRange(ConfigList.headerRow + 1, 1, lastRow - ConfigList.headerRow, lastCol).clearContent();
    }
  }
  return sh;
}

function loadExistingKeys_(list, listKeyColIndex) {
  const set = new Set();
  const lastRow = list.getLastRow();
  if (lastRow <= ConfigList.headerRow) return set;

  const vals = list.getRange(ConfigList.headerRow + 1, listKeyColIndex, lastRow - ConfigList.headerRow, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    const normalized = normalizeDateTimeKey_(vals[i][0]);
    if (!normalized) continue;
    const scoped = ConfigList.scopedKeyBySource ? normalized /* スコープ無し運用ならそのまま */ : normalized;
    set.add(scoped);
  }
  return set;
}

const PREFERRED_HOSPITALS_PROP = 'preferredHospitals';

function createSyncContext_(opt={}) {
  const props = PropertiesService.getScriptProperties();
  let preferredHospitals;
  if (opt.resetPreferred) {
    props.deleteProperty(PREFERRED_HOSPITALS_PROP);
    preferredHospitals = new Set();
  } else {
    preferredHospitals = loadPreferredHospitalSet_(props);
  }
  return {
    preferredHospitals,
    preferredDirty: false,
    props,
    skipNotification: !!opt.fullScan
  };
}

function persistSyncContext_(ctx) {
  if (!ctx || !ctx.preferredDirty) return;
  savePreferredHospitalSet_(ctx.props || PropertiesService.getScriptProperties(), ctx.preferredHospitals);
}

function loadPreferredHospitalSet_(props) {
  const source = props || PropertiesService.getScriptProperties();
  const raw = source.getProperty(PREFERRED_HOSPITALS_PROP);
  if (!raw) return new Set();
  try {
    const arr = JSON.parse(raw);
    if (Array.isArray(arr)) return new Set(arr);
  } catch (e) {
    console.warn('preferredHospitals の読み込みに失敗しました。リセットします。', e);
  }
  return new Set();
}

function savePreferredHospitalSet_(props, set) {
  const target = props || PropertiesService.getScriptProperties();
  target.setProperty(PREFERRED_HOSPITALS_PROP, JSON.stringify(Array.from(set)));
}

function normalizeHospitalName_(value) {
  const s = String(value || '').trim();
  if (!s) return '';
  return s
    .replace(/\s+/g, '')
    .toLowerCase();
}

function maybeCreateCalendarEvent_(sourceName, row, srcCfg, letterToIdx, idxMap, context) {
  if (!CALENDAR_ID) return;
  const calendar = ensureCalendar_(context);
  if (!calendar) return;

  const hospitalLetter = srcCfg.columns && srcCfg.columns['病院名'];
  const hospitalName = hospitalLetter ? getCellByLetter_(row, hospitalLetter, letterToIdx) : '';
  const title = makeCalendarTitle_(hospitalName);
  if (!title) return;

  const timestampStr = getCellByLetter_(row, srcCfg.keyCol, letterToIdx);
  const fallbackStart = toDate_(timestampStr);
  const EVENT_MINUTES = 60;

  if (sourceName === 'LP') {
    const requestStr =
      getCellByLetter_(row, 'T', letterToIdx) ||
      getCellByLetter_(row, 'S', letterToIdx);
    const start = requestStr ? parsePreferredDateTime_(requestStr, timestampStr) : null;
    const eventStart = start || fallbackStart || new Date();
    const eventEnd = new Date(eventStart.getTime() + EVENT_MINUTES * 60 * 1000);
    const details = [
      getCellByLetter_(row, 'H', letterToIdx),
      getCellByLetter_(row, 'AD', letterToIdx)
    ].map(v => {
      const val = String(v || '').trim();
      return val ? val : '';
    }).filter(Boolean).join('\n\n');
    const eventTitle = start ? title : makeInquiryTitle_(sourceName, hospitalName);

    createCalendarEventSafe_(calendar, eventTitle, eventStart, eventEnd, details);
    return;
  }

  if (sourceName === 'meeting') {
    const requestStr = getCellByLetter_(row, 'E', letterToIdx);
    const start = requestStr ? parsePreferredDateTime_(requestStr, timestampStr) : null;
    const eventStart = start || fallbackStart || new Date();
    const eventEnd = new Date(eventStart.getTime() + EVENT_MINUTES * 60 * 1000);
    const notes = [
      getCellByLetter_(row, 'F', letterToIdx),
      getCellByLetter_(row, 'G', letterToIdx)
    ].map(v => {
      const val = String(v || '').trim();
      return val ? val : '';
    }).filter(Boolean).join('\n');
    const eventTitle = start ? title : makeInquiryTitle_(sourceName, hospitalName);

    createCalendarEventSafe_(calendar, eventTitle, eventStart, eventEnd, notes);
    return;
  }
}

function ensureCalendar_(context) {
  if (!context) context = {};
  if (context.calendar === undefined) {
    try {
      context.calendar = CalendarApp.getCalendarById(CALENDAR_ID) || null;
      if (!context.calendar) {
        console.warn('指定した CALENDAR_ID のカレンダーが見つかりません。', CALENDAR_ID);
      }
    } catch (err) {
      console.error('カレンダー取得に失敗しました。', err);
      context.calendar = null;
    }
  }
  return context.calendar;
}

function getCellByLetter_(row, letter, letterToIdx) {
  if (!letter) return '';
  const idx = letterToIdx(letter) - 1;
  if (idx < 0 || idx >= row.length) return '';
  return row[idx];
}

function parsePreferredDateTime_(label, fallbackTimestamp) {
  const str = String(label || '').trim();
  if (!str) return null;
  const match = str.match(/(\d{1,2})\/(\d{1,2}).*?(\d{1,2})[:：](\d{2})/);
  if (!match) return null;
  const [, monthStr, dayStr, hourStr, minuteStr] = match;
  const month = parseInt(monthStr, 10);
  const day = parseInt(dayStr, 10);
  const hour = parseInt(hourStr, 10);
  const minute = parseInt(minuteStr, 10);
  if ([month, day, hour, minute].some(n => isNaN(n))) return null;

  const year = extractYear_(fallbackTimestamp);
  if (!year) return null;

  const date = new Date(year, month - 1, day, hour, minute, 0, 0);
  if (isNaN(date.getTime())) return null;
  const fallbackDate = toDate_(fallbackTimestamp);
  if (fallbackDate && date < fallbackDate) {
    // 年跨ぎの可能性に備えて翌年も試す
    const nextYear = new Date(year + 1, month - 1, day, hour, minute, 0, 0);
    if (!isNaN(nextYear.getTime())) {
      return nextYear;
    }
  }
  return date;
}

function extractYear_(timestamp) {
  const d = toDate_(timestamp);
  if (d) return d.getFullYear();
  const str = String(timestamp || '');
  const match = str.match(/(\d{4})/);
  if (match) {
    const year = parseInt(match[1], 10);
    if (!isNaN(year)) return year;
  }
  return (new Date()).getFullYear();
}

function toDate_(value) {
  if (value instanceof Date) return value;
  if (!value) return null;
  const d = new Date(value);
  if (!isNaN(d.getTime())) return d;
  return null;
}

function makeCalendarTitle_(hospitalName) {
  const name = String(hospitalName || '').trim();
  if (!name) return '';
  return `★デモ：${name}様（自動生成・要確認）`;
}

function makeInquiryTitle_(sourceName, hospitalName) {
  const channel = sourceName === 'meeting' ? 'meeting' : 'LP';
  const name = String(hospitalName || '').trim() || '病院名未記入';
  return `☆${channel}に問い合わせがありました。${name}`;
}

function notifyNewLead_(sourceName, row, letterToIdx) {
  try {
    const recipient = 'n.hasegawa@motocle.com';
    const channel = sourceName === 'meeting' ? 'meeting' : 'LP';
    const timestamp = String(getCellByLetter_(row, 'A', letterToIdx) || '').trim();
    const hospital = String(getCellByLetter_(row, 'C', letterToIdx) || '').trim() || '病院名未入力';
    const contact = String(getCellByLetter_(row, 'D', letterToIdx) || '').trim();
    const mail = String(getCellByLetter_(row, 'B', letterToIdx) || '').trim();
    const phone = sourceName === 'LP'
      ? String(getCellByLetter_(row, 'F', letterToIdx) || '').trim()
      : '';
    const request = sourceName === 'meeting'
      ? String(getCellByLetter_(row, 'E', letterToIdx) || '').trim()
      : String(getCellByLetter_(row, 'T', letterToIdx) || getCellByLetter_(row, 'S', letterToIdx) || '').trim();
    const extraDetails = (sourceName === 'meeting'
      ? [
          getCellByLetter_(row, 'F', letterToIdx),
          getCellByLetter_(row, 'G', letterToIdx)
        ]
      : [
          getCellByLetter_(row, 'H', letterToIdx),
          getCellByLetter_(row, 'AD', letterToIdx)
        ])
      .map(v => String(v || '').trim())
      .filter(Boolean)
      .join('\n\n');

    const subject = `【Vetty】${channel}新規問い合わせ: ${hospital}`;
    const bodyLines = [
      `ソース: ${channel}`,
      `タイムスタンプ: ${timestamp || '未入力'}`,
      `病院名: ${hospital}`,
      `担当者: ${contact || '未入力'}`,
      `メール: ${mail || '未入力'}`,
    ];
    if (phone) bodyLines.push(`電話: ${phone}`);
    if (request) bodyLines.push(`希望日時: ${request}`);
    if (extraDetails) {
      bodyLines.push('', '--- 詳細 ---', extraDetails);
    }

    MailApp.sendEmail({
      to: recipient,
      subject,
      body: bodyLines.join('\n')
    });
  } catch (err) {
    console.error('通知メール送信に失敗しました。', err);
  }
}

function createCalendarEventSafe_(calendar, title, start, end, description) {
  try {
    const options = {};
    if (description) options.description = description;
    calendar.createEvent(title, start, end, options);
  } catch (err) {
    console.error('カレンダー予定の作成に失敗しました。', { title, start, end }, err);
  }
}

// ===== メール本文 → カレンダー登録（シートのボタン用） =====
function insertDemoMeetingToCalendar() {
  const ui = SpreadsheetApp.getUi();
  try {
    if (!CALENDAR_ID) {
      throw new Error('CALENDAR_ID が未設定のためカレンダーを特定できません。');
    }
    const payload = buildCalendarEventPayloadFromEmail_();
    const calendar = CalendarApp.getCalendarById(CALENDAR_ID);
    if (!calendar) {
      throw new Error(`指定した CALENDAR_ID (${CALENDAR_ID}) のカレンダーが見つかりません。`);
    }
    const title = `デモ：${payload.hospitalName}様/${payload.ownerAlias}`;
    createCalendarEventSafe_(calendar, title, payload.start, payload.end, payload.description);
    const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
    const when = Utilities.formatDate(payload.start, tz, 'yyyy/MM/dd HH:mm');
    SpreadsheetApp.getActiveSpreadsheet().toast(`カレンダー登録: ${title} (${when})`, '完了', 5);
  } catch (err) {
    console.error('insertDemoMeetingToCalendar failed', err);
    ui.alert('カレンダー登録に失敗しました', err && err.message ? err.message : err);
    throw err;
  }
}

function buildCalendarEventPayloadFromEmail_() {
  const cfg = CALENDAR_INSERT_CONFIG || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = cfg.emailSheetName || 'email';
  const rangeNotation = cfg.emailBodyRange || 'B4:B18';
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`emailシート(${sheetName})が見つかりません。`);
  }

  const values = sheet.getRange(rangeNotation).getDisplayValues();
  const rawLines = values.map(row => String(row[0] || ''));
  const trimmedLines = rawLines.map(line => line.trim()).filter(line => line);
  if (!trimmedLines.length) {
    throw new Error(`${sheetName} の ${rangeNotation} にメール本文が入力されていません。`);
  }

  const hospitalName = extractHospitalNameFromLines_(trimmedLines);
  if (!hospitalName) {
    throw new Error('病院名を読み取れませんでした。B列4-18行の先頭に病院名を入力してください。');
  }

  const ownerName = extractOwnerNameFromLines_(trimmedLines);
  const ownerAlias = resolveOwnerAlias_(ownerName);

  const dateLine = findDateLine_(trimmedLines);
  if (!dateLine) {
    throw new Error('「日時：」で始まる行が見つかりません。B列4-18行を確認してください。');
  }
  const dateInfo = parseMeetingDateLine_(dateLine, cfg.defaultDurationMinutes || 60);
  if (!dateInfo.start || !dateInfo.end) {
    throw new Error('日時の解析に失敗しました。書式を「日時： 2025/11/13 （木） 19:00 ~」のようにしてください。');
  }

  const zoomUrl = extractZoomUrlFromLines_(trimmedLines);
  const scheduleBlock = extractScheduleBlock_(rawLines);
  const descriptionParts = [];
  if (scheduleBlock) {
    descriptionParts.push(scheduleBlock);
  } else {
    if (zoomUrl) {
      descriptionParts.push(`Zoom: ${zoomUrl}`);
    } else {
      descriptionParts.push('Zoom: （URL未設定）');
    }
    const rawText = rawLines.join('\n').trim();
    if (rawText) descriptionParts.push(rawText);
  }

  return {
    hospitalName,
    ownerName,
    ownerAlias,
    zoomUrl,
    start: dateInfo.start,
    end: dateInfo.end,
    description: descriptionParts.join('\n\n')
  };
}

function extractHospitalNameFromLines_(lines) {
  if (!Array.isArray(lines)) return '';
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!line) continue;
    const trimmed = line.replace(/\s+/g, ' ').trim();
    if (!trimmed) continue;
    if (/様/.test(trimmed)) {
      const match = trimmed.match(/^(.+?)\s*様/);
      if (match && match[1]) return match[1].trim();
    }
    if (i === 0 || /病院|クリニック|医院|動物|獣医/.test(trimmed)) {
      return trimmed.replace(/様.*$/, '').trim();
    }
  }
  return '';
}

function extractOwnerNameFromLines_(lines) {
  if (!Array.isArray(lines)) return '';
  for (const line of lines) {
    const match = line.match(/モトクル[の\s]*([^\s　様]+)(?:\s*(?:様|さん|殿))?/);
    if (match && match[1]) {
      let name = match[1].trim();
      name = name.replace(/と申します.*$/, '').replace(/[。]/g, '').trim();
      if (name) return name;
    }
  }
  return '';
}

function resolveOwnerAlias_(ownerName) {
  const cfg = CALENDAR_INSERT_CONFIG || {};
  const map = cfg.staffAlias || {};
  if (ownerName) {
    const hit = Object.keys(map).find(key => ownerName.indexOf(key) !== -1);
    if (hit) {
      return map[hit];
    }
  }
  if (ownerName) return ownerName;
  return cfg.fallbackOwnerAlias || '担当未設定';
}

function findDateLine_(lines) {
  return lines.find(line => /日時/.test(line) || /時間/.test(line)) || '';
}

function parseMeetingDateLine_(line, defaultDurationMinutes) {
  if (!line) return {};
  const normalized = line
    .replace(/[年月]/g, '/')
    .replace(/日/g, '')
    .replace(/[（）]/g, ' ')
    .replace(/〜/g, '~');

  const match = normalized.match(/(\d{4})?\/(\d{1,2})\/(\d{1,2}).*?(\d{1,2})[:：](\d{2})(?:\s*[~〜-]\s*(\d{1,2})[:：](\d{2}))?/);
  if (!match) {
    return {};
  }

  let [, yearStr, monthStr, dayStr, shStr, smStr, ehStr, emStr] = match;
  const now = new Date();
  let year = parseInt(yearStr, 10);
  const month = parseInt(monthStr, 10);
  const day = parseInt(dayStr, 10);
  const startHour = parseInt(shStr, 10);
  const startMin = parseInt(smStr, 10);
  if (Number.isNaN(month) || Number.isNaN(day) || Number.isNaN(startHour) || Number.isNaN(startMin)) {
    return {};
  }

  if (Number.isNaN(year)) {
    year = now.getFullYear();
    const probe = new Date(year, month - 1, day, startHour, startMin, 0, 0);
    if (probe < now) {
      year += 1;
    }
  }

  const start = new Date(year, month - 1, day, startHour, startMin, 0, 0);
  let end;
  if (ehStr && emStr) {
    const endHour = parseInt(ehStr, 10);
    const endMin = parseInt(emStr, 10);
    if (!Number.isNaN(endHour) && !Number.isNaN(endMin)) {
      end = new Date(year, month - 1, day, endHour, endMin, 0, 0);
      if (end <= start) {
        end = new Date(end.getTime() + 24 * 60 * 60 * 1000);
      }
    }
  }

  if (!end) {
    const durationMinutes = defaultDurationMinutes || 60;
    end = new Date(start.getTime() + durationMinutes * 60 * 1000);
  }

  return { start, end };
}

function extractZoomUrlFromLines_(lines) {
  if (!Array.isArray(lines)) return '';
  for (const line of lines) {
    const match = line.match(/https?:\/\/\S+/i);
    if (match && match[0]) {
      return match[0];
    }
  }
  return '';
}

function extractScheduleBlock_(rawLines) {
  if (!Array.isArray(rawLines)) return '';
  const block = [];
  let capturing = false;
  for (const line of rawLines) {
    const trimmed = String(line || '').trim();
    if (trimmed === '=====') {
      block.push('=====');
      if (capturing) {
        break;
      }
      capturing = true;
      continue;
    }
    if (capturing) {
      block.push(String(line || ''));
    }
  }
  if (!capturing || block.length === 0) return '';
  if (block[block.length - 1].trim() !== '=====') {
    block.push('=====');
  }
  return block.join('\n').trim();
}

function makeKey_(sourceName, raw) {
  const base = normalizeDateTimeKey_(raw);
  if (!base) return '';
  if (ConfigList.scopedKeyBySource) return `${sourceName}:${base}`;
  return base;
}

function keyToDisplay_(key) {
  // List に出す見た目（scopedKeyBySource=true のときは日時だけ抽出）
  if (ConfigList.scopedKeyBySource) {
    const idx = key.indexOf(':');
    return idx >= 0 ? key.substring(idx + 1) : key;
  }
  return key;
}

function updatePointer_(sourceName, rowNumber) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(propKey_(sourceName), String(rowNumber));
}

function propKey_(sourceName) {
  return `lastProcessed.${sourceName}`;
}

function arraysEqualTrim_(a, b) {
  if (!a || !b || a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (String(a[i]).trim() !== String(b[i]).trim()) return false;
  return true;
}

function colLetterToIndex_(letters) {
  const s = String(letters || '').toUpperCase().trim();
  if (!s) throw new Error('列記号が空です。');
  let n = 0;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c < 65 || c > 90) throw new Error(`不正な列記号: ${letters}`);
    n = n * 26 + (c - 64);
  }
  return n;
}

function normalizeDateTimeKey_(v) {
  // 目標：'yyyy/MM/dd HH:mm:ss' の文字列（ゼロ埋め）
  const tz = Session.getScriptTimeZone();
  if (v instanceof Date) {
    return Utilities.formatDate(v, tz, 'yyyy/MM/dd HH:mm:ss');
  }
  const s = String(v || '').trim();
  if (!s) return '';
  // 区切りゆらぎ（- → /、空白整形）
  const s2 = s.replace(/-/g, '/').replace(/\s+/g, ' ').trim();
  // 厳密パース
  const m = s2.match(/^(\d{4})[\/](\d{1,2})[\/](\d{1,2})\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?$/);
  if (m) {
    const pad2 = n => ('0' + n).slice(-2);
    const [_, Y, M, D, h, mnt, ssec] = m;
    return `${Y}/${pad2(M)}${'/' + pad2(D)} ${pad2(h)}:${pad2(mnt)}:${pad2(ssec || 0)}`;
  }
  // Date に賭ける（ロケール依存の可能性あり）
  const d = new Date(s2);
  if (!isNaN(d.getTime())) {
    return Utilities.formatDate(d, tz, 'yyyy/MM/dd HH:mm:ss');
  }
  // フォールバック（そのまま）：重複判定の安定性は下がる
  return s2;
}

function validateMapping_() {
  // keyField が LIST_LAYOUT にあるか
  if (!ConfigList.LIST_LAYOUT.includes(ConfigList.keyField)) {
    throw new Error('LIST_LAYOUT に keyField が含まれていません');
  }
  // 各ソースで columns が最低限 keyField を持つか（無い場合は後で自動補完）
  for (const name of Object.keys(ConfigList.SOURCES)) {
    const cols = ConfigList.SOURCES[name].columns || {};
    // 何もしない（自動補完可）。必要なら下記を有効化：
    // if (!cols[ConfigList.keyField]) throw new Error(`${name} の columns に keyField（${ConfigList.keyField}）が必要です`);
  }
}

function log_(ss, message) {
  if (!ConfigList.logSheetName) return;
  let sh = ss.getSheetByName(ConfigList.logSheetName);
  if (!sh) sh = ss.insertSheet(ConfigList.logSheetName);
  sh.appendRow([new Date(), message]);
}

// 既存の sync トリガーを全削除して、5分おきに再作成
function setupTimeTrigger() {
  const func = 'safeSync'; // ← 後述のラッパーを使います
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === func || t.getHandlerFunction() === 'sync')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger(func).timeBased().everyMinutes(5).create();
  Logger.log('installed trigger for %s', func);
}

// CONFIG の logSheetName を 'log' にしておくと分かりやすい
function safeSync() {
  try {
    CONFIG.logSheetName = CONFIG.logSheetName || 'log';
    sync();
    log_(
      SpreadsheetApp.getActiveSpreadsheet(),
      'safeSync OK ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm:ss')
    );
  } catch (e) {
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      log_(ss, 'safeSync ERROR: ' + (e && e.stack ? e.stack : e));
    } catch(_) {}
    throw e; // 実行履歴にも残す
  }
}


// ===== Calendar availability generator =====

/***** 設定値 *****/
const CALENDAR_ID = '8bb87267830d5ef31957f3a53c9826ee4392d004abcb43bb076cad72211e525d@group.calendar.google.com'; // ←共有カレンダーIDに置き換え
const DAYS = 14;                        // 明日からの日数（明日を含めて14日）
const WEEKDAY_START_HOUR = 11;          // 平日の稼働開始
const WEEKDAY_END_HOUR   = 20;          // 平日の稼働終了
const WEEKEND_START_HOUR = 12;          // 土日の稼働開始
const WEEKEND_END_HOUR   = 17;          // 土日の稼働終了

const BUFFER_BEFORE_MIN = 60;           // ブロック対象イベントの前バッファ（分）
const BUFFER_AFTER_MIN = 60;            // ブロック対象イベントの後バッファ（分）
const BLOCK_REGEX = /(ws|ｗｓ|ＷＳ|demo|ｄｅｍｏ|デモ|検査|接続|IDEXX|MT|MTK|Vetty|vetty|mt|mtk|off|OFF|予定|外出|オフ|shin|Shin|晋太郎)/i; // 部分一致・全半角・大小無視

const CALENDAR_INSERT_CONFIG = {
  emailSheetName: 'email',        // B列4-18行目にメール本文が並ぶシート
  emailBodyRange: 'B4:B18',
  defaultDurationMinutes: 60,
  fallbackOwnerAlias: 'motocle',
  staffAlias: {
    '長谷川': 'naoya',
    '坂本': 'shin'
  }
};

const SHEET_NAME = 'availability';      // 出力シート名
const MAX_PER_LIST = 20;                // 30分・60分それぞれ最大件数
const MAX_PER_DAY = 2;                  // 各リストで同一日最大件数
const MIN_HOURS_APART = 4;              // 同日内の枠は最低4時間離す

// 空き時間すべて表示用の設定
const MIN_DURATION_HOURS = 2;           // 最小表示時間（2時間以上のみ表示）
const MAX_SLOTS_PER_DAY_FULL = 2;       // 1日あたり最大表示数
const TARGET_AVAILABLE_DAYS = 15;       // 空きがある平日を10日分表示
const MAX_SEARCH_DAYS = 30;              // 最大検索日数（無限ループ防止）

const PERSON_AVAIL_CONFIGS = [
  {
    id: 'naoya',
    displayName: 'naoya',
    titleBlockKeywords: ['naoya'],   // タイトルに含まれていれば該当者の予定とみなす
    startColumn: 9                   // I列
  },
  {
    id: 'shin',
    displayName: 'shin',
    titleBlockKeywords: ['shin'],
    startColumn: 13                  // M列（I列との間に1列空ける）
  }
];
const PERSON_SECTION_COL_WIDTH = 3;      // 各個人の出力幅（日付, 曜日, 空き時間）
const PERSON_BUFFER_BEFORE_MIN = 60;     // 個人空き時間の前後バッファ調整（分）
const PERSON_BUFFER_AFTER_MIN  = 60;
const PERSON_MIN_SLOT_MINUTES  = 30;     // 30分未満の隙間は表示しない
const PERSON_SLOT_UNIT_MINUTES = 60;     // 表示は1時間単位
const PERSON_MIN_DURATION_MINUTES = 240; // 3時間以下は表示しない（>180分）

// 時間帯優先ウィンドウ（昼・夕）
const PREF_LUNCH_START = 12;            // 12:00〜15:00
const PREF_LUNCH_END   = 15;
const PREF_EVEN_START  = 19;            // 19:00〜20:00
const PREF_EVEN_END    = 20;

// スコア重み（必要なら微調整してください）
const W_FREE   = 1.0;   // 余裕さ（前後フリー合計分）
const W_WIN    = 1.0;   // 好ましい時間帯ボーナス
const W_NEAR   = 8.0;   // 近い日付の優先（1日遠いごとに減点）
const W_SAT    = 100.0;  // 土曜日ペナルティ
const W_SUN    = 200.0; // 日曜日ペナルティ

// ウィンドウ内ボーナス最大値と減衰（分）
const WINDOW_MAX_BONUS = 60;            // ウィンドウ内なら+60
const WINDOW_DECAY_PER_MIN = 1;         // 1分離れるごとに-1（0まで）

/***** メニュー *****/
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('⏱日程調整ツール')
    .addItem('両方を生成', 'generateBoth')
    .addSeparator()
    .addItem('空き枠を生成', 'generateAvailabilitySlots')
    .addItem('空き時間をすべて表示', 'generateFullAvailability')
    .addItem('期間指定で naoya 空き時間', 'promptPersonalAvailabilityNaoya')
    .addItem('期間指定で shin 空き時間', 'promptPersonalAvailabilityShin')
    .addSeparator()
    .addItem('範囲を選択（A2:C）', 'selectDataRange')
    .addToUi();
}

/***** 両方を生成 *****/
function generateBoth() {
  const slotCount = generateAvailabilitySlots();
  generateFullAvailability();
  if (typeof refreshFormChoices === 'function') {
    refreshFormChoices();
  }
  SpreadsheetApp.getActiveSpreadsheet().toast(`空き枠と空き時間を更新しました（枠数: ${slotCount}）`, '完了', 3);
}

/***** 空き時間をすべて表示（平日と土曜、空きがある日を10日分） *****/
function generateFullAvailability() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet_(ss, SHEET_NAME);
  
  // E-G列の既存データ（ヘッダー除く）をクリア
  let maxRows = sheet.getMaxRows();
  if (maxRows > 1) {
    sheet.getRange(2, 5, maxRows - 1, 3).clearContent();
  }

  // ヘッダーが空なら既定値を補完
  const header = sheet.getRange(1, 5, 1, 3).getValues()[0];
  if (!String(header[0]).trim() && !String(header[1]).trim() && !String(header[2]).trim()) {
    sheet.getRange(1, 5, 1, 3).setValues([['日付', '曜日', '空き時間']]);
  }
  
  const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
  const today = new Date();
  const startDate = toLocalDate_(addDays_(today, 1), tz); // 明日 00:00
  const cal = CalendarApp.getCalendarById(CALENDAR_ID);
  if (!cal) throw new Error('指定した CALENDAR_ID のカレンダーが見つかりません。');
  
  const rows = [];
  let availableDaysCount = 0;
  let searchDays = 0;
  
  // 空きがある平日・土曜を10日分見つけるまでループ
  while (availableDaysCount < TARGET_AVAILABLE_DAYS && searchDays < MAX_SEARCH_DAYS) {
    const day = addDays_(startDate, searchDays);
    searchDays++;
    
    // 日曜はスキップ
    const dow = day.getDay();
    if (dow === 0) continue;
    
    const { workStart, workEnd } = getWorkWindowForDay_(day);
    
    // その日のイベント（00:00〜23:59:59）
    const events = cal.getEvents(
      new Date(day.getFullYear(), day.getMonth(), day.getDate(), 0, 0, 0),
      new Date(day.getFullYear(), day.getMonth(), day.getDate(), 23, 59, 59)
    );
    
    // ブロック対象イベントを抽出（バッファ付き）
    const blocks = events
      .filter(ev => BLOCK_REGEX.test(ev.getTitle() || ''))
      .map(ev => ({
        start: new Date(ev.getStartTime().getTime() - BUFFER_BEFORE_MIN * 60 * 1000),
        end:   new Date(ev.getEndTime().getTime()   + BUFFER_AFTER_MIN * 60 * 1000)
      }))
      .sort((a, b) => a.start - b.start);
    
    // ブロックをマージ（重複する時間帯を結合）
    const mergedBlocks = [];
    for (const block of blocks) {
      if (mergedBlocks.length === 0) {
        mergedBlocks.push({...block});
      } else {
        const last = mergedBlocks[mergedBlocks.length - 1];
        if (block.start <= last.end) {
          // 重複またはつながっている場合はマージ
          last.end = new Date(Math.max(last.end.getTime(), block.end.getTime()));
        } else {
          mergedBlocks.push({...block});
        }
      }
    }
    
    // 空き時間を計算
    const freeSlots = [];
    let currentStart = workStart;
    
    for (const block of mergedBlocks) {
      const blockStart = new Date(Math.max(block.start.getTime(), workStart.getTime()));
      const blockEnd = new Date(Math.min(block.end.getTime(), workEnd.getTime()));
      
      if (blockStart >= workEnd || blockEnd <= workStart) {
        // ブロックが稼働時間外の場合はスキップ
        continue;
      }
      
      if (currentStart < blockStart) {
        // 空き時間がある
        const duration = (blockStart - currentStart) / (60 * 60 * 1000); // 時間単位
        if (duration >= MIN_DURATION_HOURS) {
          freeSlots.push({
            start: currentStart,
            end: blockStart,
            duration: duration
          });
        }
      }
      currentStart = new Date(Math.max(currentStart.getTime(), blockEnd.getTime()));
    }
    
    // 最後のブロックから稼働終了までの空き時間
    if (currentStart < workEnd) {
      const duration = (workEnd - currentStart) / (60 * 60 * 1000);
      if (duration >= MIN_DURATION_HOURS) {
        freeSlots.push({
          start: currentStart,
          end: workEnd,
          duration: duration
        });
      }
    }
    
    // 時間幅が長い順にソートして最大2つまで選択
    if (freeSlots.length > 0) {
      freeSlots.sort((a, b) => b.duration - a.duration);
      const selectedSlots = freeSlots.slice(0, MAX_SLOTS_PER_DAY_FULL);
      
      // 時刻順に並び替え
      selectedSlots.sort((a, b) => a.start - b.start);
      
      // フォーマットして出力
      const timeRanges = selectedSlots.map(slot => 
        `${formatTimeNoZero_(slot.start)}-${formatTimeNoZero_(slot.end)}`
      ).join(' , ');
      
      rows.push([
        formatDateNoYear_(day),
        `（${weekdayJa_(day)}）`,
        timeRanges
      ]);
      
      availableDaysCount++;
    }
  }
  
  // データを出力
  if (rows.length === 0) {
    sheet.getRange(2, 5).setValue('（該当する空き時間がありませんでした）');
  } else {
    const requiredRows = rows.length;
    if (requiredRows > maxRows - 1) {
      sheet.insertRowsAfter(maxRows, requiredRows - (maxRows - 1));
      maxRows = sheet.getMaxRows();
    }
    sheet.getRange(2, 5, rows.length, 3).setValues(rows);
  }
}

/***** 期間指定の個人空き時間生成 *****/
function promptPersonalAvailabilityNaoya() {
  showPersonalAvailabilityDialog_('naoya');
}

function promptPersonalAvailabilityShin() {
  showPersonalAvailabilityDialog_('shin');
}

function showPersonalAvailabilityDialog_(personId) {
  const config = getPersonConfig_(personId);
  if (!config) {
    SpreadsheetApp.getActiveSpreadsheet().toast(`設定に ${personId} が見つかりません。`, 'エラー', 5);
    return;
  }
  const html = HtmlService
    .createHtmlOutput(templatePersonalAvailabilityDialog_(config))
    .setWidth(360)
    .setHeight(240);
  SpreadsheetApp.getUi().showModalDialog(html, `${config.displayName} の空き時間`);
}

function templatePersonalAvailabilityDialog_(config) {
  const name = config.displayName || config.id;
  const personIdLiteral = JSON.stringify(config.id);
  return `
<style>
  body { font-family: 'Segoe UI', system-ui, sans-serif; }
  .dialog { padding: 16px; }
  .dialog h2 { margin: 0 0 12px; font-size: 16px; }
  .dialog label { display: block; margin-bottom: 4px; font-weight: 600; }
  .dialog input[type="date"] { width: 100%; padding: 6px; box-sizing: border-box; }
  .dialog .row { margin-bottom: 12px; }
  .dialog .actions { display: flex; gap: 8px; justify-content: flex-end; }
  .dialog button { min-width: 96px; padding: 8px 12px; }
</style>
<div class="dialog">
  <h2>${name} の空き時間を生成</h2>
  <form id="personAvailForm">
    <div class="row">
      <label for="startDate">開始日</label>
      <input type="date" id="startDate" name="startDate" required>
    </div>
    <div class="row">
      <label for="endDate">終了日</label>
      <input type="date" id="endDate" name="endDate" required>
    </div>
    <div class="actions">
      <button type="button" id="cancelBtn">キャンセル</button>
      <button type="submit">生成する</button>
    </div>
  </form>
</div>
<script>
  const form = document.getElementById('personAvailForm');
  const cancelBtn = document.getElementById('cancelBtn');
  cancelBtn.addEventListener('click', () => google.script.host.close());
  form.addEventListener('submit', event => {
    event.preventDefault();
    const start = form.startDate.value;
    const end = form.endDate.value;
    if (!start || !end) {
      alert('開始日と終了日を入力してください。');
      return;
    }
    if (end < start) {
      alert('終了日は開始日以降を指定してください。');
      return;
    }
    const submitBtn = form.querySelector('button[type="submit"]');
    submitBtn.disabled = true;
    google.script.run
      .withSuccessHandler(message => {
        if (message) {
          alert(message);
        }
        google.script.host.close();
      })
      .withFailureHandler(err => {
        alert('生成に失敗しました: ' + (err && err.message ? err.message : err));
        submitBtn.disabled = false;
      })
      .generatePersonalAvailabilityFromDialog(${personIdLiteral}, start, end);
  });
</script>`;
}

function generatePersonalAvailabilityFromDialog(personId, startIso, endIso) {
  const config = getPersonConfig_(personId);
  if (!config) {
    throw new Error(`PERSON_AVAIL_CONFIGS に ${personId} が見つかりません。`);
  }
  const start = parseIsoDate_(startIso);
  const end = parseIsoDate_(endIso);
  if (!start || !end) {
    throw new Error('日付の解析に失敗しました。');
  }
  if (end < start) {
    throw new Error('終了日は開始日以降を指定してください。');
  }
  const result = generatePersonalAvailabilityForConfig_(config, start, end);
  const message = `${config.displayName} の空き時間を更新しました（${result.generatedRows}件／対象日数 ${result.targetDays}日）`;
  SpreadsheetApp.getActiveSpreadsheet().toast(message, '完了', 3);
  return message;
}

function generatePersonalAvailabilityForConfig_(config, startDate, endDate) {
  const cal = CalendarApp.getCalendarById(CALENDAR_ID);
  if (!cal) {
    throw new Error('指定した CALENDAR_ID のカレンダーが見つかりません。');
  }
  const sheet = getOrCreateSheet_(SpreadsheetApp.getActiveSpreadsheet(), SHEET_NAME);
  ensureSheetHasColumns_(sheet, config.startColumn + PERSON_SECTION_COL_WIDTH - 1);

  const start = dateAtMidnight_(startDate);
  const end = dateAtMidnight_(endDate);
  const totalDays = Math.floor((end - start) / (24 * 60 * 60 * 1000)) + 1;
  const rows = [];

  for (let i = 0; i < totalDays; i++) {
    const day = addDays_(start, i);
    if (day.getDay() === 0) {
      continue; // 日曜日は個人枠を出力しない
    }
    const { workStart, workEnd } = getWorkWindowForDay_(day);
    if (workEnd <= workStart) continue;

    const events = cal.getEvents(
      new Date(day.getFullYear(), day.getMonth(), day.getDate(), 0, 0, 0),
      new Date(day.getFullYear(), day.getMonth(), day.getDate(), 23, 59, 59)
    );

    const blocks = [];
    events.forEach(ev => {
      if (!shouldBlockEventForPerson_(ev, config)) return;
      const startTime = new Date(Math.max(
        ev.getStartTime().getTime() - PERSON_BUFFER_BEFORE_MIN * 60000,
        workStart.getTime()
      ));
      const endTime = new Date(Math.min(
        ev.getEndTime().getTime() + PERSON_BUFFER_AFTER_MIN * 60000,
        workEnd.getTime()
      ));
      if (endTime <= startTime) return;
      blocks.push({ start: startTime, end: endTime });
    });

    const merged = mergeTimeBlocks_(blocks);
    const freeSlots = invertBlocksToFree_(workStart, workEnd, merged)
      .map(slot => ({
        start: slot.start,
        end: slot.end,
        minutes: Math.round((slot.end - slot.start) / 60000)
      }))
      .filter(slot => slot.minutes >= PERSON_MIN_SLOT_MINUTES);

    if (!freeSlots.length) continue;

    const hourUnits = freeSlots
      .map(slot => alignSlotToHours_(slot.start, slot.end))
      .filter(range => range && range.minutes >= PERSON_MIN_DURATION_MINUTES);
    if (hourUnits.length === 0) continue;

    const timeLabel = hourUnits
      .map(range => `${formatTimeNoZero_(range.start)}-${formatTimeNoZero_(range.end)}`)
      .join(' , ');

    rows.push([
      formatDateNoYear_(day),
      `（${weekdayJa_(day)}）`,
      timeLabel
    ]);
  }

  writePersonalAvailabilityRows_(sheet, config, rows);

  return {
    generatedRows: rows.length,
    targetDays: totalDays
  };
}

function shouldBlockEventForPerson_(event, config) {
  const keywords = (config.titleBlockKeywords || [])
    .filter(Boolean)
    .map(kw => kw.toString().toLowerCase());
  if (!keywords.length) {
    return true;
  }
  const title = (event.getTitle() || '').toLowerCase();
  return keywords.some(kw => title.indexOf(kw) !== -1);
}

function writePersonalAvailabilityRows_(sheet, config, rows) {
  const startCol = config.startColumn;
  const header = [
    `${config.displayName} 日付`,
    '曜日',
    '空き時間'
  ];
  sheet.getRange(1, startCol, 1, PERSON_SECTION_COL_WIDTH).setValues([header]);

  let maxRows = sheet.getMaxRows();
  const requiredRows = Math.max(rows.length + 1, 2);
  if (maxRows < requiredRows) {
    sheet.insertRowsAfter(maxRows, requiredRows - maxRows);
    maxRows = sheet.getMaxRows();
  }
  if (maxRows > 1) {
    sheet.getRange(2, startCol, maxRows - 1, PERSON_SECTION_COL_WIDTH).clearContent();
  }

  if (rows.length > 0) {
    sheet.getRange(2, startCol, rows.length, PERSON_SECTION_COL_WIDTH).setValues(rows);
  } else {
    sheet.getRange(2, startCol, 1, PERSON_SECTION_COL_WIDTH)
      .setValues([['', '', '（該当する空き時間がありませんでした）']]);
  }
}

function ensureSheetHasColumns_(sheet, requiredLastColumn) {
  const current = sheet.getMaxColumns();
  if (current < requiredLastColumn) {
    sheet.insertColumnsAfter(current, requiredLastColumn - current);
  }
}

function getPersonConfig_(personId) {
  return (PERSON_AVAIL_CONFIGS || []).find(c => c.id === personId);
}

function parseIsoDate_(value) {
  if (!value) return null;
  const parts = value.split('-').map(n => parseInt(n, 10));
  if (parts.length !== 3 || parts.some(isNaN)) return null;
  const [year, month, day] = parts;
  const date = new Date(year, month - 1, day);
  if (date.getFullYear() !== year || date.getMonth() !== month - 1 || date.getDate() !== day) {
    return null;
  }
  return dateAtMidnight_(date);
}

function alignSlotToHours_(start, end) {
  const alignedStart = roundUpToMinuteUnit_(start, PERSON_SLOT_UNIT_MINUTES);
  const alignedEnd = roundDownToMinuteUnit_(end, PERSON_SLOT_UNIT_MINUTES);
  if (alignedEnd <= alignedStart) {
    return null;
  }
  return {
    start: alignedStart,
    end: alignedEnd,
    minutes: Math.round((alignedEnd - alignedStart) / 60000)
  };
}

function roundUpToMinuteUnit_(date, minutes) {
  const unitMs = minutes * 60000;
  const timestamp = date.getTime();
  const aligned = Math.ceil(timestamp / unitMs) * unitMs;
  return new Date(aligned);
}

function roundDownToMinuteUnit_(date, minutes) {
  const unitMs = minutes * 60000;
  const timestamp = date.getTime();
  const aligned = Math.floor(timestamp / unitMs) * unitMs;
  return new Date(aligned);
}

/***** メイン：空き枠生成（30分→空行→60分、出力は日付順） *****/
function generateAvailabilitySlots() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet_(ss, SHEET_NAME);
  
  // A-C列の既存データ（ヘッダー除く）をクリア
  let maxRows = sheet.getMaxRows();
  if (maxRows > 1) {
    sheet.getRange(2, 1, maxRows - 1, 3).clearContent();
  }

  // ヘッダーが空なら既定値を補完
  const header = sheet.getRange(1, 1, 1, 3).getValues()[0];
  if (!String(header[0]).trim() && !String(header[1]).trim() && !String(header[2]).trim()) {
    sheet.getRange(1, 1, 1, 3).setValues([['日付', '時間帯', '枠']]);
  }

  const tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
  const today = new Date();
  const startDate = toLocalDate_(addDays_(today, 1), tz); // 明日 00:00
  const cal = CalendarApp.getCalendarById(CALENDAR_ID);
  if (!cal) throw new Error('指定した CALENDAR_ID のカレンダーが見つかりません。');

  const all30 = [];
  const all60 = [];

  for (let i = 0; i < DAYS; i++) {
    const day = addDays_(startDate, i);
    const { workStart, workEnd, isWeekend, isSaturday, isSunday } = getWorkWindowForDay_(day);

    // その日のイベント（00:00〜23:59:59）
    const events = cal.getEvents(
      new Date(day.getFullYear(), day.getMonth(), day.getDate(), 0, 0, 0),
      new Date(day.getFullYear(), day.getMonth(), day.getDate(), 23, 59, 59)
    );

    // ブロック対象を稼働帯でクリップ
    const blocks = events
      .filter(ev => BLOCK_REGEX.test(ev.getTitle() || ''))
      .map(ev => ({
        start: new Date(ev.getStartTime().getTime() - BUFFER_BEFORE_MIN * 60 * 1000),
        end:   new Date(ev.getEndTime().getTime()   + BUFFER_AFTER_MIN * 60 * 1000)
      }))
      .map(b => ({
        start: new Date(Math.max(b.start.getTime(), workStart.getTime())),
        end:   new Date(Math.min(b.end.getTime(),   workEnd.getTime()))
      }))
      .filter(b => b.start < b.end)
      .sort((a, b) => a.start - b.start);

    // 30分候補
    const slots30 = buildSlotsForDay_(day, workStart, workEnd, 30);
    for (const [s, e] of slots30) {
      if (!overlapsAny_(s, e, blocks)) {
        const score = scoreSlot_(s, e, blocks, workStart, workEnd, isSaturday, isSunday, startDate);
        all30.push({ start: s, end: e, score, kind: 30, isWeekend, isSaturday, isSunday });
      }
    }
    // 60分候補
    const slots60 = buildSlotsForDay_(day, workStart, workEnd, 60);
    for (const [s, e] of slots60) {
      if (!overlapsAny_(s, e, blocks)) {
        const score = scoreSlot_(s, e, blocks, workStart, workEnd, isSaturday, isSunday, startDate);
        all60.push({ start: s, end: e, score, kind: 60, isWeekend, isSaturday, isSunday });
      }
    }
  }

  // 並び順：総合スコア(降) → 平日優先 → 近い日付 → ウィンドウ距離（昇） → 開始時刻
  const cmp = (a, b) => {
    if (b.score.total !== a.score.total) return b.score.total - a.score.total;
    if (a.isWeekend !== b.isWeekend)     return (a.isWeekend ? 1 : 0) - (b.isWeekend ? 1 : 0);
    const da = dateKey_(a.start), db = dateKey_(b.start);
    if (da !== db) return a.start - b.start;
    if (a.score.distToBestWinMin !== b.score.distToBestWinMin)
      return a.score.distToBestWinMin - b.score.distToBestWinMin;
    return a.start - b.start;
  };
  all30.sort(cmp);
  all60.sort(cmp);

  // 日付分散：同一日で最大2枠、かつ4時間以上離す
  const pickWithSpread = (cands) => {
    const picked = [];
    const perDay = {}; // 日付ごとの選択済み枠の開始時刻を保存
    
    for (const c of cands) {
      if (picked.length >= MAX_PER_LIST) break;
      const key = dateKey_(c.start);
      
      if (!perDay[key]) {
        perDay[key] = [];
      }
      
      // 同日の既存枠との時間差をチェック
      let canAdd = true;
      if (perDay[key].length > 0) {
        if (perDay[key].length >= MAX_PER_DAY) {
          canAdd = false;
        } else {
          // 既存の枠との時間差を確認
          for (const existingStart of perDay[key]) {
            const hoursDiff = Math.abs(c.start - existingStart) / (60 * 60 * 1000);
            if (hoursDiff < MIN_HOURS_APART) {
              canAdd = false;
              break;
            }
          }
        }
      }
      
      if (canAdd) {
        picked.push(c);
        perDay[key].push(c.start);
      }
    }
    return picked;
  };
  
  const picked30 = pickWithSpread(all30);
  const picked60 = pickWithSpread(all60);

  // === 出力前に「日付+時刻」昇順へ並べ替え ===
  const sortByDateTime = (a, b) => a.start - b.start;
  picked30.sort(sortByDateTime);
  picked60.sort(sortByDateTime);

  // 出力：30分 → 空行 → 60分（いずれも日付順）
  const rows = [];
  for (const c of picked30) {
    rows.push([formatDateNoYear_(c.start), `（${weekdayJa_(c.start)}） ${formatTimeNoZero_(c.start)} ~`, 30]);
  }
  rows.push(['', '', '']);
  for (const c of picked60) {
    rows.push([formatDateNoYear_(c.start), `（${weekdayJa_(c.start)}） ${formatTimeNoZero_(c.start)} ~`, 60]);
  }

  const requiredRows = rows.length;
  if (requiredRows > maxRows - 1) {
    sheet.insertRowsAfter(maxRows, requiredRows - (maxRows - 1));
    maxRows = sheet.getMaxRows();
  }

  const slotRows = rows.filter(row => row[0] && row[1] && row[2]);

  if (slotRows.length === 0) {
    sheet.getRange(2, 1).setValue('（該当する空き枠がありませんでした）');
  } else {
    sheet.getRange(2, 1, rows.length, 3).setValues(rows);
    sheet.getRange(2, 3, rows.length, 1).setHorizontalAlignment('center');
  }

  updateSlotsSheet_(slotRows);

  return slotRows.length;
}

/***** availability → slots 転記：フォーム更新で使うのは A〜C 列のみ *****/
function updateSlotsSheet_(slotRows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = (CONFIG && CONFIG.SHEET_NAME) || 'slots';
  const slotsSheet = ss.getSheetByName(sheetName);
  if (!slotsSheet) {
    console.warn(`slotsシート(${sheetName})が見つかりません。フォーム選択肢用データを更新できませんでした。`);
    return;
  }

  // ヘッダーが空の場合だけ既定値をセット
  const header = slotsSheet.getRange(1, 1, 1, 3).getValues()[0];
  if (!String(header[0]).trim() && !String(header[1]).trim() && !String(header[2]).trim()) {
    slotsSheet.getRange(1, 1, 1, 3).setValues([['日付', '時間帯', '枠']]);
  }

  let maxRows = slotsSheet.getMaxRows();
  if (maxRows > 1) {
    slotsSheet.getRange(2, 1, maxRows - 1, 3).clearContent();
  }

  if (slotRows.length === 0) {
    return;
  }

  if (slotRows.length > maxRows - 1) {
    slotsSheet.insertRowsAfter(maxRows, slotRows.length - (maxRows - 1));
    maxRows = slotsSheet.getMaxRows();
  }

  slotsSheet.getRange(2, 1, slotRows.length, 3).setValues(slotRows);
  slotsSheet.getRange(2, 3, slotRows.length, 1).setHorizontalAlignment('center');
}

/***** スコアリング：余裕さ + 昼/夕ウィンドウ + 近さ + 週末ペナルティ *****/
function scoreSlot_(slotStart, slotEnd, blocks, workStart, workEnd, isSaturday, isSunday, globalStartDate) {
  // 直前/直後のブロック境界（なければ稼働境界）
  let lastEnd = workStart;
  for (const b of blocks) if (b.end <= slotStart && b.end > lastEnd) lastEnd = b.end;
  let nextStart = workEnd;
  for (const b of blocks) if (b.start >= slotEnd && b.start < nextStart) nextStart = b.start;

  const freeBeforeMin = Math.max(0, (slotStart - lastEnd) / 60000);
  const freeAfterMin  = Math.max(0, (nextStart - slotEnd) / 60000);
  const freeSpanMin   = Math.floor(freeBeforeMin + freeAfterMin);

  // ウィンドウボーナス（昼/夕のどちらか近い方を採用）
  const mid = new Date((slotStart.getTime() + slotEnd.getTime()) / 2);
  const bonusLunch = windowBonusFor_(mid, PREF_LUNCH_START, PREF_LUNCH_END);
  const bonusEven  = windowBonusFor_(mid, PREF_EVEN_START,  PREF_EVEN_END);
  const winBonus   = Math.max(bonusLunch, bonusEven);
  const distToBestWinMin = winBonus > 0 ? 0 : Math.min(
    distanceToWindowMin_(mid, PREF_LUNCH_START, PREF_LUNCH_END),
    distanceToWindowMin_(mid, PREF_EVEN_START,  PREF_EVEN_END)
  );

  // 日数距離（明日=0, 明後日=1, ...）
  const daysFromStart = Math.floor((dateAtMidnight_(slotStart) - dateAtMidnight_(globalStartDate)) / (24*60*60*1000));

  // 週末ペナルティ（土曜日と日曜日で異なる）
  let weekendPenalty = 0;
  if (isSaturday) weekendPenalty = W_SAT;
  else if (isSunday) weekendPenalty = W_SUN;

  // 合計スコア
  const total = (W_FREE * freeSpanMin) + (W_WIN * winBonus) - (W_NEAR * daysFromStart) - weekendPenalty;

  return { freeSpanMin, winBonus, distToBestWinMin, daysFromStart, weekendPenalty, total };
}

function windowBonusFor_(mid, hStart, hEnd) {
  const wStart = new Date(mid.getFullYear(), mid.getMonth(), mid.getDate(), hStart, 0, 0);
  const wEnd   = new Date(mid.getFullYear(), mid.getMonth(), mid.getDate(), hEnd,   0, 0);
  if (mid >= wStart && mid <= wEnd) return WINDOW_MAX_BONUS;
  const distMin = mid < wStart ? Math.round((wStart - mid)/60000) : Math.round((mid - wEnd)/60000);
  return Math.max(0, WINDOW_MAX_BONUS - WINDOW_DECAY_PER_MIN * distMin);
}
function distanceToWindowMin_(mid, hStart, hEnd) {
  const wStart = new Date(mid.getFullYear(), mid.getMonth(), mid.getDate(), hStart, 0, 0);
  const wEnd   = new Date(mid.getFullYear(), mid.getMonth(), mid.getDate(), hEnd,   0, 0);
  if (mid >= wStart && mid <= wEnd) return 0;
  return mid < wStart ? Math.round((wStart - mid)/60000) : Math.round((mid - wEnd)/60000);
}

function selectDataRange() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) {
    SpreadsheetApp.getUi().alert(`${SHEET_NAME} シートが見つかりません。先に「空き枠を生成」を実行してください。`);
    return;
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getUi().alert('コピー対象のデータがありません。');
    return;
  }
  const range = sheet.getRange(2, 1, lastRow - 1, 3); // A2:C
  sheet.activate();
  range.activate();
}

/***** ヘルパー *****/
function getWorkWindowForDay_(date) {
  const dow = date.getDay(); // 0=Sun, 6=Sat
  const isWeekend = (dow === 0 || dow === 6);
  const isSaturday = (dow === 6);
  const isSunday = (dow === 0);
  const startHour = isWeekend ? WEEKEND_START_HOUR : WEEKDAY_START_HOUR;
  const endHour   = isWeekend ? WEEKEND_END_HOUR   : WEEKDAY_END_HOUR;
  const workStart = new Date(date.getFullYear(), date.getMonth(), date.getDate(), startHour, 0, 0);
  const workEnd   = new Date(date.getFullYear(), date.getMonth(), date.getDate(), endHour,   0, 0);
  return { workStart, workEnd, isWeekend, isSaturday, isSunday };
}
function getOrCreateSheet_(ss, name) {
  const s = ss.getSheetByName(name);
  return s || ss.insertSheet(name);
}
function addDays_(date, days) {
  const d = new Date(date.getTime());
  d.setDate(d.getDate() + days);
  return d;
}
function toLocalDate_(date, tz) {
  return new Date(Utilities.formatDate(date, tz, 'yyyy/MM/dd 00:00:00'));
}
function dateAtMidnight_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate(), 0, 0, 0);
}
function overlaps_(s1, e1, s2, e2) {
  return s1 < e2 && e1 > s2;
}
function overlapsAny_(s, e, blocks) {
  return blocks.some(b => overlaps_(s, e, b.start, b.end));
}
function pad2_(n) { return ('0' + n).slice(-2); }
function formatDate_(d) {
  return `${d.getFullYear()}/${pad2_(d.getMonth() + 1)}/${pad2_(d.getDate())}`;
}
function formatDateNoYear_(d) {
  return `${d.getMonth() + 1}/${d.getDate()}`;
}
function formatTime_(d) {
  return `${pad2_(d.getHours())}:${pad2_(d.getMinutes())}`;
}
function formatTimeNoZero_(d) {
  return `${d.getHours()}:${pad2_(d.getMinutes())}`;
}
function weekdayJa_(d) {
  return '日月火水木金土'.charAt(d.getDay());
}
function dateKey_(d) {
  return `${d.getFullYear()}-${pad2_(d.getMonth()+1)}-${pad2_(d.getDate())}`;
}

function mergeTimeBlocks_(blocks) {
  if (!blocks || !blocks.length) return [];
  const sorted = blocks
    .map(b => ({
      start: new Date(b.start.getTime()),
      end: new Date(b.end.getTime())
    }))
    .sort((a, b) => a.start - b.start);

  const merged = [];
  let current = sorted[0];
  for (let i = 1; i < sorted.length; i++) {
    const block = sorted[i];
    if (block.start <= current.end) {
      if (block.end > current.end) {
        current.end = block.end;
      }
    } else {
      merged.push(current);
      current = block;
    }
  }
  merged.push(current);
  return merged;
}

function invertBlocksToFree_(workStart, workEnd, blocks) {
  const free = [];
  let cursor = new Date(workStart.getTime());
  const limit = new Date(workEnd.getTime());
  const sorted = (blocks || []).slice().sort((a, b) => a.start - b.start);

  sorted.forEach(block => {
    const start = new Date(Math.max(block.start.getTime(), cursor.getTime()));
    const end = new Date(Math.min(block.end.getTime(), limit.getTime()));
    if (start > cursor) {
      free.push({ start: new Date(cursor.getTime()), end: new Date(start.getTime()) });
    }
    if (end > cursor) {
      cursor = new Date(end.getTime());
    }
  });

  if (cursor < limit) {
    free.push({ start: new Date(cursor.getTime()), end: new Date(limit.getTime()) });
  }
  return free;
}

/***** 指定分の枠を生成（1日の中で） *****/
function buildSlotsForDay_(date, workStart, workEnd, minutesPerSlot) {
  const slots = [];
  // 両枠とも「開始は30分刻み」
  for (let t = new Date(workStart); t < workEnd; t = new Date(t.getTime() + 30 * 60 * 1000)) {
    const slotStart = new Date(t);
    const slotEnd   = new Date(slotStart.getTime() + minutesPerSlot * 60 * 1000);
    if (slotEnd <= workEnd) slots.push([slotStart, slotEnd]);
  }
  return slots;
}
