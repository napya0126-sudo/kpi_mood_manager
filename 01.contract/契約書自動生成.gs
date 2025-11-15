/********************************************************/
/***         以下、病院情報を編集してください        ***/
/********************************************************/
const IS_NEW_HOSPITAL = false;  // 新規開業:true / 通常:false

const CONFIG = {
  // 元フォルダ（URLでもIDでもOK）
  sourceFolder: "https://drive.google.com/drive/u/0/folders/1ZsxMDulnhg5O4WkJJgrUWtd9eOUTjPMy",

  // 新規フォルダの作成先（空欄OK：元フォルダの親に作成）
  destParentFolderId: "",

  // 新フォルダ名（空欄OK：自動生成。※日付も連番も付けません）
  newFolderName: "38. 甲斐どうぶつ病院様",
  
  // ===== 差し込み値（{波括弧}の箇所だけ置換されます）=====
  hospitalName: "甲斐どうぶつ病院",               // ｛病院名｝（院名）
  companyName: "株式会社ベットテクス",            // ｛会社名｝（法人名）
  representativeName: "小田切 時彦 様",            // ｛代表者名｝
  dateToday: "2025/10/31",                              // ｛今日の日付｝（空なら自動 yyyy/MM/dd）
  motoCrewPIC: "坂本 晋太郎",                 // ｛担当者名（モトクル側）｝
  maxConnections: "12",                        // ｛台数｝（同時接続台数）
  monthlyFeeExclTax: "68,000",                // ｛月額｝（システム利用費 月額・税別）
  contractEndDate: "2025/12/31",              // ｛契約期間終了日｝
  contractSigningDate: "2025/11/02",          // ｛契約締結日｝（yyyy/MM/dd）
  isContractSigningDateFixed: true,            // 契約締結日が決まっている:true / 未定:false
  
  // ===== 通常病院のみ必要（新規開業の場合は設定不要）=====
  oldSystemName: "ペットクルー",                     // ｛旧システム｝
  // 基本マスタデータ（例）：顧客情報、ペット情報、商品情報、料金体系
  masterDataList: "顧客情報、ペット情報、商品情報、料金体系",  // ｛マスタデータリスト｝
  // トランザクションデータ（例）：予防歴、検査結果、カルテ(文字情報)、ペットメモ、画像、処方箋情報
  trxDataList: "",                             // ｛トランザクションデータ｝（不要なら空欄）
  totalAmountExclTax: "275,000"               // ｛導入費用｝（総計・税別）
};

/********************************************************/
/***              編集はここまで                      ***/
/********************************************************/

function run() {
  const S = normalizeConfig_(CONFIG);
  const srcFolder = DriveApp.getFolderById(S.sourceFolderId);
  const parent = S.destParentFolderId
    ? DriveApp.getFolderById(S.destParentFolderId)
    : (srcFolder.getParents().hasNext() ? srcFolder.getParents().next() : DriveApp.getRootFolder());
  const dest = parent.createFolder(S.newFolderName);

  Logger.log("処理モード: " + (S.isNewHospital ? "新規開業病院" : "通常病院"));

  // 直下ファイルをコピー
  const created = [];
  const it = srcFolder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    const origName = f.getName();

    if (!shouldIncludeFile_(origName, S.isNewHospital)) continue;

    const newName = makeNewFileName_(origName, S);
    const copy = f.makeCopy(newName, dest);
    created.push(copy);
  }

  // Googleドキュメントのみ置換処理
  const keyMap = buildKeywordMap_(S);
  created.forEach(file => {
    if (file.getMimeType() !== MimeType.GOOGLE_DOCS) return;
    const doc = DocumentApp.openById(file.getId());
    const unresolved = replaceYellowHighlightsEfficient_(doc, keyMap);
    postProcessDocument_(doc, file.getName(), S);
    doc.saveAndClose();

    const filtered = filterUnresolvedPlaceholders_(unresolved, file.getName(), S);
    if (filtered.length) {
      Logger.log("未解決（" + file.getName() + "）: " + JSON.stringify(filtered));
    }
  });

  Logger.log("完了: " + dest.getUrl());
}


/* ================= ヘルパー ================= */

function normalizeConfig_(C) {
  const id = getIdFromUrlOrId_(C.sourceFolder);
  const today = new Date();
  const contractEndRaw = (C.contractEndDate || "").trim();
  const contractEndObj = contractEndRaw ? parseDateString_(contractEndRaw) : null;
  const contractEndLong = contractEndObj ? Utilities.formatDate(contractEndObj, "Asia/Tokyo", "yyyy年M月d日") : contractEndRaw;

  const contractDateRaw = (C.contractSigningDate || "").trim();
  const contractDateObj = contractDateRaw ? parseDateString_(contractDateRaw) : null;
  const contractDateStr = contractDateObj
    ? Utilities.formatDate(contractDateObj, "Asia/Tokyo", "yyyy/MM/dd")
    : contractDateRaw;
  const contractDateYear = contractDateObj ? Utilities.formatDate(contractDateObj, "Asia/Tokyo", "yyyy") : "";
  const contractDateMonth = contractDateObj ? Utilities.formatDate(contractDateObj, "Asia/Tokyo", "M") : "";
  const contractDateMonthPadded = contractDateObj ? Utilities.formatDate(contractDateObj, "Asia/Tokyo", "MM") : "";
  const contractDateDay = contractDateObj ? Utilities.formatDate(contractDateObj, "Asia/Tokyo", "d") : "";
  const contractDateDayPadded = contractDateObj ? Utilities.formatDate(contractDateObj, "Asia/Tokyo", "dd") : "";
  const contractDateLong = contractDateObj ? Utilities.formatDate(contractDateObj, "Asia/Tokyo", "yyyy年M月d日") : "";

  const isContractDateFixed = !!C.isContractSigningDateFixed;
  const contractDateMessage = isContractDateFixed
    ? "指定の締結日でご記入をお願いいたします。"
    : "記入日の日付をご記入ください。";

  return {
    sourceFolderId: id,
    destParentFolderId: (C.destParentFolderId || "").trim(),
    newFolderName: (C.newFolderName && C.newFolderName.trim()) || (C.hospitalName || "顧客名"),
    isNewHospital: IS_NEW_HOSPITAL,
    hospitalName: C.hospitalName || "",
    companyName: C.companyName || C.hospitalName || "",
    representativeName: C.representativeName || "",
    dateToday: (C.dateToday && C.dateToday.trim()) ? C.dateToday : Utilities.formatDate(today, "Asia/Tokyo", "yyyy/MM/dd"),
    motoCrewPIC: C.motoCrewPIC || "",
    maxConnections: C.maxConnections || "",
    monthlyFeeExclTax: C.monthlyFeeExclTax || "",
    contractEndDate: contractEndRaw || "2025/12/31",
    contractEndDateLong: contractEndLong || contractEndRaw,
    oldSystemName: IS_NEW_HOSPITAL ? "" : (C.oldSystemName || ""),
    masterDataList: IS_NEW_HOSPITAL ? "" : (C.masterDataList || ""),
    trxDataList: IS_NEW_HOSPITAL ? "" : (C.trxDataList || ""),
    totalAmountExclTax: IS_NEW_HOSPITAL ? "" : (C.totalAmountExclTax || ""),
    contractSigningDateRaw: contractDateRaw,
    contractSigningDate: contractDateStr,
    contractSigningDateLong: contractDateLong || contractDateStr,
    contractSigningYear: contractDateYear,
    contractSigningMonth: contractDateMonth,
    contractSigningMonthPadded: contractDateMonthPadded,
    contractSigningDay: contractDateDay,
    contractSigningDayPadded: contractDateDayPadded,
    isContractSigningDateFixed: isContractDateFixed,
    contractSigningMessage: contractDateMessage,
    todayStr8: Utilities.formatDate(today, "Asia/Tokyo", "yyyyMMdd")
  };
}

function getIdFromUrlOrId_(s) {
  if (!s) throw new Error("sourceFolder が未設定です。");
  const m = String(s).match(/\/folders\/([^/?#]+)/);
  return m ? m[1] : String(s);
}

function parseDateString_(s) {
  const str = String(s || "").trim();
  if (!str) return null;
  const m = str.match(/^(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})$/);
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  const date = new Date(year, month - 1, day);
  if (date.getFullYear() !== year || date.getMonth() !== month - 1 || date.getDate() !== day) return null;
  return date;
}

function makeNewFileName_(orig, S) {
  let name = String(orig);

  if (name.indexOf("◯◯") !== -1) {
    name = name.replace(/◯◯/g, S.hospitalName || S.companyName);
  }

  const m = name.match(/^((?:[\u2460-\u2473]|[0-9]{1,2}|[０-９]{1,2})(?:-\d+)?)(.*)$/);
  if (!m) return name;

  let leading = m[1];
  let rest = m[2] || "";

  if (/^(③-2|③|④|⑤)$/.test(leading)) {
    const prefix = (S.hospitalName || S.companyName || "") + "様-";
    rest = rest.replace(/^[\s\-–—]+/, "");
    if (prefix.trim() && !rest.startsWith(prefix)) {
      rest = prefix + rest;
    }
  }

  if (!/^\s*\d{8}\b/.test(rest)) {
    rest = " " + S.todayStr8 + " " + rest.replace(/^\s+/, "");
  }

  return (leading + rest).replace(/\s{2,}/g, " ").trim();
}

function shouldIncludeFile_(name, isNewHospital) {
  const tagged = {
    common: name.indexOf("【共通】") !== -1,
    sample: name.indexOf("【見本】") !== -1,
    isNew: name.indexOf("【新規】") !== -1,
    isExisting: name.indexOf("【既存】") !== -1
  };

  const isTypeFour = /^④/.test(name);

  if (tagged.sample) {
    if (isNewHospital && isTypeFour) return false;
    return true;
  }
  if (tagged.common) {
    if (isNewHospital && isTypeFour) return false;
    return true;
  }

  if (isNewHospital) {
    if (tagged.isExisting) return false;
    if (isTypeFour) return false;
    if (tagged.isNew) return true;
    return !tagged.isExisting;
  } else {
    if (tagged.isNew) return false;
    if (tagged.isExisting) return true;
    return !tagged.isNew;
  }
}

function buildKeywordMap_(S) {
  const map = {};
  addToMap(map, ["会社名", "{会社名}", "｛会社名｝", "法人名", "貴社名", "御社名"], S.companyName);
  addToMap(map, ["病院名", "{病院名}", "｛病院名｝", "病院", "宛名", "貴院名"], S.hospitalName);
  addToMap(map, [
    "代表者名", "{代表者名}", "｛代表者名｝",
    "院長名", "代表者",
    "代表者名（病院側）", "{代表者名（病院側）}", "｛代表者名（病院側）｝"
  ], S.representativeName);
  addToMap(map, ["今日の日付", "{今日の日付}", "｛今日の日付｝", "日付", "作成日", "発行日"], S.dateToday);
  addToMap(map, ["担当者名（モトクル側）", "{担当者名（モトクル側）}", "｛担当者名（モトクル側）｝", "担当者名", "担当"], S.motoCrewPIC);
  addToMap(map, ["台数", "{台数}", "｛台数｝", "最大接続数", "最大同時接続数", "同時接続台数"], S.maxConnections);
  addToMap(map, ["月額", "{月額}", "｛月額｝", "システム利用費 月額", "システム利用費", "月額費用"], S.monthlyFeeExclTax);
  addToMap(map, ["契約締結年月日", "{契約締結年月日}", "｛契約締結年月日｝"], S.contractSigningDateLong || S.contractSigningDate);
  addToMap(map, ["契約締結日（西暦）", "{契約締結日（西暦）}", "｛契約締結日（西暦）｝"], S.contractSigningDate);
  addToMap(map, ["契約締結日", "{契約締結日}", "｛契約締結日｝"], S.contractSigningDay);
  addToMap(map, ["契約締結年", "{契約締結年}", "｛契約締結年｝"], S.contractSigningYear);
  addToMap(map, ["契約締結月", "{契約締結月}", "｛契約締結月｝"], S.contractSigningMonth);
  addToMap(map, ["契約締結月（2桁）", "{契約締結月（2桁）}", "｛契約締結月（2桁）｝"], S.contractSigningMonthPadded);
  addToMap(map, ["契約締結日（数字）", "{契約締結日（数字）}", "｛契約締結日（数字）｝", "契約締結日（日）"], S.contractSigningDay);
  addToMap(map, ["契約締結日（2桁）", "{契約締結日（2桁）}", "｛契約締結日（2桁）｝"], S.contractSigningDayPadded);
  addToMap(map, ["指定年", "{指定年}", "｛指定年｝"], S.contractSigningYear);
  addToMap(map, ["指定月", "{指定月}", "｛指定月｝"], S.contractSigningMonth);
  addToMap(map, ["指定月（2桁）", "{指定月（2桁）}", "｛指定月（2桁）｝"], S.contractSigningMonthPadded);
  addToMap(map, ["指定日", "{指定日}", "｛指定日｝"], S.contractSigningDay);
  addToMap(map, ["指定日（2桁）", "{指定日（2桁）}", "｛指定日（2桁）｝"], S.contractSigningDayPadded);
  addToMap(map, ["契約締結日メッセージ", "{契約締結日メッセージ}", "｛契約締結日メッセージ｝"], S.contractSigningMessage, {
    styles: { bold: true, foregroundColor: "#ff0000" }
  });
  addToMap(map, ["契約期間終了日", "{契約期間終了日}", "｛契約期間終了日｝"], S.contractEndDateLong || S.contractEndDate);

  if (S.oldSystemName) {
    addToMap(map, ["旧システム", "{旧システム}", "｛旧システム｝", "旧カルテ", "旧システム名"], S.oldSystemName);
  }
  if (S.masterDataList) {
    addToMap(map, ["マスタデータリスト", "{マスタデータリスト}", "｛マスタデータリスト｝", "基本マスタデータ", "マスタデータ"], S.masterDataList);
  }
  addToMap(map, ["トランザクションデータ", "{トランザクションデータ}", "｛トランザクションデータ｝", "特定のトランザクションデータ"], S.trxDataList, { allowEmpty: true });
  if (S.totalAmountExclTax) {
    addToMap(map, ["導入費用", "{導入費用}", "｛導入費用｝", "導入費用 総計", "導入費用総計"], S.totalAmountExclTax);
  }
  return map;
}

function addToMap(map, labels, value, options) {
  const allowEmpty = !!(options && options.allowEmpty);
  if (value === null || value === undefined) {
    if (!allowEmpty) return;
    value = "";
  }
  if (typeof value === "string" && value.trim() === "") {
    if (!allowEmpty) return;
  }
  labels.forEach(label => {
    map[normalizeKey_(label)] = createReplacementDescriptor_(value, options);
  });
}

function createReplacementDescriptor_(value, options) {
  if (value && typeof value === "object" && value.text) {
    const base = Object.assign({}, value);
    if (options && options.styles) {
      base.styles = Object.assign({}, options.styles);
    }
    return base;
  }
  const descriptor = { text: String(value) };
  if (options && options.styles) {
    descriptor.styles = Object.assign({}, options.styles);
  }
  return descriptor;
}

function applyTextStyles_(text, start, end, styles) {
  if (!styles || start > end) return;
  if (styles.bold !== undefined) text.setBold(start, end, styles.bold);
  if (styles.italic !== undefined) text.setItalic(start, end, styles.italic);
  if (styles.underline !== undefined) text.setUnderline(start, end, styles.underline);
  if (styles.strikethrough !== undefined) text.setStrikethrough(start, end, styles.strikethrough);
  if (styles.foregroundColor) text.setForegroundColor(start, end, styles.foregroundColor);
  if (styles.backgroundColor) text.setBackgroundColor(start, end, styles.backgroundColor);
  if (styles.fontSize) text.setFontSize(start, end, styles.fontSize);
  if (styles.fontFamily) text.setFontFamily(start, end, styles.fontFamily);
}

function normalizeKey_(s) {
  return String(s).replace(/\s+/g, "")
                  .replace(/[：:（）()]/g, "")
                  .replace(/[{}｛｝]/g, "")
                  .toLowerCase();
}

function postProcessDocument_(doc, fileName, S) {
  if (S.trxDataList) return;
  const body = doc.getBody();
  if (/^③/.test(fileName)) {
    body.replaceText("及び特定のトランザクションデータ（[^）]*）", "");
  }
  if (/^④/.test(fileName)) {
    body.replaceText("及び特定のトランザクションデータ（[^）]*）", "");
  }
  body.replaceText("（）", "");
}

function filterUnresolvedPlaceholders_(unresolved, fileName, S) {
  if (!unresolved || !unresolved.length) return [];
  return unresolved.filter(item => {
    if (!S.trxDataList && (/^③/.test(fileName) || /^④/.test(fileName))) {
      if (item.highlighted && item.highlighted.indexOf("トランザクションデータ") !== -1) {
        return false;
      }
    }
    return true;
  });
}

function replaceYellowHighlightsEfficient_(doc, labelMap) {
  const unresolved = [];
  const body = doc.getBody();
  const replacements = [];
  collectYellowHighlights_(body, replacements, labelMap, unresolved);
  replacements.sort((a, b) => {
    if (a.text === b.text) return b.start - a.start;
    return 0;
  });
  replacements.forEach(r => {
    try {
      const text = r.text;
      const desc = r.replacement;
      const replacementText = (desc && typeof desc === "object") ? String(desc.text || "") : String(desc || "");
      text.deleteText(r.start, r.end);
      if (replacementText.length) {
        text.insertText(r.start, replacementText);
        const end = r.start + replacementText.length - 1;
        if (r.attrs) text.setAttributes(r.start, end, r.attrs);
        if (desc && typeof desc === "object" && desc.styles) {
          applyTextStyles_(text, r.start, end, desc.styles);
        }
        if (r.bgColor) {
          text.setBackgroundColor(r.start, end, r.bgColor);
        }
      }
    } catch (e) {
      Logger.log("置換エラー: " + e.toString());
    }
  });
  return unresolved;
}

function collectYellowHighlights_(elem, replacements, labelMap, unresolved) {
  const type = elem.getType && elem.getType();
  if (!type) return;

  if (type === DocumentApp.ElementType.TEXT) {
    const text = elem.asText();
    const full = text.getText();
    if (!full) return;

    const idx = text.getTextAttributeIndices();
    const contexts = getContextTexts_(text);

    let blockStart = -1;
    for (let i = 0; i < idx.length; i++) {
      const start = idx[i];
      const end = (i + 1 < idx.length) ? idx[i + 1] - 1 : full.length - 1;
      const bg = (text.getBackgroundColor(start) || "").toLowerCase();
      const isYellow = isYellow_(bg);

      if (isYellow && blockStart === -1) {
        blockStart = start;
      }
      const nextIsYellow = (i + 1 < idx.length)
        ? isYellow_((text.getBackgroundColor(idx[i + 1]) || "").toLowerCase())
        : false;

      if (isYellow && (!nextIsYellow)) {
        const blockEnd = end;
        const highlighted = full.substring(blockStart, blockEnd + 1).trim();
        const replacement = decideReplacement_(contexts, highlighted, labelMap);

        if (replacement != null) {
          replacements.push({
            text: text,
            start: blockStart,
            end: blockEnd,
            replacement: replacement,
            attrs: text.getAttributes(blockStart),
            bgColor: text.getBackgroundColor(blockStart)
          });
        } else {
          unresolved.push({
            paragraph: (contexts[0] || "").slice(0, 120),
            leftCell: (contexts[1] || "").slice(0, 120),
            highlighted
          });
        }
        blockStart = -1;
      }
    }
    return;
  }

  const n = elem.getNumChildren && elem.getNumChildren();
  for (let i = 0; i < (n || 0); i++) {
    collectYellowHighlights_(elem.getChild(i), replacements, labelMap, unresolved);
  }
}

function decideReplacement_(contexts, highlighted, map) {
  const tok = normalizeKey_(highlighted);
  if (tok && map.hasOwnProperty(tok)) {
    return map[tok];
  }
  for (const ctx of contexts) {
    const k = normalizeKey_(ctx || "");
    if (!k) continue;
    for (const key in map) {
      if (k.indexOf(key) !== -1) return map[key];
    }
  }
  return null;
}

function isYellow_(c) {
  if (!c) return false;
  const hex = c.toLowerCase();
  return (hex === "#ffff00" || hex === "#ff0" || 
          hex === "#fff176" || hex === "#ffee58" || 
          hex.indexOf("yellow") !== -1);
}

function getContextTexts_(text) {
  const result = [];
  result.push(getParagraphText_(text));
  const left = getLeftCellText_(text);
  if (left) result.push(left);
  return result;
}

function getParagraphText_(text) {
  let p = text.getParent();
  while (p && !p.getText && p.getParent) p = p.getParent();
  return (p && p.getText) ? p.getText() : "";
}

function getLeftCellText_(text) {
  let cell = null;
  let cur = text;
  while (cur && cur.getParent) {
    cur = cur.getParent();
    if (!cur || !cur.getType) break;
    if (cur.getType() === DocumentApp.ElementType.TABLE_CELL) {
      cell = cur.asTableCell();
      break;
    }
  }
  if (!cell) return "";

  let row;
  try { row = cell.getParent().asTableRow(); } catch (e) { return ""; }
  if (!row || !row.getNumCells) return "";

  const n = row.getNumCells();
  let cellIndex = -1;
  for (let i = 0; i < n; i++) {
    try {
      if (row.getCell(i) === cell) {
        cellIndex = i;
        break;
      }
    } catch (e) {}
  }

  if (cellIndex > 0) {
    try { return row.getCell(cellIndex - 1).getText(); } catch (e) {}
  }
  return "";
}

function isSampleFileName_(name) {
  return name.indexOf("【見本】") !== -1;
}
