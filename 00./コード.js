// ================================
// File: Code.gs
// ================================

// ▼初期ユーザー（settings_signals が無い場合の初期投入に使用）
const USERS = [
  {
    key: 'hasegawa',
    label: '長谷川',
    sheet: 'data_hasegawa',
    signals: {
      A: '英語：シャドテン提出＋Duo/mikan',
      B: '健康：徒歩通勤 or 自炊 or 筋トレ',
      C: '読書：1ページ'
    }
  },
  {
    key: 'maruyama',
    label: '丸山',
    sheet: 'data_maruyama',
    signals: {
      A: '英語：リスニング20分 or 英会話10分',
      B: '健康：ストレッチ or 散歩 or 早寝',
      C: '学び：動画/記事1本'
    }
  }
];

const SETTINGS_SHEET = 'settings_signals';

// 9列（SigAName/SigBName/SigCName を保存）
const DATA_HEADERS = ['Date','Mood','SigA','SigB','SigC','SigAName','SigBName','SigCName','Notes'];

// Notes 追記の区切り（ご指定どおり半角スペース）
const NOTES_APPEND_SEPARATOR = ' ';

// ===== 起動時の移行・整備 =====
function migrateIfNeeded_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const old = ss.getSheetByName('data');
  const hasH = ss.getSheetByName('data_hasegawa');
  if (old && !hasH){ old.setName('data_hasegawa'); }

  // 各ユーザーのデータシートをスキーマ保証（9列）
  for (var i=0;i<USERS.length;i++){
    ensureDataSheet_(USERS[i].sheet);
  }

  // 設定シート作成＆初期投入（無ければ）
  ensureSettingsSheet_();
  
  // 新規シート作成（Telegram通知機能用）
  ensureDashCacheSheet_();
  ensureKPITargetsSheet_();
  ensureBooksReadSheet_();
  ensureBookRecommendationsSheet_();
  ensureArticleQueueSheet_();
  ensureFutureFeaturesSheet_();
  ensureArticlePreferencesSheet_();
}

function ensureDataSheet_(sheetName){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet){ sheet = ss.insertSheet(sheetName); }

  // 列数を最低限 9 列に
  if (sheet.getMaxColumns() < DATA_HEADERS.length){
    sheet.insertColumnsAfter(sheet.getMaxColumns(), DATA_HEADERS.length - sheet.getMaxColumns());
  }

  // ヘッダー整備
  var headerRange = sheet.getRange(1,1,1,DATA_HEADERS.length);
  var headerVals = headerRange.getValues()[0];
  if (headerVals.join('') === ''){
    headerRange.setValues([DATA_HEADERS]);
  } else {
    // 名称を強制上書き（足りない列は空になるがOK）
    headerRange.setValues([DATA_HEADERS]);
  }
  return sheet;
}

// 設定シート（rotate前提、periodDays=1、startDate=2025-09-06）
function ensureSettingsSheet_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SETTINGS_SHEET);
  if (!sheet){
    sheet = ss.insertSheet(SETTINGS_SHEET);
    var headers = ['userKey','signalKey','order','label','periodDays','startDate'];
    sheet.getRange(1,1,1,headers.length).setValues([headers]);

    var rows = [];
    var baseStart = '2025-09-06'; // すべての基準日
    for (var i=0;i<USERS.length;i++){
      var u = USERS[i];

      // A: 固定相当（1件, periodDays=1）
      rows.push([u.key,'A',1,u.signals.A,1,baseStart]);

      // B:
      if (u.key === 'hasegawa'){
        // 指定：2ローテ（period=1, startDate=同じでOK）
        rows.push([u.key,'B',1,'健康：筋トレ',1,baseStart]);
        rows.push([u.key,'B',2,'健康：徒歩通勤',1,baseStart]);
      } else {
        // その他ユーザーは固定相当（1件）
        rows.push([u.key,'B',1,u.signals.B,1,baseStart]);
      }

      // C: デフォルトで 3 ローテ（例示。内容は後で自由編集可）
      rows.push([u.key,'C',1,u.signals.C,1,baseStart]);
      rows.push([u.key,'C',2,u.signals.C + '（バリアント2）',1,baseStart]);
      rows.push([u.key,'C',3,u.signals.C + '（バリアント3）',1,baseStart]);
    }
    sheet.getRange(2,1,rows.length,rows[0].length).setValues(rows);
  }
  return sheet;
}

// ===== 新規シート作成（Telegram通知機能用） =====

// dash_cache: 送信履歴を保存（二重送信防止用）
function ensureDashCacheSheet_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('dash_cache');
  if (!sheet){
    sheet = ss.insertSheet('dash_cache');
    var headers = ['date','time_slot','sent_at','message_preview'];
    sheet.getRange(1,1,1,headers.length).setValues([headers]);
  }
  return sheet;
}

// kpi_targets: 目標設定（メイン目標とサブ目標）
function ensureKPITargetsSheet_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('kpi_targets');
  if (!sheet){
    sheet = ss.insertSheet('kpi_targets');
    var headers = ['target_name','target_date','category','priority','notes','status'];
    sheet.getRange(1,1,1,headers.length).setValues([headers]);
    
    // 初期データ：メイン目標（29歳誕生日：海外企業内定）
    var initialRows = [
      ['29歳誕生日：海外AnimalTech企業の内定', '2030-01-26', 'career', 'main', 'メイン目標：すべての行動はこのために', 'active'],
      ['27歳：IELTS 7.0', '2028-01-26', 'english', 'sub', 'サブ目標：メイン目標達成のための英語力', 'active'],
      ['1年以内：Dressage AI Secretary MVP公開', '2026-01-26', 'product', 'sub', 'サブ目標：実績作り', 'active']
    ];
    sheet.getRange(2,1,initialRows.length,headers.length).setValues(initialRows);
  } else {
    // 既存シートの場合、statusカラムを追加（なければ）
    var lastCol = sheet.getLastColumn();
    var headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var hasStatus = false;
    for (var h = 0; h < headerRow.length; h++){
      if (String(headerRow[h]).toLowerCase() === 'status'){
        hasStatus = true;
        break;
      }
    }
    
    if (!hasStatus){
      // statusカラムを追加
      sheet.insertColumnAfter(lastCol);
      sheet.getRange(1, lastCol + 1).setValue('status');
      // 既存データにデフォルト値 'active' を設定
      var dataLastRow = sheet.getLastRow();
      if (dataLastRow >= 2){
        var defaultStatus = [];
        for (var r = 2; r <= dataLastRow; r++){
          defaultStatus.push(['active']);
        }
        sheet.getRange(2, lastCol + 1, defaultStatus.length, 1).setValues(defaultStatus);
      }
    }
    
    // 不足しているサブ目標を追加（重複チェック付き）
    addSubTargetsIfNeeded_(sheet);
  }
  return sheet;
}

// サブ目標を追加（既存の目標と重複しないようにチェック）
function addSubTargetsIfNeeded_(sheet){
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return; // ヘッダーのみの場合は初期データ作成時に処理される
  
  var existingTargets = sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(function(row){ return row[0]; });
  
  var newTargets = [
    ['28歳：IELTS 7.5', '2029-01-26', 'english', 'sub', 'サブ目標：27歳で7.0達成後、さらに向上', 'waiting'],
    ['月1回：日本語本×1冊＋英語本×1冊', '2099-12-31', 'reading', 'sub', '継続目標：毎月達成を目指す（日付は目安）', 'active'],
    ['AIセクレタリー完成後：追加プロダクト2つ', '2027-12-31', 'product', 'sub', 'サブ目標：AIセクレタリー完成後に2つ追加で作る', 'waiting'],
    ['日々の健康習慣：1万歩/プロテイン/食事/ランニング', '2099-12-31', 'health', 'sub', '継続目標：毎日の習慣として維持', 'active']
  ];
  
  var rowsToAdd = [];
  for (var i = 0; i < newTargets.length; i++){
    var targetName = newTargets[i][0];
    // 既に存在する目標は追加しない
    if (existingTargets.indexOf(targetName) === -1){
      rowsToAdd.push(newTargets[i]);
    }
  }
  
  if (rowsToAdd.length > 0){
    var nextRow = lastRow + 1;
    sheet.getRange(nextRow, 1, rowsToAdd.length, newTargets[0].length).setValues(rowsToAdd);
  }
}

// 公開関数：サブ目標を手動で追加する
// 使い方: addSubTarget('目標名', '2025-12-31', 'category', 'メモ', 'active')
function addSubTarget(targetName, targetDate, category, notes, status){
  if (!targetName) throw new Error('目標名は必須です');
  if (!targetDate) targetDate = '2099-12-31'; // 日付未指定の場合は継続目標として扱う
  if (!category) category = 'general';
  if (!notes) notes = '';
  if (!status) status = 'active'; // デフォルトは'active'
  
  var sheet = ensureKPITargetsSheet_();
  var lastRow = sheet.getLastRow();
  
  // 重複チェック
  if (lastRow >= 2){
    var existingTargets = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < existingTargets.length; i++){
      if (existingTargets[i][0] === targetName){
        return { ok: false, message: '同じ目標名が既に存在します' };
      }
    }
  }
  
  // 追加
  var normalizedDate = normalizeDate_(targetDate);
  var newRow = [targetName, normalizedDate, category, 'sub', notes, status];
  sheet.appendRow(newRow);
  
  return { ok: true, message: 'サブ目標を追加しました' };
}

// books_read: 読んだ本のリスト
function ensureBooksReadSheet_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('books_read');
  if (!sheet){
    sheet = ss.insertSheet('books_read');
    var headers = ['title','author','last_updated','notes','is_week_book','language'];
    sheet.getRange(1,1,1,headers.length).setValues([headers]);
    // title: 本のタイトル
    // author: 著者名（カンマ区切り可）
    // last_updated: 最終編集日（自動）
    // notes: 感想（長文対応）
    // is_week_book: 週次レポートで紹介した本かどうか（TRUE/FALSE）
    // language: 'ja' or 'en'（自動判定または手動）
  }
  return sheet;
}

// book_recommendations: 日記ベースの本推薦結果を保存
function ensureBookRecommendationsSheet_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('book_recommendations');
  if (!sheet){
    sheet = ss.insertSheet('book_recommendations');
    var headers = ['date','title','author','language','reason','source_context','priority','status'];
    sheet.getRange(1,1,1,headers.length).setValues([headers]);
    // date: 推薦生成日 (YYYY-MM-DD)
    // language: 'ja' or 'en'
    // priority: 'high','normal','low'
    // status: 'pending','read','ignored'
  } else {
    var headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var expectedHeaders = ['date','title','author','language','reason','source_context','priority','status'];
    var needsUpdate = false;
    for (var i = 0; i < expectedHeaders.length; i++){
      if (headerRow[i] !== expectedHeaders[i]){
        needsUpdate = true;
        break;
      }
    }
    if (needsUpdate){
      sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
      Logger.log('book_recommendationsシートのヘッダーを更新しました');
    }
  }
  return sheet;
}

// article_queue: 記事キュー（手動登録・RSS取得・AI検索の記事を保存）
function ensureArticleQueueSheet_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('article_queue');
  if (!sheet){
    sheet = ss.insertSheet('article_queue');
    var headers = ['url','title','language','added_date','used_date','category','priority','source','summary_en','summary_ja'];
    sheet.getRange(1,1,1,headers.length).setValues([headers]);
    // language: 'en' or 'ja'
    // priority: 'high' or 'normal'
    // source: 'manual', 'rss', 'ai_search'
    // summary_en, summary_ja: OpenAIで生成した要約
  }
  return sheet;
}

// 記事選定の好み・重み調整シート
// headers: ['type','key','weight','note']
// type: 'fav_keyword' | 'ai_tech_keyword' | 'fav_domain' | 'exclude_keyword'
function ensureArticlePreferencesSheet_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('article_preferences');
  if (!sheet){
    sheet = ss.insertSheet('article_preferences');
    var headers = ['type','key','weight','note'];
    sheet.getRange(1,1,1,headers.length).setValues([headers]);

    var rows = [
      ['fav_keyword','獣医', 4, '動物・獣医・畜産・酪農・農業を強くする'],
      ['fav_keyword','畜産', 4, ''],
      ['fav_keyword','酪農', 4, ''],
      ['fav_keyword','落農', 4, '誤変換も拾う'],
      ['fav_keyword','農業', 4, ''],
      ['fav_keyword','veterinary', 4, ''],
      ['fav_keyword','livestock', 4, ''],
      ['fav_keyword','dairy', 4, ''],
      ['fav_keyword','agriculture', 4, ''],
      ['ai_tech_keyword','AI', 0, 'AI単独は弱め。共起で強化'],
      ['ai_tech_keyword','テクノロジー', 0, ''],
      ['ai_tech_keyword','machine learning', 0, ''],
      ['fav_domain','veterinarypracticenews.com', 2, '好きなドメイン'],
      ['fav_domain','farmprogress.com', 2, ''],
      ['fav_domain','agweb.com', 2, ''],
      ['fav_domain','thecattlesite.com', 2, ''],
      ['fav_domain','dairyherd.com', 2, ''],
      ['fav_domain','beefmagazine.com', 2, ''],
      ['exclude_keyword','就職', -10, '海外就職系は除外'],
      ['exclude_keyword','転職', -10, ''],
      ['exclude_keyword','採用', -10, ''],
      ['exclude_keyword','career', -10, ''],
      ['exclude_keyword','hiring', -10, ''],
      ['exclude_keyword','job', -10, ''],
      ['exclude_keyword','海外就職', -10, ''],
      ['exclude_keyword','海外転職', -10, '']
    ];
    sheet.getRange(2,1,rows.length,headers.length).setValues(rows);
  }
  return sheet;
}

// future_features: 将来実装したい機能のリスト
function ensureFutureFeaturesSheet_(){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('future_features');
  if (!sheet){
    sheet = ss.insertSheet('future_features');
    var headers = ['feature_name','description','priority','status','notes','created_date'];
    sheet.getRange(1,1,1,headers.length).setValues([headers]);
    
    // 初期データ：将来実装したい機能
    var initialRows = [
      ['Duolingo学習データ可視化', 'Duolingoの学習時間を自動的に可視化する機能。手動インポート方式（推奨）またはAndroid/iOSアプリ開発。実装時間: 2-3時間（手動方式）。運用時間: 毎日1-2分。', 'medium', 'pending', '詳細はduolingo_feasibility.md参照', todayIso_()],
      ['週次レポート機能', '毎週土曜日の夜22:00に週次レポートを送信。達成率、ムード傾向、streak、読書進捗、Weekly Insights、Book of the Week、今週紹介した記事を含む。', 'high', 'pending', '詳細はweekly_report_mockup.md参照', todayIso_()],
      ['進捗可視化ダッシュボード', '週次・月次の進捗をグラフで可視化。マイルストーン通知、月次サマリーなど。', 'medium', 'pending', '進捗可視化の改善案3つを検討中', todayIso_()],
      ['記事の品質向上機能', 'ユーザーが記事を評価（良い/悪い）できる機能。評価に基づいて記事選定を改善。', 'low', 'pending', '後回しでOK', todayIso_()],
      ['本の自動推薦機能', '読んだ本の感想を分析して、次の本をAIが推薦する機能。', 'low', 'pending', '将来的な拡張', todayIso_()]
    ];
    sheet.getRange(2,1,initialRows.length,headers.length).setValues(initialRows);
    // priority: 'high', 'medium', 'low'
    // status: 'pending', 'in_progress', 'completed', 'cancelled'
  } else {
    // 既存シートの場合、新しい機能を追加（重複チェック付き）
    addFutureFeaturesIfNeeded_(sheet);
  }
  return sheet;
}

// 将来機能を追加（重複チェック付き）
function addFutureFeaturesIfNeeded_(sheet){
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  
  var existingFeatures = sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(function(row){ return row[0]; });
  
  var newFeatures = [
    ['記事の重複チェック機能', '同じ記事を複数回紹介しないように、URLの重複をチェックする機能。', 'medium', 'pending', 'article_queueシートで管理', todayIso_()],
    ['記事のカテゴリ自動分類', '記事を自動的にカテゴリ分類（獣医/農業/テクノロジーなど）。AIを使用。', 'low', 'pending', '将来的な拡張', todayIso_()],
    ['学習時間の自動記録', 'Duolingo以外の学習時間も記録できる機能（シャドテン、読書など）。', 'low', 'pending', 'Duolingo機能の拡張', todayIso_()],
    ['目標達成率の可視化', '各目標の達成率をグラフで表示。進捗を視覚的に把握。', 'medium', 'pending', '進捗可視化の一部', todayIso_()],
    ['日記の自動分析', '日記の内容をAIで分析して、感情の傾向や課題を抽出。', 'low', 'pending', '将来的な拡張', todayIso_()],
    ['コンテンツ6種ローテーション配信', '記事・論文・本（日本語/英語）を、朝と夜でローテーションしながら配信する機能。', 'medium', 'pending', 'animaltech/一般テックをバランスよく学ぶための土台', todayIso_()],
    ['音声日記＋AI対話インポート', '音声でAIと会話した内容を自動で文字起こしし、日記としてスプレッドシートに保存する機能。', 'high', 'pending', 'Whisperや外部サービスと連携', todayIso_()],
    ['ポッドキャスト自動配信', 'AIとの会話音声をそのまま、または軽く編集してポッドキャストとして配信する機能。', 'low', 'pending', '音声インフラ・配信サービスと連携', todayIso_()],
    ['日記ベースの本推薦（強化版）', '日記の内容やムードから悩みを抽出し、その時の自分に合う本を日本語・英語で推薦する機能。', 'medium', 'pending', 'books_readシートと連携', todayIso_()],
    ['日記RAGパーソナル知識ベース', '日記データをベクトルDBに保存し、RAGで過去の自分の考えを参照しながらアドバイスを返す機能。', 'low', 'pending', 'Cloud FunctionsやベクトルDBと連携', todayIso_()],
    ['外部マイクロサービス連携（RSS集約）', 'Cloud FunctionsやGitHub ActionsでRSSを集約・前処理し、GAS側は結果だけを取得する構成。', 'low', 'pending', 'パフォーマンス・保守性の向上', todayIso_()],
    ['アニマルテック記事比率チューニング', 'アニマルテック50%、アグリテック10%、スペースファーミング5%など、カテゴリ別の出現比率を細かく制御する機能。', 'medium', 'pending', 'topicローテーションと組み合わせて利用', todayIso_()]
  ];
  
  var rowsToAdd = [];
  for (var i = 0; i < newFeatures.length; i++){
    var featureName = newFeatures[i][0];
    if (existingFeatures.indexOf(featureName) === -1){
      rowsToAdd.push(newFeatures[i]);
    }
  }
  
  if (rowsToAdd.length > 0){
    var nextRow = lastRow + 1;
    sheet.getRange(nextRow, 1, rowsToAdd.length, newFeatures[0].length).setValues(rowsToAdd);
  }
}

// ===== 設定ロード（列名ベースで柔軟に読む） =====
function readSettings_(){
  ensureSettingsSheet_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SETTINGS_SHEET);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  // ヘッダー行の列名→index
  var header = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(function(h){return String(h||'').trim();});
  function idx(name){ var i=header.indexOf(name); return i>=0? i : -1; }
  var iUser = idx('userKey');
  var iSig  = idx('signalKey');
  var iMode = idx('mode');
  var iOrd  = idx('order');
  var iLab  = idx('label');
  var iPer  = idx('periodDays');
  var iStart= idx('startDate');

  var rows = sheet.getRange(2,1,lastRow-1, sheet.getLastColumn()).getValues();

  // cfg[userKey][signalKey] = { labels:[...], periodDays:1, startDate:'YYYY-MM-DD' }
  var cfg = {};
  var DEFAULT_START = '2025-09-06';

  for (var r=0;r<rows.length;r++){
    var row = rows[r];
    var userKey = (iUser>=0? String(row[iUser]||'').trim() : '');
    var signalKey = (iSig>=0? String(row[iSig]||'').trim().toUpperCase() : '');
    var mode  = (iMode>=0? String(row[iMode]||'').trim().toLowerCase() : '');
    var order = (iOrd>=0? parseInt(row[iOrd],10)||1 : 1);
    var label = (iLab>=0? String(row[iLab]||'').trim() : '');
    var per   = (iPer>=0? (row[iPer]===''? null : (parseInt(row[iPer],10)||null)) : null);
    var start = (iStart>=0? String(row[iStart]||'').trim() : '');

    if (!userKey || !signalKey || !label) continue;
    if (!cfg[userKey]) cfg[userKey] = {};
    if (!cfg[userKey][signalKey]) cfg[userKey][signalKey] = { labels: [], periodDays: null, startDate: '', mode: '' };

    var sigCfg = cfg[userKey][signalKey];
    if (mode && !sigCfg.mode){ sigCfg.mode = mode; }

    var startNorm = start ? normalizeDate_(start) : '';
    var entry = {
      order: order,
      label: label,
      periodDays: per,
      startDate: startNorm
    };
    sigCfg.labels.push(entry);
    if (per && (!sigCfg.periodDays || sigCfg.periodDays <= 0)){ sigCfg.periodDays = per; }
    if (startNorm){
      if (!sigCfg.startDate){
        sigCfg.startDate = startNorm;
      } else if (startNorm < sigCfg.startDate){
        sigCfg.startDate = startNorm;
      }
    }
  }

  // 並べ替え＆フォールバック
  for (var uk in cfg){
    for (var sk in cfg[uk]){
      var obj = cfg[uk][sk];
      obj.labels.sort(function(a,b){ return a.order - b.order; });
      if (!obj.labels.length){
        // 最低限のフォールバック
        obj.labels = [{ order:1, label: defaultLabel_(sk), periodDays: 1, startDate: DEFAULT_START }];
      }
      // periodDays 未設定や startDate 欠損の最終フォールバック
      if (!obj.periodDays || obj.periodDays <= 0) obj.periodDays = 1;
      if (!obj.startDate) obj.startDate = DEFAULT_START;
      if (!obj.mode) obj.mode = (obj.labels.length > 1 ? 'rotate' : 'static');
      for (var li=0; li<obj.labels.length; li++){
        if (!obj.labels[li].periodDays || obj.labels[li].periodDays <= 0){
          obj.labels[li].periodDays = obj.periodDays;
        }
        if (!obj.labels[li].startDate){
          obj.labels[li].startDate = obj.startDate;
        } else {
          obj.labels[li].startDate = normalizeDate_(obj.labels[li].startDate);
        }
      }
    }
  }
  return cfg;
}

function defaultLabel_(signalKey){
  if (signalKey === 'A') return 'シグナルA';
  if (signalKey === 'B') return 'シグナルB';
  return 'シグナルC';
}

function normalizeDate_(s){
  var t = String(s||'').trim().replace(/\//g,'-');
  // 簡易フォーマット補正（YYYY-M-D→YYYY-MM-DD）
  var m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m){
    var mm = ('0'+m[2]).slice(-2), dd=('0'+m[3]).slice(-2);
    return m[1] + '-' + mm + '-' + dd;
  }
  return t;
}

// URL正規化（重複判定用）
function normalizeUrl_(url){
  if (!url) return '';
  var u = String(url).trim();
  // フラグメント・クエリを除去（トラッキング対策）
  var hashIdx = u.indexOf('#');
  if (hashIdx >= 0) u = u.substring(0, hashIdx);
  var qIdx = u.indexOf('?');
  if (qIdx >= 0) u = u.substring(0, qIdx);
  // プロトコル正規化 + www除去
  u = u.replace(/^http:\/\//i, 'https://');
  u = u.replace(/^https?:\/\/www\./i, 'https://');
  // ホスト部を小文字化
  var m = u.match(/^(https?:\/\/)([^\/]+)(\/.*)?$/i);
  if (m){
    var scheme = m[1];
    var host = m[2].toLowerCase();
    var path = m[3] || '';
    u = scheme + host + path;
  }
  // 末尾のスラッシュを除去
  if (u.length > 1 && u.endsWith('/')){
    u = u.slice(0, -1);
  }
  return u;
}

// 過去N日間に使用された記事のドメイン出現回数を取得
function getRecentDomainCounts_(days){
  var sheet = ensureArticleQueueSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  var since = new Date(new Date().getTime() - (days||30)*24*60*60*1000);
  var rows = sheet.getRange(2,1,lastRow-1,5).getValues(); // url,title,lang,added,used
  var map = {};
  for (var i=0; i<rows.length; i++){
    var used = rows[i][4];
    var url = rows[i][0];
    if (!used || !url) continue;
    var usedDate = (used instanceof Date) ? used : new Date(used);
    if (isNaN(usedDate.getTime()) || usedDate < since) continue;
    try {
      var u = normalizeUrl_(url);
      var m = u.match(/^https?:\/\/([^\/]+)/i);
      if (!m) continue;
      var host = m[1].toLowerCase().replace(/^www\./,'');
      map[host] = (map[host]||0) + 1;
    } catch (e) {}
  }
  return map;
}

// 記事選定の好み設定を読み込み
function readArticlePreferences_(){
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('article_preferences');
  if (!sheet){
    ensureArticlePreferencesSheet_();
    sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('article_preferences');
  }
  var lastRow = sheet.getLastRow();
  var prefs = {
    favKeywords: [],
    favKeywordWeights: {},
    aiTechKeywords: [],
    aiTechKeywordWeights: {},
    favDomains: {},
    excludeKeywords: [],
    excludeKeywordWeights: {}
  };
  if (lastRow < 2) return prefs;

  var rows = sheet.getRange(2,1,lastRow-1,4).getValues();
  for (var i=0;i<rows.length;i++){
    var type = String(rows[i][0]||'').trim();
    var key = String(rows[i][1]||'').trim();
    var weightRaw = rows[i][2];
    var weight = 0;
    if (typeof weightRaw === 'number') weight = weightRaw;
    else if (typeof weightRaw === 'string' && weightRaw.trim() !== '' && !isNaN(Number(weightRaw))) weight = Number(weightRaw);
    if (!key) continue;
    var keyLower = key.toLowerCase();
    if (type === 'fav_keyword'){
      prefs.favKeywords.push(key);
      prefs.favKeywordWeights[keyLower] = weight;
    } else if (type === 'ai_tech_keyword'){
      prefs.aiTechKeywords.push(key);
      prefs.aiTechKeywordWeights[keyLower] = weight;
    } else if (type === 'fav_domain'){
      // ドメインは小文字ホストで管理
      prefs.favDomains[keyLower.replace(/^www\./,'')] = (weight || 2);
    } else if (type === 'exclude_keyword'){
      prefs.excludeKeywords.push(key);
      prefs.excludeKeywordWeights[keyLower] = (weight || -10);
    }
  }
  return prefs;
}

// 指定日のラベル算出（rotate固定）
function computeSignalLabel_(cfgForSig, dateStr){
  if (!cfgForSig || !cfgForSig.labels || !cfgForSig.labels.length){
    return '';
  }
  var mode = String(cfgForSig.mode || '').toLowerCase();
  var entries = cfgForSig.labels.map(function(x){
    return {
      label: x.label,
      periodDays: x.periodDays || cfgForSig.periodDays || 1,
      startDate: x.startDate || cfgForSig.startDate || '2025-09-06'
    };
  });
  if (entries.length === 0) return '';
  if (mode === 'static' || entries.length === 1){
    return entries[0].label || '';
  }
  var dayMs = 86400000;
  var baseTs = null;
  for (var i=0;i<entries.length;i++){
    var st = normalizeDate_(entries[i].startDate);
    var ts = new Date(st + 'T00:00:00').getTime();
    if (isNaN(ts)) continue;
    if (baseTs === null || ts < baseTs){ baseTs = ts; }
  }
  if (baseTs === null){
    var fallback = normalizeDate_(cfgForSig.startDate || '2025-09-06');
    baseTs = new Date(fallback + 'T00:00:00').getTime();
  }
  if (isNaN(baseTs)) baseTs = new Date().setHours(0,0,0,0);
  var targetTs = new Date(normalizeDate_(dateStr) + 'T00:00:00').getTime();
  if (isNaN(targetTs)) targetTs = new Date().setHours(0,0,0,0);
  var diffDays = Math.floor((targetTs - baseTs)/dayMs);
  if (!isFinite(diffDays)) diffDays = 0;
  var totalCycle = 0;
  for (var j=0;j<entries.length;j++){
    var span = parseInt(entries[j].periodDays,10);
    if (isNaN(span) || span <= 0) span = 1;
    entries[j].periodDays = span;
    totalCycle += span;
  }
  if (totalCycle <= 0) totalCycle = entries.length;
  var dayInCycle = ((diffDays % totalCycle) + totalCycle) % totalCycle;
  var acc = 0;
  for (var k=0;k<entries.length;k++){
    var dur = entries[k].periodDays;
    if (dayInCycle < acc + dur){
      return entries[k].label || '';
    }
    acc += dur;
  }
  return entries[entries.length-1].label || '';
}

function computeAllNamesForDate_(userKey, dateStr){
  var cfg = readSettings_();
  var ucfg = cfg[userKey] || {};
  var aName = computeSignalLabel_(ucfg['A'], dateStr) || defaultLabel_('A');
  var bName = computeSignalLabel_(ucfg['B'], dateStr) || defaultLabel_('B');
  var cName = computeSignalLabel_(ucfg['C'], dateStr) || defaultLabel_('C');
  return { aName: aName, bName: bName, cName: cName };
}

function todayIso_(){
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function addDaysIso_(iso, days){
  var base = new Date(normalizeDate_(iso) + 'T00:00:00');
  if (isNaN(base.getTime())) base = new Date();
  base.setDate(base.getDate() + Number(days || 0));
  return Utilities.formatDate(base, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function ensureMissingDateRows_(sheet, daysBack){
  var maxDays = Math.min(Math.max(Number(daysBack || 60), 1), 365);
  var today = todayIso_();
  var earliestTarget = addDaysIso_(today, -(maxDays-1));

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var vals = sheet.getRange(2,1,lastRow-1,1).getValues();
  var dateSet = {};
  var minDate = null;
  for (var i=0;i<vals.length;i++){
    var v = vals[i][0];
    if (!v) continue;
    var iso = (v instanceof Date)
      ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd')
      : normalizeDate_(v);
    if (!iso) continue;
    if (iso < earliestTarget || iso > today) continue;
    dateSet[iso] = true;
    if (!minDate || iso < minDate){ minDate = iso; }
  }
  if (!minDate) minDate = earliestTarget;

  var rowsToAdd = [];
  var cursor = minDate;
  var guard = 0;
  while (cursor <= today){
    if (!dateSet[cursor]){
      var row = [cursor];
      for (var c=1;c<DATA_HEADERS.length;c++){ row.push(''); }
      rowsToAdd.push(row);
      dateSet[cursor] = true;
    }
    cursor = addDaysIso_(cursor, 1);
    guard++;
    if (guard > 370) break;
  }
  if (rowsToAdd.length){
    var lastBefore = sheet.getLastRow();
    sheet.insertRowsAfter(lastBefore, rowsToAdd.length);
    sheet.getRange(lastBefore + 1, 1, rowsToAdd.length, DATA_HEADERS.length).setValues(rowsToAdd);
    sheet.sort(1);
  }
}

function clearMissingNotification_(userKey, dateStr){
  if (userKey !== 'hasegawa') return;
  if (normalizeDate_(dateStr) !== todayIso_()) return;
  PropertiesService.getScriptProperties().deleteProperty('missing_notice_' + userKey);
}

function notifyMissingEntryIfNeeded_(userKey, rows){
  if (userKey !== 'hasegawa') return;
  var today = todayIso_();
  var hasToday = rows.some(function(row){ return row.date === today; });
  var props = PropertiesService.getScriptProperties();
  var key = 'missing_notice_' + userKey;
  if (hasToday){
    props.deleteProperty(key);
    return;
  }
  if (props.getProperty(key) === today) return;
  try {
    MailApp.sendEmail(
      'napya0126@gmail.com',
      'KPI未入力のお知らせ',
      '本日（' + today + '）の長谷川さんのKPI入力がまだ確認できません。ご確認ください。'
    );
  } catch (err) {
    Logger.log('missing-entry notification failed: ' + err);
  }
  props.setProperty(key, today);
}

function isSignalCompleteValue_(val){
  if (!val) return false;
  var t = String(val).trim();
  if (!t) return false;
  if (t === '◯' || t === '○') return true;
  var upper = t.toUpperCase();
  return upper === 'O' || upper === 'Ｏ';
}

function countCompletedSignals_(sigA, sigB, sigC){
  var total = 0;
  if (isSignalCompleteValue_(sigA)) total++;
  if (isSignalCompleteValue_(sigB)) total++;
  if (isSignalCompleteValue_(sigC)) total++;
  return total;
}

// ===== 公開API =====
function getAppConfig(){
  migrateIfNeeded_();
  var cfg = readSettings_();
  var usersView = USERS.map(function(u){
    function toClient(sk){
      var c = (cfg[u.key] && cfg[u.key][sk]) ? cfg[u.key][sk] : null;
      if (!c) {
        return {
          labels: [{ label: u.signals[sk], periodDays: 1, startDate: '2025-09-06' }],
          periodDays: 1,
          startDate: '2025-09-06',
          mode: 'static'
        };
      }
      return {
        labels: c.labels.map(function(it){
          return {
            label: it.label,
            periodDays: it.periodDays || c.periodDays || 1,
            startDate: it.startDate || c.startDate || '2025-09-06'
          };
        }),
        periodDays: c.periodDays || 1,
        startDate: c.startDate || '2025-09-06',
        mode: c.mode || (c.labels.length > 1 ? 'rotate' : 'static')
      };
    }
    return {
      key: u.key,
      label: u.label,
      sheet: u.sheet,
      signals: { A: toClient('A'), B: toClient('B'), C: toClient('C') }
    };
  });
  return { users: usersView, defaultUserKey: 'hasegawa' };
}

function getUserSheet_(userKey){
  for (var i=0;i<USERS.length;i++){
    if (USERS[i].key === userKey) return USERS[i].sheet;
  }
  throw new Error('hasegawa: ' + userKey);
}

function hasRow(userKey, dateStr){
  var sheet = ensureDataSheet_(getUserSheet_(userKey));
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  var vals = sheet.getRange(2,1,lastRow-1,1).getValues();
  var target = normalizeDate_(dateStr);
  for (var i=0;i<vals.length;i++){
    var v = vals[i][0];
    var vDate = (typeof v === 'string') ? normalizeDate_(v) : Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (vDate === target) return true;
  }
  return false;
}

function getData(userKey, daysBack){
  var sheet = ensureDataSheet_(getUserSheet_(userKey));
  ensureMissingDateRows_(sheet, daysBack);
  var N = Number(daysBack || 60);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var rng = sheet.getRange(2,1,lastRow-1,DATA_HEADERS.length).getValues();
  var today = new Date();
  var since = new Date(today.getTime() - N*24*60*60*1000);
  var out = [];
  for (var i=0;i<rng.length;i++){
    var r = rng[i];
    var d = (typeof r[0] === 'string') ? new Date(normalizeDate_(r[0])) : r[0];
    if (!d || isNaN(d)) continue;
    if (d >= since){
      out.push({
        date: Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        mood: String(r[1] || ''),
        sigA: String(r[2] || ''),
        sigB: String(r[3] || ''),
        sigC: String(r[4] || ''),
        sigAName: String(r[5] || ''),
        sigBName: String(r[6] || ''),
        sigCName: String(r[7] || ''),
        notes: String(r[8] || ''),
        completedSignals: countCompletedSignals_(r[2], r[3], r[4])
      });
    }
  }
  out.sort(function(a,b){ return a.date < b.date ? -1 : (a.date > b.date ? 1 : 0); });
  notifyMissingEntryIfNeeded_(userKey, out);
  return out;
}

// 保存（完全 upsert）: Mood/A/B/C 上書き、Notes 追記（空なら保持）、A/B/C 名を同時保存
function upsertDay(userKey, payload){
  if (!userKey) throw new Error('userKey is required');
  if (!payload || !payload.date) throw new Error('date is required');

  var sheet = ensureDataSheet_(getUserSheet_(userKey));
  var lastRow = sheet.getLastRow();
  var dateStr = normalizeDate_(String(payload.date));
  var mood = String(payload.mood || '').toUpperCase();
  var sigA = String(payload.sigA || '').toUpperCase();
  var sigB = String(payload.sigB || '').toUpperCase();
  var sigC = String(payload.sigC || '').toUpperCase();
  var notesIn = String(payload.notes || '').trim();

  // 当日表示名（A/B/C）
  var names = computeAllNamesForDate_(userKey, dateStr);

  var targetRow = -1;
  if (lastRow >= 2){
    var vals = sheet.getRange(2,1,lastRow-1,1).getValues();
    for (var i=0;i<vals.length;i++){
      var v = vals[i][0];
      var vDate = (typeof v === 'string') ? normalizeDate_(v) : Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (vDate === dateStr){ targetRow = i+2; break; }
    }
  }

  if (targetRow === -1){
    var notesToSave = notesIn;
    var row = [dateStr, mood, sigA, sigB, sigC, names.aName, names.bName, names.cName, notesToSave];
    sheet.appendRow(row);
  } else {
    var existing = sheet.getRange(targetRow,1,1,DATA_HEADERS.length).getValues()[0];
    var existingNotes = String(existing[8] || '');
    var mergedNotes = existingNotes;
    if (notesIn){
      mergedNotes = existingNotes ? (existingNotes + NOTES_APPEND_SEPARATOR + notesIn) : notesIn;
    }
    var row2 = [dateStr, mood, sigA, sigB, sigC, names.aName, names.bName, names.cName, mergedNotes];
    sheet.getRange(targetRow,1,1,DATA_HEADERS.length).setValues([row2]);
  }
  clearMissingNotification_(userKey, dateStr);
  return { ok:true };
}

// 更新（部分更新）: 既存のみ。Mood/A/B/C 上書き、Notes 追記、A/B/C 名を同時保存
function updateDayPartial(userKey, payload){
  if (!userKey) throw new Error('userKey is required');
  if (!payload || !payload.date) throw new Error('date is required');

  var sheet = ensureDataSheet_(getUserSheet_(userKey));
  var lastRow = sheet.getLastRow();
  var dateStr = normalizeDate_(String(payload.date));
  var mood = String(payload.mood || '').toUpperCase();
  var sigA = String(payload.sigA || '').toUpperCase();
  var sigB = String(payload.sigB || '').toUpperCase();
  var sigC = String(payload.sigC || '').toUpperCase();
  var notesIn = String(payload.notes || '').trim();

  // 当日表示名（A/B/C）
  var names = computeAllNamesForDate_(userKey, dateStr);

  var targetRow = -1;
  if (lastRow >= 2){
    var vals = sheet.getRange(2,1,lastRow-1,1).getValues();
    for (var i=0;i<vals.length;i++){
      var v = vals[i][0];
      var vDate = (typeof v === 'string') ? normalizeDate_(v) : Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      if (vDate === dateStr){ targetRow = i+2; break; }
    }
  }
  if (targetRow === -1){
    throw new Error('指定日付の記録がありません。先に「保存」で作成してください。');
  }

  var existing = sheet.getRange(targetRow,1,1,DATA_HEADERS.length).getValues()[0];
  var existingNotes = String(existing[8] || '');
  var mergedNotes = existingNotes;
  if (notesIn){
    mergedNotes = existingNotes ? (existingNotes + NOTES_APPEND_SEPARATOR + notesIn) : notesIn;
  }

  var row = [dateStr, mood, sigA, sigB, sigC, names.aName, names.bName, names.cName, mergedNotes];
  sheet.getRange(targetRow,1,1,DATA_HEADERS.length).setValues([row]);
  clearMissingNotification_(userKey, dateStr);
  return { ok:true };
}

// Webアプリ
function doGet(e){
  migrateIfNeeded_();
  const t = HtmlService.createTemplateFromFile('Index');
  return t.evaluate()
    .setTitle('KPI & Mood Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename){
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ===== 日記・状況分析 =====

// 直近N日間の日記（Notes）を取得して要約
function getRecentJournalContext_(userKey, daysBack){
  var data = getData(userKey, daysBack || 7);
  var recentNotes = [];
  var today = todayIso_();
  
  for (var i = 0; i < data.length; i++){
    var row = data[i];
    if (row.notes && row.notes.trim()){
      recentNotes.push({
        date: row.date,
        mood: row.mood,
        notes: row.notes.trim()
      });
    }
  }
  
  // 最新の日記を優先的に使う（直近3日分）
  var contextText = '';
  var count = Math.min(3, recentNotes.length);
  for (var j = recentNotes.length - count; j < recentNotes.length; j++){
    if (recentNotes[j]){
      contextText += recentNotes[j].date + ': ' + recentNotes[j].notes + '\n';
    }
  }
  
  return {
    recentNotes: recentNotes,
    contextText: contextText,
    moodTrend: calculateMoodTrend_(data)
  };
}

// ムードの傾向を計算（直近7日間）
function calculateMoodTrend_(data){
  var last7Days = data.slice(-7);
  var moodScores = [];
  for (var i = 0; i < last7Days.length; i++){
    var mood = String(last7Days[i].mood || '').toUpperCase();
    if (mood === 'G') moodScores.push(1);
    else if (mood === 'Y') moodScores.push(0);
    else if (mood === 'R') moodScores.push(-1);
  }
  
  if (moodScores.length === 0) return { avg: 0, trend: 'stable' };
  
  var sum = 0;
  for (var j = 0; j < moodScores.length; j++){ sum += moodScores[j]; }
  var avg = sum / moodScores.length;
  
  var trend = 'stable';
  if (avg > 0.3) trend = 'positive';
  else if (avg < -0.3) trend = 'negative';
  
  return { avg: avg, trend: trend };
}

// ===== OpenAI連携 =====

// OpenAI APIを呼び出す（共通関数）
function callOpenAI_(prompt, maxTokens){
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty('OPENAI_API_KEY');
  if (!apiKey){
    throw new Error('OPENAI_API_KEYが設定されていません。Script Propertiesで設定してください。');
  }
  
  var url = 'https://api.openai.com/v1/chat/completions';
  var payload = {
    model: 'gpt-4o-mini', // コスト効率の良いモデル
    messages: [
      { role: 'system', content: 'You are a helpful assistant. Use simple English (Eiken Grade Pre-2 level or below). If you need advanced vocabulary, add Japanese annotations.' },
      { role: 'user', content: prompt }
    ],
    max_tokens: maxTokens || 500,
    temperature: 0.7
  };
  
  var options = {
    method: 'post',
    headers: {
      'Authorization': 'Bearer ' + apiKey,
      'Content-Type': 'application/json'
    },
    payload: JSON.stringify(payload)
  };
  
  try {
    var response = UrlFetchApp.fetch(url, options);
    var result = JSON.parse(response.getContentText());
    
    if (result.error){
      throw new Error('OpenAI API Error: ' + result.error.message);
    }
    
    return result.choices[0].message.content.trim();
  } catch (err){
    Logger.log('OpenAI API呼び出しエラー: ' + err);
    throw err;
  }
}

// 記事を検索・選定する（AI検索）
// 目標、日記、現在の状況を考慮して記事を選ぶ
function searchArticlesWithAI_(userKey, language, count){
  if (!count) count = 1;
  if (language !== 'en' && language !== 'ja') language = 'en';
  
  // 現在の状況を取得
  var journalContext = getRecentJournalContext_(userKey, 7);
  var targets = getKPITargets_();
  var mainTarget = null;
  var subTargets = [];
  
  for (var i = 0; i < targets.length; i++){
    if (targets[i].priority === 'main'){
      mainTarget = targets[i];
    } else {
      subTargets.push(targets[i]);
    }
  }
  
  // プロンプト構築
  var prompt = 'Find ' + count + ' article' + (count > 1 ? 's' : '') + ' that would help this person achieve their goals.\n\n';
  prompt += 'Main Goal: ' + (mainTarget ? mainTarget.target_name + ' (by ' + mainTarget.target_date + ')' : 'Not set') + '\n';
  prompt += 'Context: This person works in 10x DX (digital transformation) field, and is interested in agriculture and livestock. ';
  prompt += 'They write daily journals. Recent journal context:\n' + journalContext.contextText + '\n';
  prompt += 'Mood trend: ' + journalContext.moodTrend.trend + '\n\n';
  prompt += 'Please suggest ' + count + ' article topic' + (count > 1 ? 's' : '') + ' or search query' + (count > 1 ? 'ies' : '') + ' that would be helpful. ';
  prompt += 'Focus on: agriculture, technology, animals, veterinary medicine, AI, or animal tech. ';
  prompt += 'Do NOT suggest articles about overseas job hunting or job search.\n';
  prompt += 'Language: ' + (language === 'en' ? 'English' : 'Japanese') + '\n';
  prompt += 'Return format: For each article, provide:\n';
  prompt += '1. Title (suggested)\n';
  prompt += '2. Search query or topic keywords\n';
  prompt += '3. Why this article would help (1 sentence)\n';
  prompt += 'Use simple English (Eiken Pre-2 level).';
  
  try {
    var aiResponse = callOpenAI_(prompt, 800);
    // AIの応答をパースして記事候補を抽出（簡易版：実際の実装ではより詳細なパースが必要）
    return {
      suggestions: aiResponse,
      rawResponse: aiResponse
    };
  } catch (err){
    Logger.log('記事検索エラー: ' + err);
    return { suggestions: null, error: err.message };
  }
}

// KPI目標を取得
function getKPITargets_(){
  var sheet = ensureKPITargetsSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  
  // ヘッダー行を取得して、statusカラムの位置を確認
  var headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var statusIndex = -1;
  for (var h = 0; h < headerRow.length; h++){
    if (headerRow[h] === 'status'){
      statusIndex = h;
      break;
    }
  }
  
  var headers = ['target_name','target_date','category','priority','notes'];
  var rows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  var targets = [];
  
  for (var i = 0; i < rows.length; i++){
    // target_dateを取得（B列、インデックス1）
    var targetDate = rows[i][1];
    // 日付が空文字列やnullの場合はスキップしないが、ログに記録
    if (!targetDate || String(targetDate).trim() === ''){
      Logger.log('警告: 行' + (i + 2) + 'のtarget_dateが空です。target_name: ' + rows[i][0]);
    }
    
    // target_dateをISO(YYYY-MM-DD)へ正規化（Date型にも対応）
    var dateStr = '';
    if (targetDate instanceof Date){
      dateStr = Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    } else {
      var raw = String(targetDate || '').trim();
      // 一旦normalizeDate_を通す
      var norm = normalizeDate_(raw);
      if (norm && /^\d{4}-\d{2}-\d{2}$/.test(norm)){
        dateStr = norm;
      } else if (raw){
        // Dateパースできる場合はISOに変換
        var tmp = new Date(raw);
        if (!isNaN(tmp.getTime())){
          dateStr = Utilities.formatDate(tmp, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        } else {
          dateStr = raw; // そのまま保持（後段で検証）
        }
      } else {
        dateStr = '';
      }
    }

    var target = {
      target_name: String(rows[i][0] || '').trim(),
      target_date: dateStr,
      category: String(rows[i][2] || '').trim(),
      priority: String(rows[i][3] || '').trim().toLowerCase(),
      notes: String(rows[i][4] || '').trim()
    };
    
    // statusカラムが存在する場合は取得
    if (statusIndex >= 0){
      target.status = String(rows[i][statusIndex] || 'active').toLowerCase();
    } else {
      // statusカラムが存在しない場合はデフォルトで'active'
      target.status = 'active';
    }
    
    targets.push(target);
  }
  
  Logger.log('取得した目標数: ' + targets.length);
  for (var j = 0; j < targets.length; j++){
    Logger.log('目標[' + j + ']: name=' + targets[j].target_name + ', date=' + targets[j].target_date + ', priority=' + targets[j].priority);
  }
  
  return targets;
}

// 目標までの残り週数を計算（日曜日から計算）
function calculateWeeksUntilTarget_(targetDate){
  if (!targetDate || String(targetDate).trim() === ''){
    Logger.log('警告: targetDateが空です');
    return null;
  }
  
  var today = new Date();
  today.setHours(0, 0, 0, 0);
  
  // 日付を正規化
  var normalizedDate = '';
  if (targetDate instanceof Date){
    normalizedDate = Utilities.formatDate(targetDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  } else {
    var raw = String(targetDate).trim();
    var norm1 = normalizeDate_(raw);
    if (norm1 && /^\d{4}-\d{2}-\d{2}$/.test(norm1)){
      normalizedDate = norm1;
    } else {
      // フリーフォーマットをDateで解釈してISO化
      var tmp = new Date(raw);
      if (!isNaN(tmp.getTime())){
        normalizedDate = Utilities.formatDate(tmp, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      } else {
        normalizedDate = norm1; // 解析失敗時はそのままにして次のバリデーションで弾く
      }
    }
  }
  if (!normalizedDate){
    Logger.log('警告: 日付の正規化に失敗しました。targetDate: ' + targetDate);
    return null;
  }
  
  var target = new Date(normalizedDate + 'T00:00:00');
  if (isNaN(target.getTime())){
    Logger.log('警告: 無効な日付です。targetDate: ' + targetDate + ', normalized: ' + normalizedDate);
    return null;
  }
  
  // 今日が何曜日か取得（0=日曜日、1=月曜日、...、6=土曜日）
  var todayDayOfWeek = today.getDay();
  
  // 今週の日曜日を計算（今日が日曜日の場合は今日、それ以外は先週の日曜日）
  var thisSunday = new Date(today);
  thisSunday.setDate(today.getDate() - todayDayOfWeek);
  thisSunday.setHours(0, 0, 0, 0);
  
  // 目標日までの日数差を計算
  var diffMs = target.getTime() - thisSunday.getTime();
  var diffDays = Math.floor(diffMs / (1000 * 60 * 60 * 24));
  
  // 週数を計算（日曜日基準）
  var weeks = Math.floor(diffDays / 7);
  
  Logger.log('残り週数計算: targetDate=' + targetDate + ', weeks=' + weeks + ', days=' + diffDays);
  
  return {
    weeks: weeks,
    days: diffDays,
    isPast: diffDays < 0
  };
}

// サブ目標をローテーションで取得（statusが'active'のもののみ）
function getRotatedSubTarget_(targets){
  var subTargets = [];
  for (var i = 0; i < targets.length; i++){
    if (targets[i].priority === 'sub' && targets[i].status === 'active'){
      // statusが'active'のもののみ
      subTargets.push(targets[i]);
    }
  }
  
  if (subTargets.length === 0) return null;
  
  // 今日の日付に基づいてローテーション（7日周期）
  var today = new Date();
  var dayOfYear = Math.floor((today - new Date(today.getFullYear(), 0, 0)) / 1000 / 60 / 60 / 24);
  var index = dayOfYear % subTargets.length;
  
  return subTargets[index];
}

// ===== テスト用関数 =====
// この関数を実行すると、新しいシートが作成されます
function testCreateSheets(){
  migrateIfNeeded_();
  Logger.log('シート作成完了：dash_cache, kpi_targets, books_read, article_queue');
  return 'シート作成が完了しました。スプレッドシートを確認してください。';
}

// APIキーが正しく設定されているか確認する関数
// 実行ログ（表示→実行ログ）で結果を確認してください
function testOpenAIKey(){
  Logger.log('=== APIキー確認開始 ===');
  
  try {
    var props = PropertiesService.getScriptProperties();
    var apiKey = props.getProperty('OPENAI_API_KEY');
    
    Logger.log('1. Script PropertiesからAPIキーを取得...');
    
    if (!apiKey){
      var msg = '❌ エラー: OPENAI_API_KEYが設定されていません。Script Propertiesで設定してください。';
      Logger.log(msg);
      Browser.msgBox('APIキー確認', msg, Browser.Buttons.OK);
      return msg;
    }
    
    Logger.log('2. APIキーは設定されています（長さ: ' + apiKey.length + '文字）');
    Logger.log('3. OpenAI APIにテストリクエストを送信中...');
    
    // 簡単なテストリクエストを送信
    var result = callOpenAI_('Say "Hello, API key is working!" in simple English (Eiken Pre-2 level).', 50);
    
    var successMsg = '✅ 成功！APIキーは正しく設定されています。\n\n応答: ' + result;
    Logger.log('=== APIキー確認成功 ===');
    Logger.log('応答内容: ' + result);
    Logger.log('=== 確認完了 ===');
    
    // ポップアップでも表示
    Browser.msgBox('APIキー確認', successMsg, Browser.Buttons.OK);
    
    return successMsg;
  } catch (err) {
    Logger.log('=== APIキー確認エラー ===');
    Logger.log('エラー詳細: ' + err.toString());
    Logger.log('エラーメッセージ: ' + err.message);
    
    var errorMsg = '❌ エラーが発生しました: ' + err.message;
    
    // よくあるエラーの説明を追加
    if (err.message.indexOf('401') !== -1 || err.message.indexOf('Unauthorized') !== -1){
      errorMsg += '\n\n💡 考えられる原因: APIキーが間違っているか、無効になっています。';
      Logger.log('💡 401エラー: APIキーの確認が必要です');
    } else if (err.message.indexOf('429') !== -1){
      errorMsg += '\n\n💡 考えられる原因: リクエスト制限に達しました。しばらく待ってから再試行してください。';
      Logger.log('💡 429エラー: レート制限に達しました');
    } else if (err.message.indexOf('insufficient_quota') !== -1){
      errorMsg += '\n\n💡 考えられる原因: クレジットが不足しています。Billingページでクレジットを追加してください。';
      Logger.log('💡 クレジット不足エラー: お金を追加する必要があります');
    }
    
    Logger.log('=== 確認失敗 ===');
    
    // ポップアップでも表示
    Browser.msgBox('APIキー確認', errorMsg, Browser.Buttons.OK);
    
    return errorMsg;
  }
}

// ===== 読んだ本の管理 =====

// 読んだ本を追加する関数（タイトルのみ）
// 使い方: addBook('タイトル')
// 感想を追加・更新: addBook('タイトル', '感想の長文')
function addBook(title, notes){
  if (!title) throw new Error('タイトルは必須です');
  if (!notes) notes = '';
  
  var sheet = ensureBooksReadSheet_();
  var lastRow = sheet.getLastRow();
  var today = todayIso_();
  var headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var header = headerRow.map(function(h){ return String(h || '').trim(); });
  function idx(name){ var i = header.indexOf(name); return i >= 0 ? i : -1; }
  var idxTitle = idx('title');
  var idxLastUpdated = idx('last_updated');
  var idxNotes = idx('notes');
  var idxIsWeek = idx('is_week_book');
  var idxLang = idx('language');
  if (idxTitle < 0){
    throw new Error('books_readシートにtitle列が見つかりません');
  }
  
  // 既に同じタイトルの本があるかチェック
  if (lastRow >= 2){
    var existingTitles = sheet.getRange(2, idxTitle + 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < existingRows.length; i++){
      var existingTitle = String(existingTitles[i][0] || '').trim();
      if (existingTitle === title.trim()){
        // 既存の本の感想を更新
        if (notes){
          if (idxNotes >= 0){
            sheet.getRange(i + 2, idxNotes + 1).setValue(notes);
          }
        }
        if (idxLastUpdated >= 0){
          sheet.getRange(i + 2, idxLastUpdated + 1).setValue(today);
        }
        return { ok: true, message: '本の情報を更新しました: ' + title };
      }
    }
  }
  
  // 新しい本を追加（ヘッダー名に基づいて列を埋める）
  var newRow = new Array(header.length);
  for (var j = 0; j < header.length; j++){ newRow[j] = ''; }
  newRow[idxTitle] = title.trim();
  if (idxLastUpdated >= 0) newRow[idxLastUpdated] = today;
  if (idxNotes >= 0) newRow[idxNotes] = notes;
  if (idxIsWeek >= 0) newRow[idxIsWeek] = false;
  if (idxLang >= 0) newRow[idxLang] = 'ja';
  sheet.appendRow(newRow);
  
  return { ok: true, message: '本を追加しました: ' + title };
}

// 既存の本を一括追加（初期データ用）
function addInitialBooks(){
  var books = [
    '嫌われる勇気',
    'ゼロ秒思考',
    '世界のエリートはなぜ「美意識」を鍛えるのか',
    '問題。以下の文章を読んで、家族の幸せの形を答えなさい',
    'タクシー王子、東京を往く。',
    '世界の一流は「休日」に何をしているのか',
    '夫婦の理念 とある地方の結婚式場がはじめた、 ふたりがずっと幸せでい続ける方法'
  ];
  
  var count = 0;
  for (var i = 0; i < books.length; i++){
    try {
      addBook(books[i]);
      count++;
    } catch (err){
      Logger.log('本の追加エラー: ' + books[i] + ' - ' + err);
    }
  }
  
  return { ok: true, message: count + '冊の本を追加しました' };
}

// 読んだ本のリストを取得
function getBooksRead(){
  var sheet = ensureBooksReadSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  
  var headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var header = headerRow.map(function(h){ return String(h || '').trim(); });
  function idx(name){ var i = header.indexOf(name); return i >= 0 ? i : -1; }
  var idxTitle = idx('title');
  var idxAuthor = idx('author');
  var idxLastUpdated = idx('last_updated');
  var idxNotes = idx('notes');
  var idxIsWeek = idx('is_week_book');
  var idxLang = idx('language');
  
  var rows = sheet.getRange(2, 1, lastRow - 1, header.length).getValues();
  var books = [];
  
  for (var i = 0; i < rows.length; i++){
    var row = rows[i];
    books.push({
      title: idxTitle >= 0 ? row[idxTitle] : '',
      author: idxAuthor >= 0 ? row[idxAuthor] : '',
      last_updated: idxLastUpdated >= 0 ? row[idxLastUpdated] : '',
      notes: idxNotes >= 0 ? row[idxNotes] : '',
      is_week_book: idxIsWeek >= 0 ? row[idxIsWeek] : '',
      language: (idxLang >= 0 ? (row[idxLang] || '') : '') || 'ja'
    });
  }
  
  return books;
}

// ===== 本の自動推薦（Google Booksベース） =====

// 本を紹介する日の言語を決める（偶数日: ja, 奇数日: en）
function getTodayBookLanguage_(){
  var today = new Date();
  var startOfYear = new Date(today.getFullYear(), 0, 1);
  var dayOfYear = Math.floor((today - startOfYear) / 86400000); // 0起算
  return (dayOfYear % 2 === 0) ? 'ja' : 'en';
}

// 本のカテゴリをローテーションで決める
function getTodayBookCategory_(){
  var today = new Date();
  var startOfYear = new Date(today.getFullYear(), 0, 1);
  var dayOfYear = Math.floor((today - startOfYear) / 86400000);
  // AnimalTechを少し多めに出す
  var categories = [
    'animaltech',
    'business',
    'novel',
    'econ',
    'manga',
    'animaltech'
  ];
  var index = ((dayOfYear % categories.length) + categories.length) % categories.length;
  return categories[index];
}

// カテゴリと言語からGoogle Books用の検索クエリを作る
function buildBookSearchQuery_(category, language){
  var lang = (language === 'en') ? 'en' : 'ja';
  var cat = String(category || '').toLowerCase();
  if (cat === 'animaltech'){
    return (lang === 'en')
      ? 'animal tech OR livestock technology OR veterinary technology OR dairy farm robotics'
      : '畜産 テクノロジー OR アニマルテック OR 動物病院 テクノロジー OR 酪農 ロボット';
  }
  if (cat === 'business'){
    return (lang === 'en')
      ? 'business self help career'
      : 'ビジネス 自己啓発 キャリア';
  }
  if (cat === 'novel'){
    return (lang === 'en')
      ? 'novel fiction'
      : '小説 ベストセラー';
  }
  if (cat === 'econ'){
    return (lang === 'en')
      ? 'economics for beginners'
      : '経済学 入門';
  }
  if (cat === 'manga'){
    return (lang === 'en')
      ? 'manga graphic novel'
      : '漫画 コミック';
  }
  // デフォルト
  return (lang === 'en') ? 'nonfiction' : 'ビジネス';
}

// Google Books APIから本の候補を取得
function fetchBooksFromGoogleBooks_(query, language, maxResults){
  if (!maxResults) maxResults = 10;
  var lang = (language === 'en') ? 'en' : 'ja';
  var props = PropertiesService.getScriptProperties();
  var apiKey = props.getProperty('GOOGLE_BOOKS_API_KEY');
  var url = 'https://www.googleapis.com/books/v1/volumes'
          + '?q=' + encodeURIComponent(query)
          + '&printType=books'
          + '&maxResults=' + maxResults
          + '&langRestrict=' + lang
          + '&country=JP'
          + (apiKey ? '&key=' + encodeURIComponent(apiKey) : '');
  try {
    var response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    var code = response.getResponseCode();
    if (code !== 200){
      Logger.log('Google Books APIエラー: ' + code + ' ' + response.getContentText());
      return [];
    }
    var data = JSON.parse(response.getContentText());
    if (!data.items || !data.items.length) return [];
    var books = [];
    for (var i = 0; i < data.items.length; i++){
      var item = data.items[i];
      var info = item.volumeInfo || {};
      var title = info.title || '';
      if (!title) continue;
      var authors = '';
      if (info.authors && info.authors.length){
        authors = info.authors.join(', ');
      }
      var description = info.description || '';
      var categories = info.categories || [];
      books.push({
        title: title,
        author: authors,
        language: lang,
        description: description,
        categories: categories
      });
    }
    return books;
  } catch (err){
    Logger.log('Google Books取得エラー: ' + err);
    return [];
  }
}

// 英語教材・フレーズ集などを除外するフィルタ
function filterBookCandidates_(books, language){
  var results = [];
  var badPatterns = [
    'phrase','phrases',
    'フレーズ',
    '英単語','単語帳','単語集',
    'toeic','toefl','ielts',
    'test','問題集','模試',
    'grammar','文法',
    '英会話','英検',
    'listening','リスニング',
    '英語で話す','英語フレーズ','英語表現'
  ];
  for (var i = 0; i < books.length; i++){
    var b = books[i];
    var title = String(b.title || '');
    var desc = String(b.description || '');
    var titleLower = title.toLowerCase();
    var descLower = desc.toLowerCase();
    var bad = false;
    for (var j = 0; j < badPatterns.length; j++){
      var p = badPatterns[j];
      var pLower = p.toLowerCase();
      if (titleLower.indexOf(pLower) !== -1 || descLower.indexOf(pLower) !== -1){
        bad = true;
        break;
      }
    }
    if (bad) continue;
    results.push(b);
  }
  return results;
}

// 言語ごとに本の推薦候補を生成し、book_recommendationsに保存
function generateBookRecommendationsForLanguage_(language, maxCount){
  if (!maxCount) maxCount = 3;
  var category = getTodayBookCategory_();
  var query = buildBookSearchQuery_(category, language);
  var rawBooks = fetchBooksFromGoogleBooks_(query, language, maxCount * 4);
  var candidates = filterBookCandidates_(rawBooks, language);
  if (!candidates.length){
    Logger.log('本候補が見つかりませんでした: lang=' + language + ', query=' + query);
    return { ok: true, added: 0, raw: null };
  }
  
  var sheet = ensureBookRecommendationsSheet_();
  var today = todayIso_();
  var lastRow = sheet.getLastRow();
  var existing = {};
  if (lastRow >= 2){
    var rows = sheet.getRange(2, 1, lastRow - 1, 4).getValues(); // date,title,author,language
    for (var r = 0; r < rows.length; r++){
      var key = String(rows[r][1] || '').trim() + '||' + String(rows[r][3] || '').trim().toLowerCase();
      if (key.trim()){
        existing[key] = true;
      }
    }
  }
  
  var toAppend = [];
  var added = 0;
  for (var i = 0; i < candidates.length && added < maxCount; i++){
    var b = candidates[i];
    var title = String(b.title || '').trim();
    var author = String(b.author || '').trim();
    if (!title) continue;
    var lang = (language === 'en') ? 'en' : 'ja';
    var key = title + '||' + lang;
    if (existing[key]) continue;
    
    var reason = 'カテゴリ: ' + category + ' / 言語: ' + lang;
    var sourceContext = 'query=' + query;
    var row = [
      today,
      title,
      author,
      lang,
      reason,
      sourceContext,
      'normal',
      'pending'
    ];
    toAppend.push(row);
    existing[key] = true;
    added++;
  }
  
  if (toAppend.length){
    sheet.getRange(sheet.getLastRow() + 1, 1, toAppend.length, toAppend[0].length).setValues(toAppend);
  }
  
  Logger.log('本推薦生成(lang=' + language + '): ' + added + '件追加');
  return {
    ok: true,
    added: added,
    raw: JSON.stringify({
      language: language,
      category: category,
      query: query,
      fetched: rawBooks.length,
      candidates: candidates.length,
      added: added
    })
  };
}

// 互換用エントリポイント（名前はそのまま、実装はGoogle Booksベース）
function generateBookRecommendationsFromJournal_(
  userKey,
  daysBack,
  maxCount
){
  if (!maxCount) maxCount = 6;
  var todayLang = getTodayBookLanguage_();
  var otherLang = (todayLang === 'ja') ? 'en' : 'ja';
  var perLang = Math.max(1, Math.floor(maxCount / 2));
  var resToday = generateBookRecommendationsForLanguage_(todayLang, perLang);
  var resOther = generateBookRecommendationsForLanguage_(otherLang, perLang);
  return {
    ok: true,
    added: (resToday.added || 0) + (resOther.added || 0),
    raw: { today: resToday.raw, other: resOther.raw }
  };
}

// 公開用ラッパー：メニューや手動実行から使う
function generateBookRecommendationsFromJournal(){
  return generateBookRecommendationsFromJournal_('hasegawa', 14, 6);
}

// ===== Telegram通知機能 =====

// Telegram Bot設定を取得
function getTelegramConfig_(){
  var props = PropertiesService.getScriptProperties();
  var botToken = props.getProperty('TELEGRAM_BOT_TOKEN');
  var chatId = props.getProperty('TELEGRAM_CHAT_ID');
  
  if (!botToken || !chatId){
    throw new Error('TELEGRAM_BOT_TOKEN または TELEGRAM_CHAT_ID が設定されていません。Script Propertiesで設定してください。');
  }
  
  return {
    botToken: botToken,
    chatId: chatId
  };
}

// Telegramにメッセージを送信
function sendTelegramMessage_(message){
  try {
    var config = getTelegramConfig_();
    var url = 'https://api.telegram.org/bot' + config.botToken + '/sendMessage';
    
    var payload = {
      chat_id: config.chatId,
      text: message,
      parse_mode: 'HTML' // HTML形式で送信（改行などが反映される）
    };
    
    var options = {
      method: 'post',
      headers: {
        'Content-Type': 'application/json'
      },
      payload: JSON.stringify(payload)
    };
    
    var response = UrlFetchApp.fetch(url, options);
    var result = JSON.parse(response.getContentText());
    
    if (!result.ok){
      throw new Error('Telegram API Error: ' + JSON.stringify(result));
    }
    
    Logger.log('Telegram送信成功: ' + result.result.message_id);
    return { ok: true, messageId: result.result.message_id };
  } catch (err){
    Logger.log('Telegram送信エラー: ' + err);
    throw err;
  }
}

// Chat IDを取得する関数（Botにメッセージを送った後に実行）
function getTelegramChatId(){
  try {
    var props = PropertiesService.getScriptProperties();
    var botToken = props.getProperty('TELEGRAM_BOT_TOKEN');
    
    if (!botToken){
      var msg = '❌ エラー: TELEGRAM_BOT_TOKENが設定されていません。';
      Logger.log(msg);
      Browser.msgBox('Chat ID取得', msg, Browser.Buttons.OK);
      return msg;
    }
    
    var url = 'https://api.telegram.org/bot' + botToken + '/getUpdates';
    var response = UrlFetchApp.fetch(url);
    var result = JSON.parse(response.getContentText());
    
    if (!result.ok){
      throw new Error('Telegram API Error: ' + JSON.stringify(result));
    }
    
    if (!result.result || result.result.length === 0){
      var msg = '⚠️ Botにメッセージが見つかりません。\n\nまず、Telegramアプリで @nao_ai_Manager_bot に「/start」または何かメッセージを送信してください。\nその後、この関数を再度実行してください。';
      Logger.log(msg);
      Browser.msgBox('Chat ID取得', msg, Browser.Buttons.OK);
      return msg;
    }
    
    // 最新のメッセージからChat IDを取得
    var latestUpdate = result.result[result.result.length - 1];
    var chatId = latestUpdate.message.chat.id;
    var firstName = latestUpdate.message.chat.first_name || 'ユーザー';
    
    var msg = '✅ Chat IDを取得しました！\n\nChat ID: ' + chatId + '\nユーザー名: ' + firstName + '\n\nこのChat IDをScript Propertiesの「TELEGRAM_CHAT_ID」に設定してください。';
    Logger.log('Chat ID: ' + chatId);
    Logger.log('ユーザー名: ' + firstName);
    Browser.msgBox('Chat ID取得', msg, Browser.Buttons.OK);
    
    return 'Chat ID: ' + chatId;
  } catch (err){
    var errorMsg = 'エラー: ' + err.message;
    Logger.log(errorMsg);
    Browser.msgBox('Chat ID取得', errorMsg, Browser.Buttons.OK);
    return errorMsg;
  }
}

// テスト用：Telegram送信を試す
function testTelegram(){
  try {
    var props = PropertiesService.getScriptProperties();
    var botToken = props.getProperty('TELEGRAM_BOT_TOKEN');
    var chatId = props.getProperty('TELEGRAM_CHAT_ID');
    
    Logger.log('=== Telegram設定確認 ===');
    Logger.log('Bot Token: ' + (botToken ? '設定済み（長さ: ' + botToken.length + '）' : '未設定'));
    Logger.log('Chat ID: ' + (chatId ? chatId : '未設定'));
    
    if (!botToken){
      var msg = '❌ エラー: TELEGRAM_BOT_TOKENが設定されていません。';
      Browser.msgBox('Telegramテスト', msg, Browser.Buttons.OK);
      return msg;
    }
    
    if (!chatId){
      var msg = '❌ エラー: TELEGRAM_CHAT_IDが設定されていません。\n\n「getTelegramChatId()」関数を実行してChat IDを取得してください。';
      Browser.msgBox('Telegramテスト', msg, Browser.Buttons.OK);
      return msg;
    }
    
    var message = '✅ Telegram通知のテストです。\n\nこのメッセージが届いていれば、設定は正しく動作しています！';
    var result = sendTelegramMessage_(message);
    Logger.log('送信成功: ' + JSON.stringify(result));
    Browser.msgBox('Telegramテスト', 'メッセージを送信しました。Telegramを確認してください。', Browser.Buttons.OK);
    return '送信成功: ' + result.messageId;
  } catch (err){
    var errorMsg = '送信エラー: ' + err.message;
    Logger.log(errorMsg);
    
    // エラーの詳細を表示
    if (err.message.indexOf('chat not found') !== -1){
      errorMsg += '\n\n💡 考えられる原因:\n1. Chat IDが間違っている\n2. Botにメッセージを送っていない\n\n解決方法:\n1. Telegramで @nao_ai_Manager_bot にメッセージを送る\n2. getTelegramChatId() を実行してChat IDを取得\n3. Script PropertiesでTELEGRAM_CHAT_IDを正しく設定';
    }
    
    Browser.msgBox('Telegramテスト', errorMsg, Browser.Buttons.OK);
    return errorMsg;
  }
}

// ===== スプレッドシートメニュー =====

// ===== トリガー整備 =====
// 時間主導トリガー（06:30 朝 / 22:00 夜）を作成（重複作成はしない）
function ensureTimeTriggers_(){
  var triggers = ScriptApp.getProjectTriggers();
  var hasMorning = false, hasEvening = false;
  for (var i=0;i<triggers.length;i++){
    var fn = triggers[i].getHandlerFunction();
    if (fn === 'sendMorningNotification') hasMorning = true;
    if (fn === 'sendEveningNotification') hasEvening = true;
  }
  if (!hasMorning){
    var b1 = ScriptApp.newTrigger('sendMorningNotification').timeBased().everyDays(1).atHour(6);
    if (typeof b1.nearMinute === 'function'){
      b1.nearMinute(30);
    }
    b1.create();
  }
  if (!hasEvening){
    var b2 = ScriptApp.newTrigger('sendEveningNotification').timeBased().everyDays(1).atHour(22);
    if (typeof b2.nearMinute === 'function'){
      b2.nearMinute(0);
    }
    b2.create();
  }
  return 'Triggers ensured: morning=' + (!hasMorning) + ', evening=' + (!hasEvening);
}

// エイリアス（大文字/下線なしでも実行できるように）
function ensureTimeTriggers(){ return ensureTimeTriggers_(); }
function EnsureTimeTriggers(){ return ensureTimeTriggers_(); }

// 通知用トリガーのみ削除
function clearNotificationTriggers_(){
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i=0;i<triggers.length;i++){
    var fn = triggers[i].getHandlerFunction();
    if (fn === 'sendMorningNotification' || fn === 'sendEveningNotification'){
      ScriptApp.deleteTrigger(triggers[i]);
      removed++;
    }
  }
  return 'Removed notification triggers: ' + removed;
}

// すべてのプロジェクトトリガーを削除（注意！）
function removeAllProjectTriggers(){
  var triggers = ScriptApp.getProjectTriggers();
  for (var i=0;i<triggers.length;i++){
    ScriptApp.deleteTrigger(triggers[i]);
  }
  return 'Removed all triggers: ' + triggers.length;
}

// 通知トリガーをリセット（削除→再作成）
function resetTimeTriggers(){
  clearNotificationTriggers_();
  return ensureTimeTriggers_();
}

// スプレッドシートを開いたときにメニューを追加
function onOpen(){
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('📚 本の管理')
    .addItem('本を追加', 'showAddBookDialog')
    .addToUi();
}

// 本を追加するダイアログを表示
function showAddBookDialog(){
  var ui = SpreadsheetApp.getUi();
  
  // タイトル入力
  var titleResponse = ui.prompt(
    '本を追加',
    '本のタイトルを入力してください:',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (titleResponse.getSelectedButton() === ui.Button.OK){
    var title = titleResponse.getResponseText().trim();
    
    if (!title){
      ui.alert('エラー', 'タイトルが入力されていません。', ui.ButtonSet.OK);
      return;
    }
    
    try {
      var result = addBook(title);
      ui.alert('成功', result.message, ui.ButtonSet.OK);
      
      // 感想も追加するか確認
      var notesResponse = ui.prompt(
        '感想を追加',
        '感想を入力してください（省略可）:',
        ui.ButtonSet.OK_CANCEL
      );
      
      if (notesResponse.getSelectedButton() === ui.Button.OK){
        var notes = notesResponse.getResponseText().trim();
        if (notes){
          addBook(title, notes);
          ui.alert('完了', '本と感想を追加しました。', ui.ButtonSet.OK);
        }
      }
    } catch (err){
      ui.alert('エラー', '本の追加に失敗しました: ' + err.message, ui.ButtonSet.OK);
    }
  }
}

// ===== 朝の通知生成 =====

// トーンを判定（データに基づく）
function determineTone_(adherence, moodAvg, hasTodayEntry){
  if (!hasTodayEntry){
    return 'mini-praise';
  }
  
  if (adherence >= 0.6 && moodAvg >= 0.2){
    return 'harsh';
  }
  
  return 'supportive';
}

// 朝の通知メッセージを生成（英語、英検準2級レベル）
function generateMorningMessage_(userKey){
  var targets = getKPITargets_();
  var mainTarget = null;
  var subTarget = null;
  
  for (var i = 0; i < targets.length; i++){
    if (targets[i].priority === 'main'){
      mainTarget = targets[i];
    }
  }
  
  subTarget = getRotatedSubTarget_(targets);
  
  // 残り週数を計算
  var mainWeeks = null;
  if (mainTarget){
    mainWeeks = calculateWeeksUntilTarget_(mainTarget.target_date);
  }
  
  var subWeeks = null;
  if (subTarget){
    subWeeks = calculateWeeksUntilTarget_(subTarget.target_date);
  }
  
  // スコアを計算
  var data = getData(userKey, 7);
  var adherence = calculateAdherence_(data);
  var moodAvg = calculateMoodAvg_(data);
  var hasToday = hasTodayEntry_(data);
  var tone = determineTone_(adherence, moodAvg, hasToday);
  
  // 日記コンテキストを取得（昨日の日記を含む）
  var journalContext = getRecentJournalContext_(userKey, 7);
  
  // 本の追加状況を確認
  var books = getBooksRead();
  var recentBookDate = null;
  if (books.length > 0){
    var lastBook = books[books.length - 1];
    if (lastBook.last_updated){
      recentBookDate = new Date(lastBook.last_updated);
    }
  }
  
  // メッセージ構築（英語、英検準2級レベル）
  var message = '';
  
  // ヘッダー
  message += '<b>Good Morning!</b>\n\n';
  
  // メイン目標の残り週数（日曜日から計算）
  if (mainTarget){
    Logger.log('メイン目標: name=' + mainTarget.target_name + ', date=' + mainTarget.target_date);
    if (mainWeeks && !mainWeeks.isPast){
      message += '📌 <b>Main Goal</b>: ' + mainTarget.target_name + '【' + mainWeeks.weeks + ' weeks to go】\n\n';
    } else if (mainWeeks && mainWeeks.isPast){
      message += '📌 <b>Main Goal</b>: ' + mainTarget.target_name + '【Past due date】\n\n';
    } else if (mainTarget.target_date && mainTarget.target_date.trim() !== ''){
      // target_dateはあるが計算できなかった場合
      Logger.log('警告: メイン目標の残り週数が計算できませんでした。target_date: ' + mainTarget.target_date);
      message += '📌 <b>Main Goal</b>: ' + mainTarget.target_name + '\n\n';
    } else {
      // target_dateが空の場合
      Logger.log('警告: メイン目標のtarget_dateが空です');
      message += '📌 <b>Main Goal</b>: ' + mainTarget.target_name + '\n\n';
    }
  } else {
    Logger.log('警告: メイン目標が取得できませんでした');
  }
  
  // トーンに基づくコメント（日記コンテキストを含める）
  var comment = generateToneComment_(tone, adherence, moodAvg, journalContext);
  message += comment + '\n\n';
  
  // 記事を追加
  message = addArticlesToMorningMessage_(message, userKey);
  
  return message;
}

// 達成率を計算（直近7日間）
function calculateAdherence_(data){
  if (!data || data.length === 0) return 0;
  
  var last7Days = data.slice(-7);
  var total = 0;
  var completed = 0;
  
  for (var i = 0; i < last7Days.length; i++){
    var row = last7Days[i];
    if (row.sigA || row.sigB || row.sigC){
      total += 3;
      if (isSignalCompleteValue_(row.sigA)) completed++;
      if (isSignalCompleteValue_(row.sigB)) completed++;
      if (isSignalCompleteValue_(row.sigC)) completed++;
    }
  }
  
  return total > 0 ? completed / total : 0;
}

// ムード平均を計算（直近7日間）
function calculateMoodAvg_(data){
  if (!data || data.length === 0) return 0;
  
  var last7Days = data.slice(-7);
  var scores = [];
  
  for (var i = 0; i < last7Days.length; i++){
    var mood = String(last7Days[i].mood || '').toUpperCase();
    if (mood === 'G') scores.push(1);
    else if (mood === 'Y') scores.push(0);
    else if (mood === 'R') scores.push(-1);
  }
  
  if (scores.length === 0) return 0;
  
  var sum = 0;
  for (var j = 0; j < scores.length; j++){ sum += scores[j]; }
  return sum / scores.length;
}

// 今日の記録があるかチェック
function hasTodayEntry_(data){
  var today = todayIso_();
  for (var i = 0; i < data.length; i++){
    if (data[i].date === today){
      return true;
    }
  }
  return false;
}

// トーンに基づくコメント生成（英語、英検準2級レベル、日記コンテキストを含む）
function generateToneComment_(tone, adherence, moodAvg, journalContext){
  var prompt = 'Generate a short comment (2 sentences, max 40 words) in simple English (Eiken Pre-2 level). ';
  prompt += 'Tone: ' + tone + '\n';
  prompt += 'Context: adherence rate ' + (adherence * 100).toFixed(0) + '%, mood average ' + moodAvg.toFixed(2) + '\n';
  
  // 日記コンテキストを追加（直近3日分）
  if (journalContext && journalContext.contextText){
    prompt += 'Recent journal entries:\n' + journalContext.contextText + '\n';
    prompt += 'Please reference the journal content naturally in your comment if relevant.\n';
  }
  
  if (tone === 'harsh'){
    prompt += 'Be direct and push for improvement. Use simple words.';
  } else if (tone === 'supportive'){
    prompt += 'Be encouraging and supportive. Use simple words.';
  } else {
    prompt += 'Be gentle and praise a little. Use simple words.';
  }
  
  prompt += 'If you need advanced vocabulary, add Japanese annotation in parentheses.';
  
  try {
    return callOpenAI_(prompt, 100);
  } catch (err){
    Logger.log('コメント生成エラー: ' + err);
    return 'Keep going! You can do it.';
  }
}

// Stop生成（やめること1つ）
function generateStop_(tone){
  var suggestions = [
    'Stop checking social media',
    'Stop overthinking',
    'Stop comparing yourself to others',
    'Stop procrastinating',
    'Stop negative self-talk'
  ];
  
  var index = Math.floor(Math.random() * suggestions.length);
  return suggestions[index];
}

// Focus生成（焦点）
function generateFocus_(tone){
  var suggestions = [
    'English practice',
    'Health habits',
    'Daily progress',
    'Small steps',
    'Consistency'
  ];
  
  var index = Math.floor(Math.random() * suggestions.length);
  return suggestions[index];
}

// KPIミニ指標生成
function generateKPIIndicator_(data){
  var adherence = calculateAdherence_(data);
  var adherencePercent = (adherence * 100).toFixed(0);
  
  var trend = '→';
  if (data.length >= 14){
    var lastWeek = calculateAdherence_(data.slice(-7));
    var weekBefore = calculateAdherence_(data.slice(-14, -7));
    if (lastWeek > weekBefore) trend = '↗';
    else if (lastWeek < weekBefore) trend = '↘';
  }
  
  return '📊 This week: ' + adherencePercent + '% ' + trend;
}

// 朝の通知を送信（06:30に実行）
function sendMorningNotification(){
  try {
    var userKey = 'hasegawa';
    var message = generateMorningMessage_(userKey);
    
    // 二重送信防止チェック
    var today = todayIso_();
    if (checkAlreadySent_(userKey, today, 'morning')){
      Logger.log('既に朝の通知を送信済み: ' + today);
      return { ok: true, message: 'Already sent' };
    }
    
    var result = sendTelegramMessage_(message);
    
    // 送信履歴を保存
    saveDashCache_(userKey, today, 'morning', message.substring(0, 100));
    
    Logger.log('朝の通知送信成功: ' + result.messageId);
    return { ok: true, messageId: result.messageId };
  } catch (err){
    Logger.log('朝の通知送信エラー: ' + err);
    throw err;
  }
}

// 二重送信防止チェック
function checkAlreadySent_(userKey, dateStr, timeSlot){
  var sheet = ensureDashCacheSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  
  var rows = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  for (var i = 0; i < rows.length; i++){
    if (rows[i][0] === dateStr && rows[i][1] === timeSlot){
      return true;
    }
  }
  return false;
}

// 送信履歴を保存
function saveDashCache_(userKey, dateStr, timeSlot, messagePreview){
  var sheet = ensureDashCacheSheet_();
  var now = new Date();
  var sentAt = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  
  sheet.appendRow([dateStr, timeSlot, sentAt, messagePreview]);
}

// テスト用：朝の通知を試す
function testMorningNotification(){
  try {
    var result = sendMorningNotification();
    Logger.log('テスト送信成功: ' + JSON.stringify(result));
    Browser.msgBox('朝の通知テスト', 'メッセージを送信しました。Telegramを確認してください。', Browser.Buttons.OK);
    return '送信成功: ' + result.messageId;
  } catch (err){
    var errorMsg = '送信エラー: ' + err.message;
    Logger.log(errorMsg);
    Browser.msgBox('朝の通知テスト', errorMsg, Browser.Buttons.OK);
    return errorMsg;
  }
}

// ===== 夜の通知生成 =====

// 夜の通知メッセージを生成（英語、英検準2級レベル）
function generateEveningMessage_(userKey){
  var targets = getKPITargets_();
  var subTarget = getRotatedSubTarget_(targets);
  
  // サブ目標の残り週数を計算
  var subWeeks = null;
  if (subTarget){
    subWeeks = calculateWeeksUntilTarget_(subTarget.target_date);
  }
  
  // 今日のデータを取得
  var data = getData(userKey, 30);
  var today = todayIso_();
  var todayData = null;
  for (var i = 0; i < data.length; i++){
    if (data[i].date === today){
      todayData = data[i];
      break;
    }
  }
  
  // メッセージ構築（英語、英検準2級レベル）
  var message = '';
  
  // ヘッダー
  message += '<b>Good Evening!</b>\n\n';
  
  // サブ目標の残り週数（statusが'active'のもののみ表示、日曜日から計算）
  if (subTarget){
    // statusが'active'であることを再確認
    if (subTarget.status === 'active'){
      Logger.log('サブ目標: name=' + subTarget.target_name + ', date=' + subTarget.target_date);
      if (subWeeks && !subWeeks.isPast){
        message += '🎯 <b>Sub Goal</b>: ' + subTarget.target_name + '【' + subWeeks.weeks + ' weeks to go】\n\n';
      } else if (subWeeks && subWeeks.isPast){
        message += '🎯 <b>Sub Goal</b>: ' + subTarget.target_name + '【Past due date】\n\n';
      } else if (subTarget.target_date && subTarget.target_date.trim() !== ''){
        // target_dateはあるが計算できなかった場合
        Logger.log('警告: サブ目標の残り週数が計算できませんでした。target_date: ' + subTarget.target_date);
        message += '🎯 <b>Sub Goal</b>: ' + subTarget.target_name + '\n\n';
      } else {
        // target_dateが空の場合
        Logger.log('警告: サブ目標のtarget_dateが空です');
        message += '🎯 <b>Sub Goal</b>: ' + subTarget.target_name + '\n\n';
      }
    } else {
      Logger.log('サブ目標のstatusがactiveではありません: ' + subTarget.status);
    }
  } else {
    Logger.log('警告: サブ目標（status=active）が取得できませんでした');
  } 

  // 反省1行（EN→JA）
  var reflection = generateReflection_(todayData, data);
  message += '💭 <b>Reflection</b>: ' + reflection + '\n\n';

  // 本の推薦を追加（1日1冊、言語は日ごとにローテーション）
  message = addBookToEveningMessage_(message);

  // 記事を追加
  message = addArticlesToEveningMessage_(message, userKey);
  
  return message;
}

// Streakを計算（英語/健康/読書）
function calculateStreaks_(data){
  var today = todayIso_();
  var streaks = { eng: 0, health: 0, reading: 0 };
  
  // 今日から逆算
  var currentDate = new Date(today + 'T00:00:00');
  var dateMap = {};
  
  for (var i = 0; i < data.length; i++){
    dateMap[data[i].date] = data[i];
  }
  
  // 英語（SigA）
  var engDate = new Date(currentDate);
  while (true){
    var dateStr = Utilities.formatDate(engDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var row = dateMap[dateStr];
    if (!row || !isSignalCompleteValue_(row.sigA)){
      break;
    }
    streaks.eng++;
    engDate.setDate(engDate.getDate() - 1);
    if (streaks.eng > 365) break; // 無限ループ防止
  }
  
  // 健康（SigB）
  var healthDate = new Date(currentDate);
  while (true){
    var dateStr = Utilities.formatDate(healthDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var row = dateMap[dateStr];
    if (!row || !isSignalCompleteValue_(row.sigB)){
      break;
    }
    streaks.health++;
    healthDate.setDate(healthDate.getDate() - 1);
    if (streaks.health > 365) break;
  }
  
  // 読書（SigC）
  var readingDate = new Date(currentDate);
  while (true){
    var dateStr = Utilities.formatDate(readingDate, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var row = dateMap[dateStr];
    if (!row || !isSignalCompleteValue_(row.sigC)){
      break;
    }
    streaks.reading++;
    readingDate.setDate(readingDate.getDate() - 1);
    if (streaks.reading > 365) break;
  }
  
  return streaks;
}

// 反省を生成（EN→JA）
function generateReflection_(todayData, data){
  var prompt = 'Generate a short reflection (1 sentence, max 20 words) in simple English (Eiken Pre-2 level). ';
  
  if (todayData){
    var completed = countCompletedSignals_(todayData.sigA, todayData.sigB, todayData.sigC);
    prompt += 'Today: ' + completed + '/3 signals completed, mood: ' + (todayData.mood || 'N/A') + '\n';
  } else {
    prompt += 'Today: No entry yet\n';
  }
  
  prompt += 'Write a gentle reflection about today. If you need advanced vocabulary, add Japanese annotation in parentheses.';
  
  try {
    return callOpenAI_(prompt, 50);
  } catch (err){
    Logger.log('反省生成エラー: ' + err);
    return 'Today was a good day.';
  }
}

// 明日の一手を生成
function generateTomorrowAction_(data){
  var suggestions = [
    'Prepare your English study materials',
    'Set your alarm 10 minutes earlier',
    'Plan tomorrow\'s tasks before bed',
    'Review today\'s notes',
    'Prepare healthy snacks for tomorrow'
  ];
  
  var index = Math.floor(Math.random() * suggestions.length);
  return suggestions[index];
}

// 夜の通知を送信（22:00に実行）
function sendEveningNotification(){
  try {
    var userKey = 'hasegawa';
    var message = generateEveningMessage_(userKey);
    
    // 二重送信防止チェック
    var today = todayIso_();
    if (checkAlreadySent_(userKey, today, 'evening')){
      Logger.log('既に夜の通知を送信済み: ' + today);
      return { ok: true, message: 'Already sent' };
    }
    
    var result = sendTelegramMessage_(message);
    
    // 送信履歴を保存
    saveDashCache_(userKey, today, 'evening', message.substring(0, 100));
    
    Logger.log('夜の通知送信成功: ' + result.messageId);
    return { ok: true, messageId: result.messageId };
  } catch (err){
    Logger.log('夜の通知送信エラー: ' + err);
    throw err;
  }
}

// テスト用：夜の通知を試す
function testEveningNotification(){
  try {
    var result = sendEveningNotification();
    Logger.log('テスト送信成功: ' + JSON.stringify(result));
    Browser.msgBox('夜の通知テスト', 'メッセージを送信しました。Telegramを確認してください。', Browser.Buttons.OK);
    return '送信成功: ' + result.messageId;
  } catch (err){
    var errorMsg = '送信エラー: ' + err.message;
    Logger.log(errorMsg);
    Browser.msgBox('夜の通知テスト', errorMsg, Browser.Buttons.OK);
    return errorMsg;
  }
}

// ===== 夜の本紹介（1日1冊） =====

// 今日紹介する本を1冊選ぶ（なければ必要に応じて生成）
function pickBookForToday_(){
  var language = getTodayBookLanguage_(); // 'ja' or 'en'
  var sheet = ensureBookRecommendationsSheet_();
  var lastRow = sheet.getLastRow();
  
  // 候補がなければ事前生成を試みる
  if (lastRow < 2){
    generateBookRecommendationsFromJournal_('hasegawa', 14, 6);
    lastRow = sheet.getLastRow();
    if (lastRow < 2) return null;
  }
  
  var rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var targetRowIndex = -1;
  for (var i = 0; i < rows.length; i++){
    var rowLang = String(rows[i][3] || '').toLowerCase();
    var status = String(rows[i][7] || '').toLowerCase();
    if (rowLang !== language) continue;
    if (status && status !== 'pending') continue;
    targetRowIndex = i + 2; // シートの行番号
    break;
  }
  
  // 対象言語のpendingが無ければ、その言語だけ追加生成を試す
  if (targetRowIndex === -1){
    generateBookRecommendationsForLanguage_(language, 4);
    lastRow = sheet.getLastRow();
    if (lastRow < 2) return null;
    rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
    for (var j = 0; j < rows.length; j++){
      var rowLang2 = String(rows[j][3] || '').toLowerCase();
      var status2 = String(rows[j][7] || '').toLowerCase();
      if (rowLang2 !== language) continue;
      if (status2 && status2 !== 'pending') continue;
      targetRowIndex = j + 2;
      break;
    }
    if (targetRowIndex === -1) return null;
  }
  
  var rowValues = sheet.getRange(targetRowIndex, 1, 1, 8).getValues()[0];
  // statusを更新（pending -> used）
  sheet.getRange(targetRowIndex, 8).setValue('used');
  
  return {
    date: rowValues[0],
    title: rowValues[1],
    author: rowValues[2],
    language: rowValues[3],
    reason: rowValues[4]
  };
}

// 夜のメッセージに本紹介を追加
function addBookToEveningMessage_(message){
  try {
    var book = pickBookForToday_();
    if (!book) return message;
    var langLabel = (book.language === 'en') ? 'English Book' : 'Japanese Book';
    message += '\n📚 <b>' + langLabel + '</b>:\n';
    message += book.title;
    if (book.author){
      message += ' / ' + book.author;
    }
    if (book.reason){
      message += '\n' + book.reason;
    }
    message += '\n\n';
    return message;
  } catch (err){
    Logger.log('本紹介追加エラー: ' + err);
    return message;
  }
}

// ===== RSS + AI検索機能 =====

// 今日のRSSトピック（アニマルテック／アグリテックなど）をローテーションで決める
function getTodayArticleTopic_(){
  var today = new Date();
  var startOfYear = new Date(today.getFullYear(), 0, 1);
  var dayOfYear = Math.floor((today - startOfYear) / 86400000); // 0起算
  var topics = [
    'animal_dairy',          // 酪農・乳牛
    'animal_clinic',         // 動物病院・コンパニオンアニマル
    'agri_tech',             // 農業全般×テクノロジー
    'equitation',            // 馬術・乗馬
    'space_agri',            // 宇宙農業・スペースファーミング
    'general_llm_robotics'   // LLM・ロボティクスなど一般テック
  ];
  var index = ((dayOfYear % topics.length) + topics.length) % topics.length;
  return topics[index];
}

// RSSトピックから article_queue 用カテゴリ名へ変換
function mapArticleTopicToCategory_(topic){
  if (!topic) return 'general';
  switch (topic){
    case 'animal_dairy':
    case 'animal_clinic':
    case 'equitation':
      return 'animaltech';
    case 'agri_tech':
      return 'agritech';
    case 'space_agri':
      return 'space_agri';
    case 'general_llm_robotics':
      return 'general_tech';
    default:
      return 'general';
  }
}

// RSSフィードから記事を取得
function fetchRSSArticles_(rssUrl, maxItems){
  if (!maxItems) maxItems = 5;
  
  try {
    var response = UrlFetchApp.fetch(rssUrl);
    var xml = response.getContentText();
    
    // XMLをパース（簡易版）
    var items = [];
    var itemPattern = /<item[^>]*>([\s\S]*?)<\/item>/gi;
    var match;
    var count = 0;
    
    while ((match = itemPattern.exec(xml)) !== null && count < maxItems){
      var itemXml = match[1];
      var titleMatch = itemXml.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
      var linkMatch = itemXml.match(/<link[^>]*>([\s\S]*?)<\/link>/i);
      var descMatch = itemXml.match(/<description[^>]*>([\s\S]*?)<\/description>/i);
      
      if (titleMatch && linkMatch){
        var title = titleMatch[1].replace(/<!\[CDATA\[(.*?)\]\]>/gi, '$1').trim();
        var link = linkMatch[1].replace(/<!\[CDATA\[(.*?)\]\]>/gi, '$1').trim();
        var description = descMatch ? descMatch[1].replace(/<!\[CDATA\[(.*?)\]\]>/gi, '$1').trim() : '';
        
        // HTMLタグを削除
        title = title.replace(/<[^>]+>/g, '');
        description = description.replace(/<[^>]+>/g, '').substring(0, 200);
        
        items.push({
          title: title,
          url: link,
          description: description
        });
        count++;
      }
    }
    
    return items;
  } catch (err){
    Logger.log('RSS取得エラー: ' + err);
    return [];
  }
}

// 英語記事を取得（原文が英語の記事、確実に動作するものを優先）
function fetchEnglishArticle_(userKey){
  var today = new Date();
  var dayOfMonth = today.getDate();
  var topic = getTodayArticleTopic_();
  
  var rssUrls = [];
  
  // 月の1日のみTechCrunchを使用
  if (dayOfMonth === 1){
    rssUrls.push('https://techcrunch.com/feed/');
  }
  
  // その他の日は確実に動作するRSSを使用
  // 一般テック
  rssUrls.push('https://techcrunch.com/feed/'); // TechCrunch
  rssUrls.push('https://feeds.feedburner.com/oreilly/radar'); // O'Reilly Radar
  // 動物・獣医・畜産・酪農・農業系
  rssUrls.push('https://www.veterinarypracticenews.com/feed/'); // 獣医
  rssUrls.push('https://www.farmprogress.com/rss.xml'); // 農業・畜産
  rssUrls.push('https://www.agweb.com/rss'); // 農業
  rssUrls.push('https://www.beefmagazine.com/rss.xml'); // 畜産・牛
  rssUrls.push('https://www.dairyherd.com/rss.xml'); // 酪農
  rssUrls.push('https://www.thecattlesite.com/rss/news'); // 畜産（牛）
  rssUrls.push('https://www.thepoultrysite.com/rss/news'); // 畜産（鶏）
  rssUrls.push('https://modernfarmer.com/feed/'); // 農業一般
  // ユーザー指定サイト（RSS URL は推定。動かない場合は手動で修正）
  rssUrls.push('https://www.agricultural-robotics.com/feed/'); // Agricultural Robotics
  rssUrls.push('https://www.equitationscience.com/news?format=rss'); // International Society for Equitation Science
  rssUrls.push('https://www.latimes.com/companion-animals/rss2.0.xml'); // LA Times Companion Animals
  rssUrls.push('https://www.lely.com/en/news/rss'); // Lely（英語ニュース）
  
  var articles = [];
  for (var i = 0; i < rssUrls.length; i++){
    try {
      var items = fetchRSSArticles_(rssUrls[i], 10);
      if (items && items.length){
        articles = articles.concat(items);
      }
    } catch (err){
      Logger.log('RSS取得エラー: ' + rssUrls[i] + ' - ' + err);
    }
  }
  
  if (articles.length === 0){
    // RSSが取得できない場合、AI検索を使用
    return searchArticleWithAI_(userKey, 'en');
  }
  
  // URLで重複排除
  var seen = {};
  var uniqueArticles = [];
  for (var j = 0; j < articles.length; j++){
    var urlNorm = normalizeUrl_(articles[j].url || '');
    if (!urlNorm) continue;
    if (seen[urlNorm]) continue;
    seen[urlNorm] = true;
    uniqueArticles.push(articles[j]);
  }
  
  // 記事を選定（キーワードマッチングを緩和、確実に記事を返す）
  var selected = selectArticleByContext_(uniqueArticles, userKey, 'en', topic);
  
  return selected;
}

// 日本語記事を取得（日本国内の記事に限定、確実に動作するものを優先）
function fetchJapaneseArticle_(userKey){
  // RSS URL（日本国内の記事のみ、確実に動作するものを優先）
  var today = new Date();
  var dayOfMonth = today.getDate();
  var topic = getTodayArticleTopic_();
  
  var rssUrls = [];
  
  // 月の1日のみQiitaを使用
  if (dayOfMonth === 1){
    rssUrls.push('https://qiita.com/tags/ai/feed');
    rssUrls.push('https://qiita.com/tags/agriculture/feed');
  }
  
  // その他の日は確実に動作するRSSを使用（日本国内）
  rssUrls.push('https://qiita.com/tags/ai/feed'); // Qiita AI（確実に動作）
  rssUrls.push('https://qiita.com/tags/agriculture/feed'); // Qiita 農業
  rssUrls.push('https://qiita.com/tags/technology/feed'); // Qiita テクノロジー
  rssUrls.push('https://zenn.dev/feed'); // Zenn（技術記事、確実に動作）
  // 農業系（一般メディア）
  rssUrls.push('https://agri.mynavi.jp/feed/'); // マイナビ農業
  // 日本語中心のアニマルテック／スペースアグリ系サイト（RSS URL は推定）
  rssUrls.push('https://rakuconne.net/feed/'); // らくコネ
  rssUrls.push('https://sorabatake.jp/feed/'); // 空畑
  rssUrls.push('https://service.cygni.co.jp/feed/'); // Sygnabi コラム
  rssUrls.push('https://www.lely.com/jp/about-lely/news/rss'); // Lely 日本語ニュース（推定）
  
  var articles = [];
  for (var i = 0; i < rssUrls.length; i++){
    try {
      var items = fetchRSSArticles_(rssUrls[i], 10);
      if (items && items.length){
        articles = articles.concat(items);
      }
    } catch (err){
      Logger.log('RSS取得エラー: ' + rssUrls[i] + ' - ' + err);
    }
  }
  
  if (articles.length === 0){
    // RSSが取得できない場合、AI検索を使用
    return searchArticleWithAI_(userKey, 'ja');
  }
  
  // URLで重複排除
  var seen = {};
  var uniqueArticles = [];
  for (var j = 0; j < articles.length; j++){
    var urlNorm = normalizeUrl_(articles[j].url || '');
    if (!urlNorm) continue;
    if (seen[urlNorm]) continue;
    seen[urlNorm] = true;
    uniqueArticles.push(articles[j]);
  }
  
  // 記事を選定（キーワードマッチングを緩和、確実に記事を返す）
  var selected = selectArticleByContext_(uniqueArticles, userKey, 'ja', topic);
  
  return selected;
}

// AIを使って記事を検索・選定
function searchArticleWithAI_(userKey, language){
  var result = searchArticlesWithAI_(userKey, language, 1);
  
  if (result.error || !result.suggestions){
    return null;
  }
  
  // AIの応答から記事情報を抽出（簡易版）
  // 実際の実装では、より詳細なパースが必要
  return {
    title: 'AI Suggested Article',
    url: '',
    description: result.rawResponse.substring(0, 200),
    source: 'ai_search'
  };
}

// 使用済み記事のURLリストを取得（過去30日以内）
function getUsedArticleUrls_(){
  var sheet = ensureArticleQueueSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  
  var today = new Date();
  var thirtyDaysAgo = new Date(today.getTime() - 30 * 24 * 60 * 60 * 1000);
  var usedUrls = [];
  
  // used_dateカラム（E列、インデックス4）を確認
  var rows = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  for (var i = 0; i < rows.length; i++){
    var usedDate = rows[i][4]; // used_date
    var url = rows[i][0]; // url
    
    if (usedDate && url){
      var usedDateObj = (usedDate instanceof Date) ? usedDate : new Date(usedDate);
      if (!isNaN(usedDateObj.getTime()) && usedDateObj >= thirtyDaysAgo){
        usedUrls.push(normalizeUrl_(url).toLowerCase());
      }
    }
  }
  
  Logger.log('使用済み記事URL数: ' + usedUrls.length);
  return usedUrls;
}

// コンテキストに基づいて記事を選定（トピックに合った記事を優先、使用済み記事を除外、確実に記事を返す）
function selectArticleByContext_(articles, userKey, language, topic){
  if (articles.length === 0) return null;
  
  // 使用済み記事のURLリストを取得
  var usedUrls = getUsedArticleUrls_();
  var domainCounts = getRecentDomainCounts_(30);
  var prefs = readArticlePreferences_();
  
  // 目標・日記コンテキストを取得
  var journalContext = getRecentJournalContext_(userKey, 7);
  var targets = getKPITargets_();
  
  // デフォルトのキーワード定義
  var defaultFavKeywords = [
    'veterinary','獣医','veterinarian','veterinary medicine',
    'livestock','畜産','cattle','livestock farming','cow','牛',
    'dairy','酪農','落農','dairy farming','milk','乳牛',
    'agriculture','農業','farming','farm',
    'animal welfare','動物福祉','animal health','動物','pet','ペット','companion animal','companion animals',
    'equine','horse','horses','馬','equestrian','equitation','馬術','乗馬',
    'space agriculture','space farming','space farm','宇宙農業','宇宙酪農',
    'animal tech','animal technology','animaltech'
  ];
  var defaultAiTechKeywords = [
    'AI','artificial intelligence','machine learning','機械学習','人工知能',
    'technology','テクノロジー','tech','innovation','イノベーション',
    'digital transformation','DX','デジタル変革',
    'robot','robots','robotics','ロボット',
    'agricultural robotics',
    'LLM','large language model','ChatGPT','Claude','generative AI','生成AI'
  ];
  var defaultExcludeKeywords = [
    'job','career','hiring','recruitment','就職','転職','採用',
    'overseas job','海外就職','海外転職'
  ];

  // シートの設定とマージ
  var favKeywords = defaultFavKeywords.concat(prefs.favKeywords||[]);
  var aiTechKeywords = defaultAiTechKeywords.concat(prefs.aiTechKeywords||[]);
  var excludeKeywords = defaultExcludeKeywords.concat(prefs.excludeKeywords||[]);
  
  // トピックごとのブーストキーワード
  var topicKey = (typeof topic === 'string') ? topic : '';
  var topicBoostMap = {
    animal_dairy: [
      'dairy','酪農','乳牛','cow','cattle','milk','dairy farm','dairy farming','milk production'
    ],
    animal_clinic: [
      'veterinary','獣医','veterinarian','animal hospital','動物病院','animal clinic',
      'companion animal','companion animals','pet','ペット'
    ],
    agri_tech: [
      'agriculture','農業','agritech','agri-tech','smart farm','smart farming',
      'precision agriculture','agricultural robotics','農業ロボット'
    ],
    equitation: [
      'horse','horses','馬','equine','equestrian','equitation','馬術','乗馬','show jumping','dressage'
    ],
    space_agri: [
      'space agriculture','space farming','space farm','宇宙農業','宇宙酪農',
      'space station','ISS','Mars','月面農業'
    ],
    general_llm_robotics: [
      'robot','robots','robotics','ロボット','humanoid','Optimus','Tesla Bot',
      'LLM','large language model','ChatGPT','Claude','generative AI','生成AI'
    ]
  };
  var topicKeywords = topicBoostMap[topicKey] || [];
  
  // 記事をスコアリング
  var scoredArticles = [];
  for (var i = 0; i < articles.length; i++){
    var article = articles[i];
    // URLが確実にあることを確認
    if (!article.url || article.url.trim() === ''){
      continue; // URLがない記事はスキップ
    }
    
    // 使用済み記事をチェック（過去30日以内に使用された記事は除外）
    var articleUrlLower = normalizeUrl_(article.url).toLowerCase();
    var isUsed = false;
    for (var u = 0; u < usedUrls.length; u++){
      if (articleUrlLower === usedUrls[u]){
        isUsed = true;
        Logger.log('使用済み記事をスキップ: ' + article.url);
        break;
      }
    }
    if (isUsed){
      continue; // 使用済み記事はスキップ
    }
    
    var score = 0;
    var titleLower = (article.title || '').toLowerCase();
    var descLower = (article.description || '').toLowerCase();
    var urlLower = (article.url || '').toLowerCase();
    var fullText = titleLower + ' ' + descLower + ' ' + urlLower;
    
    // トピックキーワードによるブースト
    if (topicKeywords && topicKeywords.length){
      var topicMatched = false;
      for (var tk = 0; tk < topicKeywords.length; tk++){
        var tkLower = String(topicKeywords[tk] || '').toLowerCase();
        if (!tkLower) continue;
        if (fullText.indexOf(tkLower) !== -1){
          score += 5;
          topicMatched = true;
        }
      }
      if (topicMatched){
        score += 2; // まとめて少し追加ボーナス
      }
    }
    
    // 除外キーワードチェック（スコアを大幅に下げる）
    var hasExcludeKeyword = false;
    for (var ex = 0; ex < excludeKeywords.length; ex++){
      var excludeKeyword = excludeKeywords[ex].toLowerCase();
      if (fullText.indexOf(excludeKeyword) !== -1){
        hasExcludeKeyword = true;
        score -= 10; // デフォルト強減点
        // 追加の重み（シート設定）があれば加算（通常は負）
        if (prefs.excludeKeywordWeights && typeof prefs.excludeKeywordWeights[excludeKeyword] !== 'undefined'){
          score += prefs.excludeKeywordWeights[excludeKeyword];
        }
        break;
      }
    }
    
    // 動物/農業系キーワード（強め）
    var hasFav = false;
    for (var h = 0; h < favKeywords.length; h++){
      var k = favKeywords[h];
      var kw = k.toLowerCase();
      var matched = false;
      if (titleLower.indexOf(kw) !== -1){ score += 6; matched = true; }
      if (descLower.indexOf(kw) !== -1){ score += 3; matched = true; }
      if (urlLower.indexOf(kw) !== -1){ score += 1; matched = true; }
      if (matched){
        hasFav = true;
        if (prefs.favKeywordWeights && typeof prefs.favKeywordWeights[kw] !== 'undefined'){
          score += prefs.favKeywordWeights[kw];
        }
      }
    }

    // AI/Tech系（単独は弱め、共起でボーナス）
    var hasAiTech = false;
    for (var a = 0; a < aiTechKeywords.length; a++){
      var ak = aiTechKeywords[a];
      var akw = ak.toLowerCase();
      var matchedAi = false;
      if (titleLower.indexOf(akw) !== -1){ score += 1; matchedAi = true; }
      if (descLower.indexOf(akw) !== -1){ score += 1; matchedAi = true; }
      if (matchedAi){
        hasAiTech = true;
        if (prefs.aiTechKeywordWeights && typeof prefs.aiTechKeywordWeights[akw] !== 'undefined'){
          score += prefs.aiTechKeywordWeights[akw];
        }
      }
    }

    // 共起ボーナス（AI/Tech × 動物/農業系）
    if (hasFav && hasAiTech) score += 4;
    // AI/Tech単独ペナルティ
    if (!hasFav && hasAiTech) score -= 3;

    // ドメイン多様性・ブースト
    try {
      var hostMatch = normalizeUrl_(article.url).match(/^https?:\/\/([^\/]+)/i);
      if (hostMatch){
        var host = hostMatch[1].toLowerCase().replace(/^www\./,'');
        var cnt = domainCounts[host] || 0;
        if (cnt >= 5) score -= 4;
        else if (cnt >= 3) score -= 2;
        // シート設定のドメイン重み
        if (prefs.favDomains && typeof prefs.favDomains[host] !== 'undefined'){
          score += prefs.favDomains[host];
        }
        // コード内でのドメイン重み（ユーザー指定サイト）
        var builtInDomainWeights = {
          'rakuconne.net': 3,
          'sorabatake.jp': 3,
          'equitationscience.com': 3,
          'latimes.com': 1,
          'agricultural-robotics.com': 4,
          'lely.com': 3,
          'service.cygni.co.jp': 3
        };
        if (typeof builtInDomainWeights[host] !== 'undefined'){
          score += builtInDomainWeights[host];
        }
      }
    } catch (e) {}
    
    // すべての記事に基本スコア1を付与（確実に返すため）
    // ただし除外キーワードがある場合は0にする
    if (!hasExcludeKeyword){
      score += 1;
    }
    
    var hasTech = hasAiTech;
    scoredArticles.push({ article: article, score: score, hasTech: hasTech });
  }
  
  // スコア順にソート
  scoredArticles.sort(function(a, b){ return b.score - a.score; });
  
  // 最高スコアの記事を返す
  // ただし、テクノロジー関連（hasTech=true）の記事のみを採用する
  if (scoredArticles.length > 0){
    for (var s = 0; s < scoredArticles.length; s++){
      if (scoredArticles[s].hasTech && scoredArticles[s].score >= 1){
        Logger.log('選定されたテクノロジー記事: ' + scoredArticles[s].article.title + ' (score: ' + scoredArticles[s].score + ')');
        return scoredArticles[s].article;
      }
    }
    Logger.log('テクノロジー関連の記事が見つかりませんでした（スコアは計算済み）');
    return null;
  }
  
  // スコアリングできなかった場合でも、URLがある最初の記事を返す（使用済みでないもの）
  for (var k = 0; k < articles.length; k++){
    if (articles[k].url && articles[k].url.trim() !== ''){
      var articleUrlLower2 = normalizeUrl_(articles[k].url).toLowerCase();
      var isUsed2 = false;
      for (var u2 = 0; u2 < usedUrls.length; u2++){
        if (articleUrlLower2 === usedUrls[u2]){
          isUsed2 = true;
          break;
        }
      }
      if (!isUsed2){
        Logger.log('フォールバック記事: ' + articles[k].title);
        return articles[k];
      }
    }
  }
  
  Logger.log('警告: 使用可能な記事が見つかりませんでした');
  return null;
}

// 記事をarticle_queueに保存（要約なし、使用日を記録）
function saveArticleToQueue_(article, language, source){
  var sheet = ensureArticleQueueSheet_();
  var today = todayIso_();
  var topic = getTodayArticleTopic_();
  var category = mapArticleTopicToCategory_(topic);
  
  // 既存の記事かチェック（URLで判定）
  var lastRow = sheet.getLastRow();
  var articleUrl = article.url || '';
  var articleUrlNorm = normalizeUrl_(articleUrl);
  var existingRow = -1;
  
  if (lastRow >= 2 && articleUrlNorm){
    var rows = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
    for (var i = 0; i < rows.length; i++){
      var existingUrlNorm = normalizeUrl_(rows[i][0]).toLowerCase();
      if (existingUrlNorm === articleUrlNorm.toLowerCase()){
        existingRow = i + 2; // 行番号（ヘッダー行を考慮）
        break;
      }
    }
  }
  
  if (existingRow > 0){
    // 既存の記事の場合は、used_dateを更新
    sheet.getRange(existingRow, 5).setValue(today); // E列（used_date）
    Logger.log('既存記事の使用日を更新: ' + article.title);
  } else {
    // 新規記事の場合は追加（used_dateも今日の日付で設定）
    var newRow = [
      articleUrlNorm || '',
      article.title || '',
      language,
      today, // added_date
      today, // used_date（使用日も今日で設定）
      category,
      'normal',
      source || 'rss',
      '', // summary_en（不要）
      ''  // summary_ja（不要）
    ];
    
    sheet.appendRow(newRow);
    Logger.log('新規記事を保存: ' + article.title);
  }
  
  return { ok: true, message: 'Article saved' };
}

// 朝の通知に記事を追加（日本語記事のみ、タイトルとリンクのみ）
function addArticlesToMorningMessage_(message, userKey){
  try {
    // 日本語記事を取得（固定）
    var jaArticle = fetchJapaneseArticle_(userKey);
    if (jaArticle && jaArticle.url){
      saveArticleToQueue_(jaArticle, 'ja', 'rss');
      
      message += '\n📰 <b>Japanese Article</b>:\n';
      message += '<a href="' + jaArticle.url + '">' + jaArticle.title + '</a>\n';
    }
  } catch (err){
    Logger.log('記事追加エラー: ' + err);
    // エラーが発生しても通知は送信する
  }
  
  return message;
}

// 夜の通知に記事を追加（英語記事のみ、タイトルとリンクのみ）
function addArticlesToEveningMessage_(message, userKey){
  try {
    // 英語記事を取得（固定）
    var enArticle = fetchEnglishArticle_(userKey);
    if (enArticle && enArticle.url){
      saveArticleToQueue_(enArticle, 'en', 'rss');
      
      message += '\n📰 <b>English Article</b>:\n';
      message += '<a href="' + enArticle.url + '">' + enArticle.title + '</a>\n';
    }
  } catch (err){
    Logger.log('記事追加エラー: ' + err);
    // エラーが発生しても通知は送信する
  }
  
  return message;
}
