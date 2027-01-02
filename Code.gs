/**
 * Debit_kawam（川村伝説） - Backend API & Setup Script (v3.5.0)
 * コンテナバインドスクリプト（スプレッドシートの「拡張機能 > Apps Script」に配置）
 *
 * 【v3.5.0 主な変更点】
 * - 評価タブ画像（最大5枚）の Googleドライブ自動保存に対応（専用フォルダ「川村伝説_評価画像」を自動作成）
 * - 画像ファイルのみ「リンクを知っている全員が閲覧可」を自動付与し、高画質・高速表示＆容量パンク防止を実現
 * - 画像削除・作品削除時に不要になったドライブ画像を自動でゴミ箱へ整理
 * - 同期レスポンスへ features.evalDriveImages フラグを追加
 */

const TZ = 'Asia/Tokyo';
const API_VERSION = '3.5.0';
const EVAL_IMG_FOLDER_NAME = '川村伝説_評価画像';

// シート定義（03_体重体脂肪を削除済・既存シートに不足列があれば末尾へ安全に自動追加）
const SHEET_SCHEMAS = {
  '01_設定': ['key', 'value', 'note', 'updated_at'],
  '02_ウォーキング': ['date', 'place', 'color', 'km', 'weight_kg', 'kcal', 'memo', 'id', 'updated_at'],
  '04_学習クイズ': ['category', 'unit', 'question', 'answer', 'explanation', 'level', 'next_review_date', 'last_reviewed_at', 'correct_count', 'wrong_count', 'id', 'updated_at'],
  '05_評価_進行': ['status', 'category', 'title', 'score', 'work_title', 'quote', 'memo', 'completed_at', 'id', 'updated_at', 'volume', 'image_data'],
  '06_名言ストック': ['kind', 'quote', 'source', 'id', 'updated_at', 'explanation'],
  '07_ひな日記': ['date', 'section', 'body', 'is_milestone', 'id', 'updated_at'],
  '08_メモ': ['created_at', 'tag', 'body', 'url', 'pinned', 'id', 'updated_at'],
  '09_資産銘柄': ['name', 'valuation', 'profit_loss', 'monthly_amount', 'memo', 'id', 'updated_at'],
};

const DATA_SHEETS = Object.keys(SHEET_SCHEMAS).filter(name => name !== '01_設定');

// ============================================================================
// 1. セットアップ / マイグレーション関数（既存データを保持しつつ v2.2.0 へ更新）
// ============================================================================
function setupAll() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const now = nowIso_();

  Object.keys(SHEET_SCHEMAS).forEach(sheetName => {
    const required = SHEET_SCHEMAS[sheetName];
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    ensureSheetHeaders_(sheet, sheetName, required);
  });

  // 不要シート「03_体重体脂肪」があれば削除
  const weightSheet = ss.getSheetByName('03_体重体脂肪');
  if (weightSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(weightSheet);
    Logger.log('不要シート「03_体重体脂肪」を削除しました。');
  }

  const defaultSheet = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  initSettings_(ss, now);
  initQuotes_(ss, now);
  setupWeeklyBackupTrigger_();
  getOrCreateEvalImageFolder_();

  const token = getSettingMap_(ss)['api_token'];
  Logger.log('===============================================');
  Logger.log('【セットアップ / v3.5.0 更新完了】既存データを保持したまま構成＆評価画像フォルダを更新しました。');
  Logger.log('秘密トークン (api_token): ' + token);
  Logger.log('===============================================');
}

function ensureSheetHeaders_(sheet, sheetName, requiredHeaders) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, requiredHeaders.length).setValues([requiredHeaders]);
    sheet.getRange(1, 1, 1, requiredHeaders.length)
      .setBackground('#1e293b')
      .setFontColor('#f8fafc')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
    hideSystemCols_(sheet, requiredHeaders);
    return requiredHeaders.slice();
  }

  const lastCol = Math.max(1, sheet.getLastColumn());
  const current = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(v => String(v || '').trim());
  let added = false;

  requiredHeaders.forEach(h => {
    if (current.indexOf(h) === -1) {
      current.push(h);
      const colIdx = current.length;
      const cell = sheet.getRange(1, colIdx);
      cell.setValue(h)
        .setBackground('#1e293b')
        .setFontColor('#f8fafc')
        .setFontWeight('bold');
      added = true;
    }
  });

  if (added) {
    hideSystemCols_(sheet, current);
  }
  return current;
}

function hideSystemCols_(sheet, headers) {
  ['id', 'updated_at', 'image_data'].forEach(colName => {
    const idx = headers.indexOf(colName);
    if (idx !== -1) {
      sheet.hideColumns(idx + 1, 1);
    }
  });
}

function initSettings_(ss, now) {
  const sheet = ss.getSheetByName('01_設定');
  const existing = getSettingMap_(ss);

  const defaults = [
    ['api_token', generateToken_(32), 'PWA接続用の秘密トークン（第三者に非公開）'],
    ['hina_birthday', '2025-07-30', '誕生日(YYYY-MM-DD) ひな日記の月齢計算＆【記録】歳月に使用'],
    ['mets_value', '4.3', '早歩きMETs係数（消費カロリー計算固定値・体重60kg固定）'],
    ['walking_courses', JSON.stringify([
      { name: '定番コース', km: 8.6, color: '#38bdf8' }
    ]), 'ウォーキング定番コースJSON（name, km, color）'],
    ['exclude_today_keywords', JSON.stringify(['【試合】']), 'スケジュールから除外するキーワード'],
    ['albirex_keyword', 'アルビレックス新潟', 'ホーム試合日程カード抽出キーワード'],
    ['sim_defaults', JSON.stringify({ initial: 0, monthly: 50000, rate: 3, years: 20 }), '複利シミュレーター初期値'],
    ['weather_links', JSON.stringify([
      { name: '気象庁', url: 'https://www.jma.go.jp/bosai/forecast/#area_type=offices&area_code=270000' },
      { name: 'ウェザーニュース', url: 'https://weathernews.jp/onebox/34.777/135.562/' },
      { name: 'tenki.jp', url: 'https://tenki.jp/forecast/6/30/6200/27224/' }
    ]), '摂津市天気ワンタップリンク'],
    ['backup_folder_name', '川村伝説_自動バックアップ', 'Googleドライブ自動バックアップ保存フォルダ名'],
    ['backup_keep_generations', '5', '自動バックアップ保持世代数'],
    ['github_pages_url', 'https://debit-kawam.github.io/kawamura-legend/', '自動バックアップ時に最新アプリ本体を取得する公開URL'],
  ];

  const rowsToAdd = [];
  defaults.forEach(([key, val, note]) => {
    if (existing[key] === undefined) {
      rowsToAdd.push([key, val, note, now]);
    }
  });

  if (rowsToAdd.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAdd.length, 4).setValues(rowsToAdd);
  }
}

function initQuotes_(ss, now) {
  const sheet = ss.getSheetByName('06_名言ストック');
  if (sheet.getLastRow() > 1) return;
  const headers = ensureSheetHeaders_(sheet, '06_名言ストック', SHEET_SCHEMAS['06_名言ストック']);
  const samples = [
    { kind: '', quote: '歳月人を待たず', source: '行動指針', explanation: '時間は誰も待ってくれない。先延ばしにせず今すぐ動く。', id: Utilities.getUuid(), updated_at: now },
    { kind: '', quote: 'コネクティングドッツ', source: '行動指針', explanation: '先のことばかり悩まず、今この瞬間に努力して身につけたスキル・技術が、後で振り返ったときに全て点でつながる。', id: Utilities.getUuid(), updated_at: now },
    { kind: '', quote: '木を見て森を見ず・枝葉末節にとらわれない', source: '行動指針', explanation: '細部に固執せず、全体の目的と本質から逆算して判断する。', id: Utilities.getUuid(), updated_at: now },
  ];
  const rows = samples.map(obj => headers.map(h => obj[h] !== undefined ? obj[h] : ''));
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
}

function setupWeeklyBackupTrigger_() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'runWeeklyBackup') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('runWeeklyBackup')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(3)
    .create();
}

// ============================================================================
// 2. 毎週日曜の完全自律バックアップ（スプレッドシート5世代＋JSON＋最新ソース＋復元手順書）
// ============================================================================
function runWeeklyBackup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getSettingMap_(ss);
  const folderName = settings['backup_folder_name'] || '川村伝説_自動バックアップ';
  const keepCount = Math.max(1, parseInt(settings['backup_keep_generations'] || '5', 10));
  const baseUrl = String(settings['github_pages_url'] || 'https://debit-kawam.github.io/kawamura-legend/').replace(/\/?$/, '/');

  const folders = DriveApp.getFoldersByName(folderName);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
  const stamp = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmm');

  // ① スプレッドシート本体コピー（5世代管理）
  const ssPrefix = ss.getName() + '_backup_';
  DriveApp.getFileById(ss.getId()).makeCopy(ssPrefix + stamp, folder);
  pruneOldFilesByPrefix_(folder, ssPrefix, keepCount);

  // ② アプリ復元用 JSON フルダンプ保存（5世代管理）
  try {
    const dataDump = {};
    DATA_SHEETS.forEach(name => {
      dataDump[name] = readSheetObjects_(ss, name);
    });
    const safeSettings = {};
    Object.keys(settings).forEach(k => {
      if (k !== 'api_token') safeSettings[k] = settings[k];
    });
    const jsonPayload = JSON.stringify({
      exportedAt: nowIso_(),
      version: API_VERSION,
      settings: safeSettings,
      data: dataDump
    }, null, 2);
    const jsonPrefix = 'debit_kawam_data_';
    folder.createFile(jsonPrefix + stamp + '.json', jsonPayload, MimeType.PLAIN_TEXT);
    pruneOldFilesByPrefix_(folder, jsonPrefix, keepCount);
  } catch (err) {
    Logger.log('JSONダンプ保存エラー: ' + err.message);
  }

  // ③ 最新アプリ本体（index.html / sw.js / manifest.json）をサブフォルダへ自動保存
  try {
    const srcFolderName = '01_最新アプリ本体_そのままアップロード用';
    const subIter = folder.getFoldersByName(srcFolderName);
    const srcFolder = subIter.hasNext() ? subIter.next() : folder.createFolder(srcFolderName);

    ['index.html', 'sw.js', 'manifest.json'].forEach(fileName => {
      try {
        const res = UrlFetchApp.fetch(baseUrl + fileName + '?_t=' + Date.now(), { muteHttpExceptions: true });
        if (res.getResponseCode() === 200) {
          upsertTextFile_(srcFolder, fileName, res.getContentText('UTF-8'));
        }
      } catch (fetchErr) {
        Logger.log('ソース取得スキップ (' + fileName + '): ' + fetchErr.message);
      }
    });
  } catch (err) {
    Logger.log('アプリ本体保存エラー: ' + err.message);
  }

  // ④ 緊急復旧用「00_復元手順_まずこれを読む.txt」を最新状態で生成・上書き
  try {
    const guideText = buildRecoveryGuideText_(ss, baseUrl);
    upsertTextFile_(folder, '00_復元手順_まずこれを読む.txt', guideText);
  } catch (err) {
    Logger.log('復元手順書保存エラー: ' + err.message);
  }
}

function pruneOldFilesByPrefix_(folder, prefix, keepCount) {
  const files = [];
  const iter = folder.getFiles();
  while (iter.hasNext()) {
    const f = iter.next();
    if (!f.isTrashed() && f.getName().indexOf(prefix) === 0) {
      files.push({ file: f, updated: f.getLastUpdated().getTime() });
    }
  }
  files.sort((a, b) => b.updated - a.updated);
  for (let i = keepCount; i < files.length; i++) {
    files[i].file.setTrashed(true);
  }
}

function upsertTextFile_(folder, fileName, content) {
  const iter = folder.getFilesByName(fileName);
  if (iter.hasNext()) {
    const existing = iter.next();
    existing.setContent(content);
    while (iter.hasNext()) {
      iter.next().setTrashed(true);
    }
  } else {
    folder.createFile(fileName, content, MimeType.PLAIN_TEXT);
  }
}

function buildRecoveryGuideText_(ss, baseUrl) {
  return [
    '====================================================================',
    '  Debit_kawam（川村伝説） 緊急復旧・サイト引っ越し完全マニュアル',
    '  最終自動更新: ' + nowIso_() + ' / API v' + API_VERSION,
    '====================================================================',
    '',
    '【前提】このフォルダには以下が自動で揃っています：',
    '  1. スプレッドシートのバックアップ（最新5世代）',
    '  2. JSONバックアップ（debit_kawam_data_*.json 最新5世代）',
    '  3. 01_最新アプリ本体_そのままアップロード用（index.html / sw.js / manifest.json）',
    '  ※セキュリティのため、秘密トークン(api_token)とGAS URLはこのファイルには記載していません。',
    '    スプレッドシート本体「' + ss.getName() + '」の「01_設定」シート B2セル と GASデプロイ管理で確認してください。',
    '',
    '--------------------------------------------------------------------',
    '■ ケースA：サイト（GitHub Pages）が表示されない・引っ越ししたい（最速30秒）',
    '--------------------------------------------------------------------',
    '【推奨引っ越し先①：Cloudflare Pages（無料・Git不要・ドラッグ＆ドロップのみ）】',
    '  1. このフォルダ内の「01_最新アプリ本体_そのままアップロード用」フォルダをPCへダウンロード。',
    '     （アイコン画像 icon-192.png / icon-512.png があれば同じフォルダへ入れる）',
    '  2. Cloudflare（https://dash.cloudflare.com/）に無料ログイン。',
    '  3. 左メニュー「Workers & Pages」＞「作成」＞「Pages」＞「アセットをアップロード」。',
    '  4. プロジェクト名（例：kawamura-legend）を決め、ダウンロードしたフォルダをドラッグ＆ドロップ。',
    '  5. 発行された新しいURL（https://〜.pages.dev）をスマホで開き、ホーム画面に追加。',
    '  6. アプリの「【各種設定】」で既存の GASウェブアプリURL と 秘密トークン（01_設定 B2）を入力して同期。',
    '     → スプレッドシートのデータが即座に全復活します！',
    '',
    '【引っ越し先②：別のGitHubアカウントのGitHub Pages（無料）】',
    '  1. 新しいPublicリポジトリを作成し、上記フォルダ内のファイルをルートへアップロード。',
    '  2. リポジトリの Settings ＞ Pages ＞ Branch: main / (root) を保存。',
    '  3. 発行されたURLを開き、「【各種設定】」でGAS URLとトークンを再入力して同期。',
    '',
    '--------------------------------------------------------------------',
    '■ ケースB：スプレッドシートやGASごと壊れた・ゼロから復元したい',
    '--------------------------------------------------------------------',
    '  1. このフォルダ内の最新スプレッドシートバックアップを開く（または新規作成し、',
    '     拡張機能 ＞ Apps Script に Code.gs を貼って setupAll() を1回実行）。',
    '  2. Apps Script右上「デプロイ」＞「新しいデプロイ」＞ 種類「ウェブアプリ」',
    '     ・次のユーザーとして実行：自分',
    '     ・アクセスできるユーザー：全員',
    '     → 発行された /exec URL を控える。',
    '  3. アプリの「【各種設定】」で新しいURLと「01_設定」B2のトークンを入力して同期。',
    '  4. 必要に応じ「JSON復元」から最新 debit_kawam_data_*.json を読み込む。',
    '',
    '--------------------------------------------------------------------',
    '■ ケースC：元のGeminiチャットが消えた！新しいGeminiに復旧を案内してもらうプロンプト',
    '--------------------------------------------------------------------',
    '以下をそのまま新しいGeminiチャットへコピー＆ペーストし、このファイルも添付してください：',
    '',
    '--- ここからコピー ---',
    '個人用PWA「Debit_kawam（川村伝説）」が停止・または引っ越しが必要なため復旧を手伝ってください。',
    '構成は以下の通りです：',
    '・フロントエンド：静的PWA（index.html 1ファイル統合構成、sw.js、manifest.json、icon-192.png、icon-512.png）',
    '・旧公開URL：' + baseUrl,
    '・バックエンド：Googleスプレッドシート（コンテナバインドGAS、doGet/doPost JSON API、api_token認証）',
    '・シート構成：01_設定, 02_ウォーキング, 04_学習クイズ, 05_評価_進行, 06_名言ストック, 07_ひな日記, 08_メモ, 09_資産銘柄',
    '・手元のバックアップ：Googleドライブ「川村伝説_自動バックアップ」内に最新スプレッドシート、JSONダンプ、アプリ本体ファイルあり。',
    '今の私の状況に合わせて、最短でアプリを復旧・引っ越しするステップを1つずつ案内してください。',
    '--- ここまでコピー ---',
  ].join('\n');
}

// ============================================================================
// 3. HTTP エントリーポイント（GET / POST）
// ============================================================================
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settings = getSettingMap_(ss);

    if (!verifyToken_(params.token, settings['api_token'])) {
      return jsonResponse_({ ok: false, error: 'UNAUTHORIZED' });
    }

    const action = params.action || 'sync';
    if (action === 'ping') {
      return jsonResponse_({
        ok: true,
        app: 'Debit_kawam API',
        version: API_VERSION,
        serverTime: nowIso_(),
      });
    }

    if (action === 'sync') {
      return jsonResponse_(buildSyncPayload_(ss, settings));
    }

    return jsonResponse_({ ok: false, error: 'UNKNOWN_ACTION' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const bodyText = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(bodyText);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settings = getSettingMap_(ss);

    if (!verifyToken_(body.token, settings['api_token'])) {
      return jsonResponse_({ ok: false, error: 'UNAUTHORIZED' });
    }

    const action = body.action;
    if (action === 'batch') {
      const ops = Array.isArray(body.ops) ? body.ops : [];
      ops.forEach(op => applyMutation_(ss, op));
      const latestSettings = getSettingMap_(ss);
      return jsonResponse_(buildSyncPayload_(ss, latestSettings));
    }

    applyMutation_(ss, body);
    const latestSettings = getSettingMap_(ss);
    return jsonResponse_(buildSyncPayload_(ss, latestSettings));
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// 4. データ取得・カレンダー読み取り（7日間全日＋7〜31日後開始/最終日＋アルビ400日全試合）
// ============================================================================
function buildSyncPayload_(ss, settings) {
  const data = {};
  DATA_SHEETS.forEach(sheetName => {
    data[sheetName] = readSheetObjects_(ss, sheetName);
  });

  const safeSettings = {};
  Object.keys(settings).forEach(k => {
    if (k !== 'api_token') safeSettings[k] = settings[k];
  });

  const calendar = readMainCalendar_(settings);

  return {
    ok: true,
    version: API_VERSION,
    features: { evalDriveImages: true },
    serverTime: nowIso_(),
    settings: safeSettings,
    data: data,
    calendar: calendar,
  };
}

function readMainCalendar_(settings) {
  const result = {
    todayEvents: [],
    weekEvents: {},
    monthAfterEvents: [],
    albirexNext: null,
    albirexUpcoming: []
  };

  try {
    const cal = CalendarApp.getDefaultCalendar();
    if (!cal) return result;

    const excludeKeywords = safeJsonParse_(settings['exclude_today_keywords'], ['【試合】']);
    const albirexKey = settings['albirex_keyword'] || 'アルビレックス新潟';

    const now = new Date();
    const todayStr = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
    const todayStart = new Date(todayStr + 'T00:00:00+09:00');
    const dayMs = 24 * 60 * 60 * 1000;

    // 1〜7つ目ボタン用：今日〜6日後（7日分・全日展開）
    const weekDays = [];
    for (let d = 0; d < 7; d++) {
      const dayStart = new Date(todayStart.getTime() + d * dayMs);
      const dayEnd = new Date(dayStart.getTime() + dayMs);
      const dStr = Utilities.formatDate(dayStart, TZ, 'yyyy-MM-dd');
      result.weekEvents[dStr] = [];
      weekDays.push({ dateStr: dStr, startMs: dayStart.getTime(), endMs: dayEnd.getTime() });
    }

    // 8つ目ボタン用：7日後〜31日後（今後1ヶ月分・開始日と最終日のみ）
    const afterStartStr = Utilities.formatDate(new Date(todayStart.getTime() + 7 * dayMs), TZ, 'yyyy-MM-dd');
    const afterEndStr = Utilities.formatDate(new Date(todayStart.getTime() + 31 * dayMs), TZ, 'yyyy-MM-dd');
    const afterMap = {};
    const seenAfter = {};

    // アルビレックス全試合を網羅するため 400日先まで取得（複数日またぎの開始取得用に14日前から）
    const fetchStart = new Date(todayStart.getTime() - 14 * dayMs);
    const futureEnd = new Date(todayStart.getTime() + 401 * dayMs);
    const events = cal.getEvents(fetchStart, futureEnd);
    const seenWeek = {};
    const seenAlbi = {};

    events.forEach(ev => {
      const title = ev.getTitle() || '';
      const isAllDay = ev.isAllDayEvent();
      const start = ev.getStartTime();
      const end = ev.getEndTime();
      const startMs = start.getTime();
      const endMs = end.getTime();
      const startDateStr = Utilities.formatDate(start, TZ, 'yyyy-MM-dd');

      // 終了日の実日付（終日イベントおよび00:00ちょうど終了は1秒引いて実最終日を算出）
      const inclusiveEndDate = (endMs > startMs) ? new Date(endMs - 1000) : start;
      const endDateStr = Utilities.formatDate(inclusiveEndDate, TZ, 'yyyy-MM-dd');
      const isMultiDay = endDateStr > startDateStr;

      const evDayStart = new Date(startDateStr + 'T00:00:00+09:00');
      const daysLeft = Math.round((evDayStart.getTime() - todayStart.getTime()) / dayMs);

      const startHHmm = isAllDay ? '' : Utilities.formatDate(start, TZ, 'HH:mm');
      const endHHmm = isAllDay ? '' : Utilities.formatDate(end, TZ, 'HH:mm');
      const timeLabel = isAllDay ? '終日' : (startHHmm + '–' + endHHmm);
      const loc = ev.getLocation() || '';

      const isExcluded = excludeKeywords.some(kw => kw && title.indexOf(kw) !== -1);

      // ① 【日程】アルビレックス新潟（400日先までの全試合を抽出・制限なし）
      if (daysLeft >= 0 && albirexKey && title.indexOf(albirexKey) !== -1) {
        const aKey = startDateStr + '__' + timeLabel + '__' + title;
        if (!seenAlbi[aKey]) {
          seenAlbi[aKey] = true;
          result.albirexUpcoming.push({
            title: title,
            date: startDateStr,
            time: timeLabel,
            location: loc,
            daysLeft: daysLeft,
            isHome: detectAlbirexHome_(title, loc),
          });
        }
      }

      if (isExcluded) return;

      // ② 【管理】スケジュール 1〜7つ目（今日〜6日後・現状通り複数日予定も毎日表示）
      weekDays.forEach(wd => {
        const overlapsDay = isAllDay
          ? (startMs < wd.endMs && endMs > wd.startMs)
          : (
              startDateStr === wd.dateStr ||
              (startMs < wd.endMs && endMs > wd.startMs && (endMs - startMs) >= 12 * 60 * 60 * 1000)
            );
        if (overlapsDay) {
          const wKey = wd.dateStr + '__' + timeLabel + '__' + title;
          if (!seenWeek[wKey]) {
            seenWeek[wKey] = true;
            result.weekEvents[wd.dateStr].push({
              title: title,
              time: timeLabel,
              startHHmm: startHHmm,
              endHHmm: endHHmm,
              isAllDay: isAllDay,
            });
          }
        }
      });

      // ③ 【管理】スケジュール 8つ目（7日後〜31日後・複数日予定は開始日と最終日のみ表示）
      const pushAfter = (targetDateStr, spanTag) => {
        if (targetDateStr < afterStartStr || targetDateStr > afterEndStr) return;
        const k = targetDateStr + '__' + timeLabel + '__' + title + '__' + spanTag;
        if (seenAfter[k]) return;
        seenAfter[k] = true;
        if (!afterMap[targetDateStr]) afterMap[targetDateStr] = [];
        afterMap[targetDateStr].push({
          title: title,
          time: timeLabel,
          startHHmm: startHHmm,
          endHHmm: endHHmm,
          isAllDay: isAllDay,
          spanTag: spanTag,
        });
      };

      if (!isMultiDay) {
        pushAfter(startDateStr, '');
      } else {
        pushAfter(startDateStr, '開始');
        pushAfter(endDateStr, '最終日');
      }
    });

    // 1〜7日目のソート
    const sortDayEvents = (list) => {
      list.sort((a, b) => {
        if (a.isAllDay !== b.isAllDay) return a.isAllDay ? -1 : 1;
        return String(a.startHHmm).localeCompare(String(b.startHHmm)) || a.title.localeCompare(b.title);
      });
    };

    weekDays.forEach(wd => sortDayEvents(result.weekEvents[wd.dateStr]));
    result.todayEvents = result.weekEvents[todayStr] || [];

    // 8つ目（7日後〜31日後・予定がある日のみ日付昇順）
    Object.keys(afterMap).sort().forEach(dStr => {
      sortDayEvents(afterMap[dStr]);
      result.monthAfterEvents.push({ date: dStr, events: afterMap[dStr] });
    });

    // アルビレックス新潟：全試合を日付昇順で返却
    result.albirexUpcoming.sort((a, b) => a.daysLeft - b.daysLeft || String(a.time).localeCompare(String(b.time)));
    result.albirexNext = result.albirexUpcoming.length > 0 ? result.albirexUpcoming[0] : null;
  } catch (err) {
    result.error = err.message;
  }
  return result;
}

function detectAlbirexHome_(title, location) {
  const txt = (String(title || '') + ' ' + String(location || '')).toLowerCase();
  if (txt.indexOf('デンカ') !== -1 || txt.indexOf('ビッグスワン') !== -1 || txt.indexOf('ホーム') !== -1 || txt.indexOf('(h)') !== -1 || txt.indexOf('home') !== -1) {
    return true;
  }
  if (txt.indexOf('アウェイ') !== -1 || txt.indexOf('アウェー') !== -1 || txt.indexOf('(a)') !== -1 || txt.indexOf('away') !== -1) {
    return false;
  }
  const m = String(title || '').match(/アルビレックス新潟\s*(vs|VS|対|×|-)/);
  if (m) return true;
  return false;
}

// ============================================================================
// 5. データ書込・更新・削除・復元ロジック（動的ヘッダー対応）
// ============================================================================
function applyMutation_(ss, op) {
  const action = op.action;
  const now = nowIso_();

  if (action === 'upsert') {
    const sheetName = op.sheet;
    const schema = SHEET_SCHEMAS[sheetName];
    if (!schema || sheetName === '01_設定') throw new Error('INVALID_SHEET');

    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) sheet = ss.insertSheet(sheetName);
    const headers = ensureSheetHeaders_(sheet, sheetName, schema);

    const rowObj = Object.assign({}, op.row || {});
    if (!rowObj.id) rowObj.id = Utilities.getUuid();
    rowObj.updated_at = now;

    const values = sheet.getDataRange().getValues();
    const idCol = headers.indexOf('id');
    let targetRowIndex = -1;

    if (idCol !== -1) {
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][idCol]) === String(rowObj.id)) {
          targetRowIndex = i + 1;
          break;
        }
      }
    }

    if (sheetName === '05_評価_進行') {
      const imgCol = headers.indexOf('image_data');
      const prevImgRaw = (targetRowIndex > 1 && imgCol !== -1) ? String(values[targetRowIndex - 1][imgCol] || '') : '';
      rowObj.image_data = processEvalImagesForUpsert_(rowObj.id, rowObj.image_data, prevImgRaw);
    }

    const rowArray = headers.map(h => formatValueForSheet_(h, rowObj[h]));
    if (targetRowIndex > 1) {
      sheet.getRange(targetRowIndex, 1, 1, headers.length).setValues([rowArray]);
    } else {
      sheet.getRange(sheet.getLastRow() + 1, 1, 1, headers.length).setValues([rowArray]);
    }
    return;
  }

  if (action === 'delete') {
    const sheetName = op.sheet;
    const schema = SHEET_SCHEMAS[sheetName];
    if (!schema || sheetName === '01_設定') throw new Error('INVALID_SHEET');

    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() <= 1) return;
    const headers = ensureSheetHeaders_(sheet, sheetName, schema);
    const values = sheet.getDataRange().getValues();
    const idCol = headers.indexOf('id');
    const imgCol = headers.indexOf('image_data');
    const targetId = String(op.id || '');
    for (let i = values.length - 1; i >= 1; i--) {
      if (String(values[i][idCol]) === targetId) {
        if (sheetName === '05_評価_進行' && imgCol !== -1) {
          trashEvalImagesForRaw_(String(values[i][imgCol] || ''));
        }
        sheet.deleteRow(i + 1);
        break;
      }
    }
    return;
  }

  if (action === 'updateSettings') {
    const updates = op.updates || {};
    const sheet = ss.getSheetByName('01_設定');
    const values = sheet.getDataRange().getValues();
    const rowMap = {};
    for (let i = 1; i < values.length; i++) {
      rowMap[String(values[i][0])] = i + 1;
    }
    Object.keys(updates).forEach(key => {
      if (key === 'api_token') return;
      const val = typeof updates[key] === 'string' ? updates[key] : JSON.stringify(updates[key]);
      if (rowMap[key]) {
        sheet.getRange(rowMap[key], 2).setValue(val);
        sheet.getRange(rowMap[key], 4).setValue(now);
      } else {
        sheet.getRange(sheet.getLastRow() + 1, 1, 1, 4).setValues([[key, val, '', now]]);
      }
    });
    return;
  }

  if (action === 'restoreAll') {
    const payloadData = op.data || {};
    DATA_SHEETS.forEach(sheetName => {
      if (!Array.isArray(payloadData[sheetName])) return;
      const schema = SHEET_SCHEMAS[sheetName];
      let sheet = ss.getSheetByName(sheetName);
      if (!sheet) sheet = ss.insertSheet(sheetName);
      const headers = ensureSheetHeaders_(sheet, sheetName, schema);
      if (sheet.getLastRow() > 1) {
        sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).clearContent();
      }
      const rows = payloadData[sheetName].map(obj => {
        const copy = Object.assign({}, obj);
        if (!copy.id) copy.id = Utilities.getUuid();
        if (!copy.updated_at) copy.updated_at = now;
        return headers.map(h => formatValueForSheet_(h, copy[h]));
      });
      if (rows.length > 0) {
        sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
      }
    });
    return;
  }

  throw new Error('UNKNOWN_MUTATION: ' + action);
}

// ============================================================================
// 5B. 評価画像 Googleドライブ自動保存＆クリーンアップ（最大5枚・高画質高速配信）
// ============================================================================
function getOrCreateEvalImageFolder_() {
  const it = DriveApp.getFoldersByName(EVAL_IMG_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(EVAL_IMG_FOLDER_NAME);
}

function parseEvalImageList_(raw) {
  if (!raw) return [];
  const s = String(raw).trim();
  if (!s) return [];
  if (s.charAt(0) === '[') {
    try {
      const arr = JSON.parse(s);
      if (Array.isArray(arr)) {
        return arr.map(v => String(v || '').trim()).filter(Boolean).slice(0, 5);
      }
    } catch (e) {}
  }
  return [s];
}

function saveDataUriToDrive_(folder, dataUri, itemId, idx) {
  const m = String(dataUri).match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,([\s\S]+)$/);
  if (!m) return '';
  const mime = m[1].toLowerCase();
  const b64 = m[2];
  let ext = 'webp';
  if (mime.indexOf('jpeg') !== -1 || mime.indexOf('jpg') !== -1) ext = 'jpg';
  else if (mime.indexOf('png') !== -1) ext = 'png';
  else if (mime.indexOf('gif') !== -1) ext = 'gif';

  const bytes = Utilities.base64Decode(b64);
  const safeId = String(itemId || 'item').replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 24);
  const fileName = 'eval_' + safeId + '_' + Date.now() + '_' + idx + '.' + ext;
  const blob = Utilities.newBlob(bytes, mime, fileName);
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    Logger.log('Drive画像共有設定スキップ: ' + e.message);
  }
  return 'drv:' + file.getId();
}

function processEvalImagesForUpsert_(itemId, nextRaw, prevRaw) {
  const nextList = parseEvalImageList_(nextRaw);
  const prevList = parseEvalImageList_(prevRaw);
  let folder = null;
  const finalList = [];

  nextList.forEach((entry, idx) => {
    if (entry.indexOf('data:image/') === 0) {
      if (!folder) folder = getOrCreateEvalImageFolder_();
      try {
        const drvRef = saveDataUriToDrive_(folder, entry, itemId, idx);
        if (drvRef) finalList.push(drvRef);
      } catch (e) {
        Logger.log('Drive画像保存エラー: ' + e.message);
        if (entry.length <= 45000) finalList.push(entry);
      }
    } else if (entry.indexOf('drv:') === 0 || entry.indexOf('http://') === 0 || entry.indexOf('https://') === 0) {
      finalList.push(entry);
    }
  });

  // 削除された旧Drive画像をゴミ箱へ整理
  const keepIds = {};
  finalList.forEach(entry => {
    if (entry.indexOf('drv:') === 0) keepIds[entry.slice(4)] = true;
  });
  prevList.forEach(entry => {
    if (entry.indexOf('drv:') === 0) {
      const oldId = entry.slice(4);
      if (oldId && !keepIds[oldId]) {
        try { DriveApp.getFileById(oldId).setTrashed(true); } catch (e) {}
      }
    }
  });

  return finalList.length ? JSON.stringify(finalList) : '';
}

function trashEvalImagesForRaw_(raw) {
  const list = parseEvalImageList_(raw);
  list.forEach(entry => {
    if (entry.indexOf('drv:') === 0) {
      const id = entry.slice(4);
      if (id) {
        try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
      }
    }
  });
}

// ============================================================================
// 6. ユーティリティ関数
// ============================================================================
function readSheetObjects_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  const schema = SHEET_SCHEMAS[sheetName];
  if (!sheet) return [];
  const headers = ensureSheetHeaders_(sheet, sheetName, schema);
  if (sheet.getLastRow() <= 1) return [];

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
  const idCol = headers.indexOf('id');
  const updCol = headers.indexOf('updated_at');
  const now = nowIso_();
  const list = [];

  values.forEach((row, idx) => {
    const hasContent = row.some((cell, cIdx) => cIdx !== idCol && cIdx !== updCol && cell !== '' && cell !== null);
    if (!hasContent) return;

    if (idCol !== -1 && !row[idCol]) {
      row[idCol] = Utilities.getUuid();
      sheet.getRange(idx + 2, idCol + 1).setValue(row[idCol]);
      if (updCol !== -1) {
        row[updCol] = now;
        sheet.getRange(idx + 2, updCol + 1).setValue(row[updCol]);
      }
    }

    const obj = {};
    headers.forEach((h, cIdx) => {
      obj[h] = normalizeCellOut_(h, row[cIdx]);
    });
    list.push(obj);
  });

  return list;
}

function getSettingMap_(ss) {
  const sheet = ss.getSheetByName('01_設定');
  const map = {};
  if (!sheet || sheet.getLastRow() <= 1) return map;
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  values.forEach(([k, v]) => {
    if (k !== '' && k !== null) {
      map[String(k)] = (v instanceof Date) ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v);
    }
  });
  return map;
}

function normalizeCellOut_(colName, val) {
  if (val === '' || val === null || val === undefined) return '';
  if (colName === 'date' || colName === 'next_review_date' || colName === 'completed_at') {
    return normalizeDateStr_(val);
  }
  if (colName === 'created_at' || colName === 'last_reviewed_at' || colName === 'updated_at') {
    return (val instanceof Date) ? Utilities.formatDate(val, TZ, "yyyy-MM-dd'T'HH:mm:ss'+09:00'") : String(val);
  }
  if (colName === 'is_milestone' || colName === 'pinned' || colName === 'checked') {
    return val === true || String(val).toUpperCase() === 'TRUE';
  }
  if (['km', 'weight_kg', 'kcal', 'level', 'correct_count', 'wrong_count', 'score', 'valuation', 'profit_loss', 'monthly_amount', 'sort_order'].indexOf(colName) !== -1) {
    const n = Number(val);
    return isNaN(n) ? '' : n;
  }
  return String(val);
}

function formatValueForSheet_(colName, val) {
  if (val === undefined || val === null) return '';
  if (colName === 'date' || colName === 'next_review_date' || colName === 'completed_at') {
    const s = normalizeDateStr_(val);
    return s ? "'" + s : '';
  }
  if (colName === 'is_milestone' || colName === 'pinned' || colName === 'checked') {
    return Boolean(val);
  }
  if (colName === 'image_data') {
    const s = String(val);
    return s.length <= 45000 ? s : '';
  }
  return val;
}

function normalizeDateStr_(val) {
  if (!val) return '';
  if (val instanceof Date) return Utilities.formatDate(val, TZ, 'yyyy-MM-dd');
  return String(val).replace(/^'/, '').replace(/\//g, '-').slice(0, 10);
}

function safeJsonParse_(str, fallback) {
  try {
    return str ? JSON.parse(str) : fallback;
  } catch (e) {
    return fallback;
  }
}

function verifyToken_(provided, expected) {
  return Boolean(expected) && String(provided || '') === String(expected);
}

function generateToken_(len) {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789';
  let out = '';
  for (let i = 0; i < len; i++) {
    out += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return out;
}

function nowIso_() {
  return Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ss'+09:00'");
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
