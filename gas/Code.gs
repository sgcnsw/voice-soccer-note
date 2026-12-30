/**
 * ============================================================================
 * 3モード切替型・音声サッカーノート — Google Apps Script (GAS) 連携コード
 * ============================================================================
 * 作成済みスプレッドシート ID: 1Nqslk6uKQ9dXgAIc0OoiNSWesiEplQpHdPUp1_G3Bes
 * （スプレッドシート内の「拡張機能 > Apps Script」にそのままコピペして使えます）
 */

const DEFAULT_SPREADSHEET_ID = '1Nqslk6uKQ9dXgAIc0OoiNSWesiEplQpHdPUp1_G3Bes';

const SHEET_SCHEMAS = {
  player: {
    name: '選手',
    headers: [
      '記録日時',
      '日付',
      '対戦相手',
      '今日の目標・試合前の合言葉',
      '遠くを見る',
      'ボールの置き所',
      '細かいタッチ',
      '5秒以内の切り替え',
      'オフザボールの動き',
      '守備のポジショニング',
      '一番うまくいったプレー',
      '次の練習でやること（必要な練習）'
    ]
  },
  coach: {
    name: 'コーチ',
    headers: [
      '記録日時',
      '日付',
      '対戦相手・対象メモ',
      '事実',
      '結果',
      'その結果のきっかけ',
      '学習（次への活かし方）',
      '選手ごとの良い点・課題メモ',
      '次回の練習テーマ',
      '音声メモ原文'
    ]
  },
  self: {
    name: '自分',
    headers: [
      '記録日時',
      '日付',
      '場面・テーマメモ',
      '試したこと（仮説・身体操作・ポジショニング）',
      '手応え・結果',
      '次回の実験テーマ'
    ]
  }
};

/**
 * 接続テスト用（ブラウザでURLを開いたときや設定画面の「接続テスト」で使用）
 */
function doGet() {
  const ss = getTargetSpreadsheet_();
  ensureAllSheets_(ss);
  return createJsonOutput_({
    ok: true,
    message: '音声サッカーノート GAS連携が正常に動作しています',
    spreadsheetTitle: ss.getName(),
    sheets: ['選手', 'コーチ', '自分']
  });
}

/**
 * アプリからの記録データ受信＆該当タブ最終行への自動追記
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return createJsonOutput_({ ok: false, error: '送信データが空です' });
    }

    const payload = JSON.parse(e.postData.contents);

    // 接続テストリクエストの場合
    if (payload.action === 'ping') {
      const ss = getTargetSpreadsheet_();
      ensureAllSheets_(ss);
      return createJsonOutput_({
        ok: true,
        message: '接続テスト成功！',
        spreadsheetTitle: ss.getName()
      });
    }

    const mode = payload.mode;
    const schema = SHEET_SCHEMAS[mode];
    if (!schema) {
      return createJsonOutput_({ ok: false, error: '不明なモードです: ' + mode });
    }

    const ss = getTargetSpreadsheet_();
    const sheet = getOrCreateSheet_(ss, schema.name, schema.headers);
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    const row = buildRowForMode_(mode, payload, nowStr);

    sheet.appendRow(row);

    return createJsonOutput_({
      ok: true,
      sheet: schema.name,
      rowNumber: sheet.getLastRow(),
      savedAt: nowStr
    });
  } catch (err) {
    return createJsonOutput_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  } finally {
    lock.releaseLock();
  }
}

function buildRowForMode_(mode, p, nowStr) {
  const recordedAt = p.createdAtFormatted || nowStr;
  if (mode === 'player') {
    const checks = p.checks || {};
    return [
      recordedAt,
      p.date || '',
      p.opponent || '',
      p.goalWord || '',
      checks.lookFar || '○',
      checks.ballSpot || '○',
      checks.fineTouch || '○',
      checks.switch5s || '○',
      checks.offTheBall || '○',
      checks.defPosition || '○',
      p.bestPlay || '',
      p.nextPractice || ''
    ];
  }
  if (mode === 'coach') {
    return [
      recordedAt,
      p.date || '',
      p.targetMemo || '',
      p.fact || '',
      p.result || '',
      p.trigger || '',
      p.learning || '',
      p.playerNotes || '',
      p.nextTheme || '',
      p.rawMonologue || ''
    ];
  }
  // self mode
  return [
    recordedAt,
    p.date || '',
    p.sceneMemo || '',
    p.tried || '',
    p.feelingResult || '',
    p.nextExperiment || ''
  ];
}

function getTargetSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  return SpreadsheetApp.openById(DEFAULT_SPREADSHEET_ID);
}

function ensureAllSheets_(ss) {
  Object.keys(SHEET_SCHEMAS).forEach(function (key) {
    const s = SHEET_SCHEMAS[key];
    getOrCreateSheet_(ss, s.name, s.headers);
  });
}

function getOrCreateSheet_(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function createJsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
