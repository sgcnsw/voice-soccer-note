/* ==========================================================================
   3モード切替型・音声サッカーノート — Application Logic (app.js)
   ========================================================================== */

(function () {
  'use strict';

  const STORAGE_KEYS = {
    NOTES: 'vsn_notes_v1',
    GAS_URL: 'vsn_gas_url_v1',
    DRAFTS: 'vsn_drafts_v1'
  };

  const PLAYER_CHECK_ITEMS = [
    { key: 'lookFar', label: '遠くを見る' },
    { key: 'ballSpot', label: 'ボールの置き所' },
    { key: 'fineTouch', label: '細かいタッチ' },
    { key: 'switch5s', label: '5秒以内の切り替え' },
    { key: 'offTheBall', label: 'オフザボールの動き' },
    { key: 'defPosition', label: '守備のポジショニング' }
  ];

  const COACH_CATEGORIES = [
    { key: 'fact', label: '① 事実', inputId: 'coach-fact' },
    { key: 'result', label: '② 結果', inputId: 'coach-result' },
    { key: 'trigger', label: '③ その結果のきっかけ', inputId: 'coach-trigger' },
    { key: 'learning', label: '④ 学習（次への活かし方）', inputId: 'coach-learning' },
    { key: 'playerNotes', label: '⑤ 選手ごとの良い点・課題', inputId: 'coach-players' },
    { key: 'nextTheme', label: '⑥ 次回の練習テーマ', inputId: 'coach-next-theme' }
  ];

  const GAS_CODE_TEMPLATE = `// 3モード切替型・音声サッカーノート GAS連携コード
const DEFAULT_SPREADSHEET_ID = '1Nqslk6uKQ9dXgAIc0OoiNSWesiEplQpHdPUp1_G3Bes';

const SHEET_SCHEMAS = {
  player: {
    name: '選手',
    headers: ['記録日時','日付','対戦相手','今日の目標・試合前の合言葉','遠くを見る','ボールの置き所','細かいタッチ','5秒以内の切り替え','オフザボールの動き','守備のポジショニング','一番うまくいったプレー','次の練習でやること（必要な練習）']
  },
  coach: {
    name: 'コーチ',
    headers: ['記録日時','日付','対戦相手・対象メモ','事実','結果','その結果のきっかけ','学習（次への活かし方）','選手ごとの良い点・課題メモ','次回の練習テーマ','音声メモ原文']
  },
  self: {
    name: '自分',
    headers: ['記録日時','日付','場面・テーマメモ','試したこと（仮説・身体操作・ポジショニング）','手応え・結果','次回の実験テーマ']
  }
};

function doGet() {
  const ss = getTargetSpreadsheet_();
  ensureAllSheets_(ss);
  return createJsonOutput_({ ok: true, message: '音声サッカーノート GAS連携OK', spreadsheetTitle: ss.getName() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const payload = JSON.parse(e.postData.contents);
    if (payload.action === 'ping') {
      const ss = getTargetSpreadsheet_();
      ensureAllSheets_(ss);
      return createJsonOutput_({ ok: true, message: '接続テスト成功！', spreadsheetTitle: ss.getName() });
    }
    const schema = SHEET_SCHEMAS[payload.mode];
    if (!schema) return createJsonOutput_({ ok: false, error: '不明なモード: ' + payload.mode });
    const ss = getTargetSpreadsheet_();
    const sheet = getOrCreateSheet_(ss, schema.name, schema.headers);
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    sheet.appendRow(buildRow_(payload.mode, payload, nowStr));
    return createJsonOutput_({ ok: true, sheet: schema.name, rowNumber: sheet.getLastRow() });
  } catch (err) {
    return createJsonOutput_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function buildRow_(mode, p, nowStr) {
  const t = p.createdAtFormatted || nowStr;
  if (mode === 'player') {
    const c = p.checks || {};
    return [t, p.date||'', p.opponent||'', p.goalWord||'', c.lookFar||'○', c.ballSpot||'○', c.fineTouch||'○', c.switch5s||'○', c.offTheBall||'○', c.defPosition||'○', p.bestPlay||'', p.nextPractice||''];
  }
  if (mode === 'coach') {
    return [t, p.date||'', p.targetMemo||'', p.fact||'', p.result||'', p.trigger||'', p.learning||'', p.playerNotes||'', p.nextTheme||'', p.rawMonologue||''];
  }
  return [t, p.date||'', p.sceneMemo||'', p.tried||'', p.feelingResult||'', p.nextExperiment||''];
}

function getTargetSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(DEFAULT_SPREADSHEET_ID);
}

function ensureAllSheets_(ss) {
  Object.keys(SHEET_SCHEMAS).forEach(function(k) { getOrCreateSheet_(ss, SHEET_SCHEMAS[k].name, SHEET_SCHEMAS[k].headers); });
}

function getOrCreateSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sheet.getLastRow() === 0) { sheet.appendRow(headers); sheet.setFrozenRows(1); }
  return sheet;
}

function createJsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}`;

  // Application State
  const state = {
    activeView: 'record',
    activeMode: 'player',
    playerStep: 1,
    playerChecks: {
      lookFar: '○',
      ballSpot: '○',
      fineTouch: '○',
      switch5s: '○',
      offTheBall: '○',
      defPosition: '○'
    },
    coachSentences: [],
    historyFilter: 'all',
    printLayout: 'a4', // 'a4' | 'a6'
    selectedPrintIds: [],
    notes: [],
    gasUrl: ''
  };

  // Web Speech API Controller
  let recognition = null;
  let activeMicBtn = null;
  let activeTargetId = null;

  function getTodayISO() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function formatNowJP() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    const hh = String(d.getHours()).padStart(2, '0');
    const mm = String(d.getMinutes()).padStart(2, '0');
    return `${y}/${m}/${day} ${hh}:${mm}`;
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  let toastTimer = null;
  function showToast(msg) {
    const el = document.getElementById('toast-banner');
    if (!el) return;
    el.textContent = msg;
    el.classList.add('is-shown');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      el.classList.remove('is-shown');
    }, 3000);
  }

  // =========================================================================
  // LocalStorage Persistence
  // =========================================================================
  function loadStateFromStorage() {
    try {
      const rawNotes = localStorage.getItem(STORAGE_KEYS.NOTES);
      state.notes = rawNotes ? JSON.parse(rawNotes) : [];
    } catch (_) {
      state.notes = [];
    }
    try {
      state.gasUrl = localStorage.getItem(STORAGE_KEYS.GAS_URL) || '';
    } catch (_) {
      state.gasUrl = '';
    }
    if (state.notes.length > 0 && state.selectedPrintIds.length === 0) {
      state.selectedPrintIds = [state.notes[0].id];
    }
  }

  function saveNotesToStorage() {
    try {
      localStorage.setItem(STORAGE_KEYS.NOTES, JSON.stringify(state.notes));
    } catch (_) {
      showToast('⚠️ ブラウザ保存容量を確認してください');
    }
  }

  function saveDrafts() {
    try {
      const draft = {
        playerOpponent: val('player-opponent'),
        playerGoal: val('player-goal'),
        playerBestPlay: val('player-best-play'),
        playerNextPractice: val('player-next-practice'),
        playerChecks: state.playerChecks,
        coachTarget: val('coach-target'),
        coachRaw: val('coach-raw-monologue'),
        coachFact: val('coach-fact'),
        coachResult: val('coach-result'),
        coachTrigger: val('coach-trigger'),
        coachLearning: val('coach-learning'),
        coachPlayers: val('coach-players'),
        coachNextTheme: val('coach-next-theme'),
        selfScene: val('self-scene'),
        selfQuick: val('self-quick-voice'),
        selfTried: val('self-tried'),
        selfFeeling: val('self-feeling'),
        selfNextExp: val('self-next-exp')
      };
      localStorage.setItem(STORAGE_KEYS.DRAFTS, JSON.stringify(draft));
    } catch (_) {}
  }

  function restoreDrafts() {
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.DRAFTS);
      if (!raw) return;
      const d = JSON.parse(raw);
      setVal('player-opponent', d.playerOpponent || '');
      setVal('player-goal', d.playerGoal || '');
      setVal('player-best-play', d.playerBestPlay || '');
      setVal('player-next-practice', d.playerNextPractice || '');
      if (d.playerChecks) {
        state.playerChecks = Object.assign(state.playerChecks, d.playerChecks);
      }
      setVal('coach-target', d.coachTarget || '');
      setVal('coach-raw-monologue', d.coachRaw || '');
      setVal('coach-fact', d.coachFact || '');
      setVal('coach-result', d.coachResult || '');
      setVal('coach-trigger', d.coachTrigger || '');
      setVal('coach-learning', d.coachLearning || '');
      setVal('coach-players', d.coachPlayers || '');
      setVal('coach-next-theme', d.coachNextTheme || '');
      setVal('self-scene', d.selfScene || '');
      setVal('self-quick-voice', d.selfQuick || '');
      setVal('self-tried', d.selfTried || '');
      setVal('self-feeling', d.selfFeeling || '');
      setVal('self-next-exp', d.selfNextExp || '');
    } catch (_) {}
  }

  function val(id) {
    const el = document.getElementById(id);
    return el ? el.value.trim() : '';
  }

  function setVal(id, v) {
    const el = document.getElementById(id);
    if (el) el.value = v;
  }

  // =========================================================================
  // Web Speech API (Voice Input)
  // =========================================================================
  function stopActiveRecognition() {
    if (recognition) {
      try {
        recognition.onend = null;
        recognition.stop();
      } catch (_) {}
      recognition = null;
    }
    if (activeMicBtn) {
      activeMicBtn.classList.remove('is-recording');
      if (activeMicBtn.dataset.origLabel) {
        activeMicBtn.textContent = activeMicBtn.dataset.origLabel;
      }
    }
    if (activeTargetId) {
      const interimEl = document.getElementById('interim-' + activeTargetId);
      if (interimEl) {
        interimEl.textContent = '';
        interimEl.classList.remove('is-visible');
      }
    }
    activeMicBtn = null;
    activeTargetId = null;
  }

  function toggleVoiceInput(btn) {
    const targetId = btn.dataset.target;
    const targetInput = document.getElementById(targetId);
    if (!targetInput) return;

    // Stop if tapping the currently recording button
    if (activeMicBtn === btn) {
      stopActiveRecognition();
      showToast('音声入力を止めました（手で微修正できます）');
      targetInput.focus();
      return;
    }

    stopActiveRecognition();

    const SpeechRec = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SpeechRec) {
      showToast('このブラウザは音声ボタン非対応のため、キーボードの🎤マイクをご利用ください');
      targetInput.focus();
      return;
    }

    try {
      const rec = new SpeechRec();
      rec.lang = 'ja-JP';
      rec.interimResults = true;
      rec.continuous = targetInput.tagName === 'TEXTAREA';

      if (!btn.dataset.origLabel) {
        btn.dataset.origLabel = btn.textContent.trim();
      }
      btn.classList.add('is-recording');
      btn.textContent = '⏹️ 録音中… タップで完了';

      activeMicBtn = btn;
      activeTargetId = targetId;
      recognition = rec;

      const interimEl = document.getElementById('interim-' + targetId);

      rec.onresult = function (event) {
        let finalChunk = '';
        let interimChunk = '';

        for (let i = event.resultIndex; i < event.results.length; i++) {
          const transcript = event.results[i][0].transcript;
          if (event.results[i].isFinal) {
            finalChunk += transcript;
          } else {
            interimChunk += transcript;
          }
        }

        if (interimEl) {
          if (interimChunk) {
            interimEl.textContent = '聞き取り中：' + interimChunk;
            interimEl.classList.add('is-visible');
          } else {
            interimEl.textContent = '';
            interimEl.classList.remove('is-visible');
          }
        }

        if (finalChunk) {
          const cleaned = finalChunk.trim();
          if (cleaned) {
            const existing = targetInput.value.trim();
            if (targetInput.tagName === 'INPUT') {
              targetInput.value = existing ? existing + ' ' + cleaned : cleaned;
            } else {
              const sep = !existing
                ? ''
                : /[。！？\n]$/.test(existing)
                ? ''
                : '。';
              targetInput.value = existing + sep + cleaned + (/[。！？]$/.test(cleaned) ? '' : '。');
            }
            saveDrafts();
          }
        }
      };

      rec.onerror = function (ev) {
        stopActiveRecognition();
        if (ev.error === 'not-allowed' || ev.error === 'service-not-allowed') {
          showToast('マイク許可が必要です（専用URLで開くかキーボードの🎤をお使いください）');
        } else if (ev.error !== 'aborted' && ev.error !== 'no-speech') {
          showToast('音声認識エラー（' + ev.error + '）キーボードの🎤も使えます');
        }
      };

      rec.onend = function () {
        stopActiveRecognition();
      };

      rec.start();
    } catch (_) {
      stopActiveRecognition();
      showToast('音声入力を開始できませんでした。スマホキーボードの🎤をお使いください');
      targetInput.focus();
    }
  }

  // =========================================================================
  // Navigation & Mode Switching
  // =========================================================================
  function switchView(viewName) {
    stopActiveRecognition();
    state.activeView = viewName;

    document.querySelectorAll('.view-panel').forEach((panel) => {
      panel.classList.toggle('is-active', panel.id === 'view-' + viewName);
    });

    document.querySelectorAll('.nav-tab-btn').forEach((btn) => {
      btn.classList.toggle('is-active', btn.dataset.view === viewName);
    });

    const topBar = document.getElementById('btn-top-check30');
    if (topBar) {
      topBar.style.display = viewName === 'check30' ? 'none' : 'flex';
    }

    if (viewName === 'check30') {
      renderCheck30View();
    } else if (viewName === 'history') {
      renderHistoryAndPrintView();
    } else if (viewName === 'settings') {
      renderSettingsStatus();
    }

    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function switchMode(mode) {
    stopActiveRecognition();
    state.activeMode = mode;

    document.querySelectorAll('.mode-btn').forEach((btn) => {
      const selected = btn.dataset.mode === mode;
      btn.classList.toggle('is-selected', selected);
      btn.setAttribute('aria-selected', selected ? 'true' : 'false');
    });

    document.getElementById('panel-mode-player').hidden = mode !== 'player';
    document.getElementById('panel-mode-coach').hidden = mode !== 'coach';
    document.getElementById('panel-mode-self').hidden = mode !== 'self';
    document.getElementById('post-save-banner').hidden = true;
  }

  // =========================================================================
  // ① Player Mode Wizard & O/X Check Items
  // =========================================================================
  function renderPlayerOXButtons() {
    const container = document.getElementById('player-ox-container');
    if (!container) return;

    container.innerHTML = PLAYER_CHECK_ITEMS.map((item) => {
      const mark = state.playerChecks[item.key] === '×' ? '×' : '○';
      const cls = mark === '○' ? 'is-maru' : 'is-batsu';
      return `
        <button type="button" class="ox-item-btn ${cls}" data-check-key="${item.key}" aria-pressed="${mark === '○'}">
          <span class="ox-item-label">${escapeHtml(item.label)}</span>
          <span class="ox-mark">${mark}</span>
        </button>
      `;
    }).join('');

    container.querySelectorAll('.ox-item-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        const key = btn.dataset.checkKey;
        state.playerChecks[key] = state.playerChecks[key] === '○' ? '×' : '○';
        saveDrafts();
        renderPlayerOXButtons();
      });
    });
  }

  function setPlayerStep(step) {
    stopActiveRecognition();
    state.playerStep = Math.max(1, Math.min(6, step));

    document.querySelectorAll('.player-step').forEach((el) => {
      el.hidden = Number(el.dataset.step) !== state.playerStep;
    });

    const indicator = document.getElementById('player-step-indicator');
    if (indicator) {
      indicator.textContent = state.playerStep === 6
        ? '確認して記録'
        : `ステップ ${state.playerStep} / 5`;
    }

    const dots = document.querySelectorAll('#player-step-dots .step-dot');
    dots.forEach((dot, idx) => {
      const s = idx + 1;
      dot.classList.toggle('is-done', s < state.playerStep);
      dot.classList.toggle('is-current', s === state.playerStep);
    });

    const prevBtn = document.getElementById('btn-player-prev');
    const nextBtn = document.getElementById('btn-player-next');
    prevBtn.hidden = state.playerStep === 1;
    nextBtn.hidden = state.playerStep === 6;

    if (state.playerStep === 6) {
      renderPlayerReviewSummary();
    }
  }

  function renderPlayerReviewSummary() {
    const box = document.getElementById('player-review-summary');
    if (!box) return;

    const oxSummary = PLAYER_CHECK_ITEMS.map((item) => {
      return `${item.label}：${state.playerChecks[item.key] || '○'}`;
    }).join(' ／ ');

    box.innerHTML = `
      <div style="font-size:0.88rem; line-height:1.65;">
        <div><strong>📅 日付：</strong>${escapeHtml(val('player-date') || getTodayISO())}</div>
        <div><strong>🆚 対戦相手：</strong>${escapeHtml(val('player-opponent') || '（未入力）')}</div>
        <div><strong>🔥 目標・合言葉：</strong>${escapeHtml(val('player-goal') || '（未入力）')}</div>
        <div style="margin:6px 0;"><strong>✅ ○×チェック：</strong><br/>${escapeHtml(oxSummary)}</div>
        <div><strong>✨ 一番うまくいったプレー：</strong>${escapeHtml(val('player-best-play') || '（未入力）')}</div>
        <div><strong>🎯 次の練習でやること：</strong>${escapeHtml(val('player-next-practice') || '（未入力）')}</div>
      </div>
    `;
  }

  // =========================================================================
  // ② Coach Mode — Smart Japanese Soccer Monologue Classifier (2:A案)
  // =========================================================================
  function splitJapaneseMonologue(rawText) {
    if (!rawText) return [];

    // Insert soft breaks before common conversational topic transitions when spoken without periods
    const normalized = rawText
      .replace(/\r\n/g, '\n')
      .replace(/(。|！|？|\n)+/g, '。\n')
      .replace(/\s+(?=(それと|また、|一方で|ただ、|そして|失点のきっかけ|きっかけは|原因は|結果は|次回の練習|次の練習|学びとしては))/g, '\n')
      .replace(/(、)(?=(それと|一方で|次回の練習|次の練習|失点のきっかけ|きっかけは|結果は))/g, '。\n');

    return normalized
      .split(/\n|(?<=。)/)
      .map((s) => s.replace(/^[・\-\s]+/, '').trim())
      .filter((s) => s.length > 0);
  }

  function classifySingleCoachSentence(sentence) {
    const s = sentence;
    const scores = {
      fact: 1, // default baseline for objective match observations
      result: 0,
      trigger: 0,
      learning: 0,
      playerNotes: 0,
      nextTheme: 0
    };

    // 6. Next practice theme
    if (/次回|次の練習|練習テーマ|練習メニュー|メニュー|トレーニング|ドリル|TR|来週の練習|明日の練習|取り組む|重点的に練習/.test(s)) {
      scores.nextTheme += 6;
    }

    // 5. Player notes
    if (/くん|ちゃん|選手|背番号|[0-9０-９]+番|キャプテン|個人の|良かった点|ナイスプレー|素晴らし|褒め/.test(s)) {
      scores.playerNotes += 5;
    }
    if (/[ァ-ヶー]{2,}(は|が)/.test(s) && /良|課題|うま|ナイス|頑張|判断|ポジショニング|首振り|走/.test(s)) {
      scores.playerNotes += 4;
    }

    // 3. Trigger / Cause
    if (/きっかけ|原因|理由|要因|敗因|勝因|なぜなら|たことで|たため|遅れて|空いて|ミスから|奪われた瞬間|崩されたのは|裏を取られ/.test(s)) {
      scores.trigger += 5;
    }

    // 2. Result
    if (/結果|[0-9０-９]+対[0-9０-９]+|[0-9０-９]+-[0-9０-９]+|勝った|負けた|引き分け|勝利|敗戦|先制|逆転|追いつ|無失点|完封|得点でき|失点し/.test(s)) {
      scores.result += 5;
    }

    // 4. Learning / How to apply next
    if (/学び|学習|気づき|活かし|生かし|改善|修正|徹底|意識させ|意識する|共有|声かけ|必要がある|大事だと|大切だと|今後は/.test(s)) {
      scores.learning += 5;
    }

    // 1. Fact boosters
    if (/前半|後半|立ち上がり|時間帯|風上|風下|ピッチ|相手は|システム|フォーメーション|押し込ま|ポゼッション|展開/.test(s)) {
      scores.fact += 2;
    }

    let bestKey = 'fact';
    let bestScore = scores.fact;
    // Priority tie-break order
    const order = ['nextTheme', 'playerNotes', 'trigger', 'result', 'learning', 'fact'];
    order.forEach((key) => {
      if (scores[key] > bestScore) {
        bestScore = scores[key];
        bestKey = key;
      }
    });

    return bestKey;
  }

  function organizeCoachMonologue() {
    const raw = val('coach-raw-monologue');
    if (!raw) {
      showToast('先に「ひとりごとメモ」を音声または文字で入力してください');
      return;
    }

    const sentences = splitJapaneseMonologue(raw);
    state.coachSentences = sentences.map((text, idx) => ({
      id: idx,
      text: text.endsWith('。') ? text : text + '。',
      category: classifySingleCoachSentence(text)
    }));

    applyCoachSentencesToFields();
    renderCoachSentenceMover();

    const moverToggle = document.getElementById('btn-toggle-sentence-mover');
    const moverPanel = document.getElementById('coach-sentence-mover');
    if (moverToggle && moverPanel) {
      moverToggle.hidden = state.coachSentences.length === 0;
      moverPanel.hidden = false;
      moverToggle.textContent = '文の移動を閉じる ▴';
    }

    saveDrafts();
    showToast('✨ 6つの枠に整理しました！手修正や枠の移動もできます');
    document.getElementById('coach-organized-card').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function applyCoachSentencesToFields() {
    COACH_CATEGORIES.forEach((cat) => {
      const lines = state.coachSentences
        .filter((item) => item.category === cat.key)
        .map((item) => item.text);
      setVal(cat.inputId, lines.join('\n'));
    });
  }

  function renderCoachSentenceMover() {
    const container = document.getElementById('coach-sentence-chips');
    if (!container) return;

    if (state.coachSentences.length === 0) {
      container.innerHTML = '';
      return;
    }

    container.innerHTML = state.coachSentences.map((item) => {
      const options = COACH_CATEGORIES.map((cat) => {
        const sel = cat.key === item.category ? 'selected' : '';
        return `<option value="${cat.key}" ${sel}>${escapeHtml(cat.label)}</option>`;
      }).join('');

      return `
        <div class="sentence-chip">
          <div class="sentence-chip-text">${escapeHtml(item.text)}</div>
          <div class="sentence-chip-controls">
            <span style="font-size:0.74rem; color:var(--text-sub); font-weight:700;">振り分け先：</span>
            <select class="sentence-chip-select" data-sentence-id="${item.id}" aria-label="文の振り分け先を変更">
              ${options}
            </select>
          </div>
        </div>
      `;
    }).join('');

    container.querySelectorAll('.sentence-chip-select').forEach((sel) => {
      sel.addEventListener('change', () => {
        const id = Number(sel.dataset.sentenceId);
        const target = state.coachSentences.find((x) => x.id === id);
        if (target) {
          target.category = sel.value;
          applyCoachSentencesToFields();
          saveDrafts();
          showToast('枠を移動しました');
        }
      });
    });
  }

  // =========================================================================
  // ③ Self Mode — Quick Monologue Splitter into 3 Experiment Fields
  // =========================================================================
  function organizeSelfQuickVoice() {
    const raw = val('self-quick-voice');
    if (!raw) {
      showToast('まとめ吹き込み欄に音声またはテキストを入れてください');
      return;
    }

    const sentences = splitJapaneseMonologue(raw);
    const buckets = { tried: [], feeling: [], nextExp: [] };

    sentences.forEach((s) => {
      if (/次回|次は|次の|実験|試したい|やってみる|課題/.test(s)) {
        buckets.nextExp.push(s);
      } else if (/手応え|結果|感覚|できた|良くな|上がった|違和感|うまく|遅れ|速く/.test(s)) {
        buckets.feeling.push(s);
      } else {
        buckets.tried.push(s);
      }
    });

    if (buckets.tried.length) setVal('self-tried', buckets.tried.join('\n'));
    if (buckets.feeling.length) setVal('self-feeling', buckets.feeling.join('\n'));
    if (buckets.nextExp.length) setVal('self-next-exp', buckets.nextExp.join('\n'));

    saveDrafts();
    showToast('3項目へ振り分けました！必要に応じて微修正してください');
  }

  // =========================================================================
  // Saving & Google Sheets (GAS) Sync
  // =========================================================================
  async function sendNoteToGas(note) {
    if (!state.gasUrl) return false;

    try {
      const response = await fetch(state.gasUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(note)
      });

      if (response.ok || response.type === 'opaque') {
        try {
          const data = await response.json();
          return Boolean(data && data.ok);
        } catch (_) {
          // Redirected opaque response from script.google.com still succeeded when HTTP didn't throw
          return response.ok;
        }
      }
      return false;
    } catch (_) {
      // Fallback attempt with no-cors for strict mobile browser policies
      try {
        await fetch(state.gasUrl, {
          method: 'POST',
          mode: 'no-cors',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify(note)
        });
        return true;
      } catch (err2) {
        return false;
      }
    }
  }

  async function saveRecord(note) {
    stopActiveRecognition();
    note.id = 'note_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
    note.createdAt = Date.now();
    note.createdAtFormatted = formatNowJP();
    note.synced = false;

    // 1. Always save immediately to LocalStorage first
    state.notes.unshift(note);
    state.selectedPrintIds = [note.id];
    saveNotesToStorage();

    // 2. If GAS URL is configured, append to Google Sheets
    let gasSaved = false;
    if (state.gasUrl) {
      showToast('スプレッドシートへ送信中…');
      gasSaved = await sendNoteToGas(note);
      if (gasSaved) {
        note.synced = true;
        saveNotesToStorage();
      }
    }

    const banner = document.getElementById('post-save-banner');
    const msgEl = document.getElementById('post-save-msg');
    if (banner && msgEl) {
      msgEl.textContent = gasSaved
        ? '✅ スマホ本体＆Googleスプレッドシートに記録しました！'
        : state.gasUrl
        ? '📱 スマホ本体に保存しました（シートへは履歴画面から再送できます）'
        : '✅ スマホ本体に保存しました！（設定からスプレッドシート連携もできます）';
      banner.hidden = false;
      banner.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }

    showToast(gasSaved ? '✅ スプレッドシートに追記しました！' : '✅ ノートを保存しました！');
  }

  async function handleSavePlayer() {
    const note = {
      mode: 'player',
      date: val('player-date') || getTodayISO(),
      opponent: val('player-opponent') || '練習・試合',
      goalWord: val('player-goal'),
      checks: Object.assign({}, state.playerChecks),
      bestPlay: val('player-best-play'),
      nextPractice: val('player-next-practice')
    };

    await saveRecord(note);

    // Reset step 1 fields for next match while keeping today's date
    setVal('player-opponent', '');
    setVal('player-goal', '');
    setVal('player-best-play', '');
    setVal('player-next-practice', '');
    PLAYER_CHECK_ITEMS.forEach((i) => { state.playerChecks[i.key] = '○'; });
    renderPlayerOXButtons();
    saveDrafts();
    setPlayerStep(1);
  }

  async function handleSaveCoach() {
    // If user typed monologue but forgot to press "整理する", auto-organize before saving
    const hasAnyBox = COACH_CATEGORIES.some((c) => val(c.inputId).length > 0);
    if (!hasAnyBox && val('coach-raw-monologue')) {
      organizeCoachMonologue();
    }

    if (!hasAnyBox && !val('coach-raw-monologue')) {
      showToast('記録する内容を入力してください');
      return;
    }

    const note = {
      mode: 'coach',
      date: val('coach-date') || getTodayISO(),
      targetMemo: val('coach-target') || '試合・指導メモ',
      fact: val('coach-fact'),
      result: val('coach-result'),
      trigger: val('coach-trigger'),
      learning: val('coach-learning'),
      playerNotes: val('coach-players'),
      nextTheme: val('coach-next-theme'),
      rawMonologue: val('coach-raw-monologue')
    };

    await saveRecord(note);

    setVal('coach-target', '');
    setVal('coach-raw-monologue', '');
    COACH_CATEGORIES.forEach((c) => setVal(c.inputId, ''));
    state.coachSentences = [];
    renderCoachSentenceMover();
    document.getElementById('coach-sentence-mover').hidden = true;
    document.getElementById('btn-toggle-sentence-mover').hidden = true;
    saveDrafts();
  }

  async function handleSaveSelf() {
    if (!val('self-tried') && !val('self-feeling') && !val('self-next-exp') && val('self-quick-voice')) {
      organizeSelfQuickVoice();
    }

    if (!val('self-tried') && !val('self-feeling') && !val('self-next-exp')) {
      showToast('記録する内容を入力してください');
      return;
    }

    const note = {
      mode: 'self',
      date: val('self-date') || getTodayISO(),
      sceneMemo: val('self-scene') || 'プレー実験',
      tried: val('self-tried'),
      feelingResult: val('self-feeling'),
      nextExperiment: val('self-next-exp')
    };

    await saveRecord(note);

    setVal('self-scene', '');
    setVal('self-quick-voice', '');
    setVal('self-tried', '');
    setVal('self-feeling', '');
    setVal('self-next-exp', '');
    saveDrafts();
  }

  // =========================================================================
  // Pre-Match 30-Second Check View (直近の課題と合言葉だけ一覧表示)
  // =========================================================================
  function renderCheck30View() {
    const container = document.getElementById('check30-content');
    if (!container) return;

    const latestPlayer = state.notes.find((n) => n.mode === 'player');
    const latestCoach = state.notes.find((n) => n.mode === 'coach');
    const latestSelf = state.notes.find((n) => n.mode === 'self');

    let html = '';

    // 1. Player Card
    if (latestPlayer) {
      const ngItems = PLAYER_CHECK_ITEMS
        .filter((i) => latestPlayer.checks && latestPlayer.checks[i.key] === '×')
        .map((i) => `<span class="ng-badge">× ${escapeHtml(i.label)}</span>`)
        .join('');

      html += `
        <article class="check30-card card-player">
          <div class="card-header" style="margin-bottom:4px;">
            <span class="mode-tag tag-player">① 選手モード（直近：${escapeHtml(latestPlayer.date)}）</span>
            <span style="font-size:0.78rem; color:var(--text-sub); font-weight:700;">${escapeHtml(latestPlayer.opponent)}</span>
          </div>
          <div class="check30-block">
            <div class="check30-label">🔥 合言葉・目標</div>
            <div class="check30-value">${escapeHtml(latestPlayer.goalWord || 'ー')}</div>
          </div>
          <div class="check30-block">
            <div class="check30-label">🎯 直近の課題（次の練習・試合でやること）</div>
            <div class="check30-value">${escapeHtml(latestPlayer.nextPractice || 'ー')}</div>
            ${ngItems ? `<div class="ng-badge-list">${ngItems}</div>` : ''}
          </div>
        </article>
      `;
    } else {
      html += emptyCheck30Card('① 選手モード', 'tag-player', 'player');
    }

    // 2. Coach Card
    if (latestCoach) {
      html += `
        <article class="check30-card card-coach">
          <div class="card-header" style="margin-bottom:4px;">
            <span class="mode-tag tag-coach">② コーチモード（直近：${escapeHtml(latestCoach.date)}）</span>
            <span style="font-size:0.78rem; color:var(--text-sub); font-weight:700;">${escapeHtml(latestCoach.targetMemo)}</span>
          </div>
          <div class="check30-block">
            <div class="check30-label">💡 直近の学習（試合前の合言葉・声かけポイント）</div>
            <div class="check30-value">${escapeHtml(latestCoach.learning || 'ー')}</div>
          </div>
          <div class="check30-block">
            <div class="check30-label">🎯 直近の課題（次回の練習・試合テーマ）</div>
            <div class="check30-value">${escapeHtml(latestCoach.nextTheme || 'ー')}</div>
          </div>
        </article>
      `;
    } else {
      html += emptyCheck30Card('② コーチモード', 'tag-coach', 'coach');
    }

    // 3. Self Card
    if (latestSelf) {
      html += `
        <article class="check30-card card-self">
          <div class="card-header" style="margin-bottom:4px;">
            <span class="mode-tag tag-self">③ 自分モード（直近：${escapeHtml(latestSelf.date)}）</span>
            <span style="font-size:0.78rem; color:var(--text-sub); font-weight:700;">${escapeHtml(latestSelf.sceneMemo)}</span>
          </div>
          <div class="check30-block">
            <div class="check30-label">🧪 直近の実験テーマ・課題（今日試すこと）</div>
            <div class="check30-value">${escapeHtml(latestSelf.nextExperiment || 'ー')}</div>
          </div>
          <div class="check30-block">
            <div class="check30-label">✨ 前回の手応えメモ</div>
            <div class="check30-value" style="font-size:0.96rem;">${escapeHtml(latestSelf.feelingResult || 'ー')}</div>
          </div>
        </article>
      `;
    } else {
      html += emptyCheck30Card('③ 自分モード', 'tag-self', 'self');
    }

    container.innerHTML = html;

    container.querySelectorAll('[data-jump-mode]').forEach((btn) => {
      btn.addEventListener('click', () => {
        switchMode(btn.dataset.jumpMode);
        switchView('record');
      });
    });
  }

  function emptyCheck30Card(title, tagClass, modeKey) {
    return `
      <article class="check30-card">
        <div class="card-header">
          <span class="mode-tag ${tagClass}">${escapeHtml(title)}</span>
        </div>
        <p style="margin:4px 0 10px; font-size:0.86rem; color:var(--text-sub);">まだ記録がありません。1件記録するとここに合言葉と課題が大きく表示されます。</p>
        <button type="button" class="btn btn-outline btn-sm" data-jump-mode="${modeKey}">＋ このモードで記録する</button>
      </article>
    `;
  }

  // =========================================================================
  // Monochrome Print Preview (A4 1-Sheet & A6 4-Up on A4) + History List
  // =========================================================================
  function renderHistoryAndPrintView() {
    renderPrintSheet();
    renderHistoryList();
  }

  function getSelectedNotesForPrint() {
    if (state.notes.length === 0) return [];
    const selected = state.selectedPrintIds
      .map((id) => state.notes.find((n) => n.id === id))
      .filter(Boolean);
    if (selected.length === 0) {
      state.selectedPrintIds = [state.notes[0].id];
      return [state.notes[0]];
    }
    return state.printLayout === 'a4' ? [selected[0]] : selected.slice(0, 4);
  }

  function renderPrintSheet() {
    const container = document.getElementById('print-sheet-container');
    if (!container) return;

    document.getElementById('btn-layout-a4').classList.toggle('is-active', state.printLayout === 'a4');
    document.getElementById('btn-layout-a6').classList.toggle('is-active', state.printLayout === 'a6');

    const targets = getSelectedNotesForPrint();
    if (targets.length === 0) {
      container.innerHTML = `
        <div style="padding:18px; text-align:center;">
          <p style="margin:0 0 8px; font-weight:800;">まだ印刷できる記録がありません</p>
          <p style="margin:0; font-size:0.84rem;">「記録する」タブからノートを保存するか、「設定・連携」のサンプル追加をお試しください。</p>
        </div>
      `;
      return;
    }

    if (state.printLayout === 'a4') {
      container.innerHTML = renderA4MonochromeHTML(targets[0]);
    } else {
      // A6 2x2 (4 quadrants on 1 A4 page)
      const cells = [];
      for (let i = 0; i < 4; i++) {
        cells.push(targets[i] ? renderA6CellHTML(targets[i]) : renderA6BlankTemplateHTML());
      }
      container.innerHTML = `<div class="mono-grid-a6 screen-only-a6-stack">${cells.join('')}</div>`;
    }
  }

  function renderA4MonochromeHTML(note) {
    if (note.mode === 'player') {
      const c = note.checks || {};
      return `
        <div class="mono-sheet-a4">
          <div class="mono-title-row">
            <h2 class="mono-doc-title">サッカーノート（選手記録）</h2>
            <div class="mono-meta">日付：${escapeHtml(note.date)} ／ 対戦相手：${escapeHtml(note.opponent)}</div>
          </div>

          <div class="mono-box">
            <div class="mono-box-title">■ 今日の目標・試合前の合言葉</div>
            <div class="mono-box-body">${escapeHtml(note.goalWord || '')}</div>
          </div>

          <table class="mono-ox-table">
            <thead>
              <tr>
                ${PLAYER_CHECK_ITEMS.map((i) => `<th>${escapeHtml(i.label)}</th>`).join('')}
              </tr>
            </thead>
            <tbody>
              <tr>
                ${PLAYER_CHECK_ITEMS.map((i) => `<td class="mono-ox-mark">${escapeHtml(c[i.key] || '○')}</td>`).join('')}
              </tr>
            </tbody>
          </table>

          <div class="mono-box">
            <div class="mono-box-title">■ 一番うまくいったプレー</div>
            <div class="mono-box-body" style="min-height:84px;">${escapeHtml(note.bestPlay || '')}</div>
          </div>

          <div class="mono-box">
            <div class="mono-box-title">■ 次の練習でやること（必要な練習）</div>
            <div class="mono-box-body" style="min-height:84px;">${escapeHtml(note.nextPractice || '')}</div>
          </div>

          <div class="mono-handwrite-box">
            <div style="font-size:0.78rem; font-weight:900; margin-bottom:4px;">✎ コーチ・おうちの人からのコメント ／ 手書きメモ欄</div>
          </div>
        </div>
      `;
    }

    if (note.mode === 'coach') {
      return `
        <div class="mono-sheet-a4">
          <div class="mono-title-row">
            <h2 class="mono-doc-title">指導振り返りシート（コーチ記録）</h2>
            <div class="mono-meta">日付：${escapeHtml(note.date)} ／ 対象：${escapeHtml(note.targetMemo)}</div>
          </div>

          <table class="mono-table">
            <tbody>
              <tr>
                <th>① 事実（展開・状況）</th>
                <td>${escapeHtml(note.fact || '')}</td>
              </tr>
              <tr>
                <th>② 結果</th>
                <td>${escapeHtml(note.result || '')}</td>
              </tr>
              <tr>
                <th>③ その結果のきっかけ</th>
                <td>${escapeHtml(note.trigger || '')}</td>
              </tr>
              <tr>
                <th>④ 学習（次への活かし方）</th>
                <td>${escapeHtml(note.learning || '')}</td>
              </tr>
              <tr>
                <th>⑤ 選手ごとの良い点・課題</th>
                <td style="min-height:76px; white-space:pre-wrap;">${escapeHtml(note.playerNotes || '')}</td>
              </tr>
              <tr>
                <th>⑥ 次回の練習テーマ</th>
                <td><strong>${escapeHtml(note.nextTheme || '')}</strong></td>
              </tr>
            </tbody>
          </table>

          <div class="mono-handwrite-box">
            <div style="font-size:0.78rem; font-weight:900;">✎ 次回トレーニングメニュー図解・追記メモ欄</div>
          </div>
        </div>
      `;
    }

    // Self mode A4
    return `
      <div class="mono-sheet-a4">
        <div class="mono-title-row">
          <h2 class="mono-doc-title">プレー実験・体感ログ（自分記録）</h2>
          <div class="mono-meta">日付：${escapeHtml(note.date)} ／ テーマ：${escapeHtml(note.sceneMemo)}</div>
        </div>

        <div class="mono-box">
          <div class="mono-box-title">① 試したこと（仮説・身体操作・ポジショニング）</div>
          <div class="mono-box-body" style="min-height:85px;">${escapeHtml(note.tried || '')}</div>
        </div>

        <div class="mono-box">
          <div class="mono-box-title">② 手応え・結果</div>
          <div class="mono-box-body" style="min-height:85px;">${escapeHtml(note.feelingResult || '')}</div>
        </div>

        <div class="mono-box">
          <div class="mono-box-title">③ 次回の実験テーマ</div>
          <div class="mono-box-body" style="min-height:65px;">${escapeHtml(note.nextExperiment || '')}</div>
        </div>

        <div class="mono-handwrite-box">
          <div style="font-size:0.78rem; font-weight:900;">✎ 身体感覚スケッチ・追記メモ欄</div>
        </div>
      </div>
    `;
  }

  function renderA6CellHTML(note) {
    if (note.mode === 'player') {
      const c = note.checks || {};
      const shortLabels = [
        ['遠くを見る', c.lookFar || '○'],
        ['置き所', c.ballSpot || '○'],
        ['細かいタッチ', c.fineTouch || '○'],
        ['5秒切替', c.switch5s || '○'],
        ['オフザボール', c.offTheBall || '○'],
        ['守備位置', c.defPosition || '○']
      ];
      return `
        <div class="mono-a6-cell">
          <div class="mono-a6-header">
            <span>【選手】${escapeHtml(note.date)}</span>
            <span>vs ${escapeHtml(note.opponent)}</span>
          </div>
          <div class="mono-a6-section">
            <div class="mono-a6-label">■ 目標・合言葉</div>
            <div class="mono-a6-text">${escapeHtml(note.goalWord || '')}</div>
          </div>
          <div class="mono-a6-ox">
            ${shortLabels.map(([lbl, mk]) => `<span>${lbl}:${mk}</span>`).join('')}
          </div>
          <div class="mono-a6-section" style="flex:1;">
            <div class="mono-a6-label">■ 一番うまくいったプレー</div>
            <div class="mono-a6-text">${escapeHtml(note.bestPlay || '')}</div>
          </div>
          <div class="mono-a6-section" style="flex:1;">
            <div class="mono-a6-label">■ 次の練習でやること</div>
            <div class="mono-a6-text">${escapeHtml(note.nextPractice || '')}</div>
          </div>
        </div>
      `;
    }

    if (note.mode === 'coach') {
      return `
        <div class="mono-a6-cell">
          <div class="mono-a6-header">
            <span>【コーチ】${escapeHtml(note.date)}</span>
            <span>${escapeHtml(note.targetMemo)}</span>
          </div>
          <div class="mono-a6-section">
            <div class="mono-a6-label">■ 事実・結果</div>
            <div class="mono-a6-text">${escapeHtml([note.fact, note.result].filter(Boolean).join(' / '))}</div>
          </div>
          <div class="mono-a6-section">
            <div class="mono-a6-label">■ きっかけ → 学習</div>
            <div class="mono-a6-text">${escapeHtml([note.trigger, note.learning].filter(Boolean).join(' → '))}</div>
          </div>
          <div class="mono-a6-section" style="flex:1;">
            <div class="mono-a6-label">■ 選手メモ</div>
            <div class="mono-a6-text">${escapeHtml(note.playerNotes || '')}</div>
          </div>
          <div class="mono-a6-section">
            <div class="mono-a6-label">■ 次回練習テーマ</div>
            <div class="mono-a6-text"><strong>${escapeHtml(note.nextTheme || '')}</strong></div>
          </div>
        </div>
      `;
    }

    return `
      <div class="mono-a6-cell">
        <div class="mono-a6-header">
          <span>【自分】${escapeHtml(note.date)}</span>
          <span>${escapeHtml(note.sceneMemo)}</span>
        </div>
        <div class="mono-a6-section" style="flex:1;">
          <div class="mono-a6-label">■ 試したこと</div>
          <div class="mono-a6-text">${escapeHtml(note.tried || '')}</div>
        </div>
        <div class="mono-a6-section" style="flex:1;">
          <div class="mono-a6-label">■ 手応え・結果</div>
          <div class="mono-a6-text">${escapeHtml(note.feelingResult || '')}</div>
        </div>
        <div class="mono-a6-section">
          <div class="mono-a6-label">■ 次回の実験テーマ</div>
          <div class="mono-a6-text"><strong>${escapeHtml(note.nextExperiment || '')}</strong></div>
        </div>
      </div>
    `;
  }

  function renderA6BlankTemplateHTML() {
    return `
      <div class="mono-a6-cell">
        <div class="mono-a6-header">
          <span>【手書きメモ枠（A6切り取り）】</span>
          <span>　　/　　/　　</span>
        </div>
        <div class="mono-a6-section" style="flex:1;">
          <div class="mono-a6-label">■ 目標・テーマ</div>
        </div>
        <div class="mono-a6-section" style="flex:2;">
          <div class="mono-a6-label">■ 気づき・振り返りメモ</div>
        </div>
        <div class="mono-a6-section" style="flex:1;">
          <div class="mono-a6-label">■ 次にやること</div>
        </div>
      </div>
    `;
  }

  function renderHistoryList() {
    const listEl = document.getElementById('history-list-container');
    const retryBtn = document.getElementById('btn-retry-unsynced');
    if (!listEl) return;

    const unsyncedCount = state.notes.filter((n) => !n.synced).length;
    if (retryBtn) {
      retryBtn.hidden = !(state.gasUrl && unsyncedCount > 0);
      retryBtn.textContent = `🔄 未送信(${unsyncedCount}件)をシートへ送る`;
    }

    const filtered = state.notes.filter((n) => {
      return state.historyFilter === 'all' || n.mode === state.historyFilter;
    });

    if (filtered.length === 0) {
      listEl.innerHTML = `<div class="card" style="text-align:center; color:var(--text-sub); font-size:0.88rem;">該当する記録はまだありません。</div>`;
      return;
    }

    listEl.innerHTML = filtered.map((note) => {
      const modeLabel = note.mode === 'player' ? '① 選手' : note.mode === 'coach' ? '② コーチ' : '③ 自分';
      const tagCls = note.mode === 'player' ? 'tag-player' : note.mode === 'coach' ? 'tag-coach' : 'tag-self';
      const subTitle = note.opponent || note.targetMemo || note.sceneMemo || '';
      const summary = note.mode === 'player'
        ? `目標：${note.goalWord || 'ー'}\n次の練習：${note.nextPractice || 'ー'}`
        : note.mode === 'coach'
        ? `結果：${note.result || 'ー'}\n次回テーマ：${note.nextTheme || 'ー'}`
        : `試したこと：${note.tried || 'ー'}\n次回実験：${note.nextExperiment || 'ー'}`;

      const isSelected = state.selectedPrintIds.includes(note.id);
      const syncHtml = note.synced
        ? `<span class="sync-badge synced">シート送信済</span>`
        : `<span class="sync-badge unsynced">本体保存済</span>`;

      return `
        <div class="history-item ${isSelected ? 'is-checked-for-print' : ''}">
          <div class="history-top">
            <div style="display:flex; align-items:center; gap:6px; flex-wrap:wrap;">
              <span class="mode-tag ${tagCls}">${modeLabel}</span>
              <span class="history-date">${escapeHtml(note.date)} ${escapeHtml(subTitle)}</span>
            </div>
            ${syncHtml}
          </div>
          <div class="history-summary">${escapeHtml(summary)}</div>
          <div class="history-actions">
            <button type="button" class="btn btn-outline btn-sm" data-select-print="${note.id}">
              ${isSelected ? '✅ 印刷対象に選択中' : '🖨️ 印刷プレビューに選ぶ'}
            </button>
            <button type="button" class="btn btn-outline btn-sm" data-delete-note="${note.id}" style="color:var(--ng-color);">
              削除
            </button>
          </div>
        </div>
      `;
    }).join('');

    listEl.querySelectorAll('[data-select-print]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.dataset.selectPrint;
        if (state.printLayout === 'a4') {
          state.selectedPrintIds = [id];
        } else {
          if (state.selectedPrintIds.includes(id)) {
            if (state.selectedPrintIds.length > 1) {
              state.selectedPrintIds = state.selectedPrintIds.filter((x) => x !== id);
            }
          } else {
            state.selectedPrintIds = [...state.selectedPrintIds, id].slice(-4);
          }
        }
        renderHistoryAndPrintView();
        window.scrollTo({ top: 0, behavior: 'smooth' });
      });
    });

    listEl.querySelectorAll('[data-delete-note]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.dataset.deleteNote;
        state.notes = state.notes.filter((n) => n.id !== id);
        state.selectedPrintIds = state.selectedPrintIds.filter((x) => x !== id);
        saveNotesToStorage();
        renderHistoryAndPrintView();
        showToast('記録を削除しました');
      });
    });
  }

  function executeMonochromePrint() {
    if (state.notes.length === 0) {
      showToast('印刷する記録がありません');
      return;
    }

    // Try direct window.print(); if inside a restricted iframe, also support popup print window
    try {
      if (window.self !== window.top) {
        const sheetHtml = document.getElementById('print-sheet-container').innerHTML;
        const win = window.open('', '_blank');
        if (win && win.document) {
          const styles = Array.from(document.querySelectorAll('style, link[rel="stylesheet"]'))
            .map((el) => el.outerHTML)
            .join('\n');
          win.document.write(`<!DOCTYPE html><html lang="ja"><head><meta charset="UTF-8"><title>サッカーノート印刷</title>${styles}</head><body style="background:#fff;color:#000;padding:8mm;"><div id="view-history" style="display:block;"><div class="print-preview-wrapper" style="border:none;padding:0;">${sheetHtml}</div></div><script>window.onload=function(){setTimeout(function(){window.print();},250);};<\/script></body></html>`);
          win.document.close();
          return;
        }
      }
      window.print();
    } catch (_) {
      window.print();
    }
  }

  // =========================================================================
  // Settings & GAS Connection
  // =========================================================================
  function renderSettingsStatus() {
    setVal('input-gas-url', state.gasUrl);
    const pill = document.getElementById('btn-header-sync-status');
    if (pill) {
      pill.textContent = state.gasUrl ? '☁️ シート連携ON' : '📱 本体保存モード';
      pill.classList.toggle('is-connected', Boolean(state.gasUrl));
    }
  }

  async function testGasConnection() {
    const url = val('input-gas-url');
    const resEl = document.getElementById('gas-test-result');
    if (!url) {
      showToast('GASのWebアプリURLを入力してください');
      return;
    }
    if (!/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec/.test(url)) {
      resEl.style.color = 'var(--ng-color)';
      resEl.textContent = '⚠️ URLは https://script.google.com/macros/s/.../exec の形式か確認してください';
      return;
    }

    state.gasUrl = url;
    try { localStorage.setItem(STORAGE_KEYS.GAS_URL, url); } catch (_) {}
    renderSettingsStatus();

    resEl.style.color = 'var(--text-main)';
    resEl.textContent = '📡 スプレッドシートへ接続テスト中…';

    try {
      const resp = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: 'ping' })
      });
      const data = await resp.json();
      if (data && data.ok) {
        resEl.style.color = 'var(--ok-color)';
        resEl.textContent = `✅ 接続成功！「${data.spreadsheetTitle || 'スプレッドシート'}」と連携できました。`;
        showToast('✅ スプレッドシート連携テスト成功！');
      } else {
        resEl.style.color = 'var(--ng-color)';
        resEl.textContent = '⚠️ 応答エラー：' + (data && data.error ? data.error : '設定を確認してください');
      }
    } catch (_) {
      resEl.style.color = 'var(--warn-color)';
      resEl.textContent = 'ℹ️ URLを保存しました！デプロイ時のアクセス権が「全員」になっていれば記録時に自動追記されます。';
    }
  }

  async function retryUnsyncedNotes() {
    if (!state.gasUrl) return;
    const unsynced = state.notes.filter((n) => !n.synced);
    if (unsynced.length === 0) return;

    showToast(`${unsynced.length}件のデータを送信中…`);
    let okCount = 0;
    // Send in chronological order so sheet rows stay ordered
    for (let i = unsynced.length - 1; i >= 0; i--) {
      const ok = await sendNoteToGas(unsynced[i]);
      if (ok) {
        unsynced[i].synced = true;
        okCount++;
      }
    }
    saveNotesToStorage();
    renderHistoryAndPrintView();
    showToast(`✅ ${okCount}件をスプレッドシートへ送信しました！`);
  }

  function insertDemoSampleNotes() {
    const today = getTodayISO();
    const samples = [
      {
        id: 'demo_self_' + Date.now(),
        mode: 'self',
        date: today,
        sceneMemo: '中盤でのターンと視野確保',
        tried: 'パスを受ける1秒前に軸足の向きをゴール方向へ半身にして、背中で相手DFの距離を感じながらトラップした。',
        feelingResult: 'ファーストタッチで自然に前を向けて、相手が食いついた逆へワンタッチで剥がせた。かなり感覚が良い。',
        nextExperiment: 'プレッシャーが速い相手に対して、逆足のアウトサイドでも同じ半身ターンができるか実験する。',
        createdAt: Date.now() - 2000,
        createdAtFormatted: formatNowJP(),
        synced: false
      },
      {
        id: 'demo_coach_' + Date.now(),
        mode: 'coach',
        date: today,
        targetMemo: 'U-11 トレーニングマッチ vs 青葉FC',
        fact: '前半は相手のハイプレスに対して最終ラインでボールを持つ時間が続いた。',
        result: '後半にサイドから2得点して2対1で勝利。',
        trigger: '失点のきっかけは奪われた直後の切り替えが一歩遅れて中央のスペースを使われたこと。',
        learning: '奪われた瞬間5秒以内のボールホルダーへの囲い込みを合言葉として全員で共有する。',
        playerNotes: 'タロウくん：後半の背後へのランニングと声かけが抜群。\nハルトくん：受ける前の首振りを増やすとさらに前を向ける。',
        nextTheme: '攻守の切り替え（トランジション5秒）とサポートの角度作り。',
        rawMonologue: 'サンプル記録',
        createdAt: Date.now() - 1000,
        createdAtFormatted: formatNowJP(),
        synced: false
      },
      {
        id: 'demo_player_' + Date.now(),
        mode: 'player',
        date: today,
        opponent: '青葉FC',
        goalWord: 'ボールを受ける前に首を2回ふる！5秒で取り返す！',
        checks: {
          lookFar: '○',
          ballSpot: '○',
          fineTouch: '○',
          switch5s: '×',
          offTheBall: '○',
          defPosition: '×'
        },
        bestPlay: '後半10分に顔を上げて遠くのスペースを見て、逆サイドの味方へピタッとスルーパスを通せた！',
        nextPractice: 'ボールを取られたあと5秒以内に全力で切り替えて奪い返す練習をする！',
        createdAt: Date.now(),
        createdAtFormatted: formatNowJP(),
        synced: false
      }
    ];

    state.notes = [...samples, ...state.notes];
    state.selectedPrintIds = samples.map((s) => s.id);
    saveNotesToStorage();
    showToast('✨ 3モードのサンプル記録を追加しました！（30秒チェックや印刷でお試しください）');
    switchView('check30');
  }

  // =========================================================================
  // Initialization & Event Wiring
  // =========================================================================
  function init() {
    loadStateFromStorage();

    // Auto-fill today's date in all 3 modes
    const today = getTodayISO();
    setVal('player-date', today);
    setVal('coach-date', today);
    setVal('self-date', today);

    restoreDrafts();
    renderPlayerOXButtons();
    setPlayerStep(1);
    renderSettingsStatus();

    const gasCodeDisplay = document.getElementById('gas-code-display');
    if (gasCodeDisplay) {
      gasCodeDisplay.textContent = GAS_CODE_TEMPLATE;
    }

    // Mode tabs
    document.querySelectorAll('.mode-btn').forEach((btn) => {
      btn.addEventListener('click', () => switchMode(btn.dataset.mode));
    });

    // Bottom navigation & top quick check bar
    document.querySelectorAll('.nav-tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => switchView(btn.dataset.view));
    });
    document.getElementById('btn-top-check30').addEventListener('click', () => switchView('check30'));
    document.getElementById('btn-header-sync-status').addEventListener('click', () => switchView('settings'));

    // Voice input buttons
    document.querySelectorAll('.voice-btn').forEach((btn) => {
      btn.addEventListener('click', () => toggleVoiceInput(btn));
    });

    // Auto-save drafts on manual edits
    document.querySelectorAll('input, textarea').forEach((el) => {
      el.addEventListener('input', saveDrafts);
    });

    // Player wizard controls
    document.getElementById('btn-player-prev').addEventListener('click', () => {
      setPlayerStep(state.playerStep - 1);
    });
    document.getElementById('btn-player-next').addEventListener('click', () => {
      setPlayerStep(state.playerStep + 1);
    });
    document.getElementById('btn-save-player').addEventListener('click', handleSavePlayer);

    // Coach mode controls
    document.getElementById('btn-coach-sample').addEventListener('click', () => {
      setVal(
        'coach-raw-monologue',
        '前半は風下で押し込まれる時間帯が長かった。立ち上がり5分に左サイドを崩されて先制され、結果は1対2で負けた。失点のきっかけはボールを失った瞬間の切り替えが遅れてボランチの脇が空いたこと。奪われた後5秒以内の囲い込みをチーム全体で徹底する必要がある。タロウくんは後半何度も背後へのランニングでチャンスを作っていて素晴らしかった。ハルトくんは受ける前の首振りが少なく後ろから奪われる場面が課題。次回の練習テーマは奪われた直後の切り替えとサポートの角度作りに取り組む。'
      );
      saveDrafts();
      showToast('例文を入力しました。「6つの枠に整理する」を押してみてください！');
    });
    document.getElementById('btn-coach-organize').addEventListener('click', organizeCoachMonologue);
    document.getElementById('btn-toggle-sentence-mover').addEventListener('click', () => {
      const panel = document.getElementById('coach-sentence-mover');
      const btn = document.getElementById('btn-toggle-sentence-mover');
      panel.hidden = !panel.hidden;
      btn.textContent = panel.hidden ? '文の移動 ▾' : '文の移動を閉じる ▴';
    });
    document.getElementById('btn-save-coach').addEventListener('click', handleSaveCoach);

    // Self mode controls
    document.getElementById('btn-self-organize').addEventListener('click', organizeSelfQuickVoice);
    document.getElementById('btn-save-self').addEventListener('click', handleSaveSelf);

    // Post-save shortcut buttons
    document.getElementById('btn-post-save-print').addEventListener('click', () => switchView('history'));
    document.getElementById('btn-post-save-check30').addEventListener('click', () => switchView('check30'));

    // Print & History controls
    document.getElementById('btn-layout-a4').addEventListener('click', () => {
      state.printLayout = 'a4';
      if (state.selectedPrintIds.length > 1) {
        state.selectedPrintIds = [state.selectedPrintIds[0]];
      }
      renderHistoryAndPrintView();
    });
    document.getElementById('btn-layout-a6').addEventListener('click', () => {
      state.printLayout = 'a6';
      renderHistoryAndPrintView();
    });
    document.getElementById('btn-exec-print').addEventListener('click', executeMonochromePrint);
    document.getElementById('btn-retry-unsynced').addEventListener('click', retryUnsyncedNotes);

    document.querySelectorAll('.filter-pill').forEach((pill) => {
      pill.addEventListener('click', () => {
        state.historyFilter = pill.dataset.filter;
        document.querySelectorAll('.filter-pill').forEach((p) => {
          p.classList.toggle('is-active', p === pill);
        });
        renderHistoryList();
      });
    });

    // Settings controls
    document.getElementById('btn-save-gas-url').addEventListener('click', () => {
      const url = val('input-gas-url');
      state.gasUrl = url;
      try { localStorage.setItem(STORAGE_KEYS.GAS_URL, url); } catch (_) {}
      renderSettingsStatus();
      showToast(url ? '✅ GAS連携URLを保存しました' : '連携URLをクリアしました（本体保存モード）');
    });
    document.getElementById('btn-test-gas-url').addEventListener('click', testGasConnection);

    document.getElementById('btn-copy-gas-code').addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(GAS_CODE_TEMPLATE);
        showToast('📋 GASコードをコピーしました！Apps Scriptに貼り付けてください');
      } catch (_) {
        const range = document.createRange();
        range.selectNodeContents(document.getElementById('gas-code-display'));
        const sel = window.getSelection();
        sel.removeAllRanges();
        sel.addRange(range);
        showToast('コードを選択しました。「コピー」を押してください');
      }
    });

    document.getElementById('btn-insert-demo-data').addEventListener('click', insertDemoSampleNotes);
    document.getElementById('btn-export-json').addEventListener('click', () => {
      const blob = new Blob([JSON.stringify(state.notes, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `voice-soccer-note-backup-${getTodayISO()}.json`;
      a.click();
      URL.revokeObjectURL(url);
      showToast('バックアップJSONを書き出しました');
    });
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
