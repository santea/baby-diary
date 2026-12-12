/**
 * 연준이 육아 기록 — AI 음성 CRUD 백엔드 API (Google Apps Script)
 * -----------------------------------------------------------------
 * GitHub Pages(index.html)와 연동되는 JSON API + Google Tasks("하이 구글") 동기화
 *
 * [배포 안내]
 * 이 파일(gas/Code.gs)이 변경될 때마다 Google Apps Script 편집기에 복사·붙여넣기 후
 * [배포 → 배포 관리 → 수정(연필) → 버전: 새 버전 → 배포]를 진행해야 서버에 반영됩니다.
 */

const SHEET_LOG = '일일기록';
const SHEET_MEDICAL = '병원_예방접종_성장';
const SHEET_CONFIG = '설정';
const SHEET_BACKUP = '삭제백업';
const TZ = 'Asia/Seoul';
const LOCK_TIMEOUT_MS = 10000;

function doGet(e) {
  return jsonOut_({
    ok: true,
    service: '연준이 육아 기록 AI CRUD API',
    timestamp: nowTimestamp_()
  });
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const req = JSON.parse(raw);

    const savedPin = PropertiesService.getUserProperties().getProperty('FAMILY_PIN');
    if (savedPin && String(req.pin || '') !== String(savedPin)) {
      return jsonOut_({
        ok: false,
        error: 'PIN_REQUIRED',
        reply: '가족 PIN 번호가 올바르지 않습니다. ⚙️ 설정에서 확인해 주세요.'
      });
    }

    const action = String(req.action || '');
    if (action === 'bootstrap') {
      return jsonOut_({ ok: true, ...getAppBootstrap() });
    }
    if (action === 'getHistory') {
      return jsonOut_({
        ok: true,
        ...buildDashboardPayload_(300, 100, 7, false)
      });
    }
    if (action === 'processNaturalLanguage') {
      return jsonOut_(withScriptLock_(() => processNaturalLanguage(req.utterance, req.source || 'AI음성')));
    }
    if (action === 'createRecord') {
      return jsonOut_(withScriptLock_(() => {
        const created = createRecord(req.record || {}, req.source || 'UI버튼');
        return {
          ok: true,
          record: created,
          reply: `${created.detail || created.category} ${created.value !== '' ? created.value + created.unit : ''} 기록했습니다.`,
          ...buildDashboardPayload_(100, 50, 7, true)
        };
      }));
    }
    if (action === 'updateRecord') {
      return jsonOut_(withScriptLock_(() => {
        const res = updateRecord(req.id, req.updates || {});
        return {
          ...res,
          reply: res.ok ? '기록을 수정했습니다.' : res.message,
          ...buildDashboardPayload_(100, 50, 7, true)
        };
      }));
    }
    if (action === 'deleteRecord') {
      return jsonOut_(withScriptLock_(() => {
        const res = deleteRecord(req.id);
        return {
          ...res,
          reply: res.ok ? '기록을 삭제했습니다. (삭제백업 시트에 보관됨)' : res.message,
          ...buildDashboardPayload_(100, 50, 7, true)
        };
      }));
    }
    if (action === 'updateMedicalRecord') {
      return jsonOut_(withScriptLock_(() => {
        const res = updateMedicalRecord(req.rowNum, req.updates || {});
        return {
          ...res,
          reply: res.ok ? '병원·접종·성장 기록을 수정했습니다.' : res.message,
          ...buildDashboardPayload_(100, 50, 7, true)
        };
      }));
    }
    if (action === 'deleteMedicalRecord') {
      return jsonOut_(withScriptLock_(() => {
        const res = deleteMedicalRecord(req.rowNum);
        return {
          ...res,
          reply: res.ok ? '병원·접종·성장 기록을 삭제했습니다. (삭제백업 시트에 보관됨)' : res.message,
          ...buildDashboardPayload_(100, 50, 7, true)
        };
      }));
    }
    if (action === 'saveSettings') {
      return jsonOut_(withScriptLock_(() => saveSettings_(req.apiKey, req.newPin)));
    }

    return jsonOut_({ ok: false, reply: `알 수 없는 요청입니다: ${action}` });
  } catch (err) {
    return jsonOut_({ ok: false, reply: `서버 오류: ${err.message}` });
  }
}

function withScriptLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_TIMEOUT_MS)) {
    throw new Error('다른 기기에서 기록을 저장 중입니다. 잠시 후 다시 시도해 주세요.');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function testGeminiConnection() {
  const apiKey = PropertiesService.getUserProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    Logger.log('GEMINI_API_KEY가 저장되어 있지 않습니다.');
    return;
  }
  const config = getConfig_();
  const res = callGeminiAgent_(apiKey.trim(), config, '연준이 분유 80 지금 먹었어', [], getTodaySummary());
  Logger.log(JSON.stringify(res, null, 2));
}

/* ===========================
 * 설정 및 API 키 / PIN 관리
 * =========================== */

function getConfig_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_CONFIG);
  const config = {
    babyName: '연준',
    model: 'gemini-3.5-flash-lite',
    taskListName: '연준이 기록',
    defaultUnit: 'ml'
  };
  if (sheet && sheet.getLastRow() >= 2) {
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
    rows.forEach(([key, val]) => {
      if (key === '아기이름' && val) config.babyName = String(val).trim();
      if (key === 'Gemini_API_모델' && val) config.model = String(val).trim();
      if (key === 'Google_Tasks_목록명' && val) config.taskListName = String(val).trim();
      if (key === '기본_분유단위' && val) config.defaultUnit = String(val).trim();
    });
  }
  return config;
}

function saveSettings_(apiKey, newPin) {
  const props = PropertiesService.getUserProperties();
  if (apiKey !== undefined && apiKey !== null && String(apiKey).trim() !== '') {
    props.setProperty('GEMINI_API_KEY', String(apiKey).trim());
  }
  if (newPin !== undefined && newPin !== null) {
    const p = String(newPin).trim();
    if (p) props.setProperty('FAMILY_PIN', p);
    else props.deleteProperty('FAMILY_PIN');
  }
  return {
    ok: true,
    hasKey: Boolean(props.getProperty('GEMINI_API_KEY')),
    hasPin: Boolean(props.getProperty('FAMILY_PIN')),
    reply: '설정이 안전하게 저장되었습니다.'
  };
}

function getAppBootstrap() {
  const props = PropertiesService.getUserProperties();
  return {
    config: getConfig_(),
    hasKey: Boolean(props.getProperty('GEMINI_API_KEY')),
    hasPin: Boolean(props.getProperty('FAMILY_PIN')),
    ...buildDashboardPayload_(100, 50, 7, true)
  };
}

/* ===========================
 * 시트 CRUD 기본 함수
 * =========================== */

function getLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_LOG);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_LOG);
    sheet.appendRow(['ID', '날짜', '시간', '카테고리', '세부항목', '수치', '단위', '메모', '입력방식', '수정시각']);
  }
  return sheet;
}

function getMedicalSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_MEDICAL);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_MEDICAL);
    sheet.appendRow(['날짜', '구분', '병원명_항목', '체중(kg)', '신장(cm)', '머리둘레(cm)', '진단_접종내용', '처방약_메모', '다음예정일']);
  }
  return sheet;
}

function getBackupSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_BACKUP);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_BACKUP);
    sheet.appendRow(['삭제시각', '원본시트', '컬럼1', '컬럼2', '컬럼3', '컬럼4', '컬럼5', '컬럼6', '컬럼7', '컬럼8', '컬럼9', '컬럼10']);
  }
  return sheet;
}

function backupDeletedRow_(sheetName, rowValues) {
  const backupSheet = getBackupSheet_();
  const formatted = rowValues.map((val, idx) => {
    if (val instanceof Date) {
      return idx === 2 && sheetName === SHEET_LOG ? formatCellTime_(val) : formatCellDate_(val);
    }
    return val;
  });
  backupSheet.appendRow([nowTimestamp_(), sheetName, ...formatted]);
}

function toNumberOrEmpty_(val) {
  if (val === undefined || val === null || String(val).trim() === '') return '';
  const num = Number(val);
  return isNaN(num) ? '' : num;
}

function generateId_(dateStr) {
  const compact = String(dateStr).replace(/-/g, '');
  const hms = Utilities.formatDate(new Date(), TZ, 'HHmmss');
  const rand = Math.floor(1000 + Math.random() * 9000);
  return `REC-${compact}-${hms}-${rand}`;
}

function nowDate_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function nowTime_() {
  return Utilities.formatDate(new Date(), TZ, 'HH:mm');
}

function nowTimestamp_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function createRecord(record, source) {
  const sheet = getLogSheet_();
  const dateStr = record.date || nowDate_();
  const timeStr = record.time || nowTime_();
  const category = record.category || '메모';
  const id = generateId_(dateStr);
  const numericVal = toNumberOrEmpty_(record.value);
  const row = [
    id,
    dateStr,
    timeStr,
    category,
    record.detail || '',
    numericVal,
    record.unit || '',
    record.memo || '',
    source || record.source || 'UI버튼',
    nowTimestamp_()
  ];
  sheet.appendRow(row);

  if (category === '병원' || category === '예방접종' || category === '성장') {
    const medSheet = getMedicalSheet_();
    const m = record.medical || {};
    const weightVal = toNumberOrEmpty_(
      m.weightKg !== undefined && m.weightKg !== ''
        ? m.weightKg
        : (category === '성장' && record.unit === 'kg' ? record.value : '')
    );
    const heightVal = toNumberOrEmpty_(
      m.heightCm !== undefined && m.heightCm !== ''
        ? m.heightCm
        : (category === '성장' && record.unit === 'cm' ? record.value : '')
    );
    const headVal = toNumberOrEmpty_(m.headCm);
    medSheet.appendRow([
      dateStr,
      category,
      m.hospitalOrItem || record.detail || category,
      weightVal,
      heightVal,
      headVal,
      m.diagnosisOrVaccine || record.detail || '',
      m.prescriptionOrMemo || record.memo || '',
      m.nextDate || ''
    ]);
  }

  return rowToObj_(row);
}

function updateRecord(id, updates) {
  const sheet = getLogSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false, message: '수정할 기록이 없습니다.' };

  const values = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      const rowNum = i + 2;
      const current = values[i];
      const nextVal = updates.value !== undefined
        ? toNumberOrEmpty_(updates.value)
        : current[5];
      const next = [
        current[0],
        updates.date !== undefined ? updates.date : formatCellDate_(current[1]),
        updates.time !== undefined ? updates.time : formatCellTime_(current[2]),
        updates.category !== undefined ? updates.category : current[3],
        updates.detail !== undefined ? updates.detail : current[4],
        nextVal,
        updates.unit !== undefined ? updates.unit : current[6],
        updates.memo !== undefined ? updates.memo : current[7],
        current[8],
        nowTimestamp_()
      ];
      sheet.getRange(rowNum, 1, 1, 10).setValues([next]);
      return { ok: true, id, updated: rowToObj_(next) };
    }
  }
  return { ok: false, message: `ID(${id})를 찾지 못했습니다.` };
}

function deleteRecord(id) {
  const sheet = getLogSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false, message: '삭제할 기록이 없습니다.' };

  const values = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    if (String(values[i][0]) === String(id)) {
      backupDeletedRow_(SHEET_LOG, values[i]);
      sheet.deleteRow(i + 2);
      return { ok: true, id };
    }
  }
  return { ok: false, message: `ID(${id})를 찾지 못했습니다.` };
}

function updateMedicalRecord(rowNum, updates) {
  const sheet = getMedicalSheet_();
  const r = Number(rowNum);
  if (!r || r < 2 || r > sheet.getLastRow()) {
    return { ok: false, message: '수정할 병원·성장 기록 행을 찾지 못했습니다.' };
  }
  const current = sheet.getRange(r, 1, 1, 9).getValues()[0];
  const next = [
    updates.date !== undefined ? updates.date : formatCellDate_(current[0]),
    updates.type !== undefined ? updates.type : current[1],
    updates.hospitalOrItem !== undefined ? updates.hospitalOrItem : current[2],
    updates.weightKg !== undefined ? toNumberOrEmpty_(updates.weightKg) : current[3],
    updates.heightCm !== undefined ? toNumberOrEmpty_(updates.heightCm) : current[4],
    updates.headCm !== undefined ? toNumberOrEmpty_(updates.headCm) : current[5],
    updates.diagnosisOrVaccine !== undefined ? updates.diagnosisOrVaccine : current[6],
    updates.prescriptionOrMemo !== undefined ? updates.prescriptionOrMemo : current[7],
    updates.nextDate !== undefined ? updates.nextDate : formatCellDate_(current[8])
  ];
  sheet.getRange(r, 1, 1, 9).setValues([next]);
  return { ok: true, rowNum: r };
}

function deleteMedicalRecord(rowNum) {
  const sheet = getMedicalSheet_();
  const r = Number(rowNum);
  if (!r || r < 2 || r > sheet.getLastRow()) {
    return { ok: false, message: '삭제할 병원·성장 기록 행을 찾지 못했습니다.' };
  }
  const current = sheet.getRange(r, 1, 1, 9).getValues()[0];
  backupDeletedRow_(SHEET_MEDICAL, current);
  sheet.deleteRow(r);
  return { ok: true, rowNum: r };
}

function formatCellDate_(val) {
  if (val instanceof Date) return Utilities.formatDate(val, TZ, 'yyyy-MM-dd');
  return String(val || '');
}

function formatCellTime_(val) {
  if (val instanceof Date) return Utilities.formatDate(val, TZ, 'HH:mm');
  return String(val || '');
}

function rowToObj_(row) {
  return {
    id: String(row[0] || ''),
    date: formatCellDate_(row[1]),
    time: formatCellTime_(row[2]),
    category: String(row[3] || ''),
    detail: String(row[4] || ''),
    value: toNumberOrEmpty_(row[5]),
    unit: String(row[6] || ''),
    memo: String(row[7] || ''),
    source: String(row[8] || ''),
    updatedAt: String(row[9] || '')
  };
}

function readAllSortedLogs_() {
  const sheet = getLogSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const rows = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const indexed = [];
  rows.forEach((r, idx) => {
    if (!r[0]) return;
    indexed.push({ obj: rowToObj_(r), idx });
  });
  indexed.sort((a, b) => {
    const cmp = (`${b.obj.date} ${b.obj.time}`).localeCompare(`${a.obj.date} ${a.obj.time}`);
    return cmp !== 0 ? cmp : (b.idx - a.idx);
  });
  return indexed.map(x => x.obj);
}

function getRecentLogs(limit) {
  const all = readAllSortedLogs_();
  return all.slice(0, limit || 100);
}

function getMedicalLogs(limit) {
  const sheet = getMedicalSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const rows = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  const list = [];
  rows.forEach((r, idx) => {
    if (!r[0] && !r[1]) return;
    list.push({
      rowNum: idx + 2,
      date: formatCellDate_(r[0]),
      type: String(r[1] || ''),
      hospitalOrItem: String(r[2] || ''),
      weightKg: toNumberOrEmpty_(r[3]),
      heightCm: toNumberOrEmpty_(r[4]),
      headCm: toNumberOrEmpty_(r[5]),
      diagnosisOrVaccine: String(r[6] || ''),
      prescriptionOrMemo: String(r[7] || ''),
      nextDate: formatCellDate_(r[8])
    });
  });
  list.sort((a, b) => {
    const cmp = b.date.localeCompare(a.date);
    return cmp !== 0 ? cmp : (b.rowNum - a.rowNum);
  });
  return list.slice(0, limit || 50);
}

function computeDailyStatsFromLogs_(logs, days) {
  const map = {};
  const today = new Date();
  for (let d = days - 1; d >= 0; d--) {
    const dt = new Date(today.getTime() - d * 86400000);
    const key = Utilities.formatDate(dt, TZ, 'yyyy-MM-dd');
    map[key] = { date: key, formulaMl: 0, feedCount: 0, peeCount: 0, poopCount: 0 };
  }
  logs.forEach(item => {
    const bucket = map[item.date];
    if (!bucket) return;
    if (item.category === '수유') {
      bucket.feedCount++;
      if (item.unit === 'ml' && !isNaN(Number(item.value))) bucket.formulaMl += Number(item.value);
    }
    if (item.category === '기저귀') {
      if (item.detail.includes('소변') || item.detail.includes('혼합')) bucket.peeCount++;
      if (item.detail.includes('대변') || item.detail.includes('혼합')) bucket.poopCount++;
    }
  });
  return Object.keys(map).sort().map(k => map[k]);
}

function getDailyStats(days) {
  return computeDailyStatsFromLogs_(getRecentLogs(500), days || 7);
}

function computeTodaySummaryFromLogs_(logs) {
  const today = nowDate_();
  let totalFormula = 0;
  let feedCount = 0;
  let peeCount = 0;
  let poopCount = 0;
  let lastFeedTime = '-';
  let lastTemp = '-';
  let lastBathDate = '-';
  let lastHospitalDate = '-';

  logs.forEach(item => {
    if (item.date === today) {
      if (item.category === '수유') {
        feedCount++;
        if (item.unit === 'ml' && !isNaN(Number(item.value))) {
          totalFormula += Number(item.value);
        }
        if (lastFeedTime === '-') lastFeedTime = item.time;
      }
      if (item.category === '기저귀') {
        if (item.detail.includes('소변') || item.detail.includes('혼합')) peeCount++;
        if (item.detail.includes('대변') || item.detail.includes('혼합')) poopCount++;
      }
    }
    if (lastTemp === '-' && item.category === '체온' && item.value !== '') {
      lastTemp = `${item.value}℃`;
    }
    if (lastBathDate === '-' && item.category === '목욕') {
      lastBathDate = item.date;
    }
    if (lastHospitalDate === '-' && (item.category === '병원' || item.category === '예방접종')) {
      lastHospitalDate = item.date;
    }
  });

  return {
    today,
    totalFormula,
    feedCount,
    peeCount,
    poopCount,
    lastFeedTime,
    lastTemp,
    lastBathDate,
    lastHospitalDate
  };
}

function getTodaySummary() {
  return computeTodaySummaryFromLogs_(getRecentLogs(200));
}

function buildDashboardPayload_(recentLimit, medLimit, statDays, includeSummary) {
  const allLogs = readAllSortedLogs_();
  const payload = {
    recentLogs: allLogs.slice(0, recentLimit || 100),
    medicalLogs: getMedicalLogs(medLimit || 50),
    dailyStats: computeDailyStatsFromLogs_(allLogs.slice(0, 500), statDays || 7)
  };
  if (includeSummary) {
    payload.summary = computeTodaySummaryFromLogs_(allLogs.slice(0, 200));
  }
  return payload;
}

/* ===========================
 * AI 에이전트: 자유 자연어 CRUD
 * =========================== */

function processNaturalLanguage(utterance, source) {
  const text = String(utterance || '').trim();
  if (!text) return { ok: false, reply: '입력 내용이 비어 있습니다.' };

  const config = getConfig_();
  const allLogsBefore = readAllSortedLogs_();
  const recentLogs = allLogsBefore.slice(0, 20);
  const summary = computeTodaySummaryFromLogs_(allLogsBefore.slice(0, 200));
  const apiKey = PropertiesService.getUserProperties().getProperty('GEMINI_API_KEY');

  let plan;
  if (apiKey) {
    try {
      plan = callGeminiAgent_(apiKey.trim(), config, text, recentLogs, summary);
    } catch (err) {
      plan = fallbackKoreanParser_(text, recentLogs, summary);
      plan.reply = `(AI 일시 지연 → 기본 파서로 처리) ${plan.reply}`;
    }
  } else {
    plan = fallbackKoreanParser_(text, recentLogs, summary);
  }

  const results = [];
  const actions = Array.isArray(plan.actions) ? plan.actions : [];

  actions.forEach(act => {
    const op = String(act.operation || '').toUpperCase();
    if (op === 'CREATE') {
      const created = createRecord({
        date: act.date || nowDate_(),
        time: act.time || nowTime_(),
        category: act.category || '메모',
        detail: act.detail || '',
        value: act.value,
        unit: act.unit || '',
        memo: act.memo || '',
        medical: act.medical || null
      }, source || 'AI음성');
      results.push({ operation: 'CREATE', record: created });
    } else if (op === 'UPDATE' && act.targetId) {
      const res = updateRecord(act.targetId, act.updates || {});
      results.push({ operation: 'UPDATE', ...res });
    } else if (op === 'DELETE' && act.targetId) {
      const res = deleteRecord(act.targetId);
      results.push({ operation: 'DELETE', ...res });
    }
  });

  return {
    ok: true,
    reply: plan.reply || '요청하신 작업을 처리했습니다.',
    actions: results,
    ...buildDashboardPayload_(100, 50, 7, true)
  };
}

function callGeminiAgent_(apiKey, config, userText, recentLogs, summary) {
  const modelName = (config.model || 'gemini-3.5-flash-lite').replace(/^models\//, '');
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modelName)}:generateContent?key=${encodeURIComponent(apiKey)}`;
  const nowStr = `${nowDate_()} ${nowTime_()} (한국시간)`;

  const systemPrompt = `당신은 신생아 '${config.babyName}'의 육아 기록을 관리하는 AI CRUD 에이전트입니다.
현재 시각: ${nowStr}
오늘 요약: ${JSON.stringify(summary)}
최근 기록 목록(수정/삭제 시 반드시 여기서 정확한 targetId 선택):
${JSON.stringify(recentLogs)}

사용자의 자유로운 한국어 발화를 분석해 아래 JSON 형식으로만 응답하세요.
카테고리는 반드시 다음 중 하나를 사용: 수유, 기저귀, 수면, 체온, 목욕, 병원, 예방접종, 투약, 성장, 메모.

규칙:
1. "지금", "방금"은 현재 날짜/시간, "30분 전" 등은 현재 시각에서 계산한 HH:mm으로 변환.
2. 한 문장에 여러 기록이 있으면 actions 배열에 여러 CREATE 객체를 넣으세요.
3. 카테고리가 "병원", "예방접종", "성장"인 경우 medical 객체에 병원명/항목, 체중(kg), 신장(cm), 머리둘레(cm), 진단/접종내용, 처방약/메모, 다음예정일(YYYY-MM-DD)을 추출해 채우세요.
4. "방금 적은 분유 80을 100으로 고쳐줘"처럼 수정 요청이면 operation:"UPDATE"와 최근 기록의 targetId, updates 객체를 반환.
5. "방금 기록 지워줘"처럼 삭제 요청이면 operation:"DELETE"와 targetId 반환.
6. "오늘 얼마나 먹었어?" 같은 조회/질문이면 actions는 빈 배열([])로 두고 reply에 정확한 답변을 친절하게 작성.
7. 반드시 유효한 JSON 객체만 출력하세요.

출력 JSON 스키마:
{
  "reply": "사용자에게 들려줄 짧고 명확한 한국어 확인/답변 문장",
  "actions": [
    {
      "operation": "CREATE | UPDATE | DELETE",
      "date": "YYYY-MM-DD",
      "time": "HH:mm",
      "category": "수유",
      "detail": "분유",
      "value": 80,
      "unit": "ml",
      "memo": "",
      "medical": {
        "hospitalOrItem": "병원명 또는 접종명",
        "weightKg": "",
        "heightCm": "",
        "headCm": "",
        "diagnosisOrVaccine": "",
        "prescriptionOrMemo": "",
        "nextDate": ""
      },
      "targetId": "REC-...",
      "updates": { "value": 100, "memo": "..." }
    }
  ]
}`;

  const payload = {
    contents: [{ role: 'user', parts: [{ text: userText }] }],
    systemInstruction: { parts: [{ text: systemPrompt }] },
    generationConfig: {
      temperature: 0.1,
      responseMimeType: 'application/json'
    }
  };

  let response, code, rawBody, body;
  for (let attempt = 0; attempt < 2; attempt++) {
    response = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    code = response.getResponseCode();
    rawBody = response.getContentText();
    if ((code === 503 || code === 429) && attempt === 0) {
      Utilities.sleep(1000);
      continue;
    }
    break;
  }

  body = JSON.parse(rawBody);
  if (code !== 200) {
    throw new Error(body.error ? `${code} ${body.error.message}` : `HTTP ${code}`);
  }
  if (!body.candidates || !body.candidates[0] || !body.candidates[0].content) {
    throw new Error('Gemini 응답에 candidates가 없습니다.');
  }
  let rawText = body.candidates[0].content.parts[0].text || '';
  rawText = rawText.replace(/^```json\s*/i, '').replace(/```$/i, '').trim();
  return JSON.parse(rawText);
}

function fallbackKoreanParser_(text, recentLogs, summary) {
  const t = text.replace(/\s+/g, ' ').trim();

  if (/(얼마나|몇\s*번|몇\s*ml|요약|알려|언제)/.test(t)) {
    return {
      reply: `오늘 연준이는 수유 ${summary.feedCount}회(총 ${summary.totalFormula}ml), 소변 ${summary.peeCount}회, 대변 ${summary.poopCount}회 기록되었고 최근 체온은 ${summary.lastTemp}입니다.`,
      actions: []
    };
  }
  if (/(삭제|지워|취소)/.test(t) && recentLogs.length > 0) {
    const target = recentLogs[0];
    return {
      reply: `가장 최근 기록(${target.category} ${target.detail} ${target.value}${target.unit})을 삭제했습니다.`,
      actions: [{ operation: 'DELETE', targetId: target.id }]
    };
  }
  if (/(수정|고쳐|바꿔|아니고)/.test(t) && recentLogs.length > 0) {
    const target = recentLogs[0];
    const nums = t.match(/(\d+(?:\.\d+)?)/g);
    const newVal = nums ? Number(nums[nums.length - 1]) : target.value;
    return {
      reply: `최근 ${target.detail || target.category} 기록의 수치를 ${newVal}${target.unit}로 수정했습니다.`,
      actions: [{ operation: 'UPDATE', targetId: target.id, updates: { value: newVal } }]
    };
  }

  const numMatch = t.match(/(\d+(?:\.\d+)?)/);
  const num = numMatch ? Number(numMatch[1]) : 1;

  if (/(분유|모유|유축|수유|먹었|먹임)/.test(t)) {
    const detail = t.includes('모유') ? '모유' : (t.includes('유축') ? '유축' : '분유');
    return {
      reply: `${detail} ${num}ml 기록했습니다.`,
      actions: [{ operation: 'CREATE', category: '수유', detail, value: num, unit: 'ml', memo: '' }]
    };
  }
  if (/(대변|응가|똥|소변|쉬|기저귀)/.test(t)) {
    const hasPoop = /(대변|응가|똥)/.test(t);
    const hasPee = /(소변|쉬)/.test(t);
    const detail = (hasPoop && hasPee) ? '혼합' : (hasPoop ? '대변' : '소변');
    return {
      reply: `기저귀(${detail}) 기록했습니다.`,
      actions: [{ operation: 'CREATE', category: '기저귀', detail, value: 1, unit: '회', memo: t }]
    };
  }
  if (/(체온|열|도)/.test(t)) {
    return {
      reply: `체온 ${num}℃ 기록했습니다.`,
      actions: [{ operation: 'CREATE', category: '체온', detail: '체온측정', value: num, unit: '℃', memo: '' }]
    };
  }
  if (/(목욕|샤워|씻)/.test(t)) {
    return {
      reply: '목욕 기록을 저장했습니다.',
      actions: [{ operation: 'CREATE', category: '목욕', detail: '목욕', value: 1, unit: '회', memo: '' }]
    };
  }
  if (/(병원|소아과|접종|주사)/.test(t)) {
    const isVac = /(접종|주사)/.test(t);
    return {
      reply: `${isVac ? '예방접종' : '병원 방문'} 기록을 일일기록과 병원_예방접종_성장 시트에 저장했습니다.`,
      actions: [{
        operation: 'CREATE',
        category: isVac ? '예방접종' : '병원',
        detail: isVac ? '예방접종' : '소아과',
        value: 1,
        unit: '회',
        memo: t,
        medical: { hospitalOrItem: isVac ? '예방접종' : '소아과', diagnosisOrVaccine: t }
      }]
    };
  }
  return {
    reply: '메모로 기록했습니다.',
    actions: [{ operation: 'CREATE', category: '메모', detail: '자유메모', value: '', unit: '', memo: t }]
  };
}

/* ===========================
 * "하이 구글" 음성 연동: Google Tasks 자동 동기화
 * =========================== */

function syncGoogleTasksWithAI() {
  if (typeof Tasks === 'undefined') {
    throw new Error('Apps Script 편집기 좌측 [서비스 +]에서 Google Tasks API를 먼저 추가해 주세요.');
  }
  withScriptLock_(() => {
    const config = getConfig_();
    const lists = Tasks.Tasklists.list().items || [];
    const targetList = lists.find(l => l.title === config.taskListName) || lists[0];
    if (!targetList) return;

    const tasksRes = Tasks.Tasks.list(targetList.id, { showCompleted: false, maxResults: 20 });
    const items = tasksRes.items || [];
    const babyKeyword = new RegExp(`(${config.babyName}|분유|모유|기저귀|대변|소변|목욕|샤워|체온|병원|접종)`);

    items.forEach(task => {
      if (!task.title) return;
      if (targetList.title !== config.taskListName && !babyKeyword.test(task.title)) return;

      const result = processNaturalLanguage(task.title, '하이구글(Tasks)');
      task.status = 'completed';
      task.notes = `[AI 기록 완료 ${nowTimestamp_()}] ${result.reply}`;
      Tasks.Tasks.update(task, targetList.id, task.id);
    });
  });
}
