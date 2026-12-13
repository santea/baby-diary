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
const LOCK_TIMEOUT_MS = 15000;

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
    const tone = normalizeTone_(req.tone);
    if (action === 'bootstrap') {
      return jsonOut_({ ok: true, ...getAppBootstrap() });
    }
    if (action === 'getHistory') {
      return jsonOut_({
        ok: true,
        ...buildDashboardPayload_(0, 0, 7, false)
      });
    }
    if (action === 'processNaturalLanguage') {
      return jsonOut_(withScriptLock_(() => processNaturalLanguage(req.utterance, req.source || 'AI음성', req.history || [], tone)));
    }
    if (action === 'createRecord') {
      return jsonOut_(withScriptLock_(() => {
        const created = createRecord(req.record || {}, req.source || 'UI버튼');
        const valText = created.value !== '' ? created.value + created.unit : '';
        const label = `${created.detail || created.category}${valText ? ' ' + valText : ''}`.trim();
        return {
          ok: true,
          record: created,
          reply: formatActionReply_(tone, 'create', label),
          ...buildDashboardPayload_(0, 0, 7, true)
        };
      }));
    }
    if (action === 'updateRecord') {
      return jsonOut_(withScriptLock_(() => {
        const res = updateRecord(req.id, req.updates || {});
        return {
          ...res,
          reply: res.ok ? formatActionReply_(tone, 'update') : res.message,
          ...buildDashboardPayload_(0, 0, 7, true)
        };
      }));
    }
    if (action === 'deleteRecord') {
      return jsonOut_(withScriptLock_(() => {
        const res = deleteRecord(req.id);
        return {
          ...res,
          reply: res.ok ? formatActionReply_(tone, 'delete') : res.message,
          ...buildDashboardPayload_(0, 0, 7, true)
        };
      }));
    }
    if (action === 'updateMedicalRecord') {
      return jsonOut_(withScriptLock_(() => {
        const res = updateMedicalRecord(req.rowNum, req.updates || {}, req.expected);
        return {
          ...res,
          reply: res.ok ? formatActionReply_(tone, 'updateMed') : res.message,
          ...buildDashboardPayload_(0, 0, 7, true)
        };
      }));
    }
    if (action === 'deleteMedicalRecord') {
      return jsonOut_(withScriptLock_(() => {
        const res = deleteMedicalRecord(req.rowNum, req.expected);
        return {
          ...res,
          reply: res.ok ? formatActionReply_(tone, 'deleteMed') : res.message,
          ...buildDashboardPayload_(0, 0, 7, true)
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
    ...buildDashboardPayload_(0, 0, 7, true)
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
      if (sheetName === SHEET_LOG && idx === 2) return formatCellTime_(val);
      if (sheetName === SHEET_LOG && idx === 9) return Utilities.formatDate(val, TZ, 'yyyy-MM-dd HH:mm:ss');
      return formatCellDate_(val);
    }
    return val;
  });
  backupSheet.appendRow([nowTimestamp_(), sheetName, ...formatted]);
}

function hasNonEmptyString_(val) {
  return val !== undefined && val !== null && String(val).trim() !== '';
}

function toNumberOrEmpty_(val) {
  if (val === undefined || val === null || String(val).trim() === '') return '';
  const num = Number(val);
  return isNaN(num) ? '' : num;
}

/**
 * 기존 셀 숫자값을 안전하게 갱신하기 위한 헬퍼:
 * - undefined / null: 기존 값 유지 (Gemini가 변경하지 않은 필드를 null로 보낼 때 보호)
 * - '' (빈 문자열): 사용자가 입력란을 비운 경우 ''로 초기화
 * - 유효한 숫자: Number 변환값 반환
 * - 숫자가 아닌 잘못된 문자열(NaN): 기존 값을 지우지 않고 그대로 유지
 */
function resolveNumericUpdate_(incoming, currentVal) {
  if (incoming === undefined || incoming === null) return currentVal;
  if (String(incoming).trim() === '') return '';
  const num = Number(incoming);
  return isNaN(num) ? currentVal : num;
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

/**
 * 일일기록 수정:
 * 기존 데이터를 보호하기 위해 전체 행(10개 컬럼)을 덮어쓰지 않고,
 * 실제로 값이 변경된 셀만 개별 업데이트합니다. (ID, 입력방식, 변경 없는 날짜/시간/수식 보존)
 */
function updateRecord(id, updates) {
  const sheet = getLogSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { ok: false, message: '수정할 기록이 없습니다.' };

  const values = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      const rowNum = i + 2;
      const current = [...values[i]];
      const cellWrites = [];

      // 필수 필드(날짜, 시간, 카테고리, 단위)는 비어 있지 않은 유효 문자열일 때만 변경 허용
      if (hasNonEmptyString_(updates.date)) {
        const nextDate = formatCellDate_(updates.date);
        if (nextDate !== formatCellDate_(current[1])) {
          current[1] = nextDate;
          cellWrites.push({ col: 2, val: nextDate });
        }
      }
      if (hasNonEmptyString_(updates.time)) {
        const nextTime = String(updates.time).trim();
        if (nextTime !== formatCellTime_(current[2])) {
          current[2] = nextTime;
          cellWrites.push({ col: 3, val: nextTime });
        }
      }
      if (hasNonEmptyString_(updates.category)) {
        const nextCat = String(updates.category).trim();
        if (nextCat !== String(current[3] || '')) {
          current[3] = nextCat;
          cellWrites.push({ col: 4, val: nextCat });
        }
      }
      if (updates.detail !== undefined && updates.detail !== null) {
        const nextDetail = String(updates.detail);
        if (nextDetail !== String(current[4] || '')) {
          current[4] = nextDetail;
          cellWrites.push({ col: 5, val: nextDetail });
        }
      }
      if (updates.value !== undefined && updates.value !== null) {
        const nextVal = resolveNumericUpdate_(updates.value, current[5]);
        const curNorm = current[5] === '' ? '' : current[5];
        if (nextVal !== curNorm) {
          current[5] = nextVal;
          cellWrites.push({ col: 6, val: nextVal });
        }
      }
      if (hasNonEmptyString_(updates.unit)) {
        const nextUnit = String(updates.unit).trim();
        if (nextUnit !== String(current[6] || '')) {
          current[6] = nextUnit;
          cellWrites.push({ col: 7, val: nextUnit });
        }
      }
      if (updates.memo !== undefined && updates.memo !== null) {
        const nextMemo = String(updates.memo);
        if (nextMemo !== String(current[7] || '')) {
          current[7] = nextMemo;
          cellWrites.push({ col: 8, val: nextMemo });
        }
      }

      if (cellWrites.length > 0) {
        const ts = nowTimestamp_();
        current[9] = ts;
        cellWrites.push({ col: 10, val: ts });
        cellWrites.forEach(w => sheet.getRange(rowNum, w.col).setValue(w.val));
      }

      return { ok: true, id, updated: rowToObj_(current) };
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

function matchesExpectedMedicalRow_(currentRow, expected) {
  if (!expected || typeof expected !== 'object') return true;
  if (expected.date !== undefined && formatCellDate_(currentRow[0]) !== formatCellDate_(expected.date)) {
    return false;
  }
  if (expected.type !== undefined && String(currentRow[1] || '') !== String(expected.type || '')) {
    return false;
  }
  if (expected.hospitalOrItem !== undefined && String(currentRow[2] || '') !== String(expected.hospitalOrItem || '')) {
    return false;
  }
  return true;
}

/**
 * 병원·예방접종·성장 기록 수정:
 * 1) expected 스냅샷이 전달된 경우 행 밀림 여부를 먼저 검증해 엉뚱한 행 덮어쓰기를 차단합니다.
 * 2) 실제로 변경된 셀만 개별 업데이트하여 기존 날짜·구분·수식 셀을 보존합니다.
 */
function updateMedicalRecord(rowNum, updates, expected) {
  const sheet = getMedicalSheet_();
  const r = Number(rowNum);
  if (!r || r < 2 || r > sheet.getLastRow()) {
    return { ok: false, message: '수정할 병원·성장 기록 행을 찾지 못했습니다.' };
  }
  const current = sheet.getRange(r, 1, 1, 9).getValues()[0];
  if (!matchesExpectedMedicalRow_(current, expected)) {
    return {
      ok: false,
      message: '다른 기기나 시트에서 목록 순서가 변경되었습니다. 🔄 새로고침 후 다시 시도해 주세요.'
    };
  }

  const cellWrites = [];

  if (hasNonEmptyString_(updates.date)) {
    const nextDate = formatCellDate_(updates.date);
    if (nextDate !== formatCellDate_(current[0])) {
      cellWrites.push({ col: 1, val: nextDate });
    }
  }
  if (hasNonEmptyString_(updates.type)) {
    const nextType = String(updates.type).trim();
    if (nextType !== String(current[1] || '')) {
      cellWrites.push({ col: 2, val: nextType });
    }
  }
  if (updates.hospitalOrItem !== undefined && updates.hospitalOrItem !== null) {
    const nextHosp = String(updates.hospitalOrItem);
    if (nextHosp !== String(current[2] || '')) {
      cellWrites.push({ col: 3, val: nextHosp });
    }
  }
  if (updates.weightKg !== undefined && updates.weightKg !== null) {
    const nextW = resolveNumericUpdate_(updates.weightKg, current[3]);
    if (nextW !== current[3]) cellWrites.push({ col: 4, val: nextW });
  }
  if (updates.heightCm !== undefined && updates.heightCm !== null) {
    const nextH = resolveNumericUpdate_(updates.heightCm, current[4]);
    if (nextH !== current[4]) cellWrites.push({ col: 5, val: nextH });
  }
  if (updates.headCm !== undefined && updates.headCm !== null) {
    const nextHead = resolveNumericUpdate_(updates.headCm, current[5]);
    if (nextHead !== current[5]) cellWrites.push({ col: 6, val: nextHead });
  }
  if (updates.diagnosisOrVaccine !== undefined && updates.diagnosisOrVaccine !== null) {
    const nextDiag = String(updates.diagnosisOrVaccine);
    if (nextDiag !== String(current[6] || '')) {
      cellWrites.push({ col: 7, val: nextDiag });
    }
  }
  if (updates.prescriptionOrMemo !== undefined && updates.prescriptionOrMemo !== null) {
    const nextMemo = String(updates.prescriptionOrMemo);
    if (nextMemo !== String(current[7] || '')) {
      cellWrites.push({ col: 8, val: nextMemo });
    }
  }
  if (updates.nextDate !== undefined && updates.nextDate !== null) {
    const nextDue = String(updates.nextDate).trim() === '' ? '' : formatCellDate_(updates.nextDate);
    if (nextDue !== formatCellDate_(current[8])) {
      cellWrites.push({ col: 9, val: nextDue });
    }
  }

  cellWrites.forEach(w => sheet.getRange(r, w.col).setValue(w.val));
  return { ok: true, rowNum: r };
}

function deleteMedicalRecord(rowNum, expected) {
  const sheet = getMedicalSheet_();
  const r = Number(rowNum);
  if (!r || r < 2 || r > sheet.getLastRow()) {
    return { ok: false, message: '삭제할 병원·성장 기록 행을 찾지 못했습니다.' };
  }
  const current = sheet.getRange(r, 1, 1, 9).getValues()[0];
  if (!matchesExpectedMedicalRow_(current, expected)) {
    return {
      ok: false,
      message: '다른 기기나 시트에서 목록 순서가 변경되었습니다. 🔄 새로고침 후 다시 시도해 주세요.'
    };
  }
  backupDeletedRow_(SHEET_MEDICAL, current);
  sheet.deleteRow(r);
  return { ok: true, rowNum: r };
}

function formatCellDate_(val) {
  if (val instanceof Date) return Utilities.formatDate(val, TZ, 'yyyy-MM-dd');
  const s = String(val || '').trim();
  const m = s.match(/^(\d{4})[./-\s]+(\d{1,2})[./-\s]+(\d{1,2})\.?$/);
  if (m) {
    return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  }
  return s;
}

function formatCellTime_(val) {
  if (val instanceof Date) return Utilities.formatDate(val, TZ, 'HH:mm');
  return String(val || '');
}

function normalizeTimeForSort_(t) {
  const m = String(t || '').trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? `${m[1].padStart(2, '0')}:${m[2]}` : String(t || '');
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
    updatedAt: row[9] instanceof Date
      ? Utilities.formatDate(row[9], TZ, 'yyyy-MM-dd HH:mm:ss')
      : String(row[9] || '')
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
    const keyA = `${a.obj.date} ${normalizeTimeForSort_(a.obj.time)}`;
    const keyB = `${b.obj.date} ${normalizeTimeForSort_(b.obj.time)}`;
    const cmp = keyB.localeCompare(keyA);
    return cmp !== 0 ? cmp : (b.idx - a.idx);
  });
  return indexed.map(x => x.obj);
}

function getRecentLogs(limit) {
  const all = readAllSortedLogs_();
  return limit && limit > 0 ? all.slice(0, limit) : all;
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
  return limit && limit > 0 ? list.slice(0, limit) : list;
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
    recentLogs: recentLimit && recentLimit > 0 ? allLogs.slice(0, recentLimit) : allLogs,
    medicalLogs: getMedicalLogs(medLimit),
    dailyStats: computeDailyStatsFromLogs_(allLogs, statDays || 7)
  };
  if (includeSummary) {
    payload.summary = computeTodaySummaryFromLogs_(allLogs);
  }
  return payload;
}

/* ===========================
 * AI 에이전트: 말투 프리셋 & 멀티턴 자연어 CRUD
 * =========================== */

function normalizeTone_(tone) {
  const t = String(tone || '').trim();
  if (t === 'polite' || t === 'casual' || t === 'minimal' || t === 'warm_short') return t;
  return 'warm_short';
}

function getTonePromptGuide_(tone) {
  const t = normalizeTone_(tone);
  if (t === 'polite') {
    return '정중하고 명확한 존댓말로 1문장으로 답하세요. 예: "분유 80ml 기록했습니다.", "분유를 몇 ml 먹였는지 알려주시겠어요?"';
  }
  if (t === 'casual') {
    return '친근한 반말로 짧고 가볍게 1문장으로 답하세요. 예: "분유 80ml 적었어!", "분유 몇 ml 먹였어?"';
  }
  if (t === 'minimal') {
    return '군더더기 없이 핵심 단어만으로 아주 짧게 답하세요. 예: "분유 80ml 완료", "분유 용량(ml)?"';
  }
  return '다정한 육아 메이트 말투로 짧고 따뜻하게 1문장(15~25자 내외)으로 답하세요. 예: "분유 80ml 남겼어요!", "분유 몇 ml 먹였나요?", "오늘도 고생 많아요!"';
}

function formatActionReply_(tone, kind, label) {
  const t = normalizeTone_(tone);
  const L = String(label || '').trim();
  const map = {
    warm_short: {
      create: `${L} 남겼어요!`,
      update: L ? `${L}로 수정했어요!` : '수정 완료했어요!',
      delete: '기록 삭제했어요! (백업 보관됨)',
      updateMed: '병원·성장 기록 수정했어요!',
      deleteMed: '병원·성장 기록 삭제했어요! (백업 보관됨)',
      cancel: '알겠어요, 취소했어요!',
      memo: '메모 남겼어요!'
    },
    polite: {
      create: `${L} 기록했습니다.`,
      update: L ? `${L}로 수정했습니다.` : '기록을 수정했습니다.',
      delete: '기록을 삭제했습니다. (삭제백업 시트에 보관됨)',
      updateMed: '병원·접종·성장 기록을 수정했습니다.',
      deleteMed: '병원·접종·성장 기록을 삭제했습니다. (삭제백업 시트에 보관됨)',
      cancel: '요청을 취소했습니다.',
      memo: '메모로 기록했습니다.'
    },
    casual: {
      create: `${L} 적었어!`,
      update: L ? `${L}로 고쳤어!` : '수정해 뒀어!',
      delete: '삭제했어! (백업 보관)',
      updateMed: '병원·성장 기록 고쳤어!',
      deleteMed: '병원·성장 기록 지웠어! (백업 보관)',
      cancel: '응, 취소했어!',
      memo: '메모 적어뒀어!'
    },
    minimal: {
      create: `${L} 완료`,
      update: L ? `${L} 수정 완료` : '수정 완료',
      delete: '삭제 완료',
      updateMed: '병원 기록 수정 완료',
      deleteMed: '병원 기록 삭제 완료',
      cancel: '취소됨',
      memo: '메모 완료'
    }
  };
  return (map[t] && map[t][kind]) || `${L} 처리했어요!`;
}

function sanitizeHistory_(history) {
  if (!Array.isArray(history)) return [];
  const raw = [];
  history.slice(-8).forEach(item => {
    if (!item || typeof item !== 'object') return;
    const text = String(item.text || '').trim().slice(0, 300);
    if (!text) return;
    const role = item.role === 'model' ? 'model' : 'user';
    if (raw.length === 0 && role === 'model') return; // Gemini requires leading 'user' turn
    if (raw.length > 0 && raw[raw.length - 1].role === role) {
      raw[raw.length - 1].text = `${raw[raw.length - 1].text} / ${text}`.slice(0, 300);
    } else {
      raw.push({ role, text });
    }
  });
  // Since the current user utterance is appended next, drop any dangling trailing 'user' turn
  if (raw.length > 0 && raw[raw.length - 1].role === 'user') {
    raw.pop();
  }
  return raw;
}

function sanitizeQuickReplies_(list) {
  if (!Array.isArray(list)) return [];
  return list
    .map(x => String(x || '').trim())
    .filter(Boolean)
    .slice(0, 5);
}

function processNaturalLanguage(utterance, source, history, tone) {
  const text = String(utterance || '').trim();
  if (!text) return { ok: false, reply: '입력 내용이 비어 있습니다.' };

  const safeTone = normalizeTone_(tone);
  const safeHistory = sanitizeHistory_(history);
  const allowClarification = String(source || '') !== '하이구글(Tasks)';

  const config = getConfig_();
  const allLogsBefore = readAllSortedLogs_();
  const recentLogs = allLogsBefore.slice(0, 20);
  const summary = computeTodaySummaryFromLogs_(allLogsBefore.slice(0, 200));
  const dailyStats = computeDailyStatsFromLogs_(allLogsBefore, 7);
  const apiKey = PropertiesService.getUserProperties().getProperty('GEMINI_API_KEY');

  let plan;
  if (apiKey) {
    try {
      plan = callGeminiAgent_(apiKey.trim(), config, text, recentLogs, summary, dailyStats, safeHistory, safeTone, allowClarification);
    } catch (err) {
      plan = fallbackKoreanParser_(text, recentLogs, summary, safeHistory, safeTone, allowClarification);
      plan.reply = `(AI 일시 지연 → 기본 처리) ${plan.reply}`;
    }
  } else {
    plan = fallbackKoreanParser_(text, recentLogs, summary, safeHistory, safeTone, allowClarification);
  }

  const isClarifying = allowClarification && (
    String(plan.status || '').toUpperCase() === 'NEED_CLARIFICATION' ||
    plan.needsClarification === true
  );

  if (isClarifying) {
    return {
      ok: true,
      status: 'NEED_CLARIFICATION',
      needsClarification: true,
      reply: plan.reply || '조금만 더 알려주실래요?',
      quickReplies: sanitizeQuickReplies_(plan.quickReplies),
      actions: []
    };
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
    status: 'DONE',
    needsClarification: false,
    reply: plan.reply || '요청하신 작업을 처리했어요!',
    quickReplies: [],
    actions: results,
    ...buildDashboardPayload_(0, 0, 7, true)
  };
}

function callGeminiAgent_(apiKey, config, userText, recentLogs, summary, dailyStats, history, tone, allowClarification) {
  const modelName = (config.model || 'gemini-3.5-flash-lite').replace(/^models\//, '');
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modelName)}:generateContent?key=${encodeURIComponent(apiKey)}`;
  const nowStr = `${nowDate_()} ${nowTime_()} (한국시간)`;
  const safeStats = Array.isArray(dailyStats) ? dailyStats : [];
  const safeHistory = sanitizeHistory_(history);
  const canAsk = allowClarification !== false;

  const clarificationRule = canAsk
    ? `7. 불확실한 입력·확인 사이클(중요):
   - 핵심 정보가 빠져 있어 추측하면 틀릴 수 있는 경우(예: "분유 먹였어"처럼 용량 누락, "모유 먹였어"처럼 용량/시간 누락, "아까 잤어"처럼 수면 시간 누락, 수정 대상/값이 모호한 경우)에는 바로 기록하지 말고 status:"NEED_CLARIFICATION", actions:[]로 되물으세요.
   - 기록 삭제("방금 거 지워줘" 등)는 아직 직전 대화에서 사용자 확인을 받지 않았다면 먼저 어떤 기록을 지울지 짧게 확인 질문을 하세요(status:"NEED_CLARIFICATION", actions:[]). 사용자가 이전 질문에 "응/네/맞아/지워" 등으로 확정 답을 준 경우에는 즉시 status:"DONE"과 DELETE를 반환하세요.
   - 이전 대화(history)가 있을 때는 앞 문맥과 현재 답변을 합쳐 하나의 완전한 기록으로 확정하세요.
   - 사용자가 "취소/됐어/그만/아니"라고 하면 actions:[]와 status:"DONE"으로 대화를 마무리하세요.
   - status:"NEED_CLARIFICATION"일 때는 사용자가 원탭으로 답할 수 있게 quickReplies에 2~4개의 짧은 후보(예: ["20ml","80ml","100ml","취소"] 또는 ["네, 삭제","취소"])를 채우세요.`
    : `7. 단일 턴 처리 모드이므로 되묻지 말고 status:"DONE"으로 최선의 기록을 완료하세요.`;

  const systemPrompt = `당신은 신생아 '${config.babyName}'의 육아 기록을 관리하는 AI CRUD 에이전트입니다.
현재 시각: ${nowStr}
오늘 요약: ${JSON.stringify(summary)}
최근 7일 일별 요약(어제/이번주 질문 답변용): ${JSON.stringify(safeStats)}
최근 기록 목록(수정/삭제 시 반드시 여기서 정확한 targetId 선택):
${JSON.stringify(recentLogs)}

말투 지침: ${getTonePromptGuide_(tone)}
TTS로 음성 재생되므로 reply는 이모지·특수기호를 최소화하고 듣기 자연스럽고 간결하게 작성하세요.

사용자의 자유로운 한국어 발화를 분석해 아래 JSON 형식으로만 응답하세요.
카테고리는 반드시 다음 중 하나를 사용: 수유, 기저귀, 수면, 체온, 목욕, 병원, 예방접종, 투약, 성장, 메모.

규칙:
1. "지금", "방금"은 현재 날짜/시간, "30분 전" 등은 현재 시각에서 계산한 HH:mm으로 변환.
2. 한 문장에 여러 기록이 있으면 actions 배열에 여러 CREATE 객체를 넣으세요.
3. 카테고리가 "병원", "예방접종", "성장"인 경우 medical 객체에 병원명/항목, 체중(kg), 신장(cm), 머리둘레(cm), 진단/접종내용, 처방약/메모, 다음예정일(YYYY-MM-DD)을 추출해 채우세요.
4. "방금 적은 분유 80을 100으로 고쳐줘"처럼 수정 요청이면 operation:"UPDATE"와 최근 기록의 targetId, 그리고 실제로 변경할 필드만 담은 updates 객체를 반환(변경하지 않는 필드는 updates에 포함하지 마세요).
5. "방금 기록 지워줘"처럼 명시적인 기록 삭제 요청일 때만 operation:"DELETE"와 targetId 반환.
6. "오늘 얼마나 먹었어?", "어제 총 수유량 알려줘" 같은 조회/질문이면 actions는 빈 배열([])로 두고 status:"DONE", reply에 정확한 답변을 작성.
${clarificationRule}
8. 반드시 유효한 JSON 객체만 출력하세요.

출력 JSON 스키마:
{
  "status": "DONE | NEED_CLARIFICATION",
  "reply": "사용자에게 들려줄 짧고 명확한 한국어 확인/질문/답변 문장",
  "quickReplies": ["80ml", "100ml", "취소"],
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

  const contents = safeHistory.map(h => ({
    role: h.role === 'model' ? 'model' : 'user',
    parts: [{ text: h.text }]
  }));
  contents.push({ role: 'user', parts: [{ text: userText }] });

  const payload = {
    contents,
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

function fallbackKoreanParser_(text, recentLogs, summary, history, tone, allowClarification) {
  const t = text.replace(/\s+/g, ' ').trim();
  const safeTone = normalizeTone_(tone);
  const safeHistory = sanitizeHistory_(history);
  const canAsk = allowClarification !== false;

  // 멀티턴 후속 응답 처리
  if (safeHistory.length > 0) {
    if (/^(취소|그만|됐어|아니|안\s*할래|취소할게)/.test(t)) {
      return {
        status: 'DONE',
        reply: formatActionReply_(safeTone, 'cancel'),
        actions: []
      };
    }
    const lastModel = [...safeHistory].reverse().find(h => h.role === 'model');
    const lastUser = [...safeHistory].reverse().find(h => h.role === 'user');
    const lastModelText = lastModel ? lastModel.text : '';
    const lastUserText = lastUser ? lastUser.text : '';

    if (/(몇\s*ml|얼마나\s*먹)/.test(lastModelText)) {
      const m = t.match(/(\d+(?:\.\d+)?)/);
      const combined = `${lastUserText} ${t}`;
      const detail = combined.includes('모유') ? '모유' : (combined.includes('유축') ? '유축' : '분유');
      if (m) {
        const val = Number(m[1]);
        return {
          status: 'DONE',
          reply: formatActionReply_(safeTone, 'create', `${detail} ${val}ml`),
          actions: [{ operation: 'CREATE', category: '수유', detail, value: val, unit: 'ml', memo: '' }]
        };
      }
      return {
        status: 'NEED_CLARIFICATION',
        reply: `${detail} 몇 ml 먹였는지 숫자로 알려주세요!`,
        quickReplies: ['20ml', '80ml', '100ml', '취소'],
        actions: []
      };
    }

    if (/(삭제할까요|지울까요|지워도)/.test(lastModelText) && recentLogs.length > 0) {
      if (/^(응|어|네|예|맞아|지워|삭제|그래|오케이|ok|네,\s*삭제)/i.test(t)) {
        const target = recentLogs[0];
        return {
          status: 'DONE',
          reply: formatActionReply_(safeTone, 'delete'),
          actions: [{ operation: 'DELETE', targetId: target.id }]
        };
      }
      return {
        status: 'DONE',
        reply: formatActionReply_(safeTone, 'cancel'),
        actions: []
      };
    }
  }

  if (/(얼마나|몇\s*번|몇\s*ml|요약|알려|언제)/.test(t)) {
    return {
      status: 'DONE',
      reply: `오늘 수유 ${summary.feedCount}회(${summary.totalFormula}ml), 소변 ${summary.peeCount}회, 대변 ${summary.poopCount}회예요!`,
      actions: []
    };
  }

  const isExplicitDelete = /(기록|방금|최근).*(삭제|지워|취소)|^(삭제|지워)/.test(t) && !/예약\s*취소/.test(t);
  if (isExplicitDelete && recentLogs.length > 0) {
    const target = recentLogs[0];
    const targetLabel = `${target.detail || target.category}${target.value !== '' ? ' ' + target.value + target.unit : ''}`.trim();
    if (canAsk) {
      return {
        status: 'NEED_CLARIFICATION',
        reply: `방금 ${targetLabel} 기록을 삭제할까요?`,
        quickReplies: ['네, 삭제', '취소'],
        actions: []
      };
    }
    return {
      status: 'DONE',
      reply: formatActionReply_(safeTone, 'delete'),
      actions: [{ operation: 'DELETE', targetId: target.id }]
    };
  }

  const isExplicitUpdate = /(수정|고쳐)/.test(t) || /(?:으로|로)\s*바꿔|기록.*바꿔|아니고\s*\d/.test(t);
  if (isExplicitUpdate && recentLogs.length > 0) {
    const target = recentLogs[0];
    const nums = t.match(/(\d+(?:\.\d+)?)/g);
    const newVal = nums ? Number(nums[nums.length - 1]) : target.value;
    return {
      status: 'DONE',
      reply: formatActionReply_(safeTone, 'update', `${target.detail || target.category} ${newVal}${target.unit}`),
      actions: [{ operation: 'UPDATE', targetId: target.id, updates: { value: newVal } }]
    };
  }

  const numMatch = t.match(/(\d+(?:\.\d+)?)/);
  const num = numMatch ? Number(numMatch[1]) : 1;

  if (/(분유|모유|유축|수유|먹었|먹임)/.test(t)) {
    const detail = t.includes('모유') ? '모유' : (t.includes('유축') ? '유축' : '분유');
    if (!numMatch && canAsk) {
      return {
        status: 'NEED_CLARIFICATION',
        reply: `${detail} 몇 ml 먹였나요?`,
        quickReplies: ['20ml', '80ml', '100ml', '취소'],
        actions: []
      };
    }
    const feedUnit = (detail === '모유' && /\d+\s*분/.test(t) && !/ml|미리/i.test(t)) ? '분' : 'ml';
    return {
      status: 'DONE',
      reply: formatActionReply_(safeTone, 'create', `${detail} ${num}${feedUnit}`),
      actions: [{ operation: 'CREATE', category: '수유', detail, value: num, unit: feedUnit, memo: '' }]
    };
  }

  if (/(낮잠|밤잠|통잠|취침|수면)/.test(t)) {
    const rangeM = t.match(/(\d{1,2}:\d{2})\s*[~\-～]\s*(\d{1,2}:\d{2})/);
    const durM = t.match(/(\d+(?:\.\d+)?)\s*(시간|분)/);
    if (rangeM || durM) {
      let mins = 60;
      if (durM) {
        mins = durM[2] === '시간' ? Math.round(Number(durM[1]) * 60) : Math.round(Number(durM[1]));
      } else if (rangeM) {
        const [sh, sm] = rangeM[1].split(':').map(Number);
        const [eh, em] = rangeM[2].split(':').map(Number);
        let diff = (eh * 60 + em) - (sh * 60 + sm);
        if (diff <= 0) diff += 1440;
        mins = diff;
      }
      const detail = /(밤잠|통잠|취침)/.test(t) ? '밤잠' : '낮잠';
      return {
        status: 'DONE',
        reply: formatActionReply_(safeTone, 'create', `${detail} ${mins}분`),
        actions: [{ operation: 'CREATE', category: '수면', detail, value: mins, unit: '분', memo: rangeM ? `${rangeM[1]}~${rangeM[2]}` : t }]
      };
    }
  }

  if (/(대변|응가|똥|소변|쉬|기저귀)/.test(t)) {
    const hasPoop = /(대변|응가|똥)/.test(t);
    const hasPee = /(소변|쉬)/.test(t);
    const detail = (hasPoop && hasPee) ? '혼합' : (hasPoop ? '대변' : '소변');
    return {
      status: 'DONE',
      reply: formatActionReply_(safeTone, 'create', `기저귀 ${detail}`),
      actions: [{ operation: 'CREATE', category: '기저귀', detail, value: 1, unit: '회', memo: t }]
    };
  }
  if (/(체온|미열|고열|\d+(?:\.\d+)?\s*도|열\s*(?:나|있|재|체크|측정))/.test(t)) {
    return {
      status: 'DONE',
      reply: formatActionReply_(safeTone, 'create', `체온 ${num}℃`),
      actions: [{ operation: 'CREATE', category: '체온', detail: '체온측정', value: num, unit: '℃', memo: '' }]
    };
  }
  if (/(목욕|샤워|씻)/.test(t)) {
    return {
      status: 'DONE',
      reply: formatActionReply_(safeTone, 'create', '목욕'),
      actions: [{ operation: 'CREATE', category: '목욕', detail: '목욕', value: 1, unit: '회', memo: '' }]
    };
  }
  if (/(병원|소아과|접종|주사)/.test(t)) {
    const isVac = /(접종|주사)/.test(t);
    return {
      status: 'DONE',
      reply: formatActionReply_(safeTone, 'create', isVac ? '예방접종' : '병원 방문'),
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
    status: 'DONE',
    reply: formatActionReply_(safeTone, 'memo'),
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
  const config = getConfig_();
  const lists = Tasks.Tasklists.list().items || [];
  const targetList = lists.find(l => l.title === config.taskListName) || lists[0];
  if (!targetList) return;

  const tasksRes = Tasks.Tasks.list(targetList.id, { showCompleted: false, maxResults: 20 });
  const items = tasksRes.items || [];
  const babyKeyword = new RegExp(`(${config.babyName}|분유|모유|기저귀|대변|소변|목욕|샤워|체온|병원|접종|수면|낮잠|밤잠)`);

  items.forEach(task => {
    if (!task.title) return;
    if (targetList.title !== config.taskListName && !babyKeyword.test(task.title)) return;

    const result = withScriptLock_(() => processNaturalLanguage(task.title, '하이구글(Tasks)'));
    task.status = 'completed';
    task.notes = `[AI 기록 완료 ${nowTimestamp_()}] ${result.reply}`;
    Tasks.Tasks.update(task, targetList.id, task.id);
  });
}
