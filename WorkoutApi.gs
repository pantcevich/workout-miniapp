const WORKOUT_SHEET_NAME = 'Тренировки';
const STRATEGY_SHEET_NAME = 'Стратегия';
const CHARTS_DATA_SHEET_NAME = 'Данные_графиков';
const API_TOKEN = 'hb19807098blr';

function doGet(e) {
  try {
    const token = (e && e.parameter && e.parameter.token) || '';
    if (token !== API_TOKEN) {
      return jsonResponse({ ok: false, error: 'Unauthorized' });
    }

    const action = (e && e.parameter && e.parameter.action) || 'nextWorkout';
    if (action === 'nextWorkout') {
      return jsonResponse(getNextWorkout());
    }
    if (action === 'analytics') {
      return jsonResponse(getAnalyticsData());
    }
    return jsonResponse({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.token !== API_TOKEN) {
      return jsonResponse({ ok: false, error: 'Unauthorized' });
    }

    if (body.action === 'saveWorkout') {
      return jsonResponse(saveWorkoutFact(body));
    }
    return jsonResponse({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function getNextWorkout() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(WORKOUT_SHEET_NAME);
  if (!sheet) {
    return { ok: false, error: 'Лист Тренировки не найден' };
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { ok: true, workout: null, message: 'Нет строк в базе тренировок' };
  }

  // Читаем столбцы A..L (1..12):
  // A: план дата, B: факт дата, C: тренировка, D: упражнение,
  // E: план вес, F: план 3 по ..., G: коррект. план вес, H: коррект. план 3 по ...,
  // I: факт подход 1, J: факт подход 2, K: факт подход 3, L: RIR
  const values = sheet.getRange(2, 1, lastRow - 1, 12).getValues();

  const sessionsMap = {};
  const sessionOrder = [];
  const incompleteMap = {};
  const incompleteOrder = [];
  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd.MM.yyyy');

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const planDateVal = row[0];
    const factDateVal = row[1];
    const splitVal = String(row[2] || '').trim();
    const exerciseVal = String(row[3] || '').trim();

    if (!exerciseVal && !splitVal) continue;

    const isFactDateEmpty = factDateVal === '' || factDateVal === null || factDateVal === undefined;
    const s1Empty = row[8] === '' || row[8] === null || row[8] === undefined;
    const s2Empty = row[9] === '' || row[9] === null || row[9] === undefined;
    const s3Empty = row[10] === '' || row[10] === null || row[10] === undefined;
    const allSetsEmpty = s1Empty && s2Empty && s3Empty;

    const planDateKey = formatDateKey(planDateVal);
    const factDateStr = isFactDateEmpty ? '' : formatDateDDMMYYYY(factDateVal);

    if (!isFactDateEmpty && allSetsEmpty) {
      const incKey = `${planDateKey}__${factDateStr}__${splitVal}`;
      if (!incompleteMap[incKey]) {
        const dtObj = parseInputDateToDateObject(planDateVal || factDateVal);
        incompleteMap[incKey] = {
          planDate: planDateKey,
          factDate: factDateStr,
          split: splitVal,
          todayDate: todayStr,
          sortTs: dtObj && !isNaN(dtObj.getTime()) ? dtObj.getTime() : Number.MAX_SAFE_INTEGER,
          orderIdx: incompleteOrder.length,
          exercises: []
        };
        incompleteOrder.push(incKey);
      }

      incompleteMap[incKey].exercises.push({
        rowIndex: i + 2,
        exercise: exerciseVal,
        planWeight: row[4],
        planReps: row[5],
        corrWeight: row[6],
        corrReps: row[7],
        factSet1: '',
        factSet2: '',
        factSet3: '',
        rir: row[11] === '' ? '' : row[11]
      });
      continue;
    }

    if (!isFactDateEmpty) continue;

    const sessionKey = `${planDateKey}__${splitVal}`;
    if (!sessionsMap[sessionKey]) {
      const dtObj = parseInputDateToDateObject(planDateVal);
      sessionsMap[sessionKey] = {
        planDate: planDateKey,
        split: splitVal,
        sortTs: dtObj && !isNaN(dtObj.getTime()) ? dtObj.getTime() : Number.MAX_SAFE_INTEGER,
        orderIdx: sessionOrder.length,
        exercises: []
      };
      sessionOrder.push(sessionKey);
    }

    sessionsMap[sessionKey].exercises.push({
      rowIndex: i + 2,
      exercise: exerciseVal,
      planWeight: row[4],
      planReps: row[5],
      corrWeight: row[6],
      corrReps: row[7],
      factSet1: row[8] === '' ? '' : row[8],
      factSet2: row[9] === '' ? '' : row[9],
      factSet3: row[10] === '' ? '' : row[10],
      rir: row[11] === '' ? '' : row[11]
    });
  }

  const candidateIncomplete = incompleteOrder
    .map(k => incompleteMap[k])
    .filter(s => s.exercises.length > 0)
    .sort((a, b) => (a.sortTs - b.sortTs) || (a.orderIdx - b.orderIdx));

  const pendingIncompleteWorkout = candidateIncomplete.length ? candidateIncomplete[0] : null;

  const candidateSessions = sessionOrder
    .map(k => sessionsMap[k])
    .filter(s => s.exercises.length > 0)
    .sort((a, b) => (a.sortTs - b.sortTs) || (a.orderIdx - b.orderIdx));

  if (!candidateSessions.length) {
    return {
      ok: true,
      workout: null,
      pendingIncompleteWorkout: pendingIncompleteWorkout,
      message: pendingIncompleteWorkout
        ? `Найдена незаполненная тренировка ${pendingIncompleteWorkout.split} (${pendingIncompleteWorkout.factDate})`
        : 'Все запланированные тренировки выполнены!'
    };
  }

  const chosenSession = candidateSessions[0];

  return {
    ok: true,
    workout: {
      planDate: chosenSession.planDate,
      split: chosenSession.split,
      todayDate: todayStr,
      exercises: chosenSession.exercises
    },
    pendingIncompleteWorkout: pendingIncompleteWorkout
  };
}

function normalizeSplitKey(val) {
  return String(val || '').trim().toLowerCase().replace(/^тренировка\s+/, '');
}

function saveWorkoutFact(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(WORKOUT_SHEET_NAME);
  if (!sheet) {
    return { ok: false, error: 'Лист Тренировки не найден' };
  }

  const rawFactDate = payload.factDate || new Date();
  const dateToWrite = parseInputDateToDateObject(rawFactDate);
  const formattedFactDate = formatDateDDMMYYYY(dateToWrite);
  const updates = Array.isArray(payload.updates) ? payload.updates : [];

  const lastRow = sheet.getLastRow();
  const rows = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 4).getValues() : [];

  let updatedCount = 0;

  updates.forEach(item => {
    const isUpdate = Boolean(item.isUpdate || payload.isUpdate);
    let r = Number(item.rowIndex);
    const targetSplitKey = normalizeSplitKey(item.split || payload.split || '');
    const targetExercise = String(item.exercise || '').trim();
    const lookupDateStr = isUpdate
      ? formatDateDDMMYYYY(item.originalFactDate || item.factDate || payload.factDate)
      : formatDateDDMMYYYY(item.factDate || payload.factDate);

    if (isUpdate || !r || r < 2 || r > lastRow) {
      r = 0;
      for (let i = 0; i < rows.length; i++) {
        const rowFactDate = formatDateDDMMYYYY(rows[i][1]);
        const rowSplitKey = normalizeSplitKey(rows[i][2]);
        const rowEx = String(rows[i][3] || '').trim();
        const splitMatches = !targetSplitKey || rowSplitKey === targetSplitKey;
        const dateMatches = !lookupDateStr || rowFactDate === lookupDateStr;
        if (rowEx === targetExercise && splitMatches && dateMatches) {
          r = i + 2;
          break;
        }
      }
      if (!r && lookupDateStr) {
        for (let i = 0; i < rows.length; i++) {
          const rowFactDate = formatDateDDMMYYYY(rows[i][1]);
          const rowEx = String(rows[i][3] || '').trim();
          if (rowEx === targetExercise && rowFactDate === lookupDateStr) {
            r = i + 2;
            break;
          }
        }
      }
    }

    if (!r || r < 2 || r > lastRow) return;

    sheet.getRange(r, 2).setValue(dateToWrite);
    sheet.getRange(r, 9, 1, 3).setValues([[
      item.factSet1 === '' || item.factSet1 === undefined ? '' : Number(item.factSet1),
      item.factSet2 === '' || item.factSet2 === undefined ? '' : Number(item.factSet2),
      item.factSet3 === '' || item.factSet3 === undefined ? '' : Number(item.factSet3)
    ]]);
    sheet.getRange(r, 12).setValue(
      item.rir === '' || item.rir === undefined ? '' : Number(item.rir)
    );
    updatedCount++;
  });

  SpreadsheetApp.flush();
  return { ok: true, savedCount: updatedCount, factDate: formattedFactDate };
}

function getAnalyticsData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const chartsSheet = ss.getSheetByName(CHARTS_DATA_SHEET_NAME);
  if (!chartsSheet) {
    return { ok: false, error: 'Лист Данные_графиков не найден' };
  }

  const lastRow = chartsSheet.getLastRow();
  const lastCol = chartsSheet.getLastColumn();
  if (lastRow < 2 || lastCol < 11) {
    return { ok: true, splits: [], exercises: [] };
  }

  const exerciseSplitMap = {};
  const splitOrder = [];

  function registerSplit(splitName) {
    const cleanSplit = String(splitName || '').trim();
    if (cleanSplit && splitOrder.indexOf(cleanSplit) === -1) {
      splitOrder.push(cleanSplit);
    }
    return cleanSplit;
  }

  const strategySheet = ss.getSheetByName(STRATEGY_SHEET_NAME);
  if (strategySheet && strategySheet.getLastRow() >= 2) {
    const stratRows = strategySheet.getRange(2, 1, strategySheet.getLastRow() - 1, 2).getValues();
    stratRows.forEach(r => {
      const exName = String(r[0] || '').trim();
      const spName = registerSplit(r[1]);
      if (exName && spName && !exerciseSplitMap[exName]) {
        exerciseSplitMap[exName] = spName;
      }
    });
  }

  const workoutSheet = ss.getSheetByName(WORKOUT_SHEET_NAME);
  const exerciseOrderFromWorkout = [];
  if (workoutSheet && workoutSheet.getLastRow() >= 2) {
    const wRows = workoutSheet.getRange(2, 3, workoutSheet.getLastRow() - 1, 2).getValues();
    wRows.forEach(r => {
      const spName = registerSplit(r[0]);
      const exName = String(r[1] || '').trim();
      if (exName && exerciseOrderFromWorkout.indexOf(exName) === -1) {
        exerciseOrderFromWorkout.push(exName);
      }
      if (exName && spName && !exerciseSplitMap[exName]) {
        exerciseSplitMap[exName] = spName;
      }
    });
  }

  const allData = chartsSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headerRow = allData[0] || [];
  const exercises = [];

  for (let startCol = 0; startCol + 10 < lastCol; startCol += 13) {
    const col0Header = String(headerRow[startCol] || '').trim();
    const col1Header = String(headerRow[startCol + 1] || '').trim();
    if (!col0Header && !col1Header) continue;

    const exIndex = Math.floor(startCol / 13);
    const exerciseName =
      exerciseOrderFromWorkout[exIndex] ||
      Object.keys(exerciseSplitMap)[exIndex] ||
      `Упражнение ${exIndex + 1}`;
    const splitName = exerciseSplitMap[exerciseName] || 'Без сплита';
    registerSplit(splitName);

    const points = [];
    for (let r = 1; r < allData.length; r++) {
      const row = allData[r];
      const dateRaw = row[startCol];
      const planWeight = parseNumOrNull(row[startCol + 1]);
      const corrEqWeight = parseNumOrNull(row[startCol + 9]);
      const factEqWeight = parseNumOrNull(row[startCol + 10]);

      const dateStr = formatDateDDMMYYYY(dateRaw);
      const hasAnyValue =
        planWeight !== null || corrEqWeight !== null || factEqWeight !== null;

      if (!dateStr && !hasAnyValue) continue;

      points.push({
        date: dateStr,
        planWeight: planWeight,
        corrEqWeight: corrEqWeight,
        factEqWeight: factEqWeight,
        planReps: parseNumOrNull(row[startCol + 2]),
        corrWeight: parseNumOrNull(row[startCol + 3]),
        corrReps: parseNumOrNull(row[startCol + 4]),
        factSet1: parseNumOrNull(row[startCol + 5]),
        factSet2: parseNumOrNull(row[startCol + 6]),
        factSet3: parseNumOrNull(row[startCol + 7]),
        rir: parseNumOrNull(row[startCol + 8]),
        diffPct: row[startCol + 11] === '' ? null : row[startCol + 11]
      });
    }

    exercises.push({
      id: `ex_${exIndex}`,
      exercise: exerciseName,
      split: splitName,
      points: points
    });
  }

  return {
    ok: true,
    splits: splitOrder,
    exercises: exercises
  };
}

function parseNumOrNull(val) {
  if (val === '' || val === null || val === undefined) return null;
  if (typeof val === 'number') return isNaN(val) ? null : val;
  const normalized = String(val).replace(',', '.').replace('%', '').trim();
  if (!normalized) return null;
  const num = Number(normalized);
  return isNaN(num) ? null : num;
}

function parseInputDateToDateObject(val) {
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return val;
  }
  const str = String(val || '').trim();
  const ddmmyyyy = str.match(/^(\d{2})\.(\d{2})\.(\d{4})$/);
  if (ddmmyyyy) {
    const day = Number(ddmmyyyy[1]);
    const month = Number(ddmmyyyy[2]) - 1;
    const year = Number(ddmmyyyy[3]);
    return new Date(year, month, day);
  }
  const yyyymmdd = str.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (yyyymmdd) {
    return new Date(Number(yyyymmdd[1]), Number(yyyymmdd[2]) - 1, Number(yyyymmdd[3]));
  }
  const parsed = new Date(str);
  return isNaN(parsed.getTime()) ? new Date() : parsed;
}

function formatDateDDMMYYYY(val) {
  if (val === '' || val === null || val === undefined) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'dd.MM.yyyy');
  }
  const str = String(val).trim();
  const ddmmyyyy = str.match(/^(\d{2})\.(\d{2})\.(\d{4})$/);
  if (ddmmyyyy) return str;
  const yyyymmdd = str.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (yyyymmdd) return `${yyyymmdd[3]}.${yyyymmdd[2]}.${yyyymmdd[1]}`;
  return str;
}

function formatDateKey(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
