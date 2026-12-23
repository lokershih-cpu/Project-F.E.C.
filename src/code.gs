const SPREADSHEET_ID = '1X7Xg9NKfX47HxUGssOB30jUzbnMO116F9eKitjIirhU';
const SCHEDULE_SHEET_NAME = 'Schedules';
const PROFILE_SHEET_NAME = 'Profiles';
const GAME_SHEET_NAME = 'GameScores';
const GAME_MODE_SHEET_NAME = 'GameScores_ByMode';

const SCHEDULE_HEADERS = [
  'id', 'title', 'category', 'dayOfWeek', 'startTime', 'endTime', 'hourlyRate', 'location', 'ownerId'
];
const PROFILE_HEADERS = ['ownerId', 'passwordHash'];
const GAME_HEADERS = ['ownerId', 'bestScore', 'updatedAt'];
const GAME_MODE_HEADERS = ['ownerId', 'modeKey', 'bestScore', 'updatedAt'];

const VALID_GAME_MODES = ['frog', 'reflex', 'flip', 'calc', 's67'];

function getSs_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

/**
 * 依網址參數渲染三個獨立 HTML 頁面之一，並注入完整部署網址 baseUrl：
 * 預設 ScheduleView | ?page=worklog -> WorkLogView | ?page=game -> MiniGame
 */
function doGet(e) {
  const page = (e && e.parameter && e.parameter.page)
    ? String(e.parameter.page).trim().toLowerCase()
    : 'schedule';

  let fileName = 'ScheduleView';
  let pageTitle = 'CampusFlow - 奶蛙・奶蛋・奶雞 個人課表與打工排程管理';

  if (page === 'worklog') {
    fileName = 'WorkLogView';
    pageTitle = 'CampusFlow - 奶蛙・奶蛋・奶雞 個人打工工時與班表明細';
  } else if (page === 'game') {
    fileName = 'MiniGame';
    pageTitle = 'CampusFlow - 奶蛙・奶蛋・奶雞 小遊戲中心與分模式排行榜';
  }

  const tpl = HtmlService.createTemplateFromFile(fileName);
  tpl.baseUrl = ScriptApp.getService().getUrl();

  return tpl.evaluate()
    .setTitle(pageTitle)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function hashPassword_(ownerId, rawPassword) {
  const input = `${String(ownerId || '').trim().toLowerCase()}::${String(rawPassword || '')}`;
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, input, Utilities.Charset.UTF_8);
  return bytes.map(b => {
    const v = (b < 0) ? b + 256 : b;
    return v.toString(16).padStart(2, '0');
  }).join('');
}

function verifyOrRegisterOwner_(ownerId, rawPassword) {
  const cleanId = String(ownerId || '').trim().toLowerCase();
  const pwd = String(rawPassword || '');

  if (!cleanId) {
    return { ok: false, message: '請先輸入個人代號或學號' };
  }
  if (!pwd || pwd.length < 4) {
    return { ok: false, message: '請輸入至少 4 位數的管理表密碼' };
  }

  const ss = getSs_();
  const profileSheet = ensureSheetWithHeaders_(ss, PROFILE_SHEET_NAME, PROFILE_HEADERS);
  const profiles = readRowsAsObjects_(profileSheet);
  const targetHash = hashPassword_(cleanId, pwd);

  const existing = profiles.find(p => String(p.ownerId || '').trim().toLowerCase() === cleanId);
  if (!existing) {
    profileSheet.appendRow([cleanId, targetHash]);
    return { ok: true, ownerId: cleanId, isNew: true, message: `已建立「${cleanId}」的密碼保護管理表` };
  }

  if (String(existing.passwordHash || '') !== targetHash) {
    return { ok: false, ownerId: cleanId, message: '管理表密碼錯誤，請重新輸入' };
  }

  return { ok: true, ownerId: cleanId, isNew: false, message: '身分驗證成功' };
}

function getScheduleData(filterCategory, filterDay, keyword, ownerId, rawPassword) {
  const auth = verifyOrRegisterOwner_(ownerId, rawPassword);
  if (!auth.ok) {
    return {
      ok: false,
      authRequired: true,
      message: auth.message,
      ownerId: String(ownerId || '').trim().toLowerCase(),
      items: [],
      summary: { totalCount: 0, workCount: 0, totalWorkHours: 0, totalEstPay: 0 }
    };
  }

  const cleanOwner = auth.ownerId;
  const ss = getSs_();
  const sheet = ensureSheetWithHeaders_(ss, SCHEDULE_SHEET_NAME, SCHEDULE_HEADERS);

  const myRows = readRowsAsObjects_(sheet).filter(
    r => String(r.ownerId || '').trim().toLowerCase() === cleanOwner
  );

  const items = myRows.map(r => {
    const startTime = normalizeTime_(r.startTime);
    const endTime = normalizeTime_(r.endTime);
    const category = String(r.category || '課表');
    const hourlyRate = Number(r.hourlyRate || 0);
    const diffMins = Math.max(0, toMinutes_(endTime) - toMinutes_(startTime));
    const hours = Number((diffMins / 60).toFixed(2));
    const estPay = (category === '打工' && hourlyRate > 0) ? Math.round(hours * hourlyRate) : 0;

    return {
      id: String(r.id || ''),
      title: String(r.title || ''),
      category: category,
      dayOfWeek: String(r.dayOfWeek || '1'),
      startTime: startTime,
      endTime: endTime,
      hourlyRate: hourlyRate,
      location: String(r.location || ''),
      hours: hours,
      estPay: estPay
    };
  });

  const workItems = items.filter(item => item.category === '打工');
  const totalWorkHours = Number(workItems.reduce((sum, item) => sum + item.hours, 0).toFixed(2));
  const totalEstPay = workItems.reduce((sum, item) => sum + item.estPay, 0);

  const kw = String(keyword || '').trim().toLowerCase();
  const filtered = items.filter(item => {
    const matchCat = (!filterCategory || filterCategory === 'ALL') || item.category === filterCategory;
    const matchDay = (!filterDay || filterDay === 'ALL') || item.dayOfWeek === String(filterDay);
    const matchKw = !kw ||
      item.title.toLowerCase().includes(kw) ||
      item.location.toLowerCase().includes(kw);
    return matchCat && matchDay && matchKw;
  });

  return {
    ok: true,
    ownerId: cleanOwner,
    items: filtered,
    summary: {
      totalCount: items.length,
      workCount: workItems.length,
      totalWorkHours: totalWorkHours,
      totalEstPay: totalEstPay
    }
  };
}

function createSchedule(payload, ownerId, rawPassword) {
  const auth = verifyOrRegisterOwner_(ownerId, rawPassword);
  if (!auth.ok) return { ok: false, message: auth.message };

  if (!payload || !String(payload.title || '').trim()) {
    return { ok: false, message: '請輸入名稱' };
  }

  const startStr = normalizeTime_(payload.startTime);
  const endStr = normalizeTime_(payload.endTime);
  if (toMinutes_(endStr) <= toMinutes_(startStr)) {
    return { ok: false, message: '結束時間必須晚於開始時間' };
  }

  const dayStr = String(payload.dayOfWeek || '1');
  const cleanOwner = auth.ownerId;
  const ss = getSs_();
  const sheet = ensureSheetWithHeaders_(ss, SCHEDULE_SHEET_NAME, SCHEDULE_HEADERS);

  const myExisting = readRowsAsObjects_(sheet).filter(
    item => String(item.ownerId || '').trim().toLowerCase() === cleanOwner
  );

  const conflict = myExisting.find(item => {
    const itemStart = normalizeTime_(item.startTime);
    const itemEnd = normalizeTime_(item.endTime);
    return String(item.dayOfWeek) === dayStr && isTimeOverlap_(itemStart, itemEnd, startStr, endStr);
  });

  if (conflict && !payload.forceSave) {
    return {
      ok: false,
      isConflict: true,
      message: `與你自己的「${conflict.title}」（${normalizeTime_(conflict.startTime)} - ${normalizeTime_(conflict.endTime)}）時段重疊`
    };
  }

  const id = 'SCH-' + Utilities.getUuid().slice(0, 8);
  sheet.appendRow([
    id,
    String(payload.title).trim(),
    String(payload.category || '課表'),
    dayStr,
    startStr,
    endStr,
    Number(payload.hourlyRate || 0),
    String(payload.location || '').trim(),
    cleanOwner
  ]);

  return { ok: true, id: id, message: `已新增至「${cleanOwner}」的管理表` };
}

function updateSchedule(payload, ownerId, rawPassword) {
  const auth = verifyOrRegisterOwner_(ownerId, rawPassword);
  if (!auth.ok) return { ok: false, message: auth.message };

  if (!payload || !payload.id) return { ok: false, message: '缺少資料 ID' };
  if (!String(payload.title || '').trim()) return { ok: false, message: '名稱不可為空' };

  const startStr = normalizeTime_(payload.startTime);
  const endStr = normalizeTime_(payload.endTime);
  if (toMinutes_(endStr) <= toMinutes_(startStr)) {
    return { ok: false, message: '結束時間必須晚於開始時間' };
  }

  const dayStr = String(payload.dayOfWeek || '1');
  const cleanOwner = auth.ownerId;
  const ss = getSs_();
  const sheet = ensureSheetWithHeaders_(ss, SCHEDULE_SHEET_NAME, SCHEDULE_HEADERS);
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  const ownerColIdx = headers.indexOf('ownerId');

  const rowIdx = findRowIndexById_(data, payload.id);
  if (rowIdx === -1) return { ok: false, message: '找不到指定的資料' };

  const rowOwner = (ownerColIdx !== -1)
    ? String(data[rowIdx][ownerColIdx] || '').trim().toLowerCase()
    : '';
  if (rowOwner && rowOwner !== cleanOwner) {
    return { ok: false, message: '只能修改自己管理表中的資料' };
  }

  const myOtherItems = readRowsAsObjects_(sheet).filter(
    item => String(item.id) !== String(payload.id) &&
      String(item.ownerId || '').trim().toLowerCase() === cleanOwner
  );

  const conflict = myOtherItems.find(item => {
    const itemStart = normalizeTime_(item.startTime);
    const itemEnd = normalizeTime_(item.endTime);
    return String(item.dayOfWeek) === dayStr && isTimeOverlap_(itemStart, itemEnd, startStr, endStr);
  });

  if (conflict && !payload.forceSave) {
    return {
      ok: false,
      isConflict: true,
      message: `修改後將與你自己的「${conflict.title}」（${normalizeTime_(conflict.startTime)} - ${normalizeTime_(conflict.endTime)}）重疊`
    };
  }

  const sheetRowNum = rowIdx + 1;
  sheet.getRange(sheetRowNum, 2, 1, 7).setValues([[
    String(payload.title).trim(),
    String(payload.category || '課表'),
    dayStr,
    startStr,
    endStr,
    Number(payload.hourlyRate || 0),
    String(payload.location || '').trim()
  ]]);
  if (ownerColIdx !== -1) {
    sheet.getRange(sheetRowNum, ownerColIdx + 1).setValue(cleanOwner);
  }

  return { ok: true, message: '資料已更新' };
}

function deleteSchedule(id, ownerId, rawPassword) {
  const auth = verifyOrRegisterOwner_(ownerId, rawPassword);
  if (!auth.ok) return { ok: false, message: auth.message };
  if (!id) return { ok: false, message: '缺少資料 ID' };

  const cleanOwner = auth.ownerId;
  const ss = getSs_();
  const sheet = ensureSheetWithHeaders_(ss, SCHEDULE_SHEET_NAME, SCHEDULE_HEADERS);
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  const ownerColIdx = headers.indexOf('ownerId');

  const rowIdx = findRowIndexById_(data, id);
  if (rowIdx === -1) return { ok: false, message: '找不到指定的資料' };

  const rowOwner = (ownerColIdx !== -1)
    ? String(data[rowIdx][ownerColIdx] || '').trim().toLowerCase()
    : '';
  if (rowOwner && rowOwner !== cleanOwner) {
    return { ok: false, message: '只能刪除自己管理表中的資料' };
  }

  sheet.deleteRow(rowIdx + 1);
  return { ok: true, message: '資料已刪除' };
}

/* ================= 小遊戲分模式排行榜 CRUD ================= */

function normalizeGameMode_(modeKey) {
  const m = String(modeKey || 'ALL').trim().toLowerCase();
  if (m === 'all') return 'ALL';
  return VALID_GAME_MODES.indexOf(m) !== -1 ? m : 'frog';
}

/**
 * [Game Read] 讀取指定模式（或 ALL 總榜）的前 10 名排行榜與個人最高分
 */
function getGameLeaderboard(ownerId, modeKey) {
  const cleanMode = normalizeGameMode_(modeKey);
  const cleanOwner = String(ownerId || '').trim().toLowerCase();
  const ss = getSs_();
  const modeSheet = ensureSheetWithHeaders_(ss, GAME_MODE_SHEET_NAME, GAME_MODE_HEADERS);
  const modeRows = readRowsAsObjects_(modeSheet);

  let ranked = [];

  if (cleanMode === 'ALL') {
    // 總榜：加總每位玩家在各模式的最高分（若尚未寫入分模式表，則回退讀取舊 GameScores）
    const sumMap = {};
    modeRows.forEach(r => {
      const uid = String(r.ownerId || '').trim().toLowerCase();
      const sc = Number(r.bestScore || 0);
      if (!uid || sc <= 0) return;
      if (!sumMap[uid]) {
        sumMap[uid] = { ownerId: uid, bestScore: 0, updatedAt: String(r.updatedAt || '') };
      }
      sumMap[uid].bestScore += sc;
      if (String(r.updatedAt || '') > sumMap[uid].updatedAt) {
        sumMap[uid].updatedAt = String(r.updatedAt || '');
      }
    });

    if (Object.keys(sumMap).length === 0) {
      const legacySheet = ensureSheetWithHeaders_(ss, GAME_SHEET_NAME, GAME_HEADERS);
      readRowsAsObjects_(legacySheet).forEach(r => {
        const uid = String(r.ownerId || '').trim().toLowerCase();
        const sc = Number(r.bestScore || 0);
        if (uid && sc > 0) {
          sumMap[uid] = { ownerId: uid, bestScore: sc, updatedAt: String(r.updatedAt || '') };
        }
      });
    }

    ranked = Object.values(sumMap).sort((a, b) => b.bestScore - a.bestScore);
  } else {
    ranked = modeRows
      .filter(r => String(r.modeKey || '').trim().toLowerCase() === cleanMode)
      .map(r => ({
        ownerId: String(r.ownerId || '').trim().toLowerCase(),
        bestScore: Number(r.bestScore || 0),
        updatedAt: String(r.updatedAt || '')
      }))
      .filter(r => r.ownerId && r.bestScore > 0)
      .sort((a, b) => b.bestScore - a.bestScore);
  }

  const myRec = ranked.find(r => r.ownerId === cleanOwner);

  return {
    ok: true,
    modeKey: cleanMode,
    myBest: myRec ? myRec.bestScore : 0,
    top10: ranked.slice(0, 10)
  };
}

/**
 * [Game Create/Update] 驗證密碼後儲存或更新該使用者在指定小遊戲模式的最高分
 */
function saveGameScore(score, ownerId, rawPassword, modeKey) {
  const auth = verifyOrRegisterOwner_(ownerId, rawPassword);
  if (!auth.ok) return { ok: false, message: auth.message };

  const cleanMode = normalizeGameMode_(modeKey === 'ALL' ? 'frog' : modeKey);
  const numScore = Math.max(0, Math.floor(Number(score || 0)));
  const cleanOwner = auth.ownerId;
  const ss = getSs_();
  const sheet = ensureSheetWithHeaders_(ss, GAME_MODE_SHEET_NAME, GAME_MODE_HEADERS);
  const data = sheet.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');

  let foundRowNum = -1;
  let prevBest = 0;

  for (let i = 1; i < data.length; i++) {
    const rowUser = String(data[i][0] || '').trim().toLowerCase();
    const rowMode = String(data[i][1] || '').trim().toLowerCase();
    if (rowUser === cleanOwner && rowMode === cleanMode) {
      foundRowNum = i + 1;
      prevBest = Number(data[i][2] || 0);
      break;
    }
  }

  if (foundRowNum === -1) {
    sheet.appendRow([cleanOwner, cleanMode, numScore, nowStr]);
    syncLegacyTotalScore_(ss, cleanOwner, nowStr);
    return { ok: true, isNewRecord: true, bestScore: numScore, message: `已建立「${cleanOwner}」此模式最高分：${numScore} 分！` };
  }

  if (numScore > prevBest) {
    sheet.getRange(foundRowNum, 3, 1, 2).setValues([[numScore, nowStr]]);
    syncLegacyTotalScore_(ss, cleanOwner, nowStr);
    return { ok: true, isNewRecord: true, bestScore: numScore, message: `恭喜打破此模式個人紀錄！新最高分：${numScore} 分` };
  }

  return { ok: true, isNewRecord: false, bestScore: prevBest, message: `本局得分 ${numScore} 分（此模式最高 ${prevBest} 分）` };
}

function syncLegacyTotalScore_(ss, cleanOwner, nowStr) {
  const modeSheet = ensureSheetWithHeaders_(ss, GAME_MODE_SHEET_NAME, GAME_MODE_HEADERS);
  const total = readRowsAsObjects_(modeSheet)
    .filter(r => String(r.ownerId || '').trim().toLowerCase() === cleanOwner)
    .reduce((acc, r) => acc + Number(r.bestScore || 0), 0);

  const legacySheet = ensureSheetWithHeaders_(ss, GAME_SHEET_NAME, GAME_HEADERS);
  const data = legacySheet.getDataRange().getValues();
  const rowIdx = findRowIndexById_(data, cleanOwner);
  if (rowIdx === -1) {
    legacySheet.appendRow([cleanOwner, total, nowStr]);
  } else {
    legacySheet.getRange(rowIdx + 1, 2, 1, 2).setValues([[total, nowStr]]);
  }
}

/* ================= 內部輔助函式 ================= */

function ensureSheetWithHeaders_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  }
  return sheet;
}

function findRowIndexById_(values, targetId) {
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim().toLowerCase() === String(targetId).trim().toLowerCase()) {
      return i;
    }
  }
  return -1;
}

function readRowsAsObjects_(sheet) {
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(h => String(h).trim());
  return values.slice(1)
    .filter(row => row.some(cell => String(cell).trim() !== ''))
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => {
        obj[h] = row[i];
      });
      return obj;
    });
}

function isTimeOverlap_(startA, endA, startB, endB) {
  return toMinutes_(startA) < toMinutes_(endB) && toMinutes_(startB) < toMinutes_(endA);
}

function toMinutes_(hhmm) {
  const str = normalizeTime_(hhmm);
  const parts = str.split(':');
  return Number(parts[0] || 0) * 60 + Number(parts[1] || 0);
}

function normalizeTime_(val) {
  if (!val && val !== 0) return '00:00';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'HH:mm');
  }
  const match = String(val).trim().match(/^(\d{1,2}):(\d{2})/);
  if (match) {
    return `${String(Number(match[1])).padStart(2, '0')}:${match[2]}`;
  }
  return '00:00';
}
