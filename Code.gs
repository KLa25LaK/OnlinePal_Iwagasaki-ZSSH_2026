/**
 * =====================================================================
 *  ONLINE PAL — Google Apps Script 後端 (Code.gs)
 *  日本岩ヶ崎高校 × 基隆市立中山高中 非同步交流專用
 *  支援：正式 15 人交流區 (OP_*) ＋ 兩位老師獨立雙人測試區 (SB_*)
 * =====================================================================
 */

const MEDIA_FOLDER_NAME = 'ONLINEPAL_Iwagasaki_ZSSH_Media';

const SHEETS = {
  SETTINGS: 'OP_Settings',
  USERS: 'OP_Users',
  INTROS: 'OP_Intros',
  ROUNDS: 'OP_Rounds',
  POSTS: 'OP_Posts',
  COMMENTS: 'OP_Comments',
  STAMPS: 'OP_Stamps',
  PASSPORTS: 'OP_Passports'
};

const SANDBOX_SHEETS = {
  SETTINGS: 'SB_Settings',
  USERS: 'SB_Users',
  INTROS: 'SB_Intros',
  ROUNDS: 'SB_Rounds',
  POSTS: 'SB_Posts',
  COMMENTS: 'SB_Comments',
  STAMPS: 'SB_Stamps',
  PASSPORTS: 'SB_Passports'
};

let ACTIVE_SHEETS = SHEETS;

function doGet() {
  return jsonOut({ ok: true, service: 'ONLINE PAL API (Iwagasaki × ZSSH)' });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action || '';
    const isSandbox = !!body.sandbox;
    ACTIVE_SHEETS = SHEETS;
    ensureSetup();

    if (action === 'publicRoster' && !isSandbox) {
      return jsonOut({ ok: true, state: buildPublicState() });
    }

    if (action === 'login' && !isSandbox) {
      const user = authenticate(body.uid, body.pin);
      if (!user) return jsonOut({ error: 'PIN 碼錯誤 / Invalid PIN' });
      return jsonOut({ ok: true, user: stripPin(user, false) });
    }

    // 永遠先以正式 OP_Users 驗證真實身分
    const realMe = authenticate(body.uid, body.pin);
    if (!realMe) return jsonOut({ error: '身分驗證失敗，請重新登入 / Unauthorized' });

    let me = realMe;
    if (isSandbox) {
      // 老師專屬雙人測試區：僅限老師進入，資料完全隔離於 SB_* 分頁，絕不動到正式 OP_*！
      requireTeacher(realMe);
      ACTIVE_SHEETS = SANDBOX_SHEETS;
      ensureSandboxSetup();
      const sbUsers = readUsers();
      const asRole = body.asRole === 'teacher' ? 'teacher' : 'student';
      const mappedId = asRole === 'teacher'
        ? realMe.id
        : (realMe.team === 'JP' ? 'SB_JP' : 'SB_TW');
      me = sbUsers.find((u) => u.id === mappedId) || realMe;
    }

    if (action === 'bootstrap') {
      return jsonOut({ ok: true, state: buildFullState(me), me: stripPin(me, false) });
    }

    if (action === 'getPhotoData') {
      return jsonOut({ ok: true, map: handleGetPhotoData(body.fileIds || []) });
    }

    // 寫入動作全部加鎖，避免多人同時上傳互蓋
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      switch (action) {
        case 'saveIntro':
          return jsonOut({ ok: true, intro: handleSaveIntro(me, body.item) });
        case 'savePost':
          return jsonOut({ ok: true, post: handleSavePost(me, body.item) });
        case 'deletePost':
          handleDeletePost(me, body.postId);
          return jsonOut({ ok: true });
        case 'addComment':
          handleAddComment(me, body.comment);
          return jsonOut({ ok: true });
        case 'toggleStamp':
          handleToggleStamp(me, body.targetId, body.stamp);
          return jsonOut({ ok: true });
        case 'stampPassport':
          handleStampPassport(me, body.comment, body.passport);
          return jsonOut({ ok: true });
        case 'revealMatch':
          handleRevealMatch(me, body.roundNo);
          return jsonOut({ ok: true });
        case 'claimLetter':
          return jsonOut({ ok: true, assignment: handleClaimLetter(me, body.roundNo, body.targetPostId, body.threadNo, body.side, body.twGroup) });
        case 'startNextRound':
          requireTeacher(realMe);
          handleStartNextRound(body.round, body.scheduleMode);
          return jsonOut({ ok: true });
        case 'saveSettings':
          requireTeacher(realMe);
          saveSettingsObj(body.settings);
          return jsonOut({ ok: true });
        case 'unlockStudents':
          requireTeacher(realMe);
          return jsonOut({ ok: true, unlocked: handleUnlockSchoolLogins(realMe) });
        case 'saveRoster':
          requireTeacher(realMe);
          handleSaveRoster(me, body.users, body.settings);
          return jsonOut({ ok: true });
        case 'resetSandbox':
          if (!isSandbox) throw new Error('僅限測試區執行 / Sandbox only');
          requireTeacher(realMe);
          handleResetSandbox();
          return jsonOut({ ok: true });
        default:
          return jsonOut({ error: 'Unknown action: ' + action });
      }
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return jsonOut({ error: String(err && err.message ? err.message : err) });
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function requireTeacher(me) {
  if (!me || me.role !== 'teacher') {
    throw new Error('只有老師可以執行此操作 / Teacher only');
  }
}

/* ==================== 自動初始化試算表與雲端資料夾 ==================== */
function ensureSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(SHEETS.SETTINGS) && ss.getSheetByName(SHEETS.USERS)) return;
  setupDatabase();
}

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const ensureSheet = (name, headers) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(headers);
      sh.setFrozenRows(1);
    }
    return sh;
  };

  const shSet = ensureSheet(SHEETS.SETTINGS, ['key', 'value']);
  if (shSet.getLastRow() <= 1) {
    const defaultSettings = {
      siteTitle: 'ONLINEPAL',
      schoolTW: { zh: '基隆市立中山高中', en: 'Keelung Zhongshan High School (ZSSH)', ja: '基隆市立中山高校' },
      schoolJP: { zh: '日本岩ヶ崎高校', en: 'Iwagasaki High School', ja: '岩ヶ崎高校' },
      dates: {
        WARMUP_START: '2026-12-14',
        PASSPORT_START: '2026-12-17',
        RELAY_START: '2026-12-14',
        MEETUP_JAN: '2027-01-22',
        MEETUP_FEB: '2027-02-19',
        MEETUP_FINAL: '2027-03-17'
      },
      scheduleMode: 'mon_thu',
      paused: false,
      currentRound: 0
    };
    shSet.appendRow(['settings_json', JSON.stringify(defaultSettings)]);
  }

  const shUsers = ensureSheet(SHEETS.USERS, ['id', 'name', 'team', 'role', 'avatar', 'pin', 'interests_json', 'active']);
  if (shUsers.getLastRow() <= 1) {
    // 15 位正式參與學生（台灣中山 A組 TW01~TW05、B組 TW06~TW10 + 日本岩ヶ崎 JP01~JP05）＋ 2 位老師
    const seedUsers = [
      ['TW01', '周沚褕', 'TW', 'student', '01', '6586', '[]', true],
      ['TW02', '吳沛儒', 'TW', 'student', '02', '9959', '[]', true],
      ['TW03', '戴開妍', 'TW', 'student', '03', '2256', '[]', true],
      ['TW04', '黃伃岑', 'TW', 'student', '04', '2149', '[]', true],
      ['TW05', '郭芃輝', 'TW', 'student', '05', '2047', '[]', true],
      ['TW06', '沈怡婕', 'TW', 'student', '06', '5348', '[]', true],
      ['TW07', '陳韡妮', 'TW', 'student', '07', '6327', '[]', true],
      ['TW08', '簡瑞伶', 'TW', 'student', '08', '4244', '[]', true],
      ['TW09', '徐筱媗', 'TW', 'student', '09', '6721', '[]', true],
      ['TW10', '張翊岑', 'TW', 'student', '10', '6597', '[]', true],
      ['JP01', 'Sakurako Hoshino', 'JP', 'student', '01', '5285', '[]', true],
      ['JP02', 'Sara Ichikawa', 'JP', 'student', '02', '6653', '[]', true],
      ['JP03', 'Miku 実久', 'JP', 'student', '03', '7930', '[]', true],
      ['JP04', 'Kotoha 琴羽', 'JP', 'student', '04', '2030', '[]', true],
      ['JP05', 'Eika 瑛香', 'JP', 'student', '05', '2557', '[]', true],
      ['TEACHER_TW', 'Ms Chen', 'TW', 'teacher', 'TW', '9001', '[]', true],
      ['TEACHER_JP', 'Mr. Morishita', 'JP', 'teacher', 'JP', '9002', '[]', true]
    ];
    seedUsers.forEach((r) => shUsers.appendRow(r));
  }

  ensureSheet(SHEETS.INTROS, ['id', 'userId', 'json', 'updatedAt']);
  ensureSheet(SHEETS.ROUNDS, ['roundNo', 'json']);
  ensureSheet(SHEETS.POSTS, ['id', 'kind', 'roundNo', 'userId', 'json', 'createdAt']);
  ensureSheet(SHEETS.COMMENTS, ['id', 'targetId', 'userId', 'text', 'createdAt']);
  ensureSheet(SHEETS.STAMPS, ['targetId', 'stamp', 'userId']);
  ensureSheet(SHEETS.PASSPORTS, ['viewerId', 'targetUserId', 'stampedAt']);

  // 預先建立媒體資料夾
  getMediaFolder();
}

/* ==================== 兩位老師獨立測試區 (SB_*) 初始化與重設 ==================== */
function ensureSandboxSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ensureSheet = (name, headers) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(headers);
      sh.setFrozenRows(1);
    }
    return sh;
  };

  const shSet = ensureSheet(SANDBOX_SHEETS.SETTINGS, ['key', 'value']);
  if (shSet.getLastRow() <= 1) {
    const sbSettings = {
      siteTitle: 'ONLINE PAL',
      schoolTW: { zh: '基隆市立中山高中', en: 'Keelung Zhongshan High School (ZSSH)', ja: '基隆市立中山高校' },
      schoolJP: { zh: '日本岩ヶ崎高校', en: 'Iwagasaki High School', ja: '岩ヶ崎高校' },
      dates: {
        WARMUP_START: '2026-12-14',
        PASSPORT_START: '2026-12-17',
        RELAY_START: '2026-12-14',
        MEETUP_JAN: '2027-01-22',
        MEETUP_FEB: '2027-02-19',
        MEETUP_FINAL: '2027-03-17'
      },
      scheduleMode: 'mon_thu',
      paused: false,
      currentRound: 0
    };
    shSet.appendRow(['settings_json', JSON.stringify(sbSettings)]);
  }

  const shUsers = ensureSheet(SANDBOX_SHEETS.USERS, ['id', 'name', 'team', 'role', 'avatar', 'pin', 'interests_json', 'active']);
  if (shUsers.getLastRow() <= 1) {
    const sbUsers = [
      ['SB_TW', 'Ms Chen (Test)', 'TW', 'student', 'TW', '9001', '[]', true],
      ['SB_JP', 'Mr. Morishita (Test)', 'JP', 'student', 'JP', '9002', '[]', true],
      ['TEACHER_TW', 'Ms Chen', 'TW', 'teacher', 'TW', '9001', '[]', true],
      ['TEACHER_JP', 'Mr. Morishita', 'JP', 'teacher', 'JP', '9002', '[]', true]
    ];
    sbUsers.forEach((r) => shUsers.appendRow(r));
  }

  ensureSheet(SANDBOX_SHEETS.INTROS, ['id', 'userId', 'json', 'updatedAt']);
  ensureSheet(SANDBOX_SHEETS.ROUNDS, ['roundNo', 'json']);
  ensureSheet(SANDBOX_SHEETS.POSTS, ['id', 'kind', 'roundNo', 'userId', 'json', 'createdAt']);
  ensureSheet(SANDBOX_SHEETS.COMMENTS, ['id', 'targetId', 'userId', 'text', 'createdAt']);
  ensureSheet(SANDBOX_SHEETS.STAMPS, ['targetId', 'stamp', 'userId']);
  ensureSheet(SANDBOX_SHEETS.PASSPORTS, ['viewerId', 'targetUserId', 'stampedAt']);
}

function handleResetSandbox() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const clearDataRows = (sheetName) => {
    const sh = ss.getSheetByName(sheetName);
    if (sh && sh.getLastRow() > 1) {
      sh.deleteRows(2, sh.getLastRow() - 1);
    }
  };
  clearDataRows(SANDBOX_SHEETS.INTROS);
  clearDataRows(SANDBOX_SHEETS.ROUNDS);
  clearDataRows(SANDBOX_SHEETS.POSTS);
  clearDataRows(SANDBOX_SHEETS.COMMENTS);
  clearDataRows(SANDBOX_SHEETS.STAMPS);
  clearDataRows(SANDBOX_SHEETS.PASSPORTS);
  const st = readSettings();
  st.currentRound = 0;
  st.paused = false;
  saveSettingsObj(st);
}

function getMediaFolder() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('MEDIA_FOLDER_ID');
  if (savedId) {
    try { return DriveApp.getFolderById(savedId); } catch (_) {}
  }
  const iter = DriveApp.getFoldersByName(MEDIA_FOLDER_NAME);
  const folder = iter.hasNext() ? iter.next() : DriveApp.createFolder(MEDIA_FOLDER_NAME);
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  props.setProperty('MEDIA_FOLDER_ID', folder.getId());
  return folder;
}

/* ==================== 照片與 5 秒內影片上傳／直讀（支援正式版下載影片！） ==================== */
function validateMediaItems(photos, intro) {
  if(!Array.isArray(photos)||!photos.length||photos.length>10)throw new Error('照片＋影片合計必須為 1–10 個 / 1–10 media items required');
  if(intro&&photos.length!==10)throw new Error('自我介紹需要十個照片或短影片片段 / Introduction requires 10 photo or video moments');
  photos.forEach(p=>{
    const video=p.mediaType==='video'||String(p.mime||'').startsWith('video/');
    if(video&&((p.base64&&p.duration==null)||(p.duration!=null&&(!isFinite(Number(p.duration))||Number(p.duration)<=0||Number(p.duration)>5))))throw new Error('每支影片必須在 5 秒以內 / Videos must be 5 seconds or shorter');
  });
}

function processPhotos(photos, prefix) {
  validateMediaItems(photos,false);
  const folder = getMediaFolder();
  return (photos || []).slice(0, 10).map((p, idx) => {
    const isVid = p.mediaType === 'video' || String(p.mime || '').startsWith('video/');
    if (p.base64) {
      const bytes = Utilities.base64Decode(p.base64);
      const mime = p.mime || (isVid ? 'video/mp4' : 'image/jpeg');
      const ext = isVid ? 'mp4' : 'jpg';
      const blob = Utilities.newBlob(bytes, mime, `${prefix}_${Date.now()}_${idx + 1}.${ext}`);
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return {
        fileId: file.getId(),
        duration: isVid ? Number(p.duration)||null : null,
        mediaType: isVid ? 'video' : 'photo',
        mime,
        caption: String(p.caption || '').slice(0, 4000)
      };
    }
    return {
      fileId: p.fileId || '',
      duration: isVid ? Number(p.duration)||null : null,
      mediaType: isVid ? 'video' : 'photo',
      mime: p.mime || (isVid ? 'video/mp4' : 'image/jpeg'),
      url: p.fileId ? '' : (p.url || ''),
      caption: String(p.caption || '').slice(0, 4000)
    };
  });
}

function handleGetPhotoData(fileIds) {
  const out = {};
  (fileIds || []).slice(0, 15).forEach((fid) => {
    if (!fid) return;
    try {
      const file = DriveApp.getFileById(String(fid));
      const blob = file.getBlob();
      const mime = blob.getContentType() || 'image/jpeg';
      out[fid] = `data:${mime};base64,${Utilities.base64Encode(blob.getBytes())}`;
    } catch (_) {}
  });
  return out;
}

/* ==================== 讀取資料工具 ==================== */
function readSettings() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.SETTINGS);
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0] === 'settings_json') {
      try { return JSON.parse(vals[i][1]); } catch (_) {}
    }
  }
  return {};
}

function saveSettingsObj(obj) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.SETTINGS);
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0] === 'settings_json') {
      sh.getRange(i + 1, 2).setValue(JSON.stringify(obj));
      return;
    }
  }
  sh.appendRow(['settings_json', JSON.stringify(obj)]);
}

function readUsers() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.USERS);
  const vals = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    if (!r[0]) continue;
    let interests = [];
    try { interests = JSON.parse(r[6] || '[]'); } catch (_) {}
    out.push({
      id: String(r[0]),
      name: String(r[1] || '').trim(),
      claimed: String(r[1] || '').trim().length > 0,
      active: r[7] === false || String(r[7]).toUpperCase() === 'FALSE' ? false : true,
      team: String(r[2]),
      role: String(r[3]),
      avatar: String(r[4] || '01'),
      pin: String(r[5]),
      interests
    });
  }
  return out;
}

function stripPin(u, keepPin) {
  return {
    id: u.id,
    name: u.name || '',
    claimed: !!u.claimed || (u.name && u.name.trim().length > 0),
    active: u.active !== false,
    team: u.team,
    role: u.role,
    avatar: u.avatar,
    pin: keepPin ? u.pin : '',
    interests: u.interests || []
  };
}

/* ==================== 防止亂猜 PIN：連續輸錯就暫時鎖住該帳號 ====================
 * 同一個帳號連續輸錯 5 次 → 鎖 15 分鐘；之後每再被鎖一次，時間加倍（30 分、1 小時…最長 24 小時）。
 * 輸入正確一次就全部歸零。PIN 本身完全不變。
 * 若學生被鎖住急著要用：到 Apps Script 編輯器選函式「unlockAllLogins」按「執行」即可立刻解鎖全部帳號。
 */
const LOGIN_MAX_FAILS = 5;
const LOGIN_BASE_LOCK_MS = 15 * 60 * 1000;
const LOGIN_MAX_LOCK_MS = 24 * 60 * 60 * 1000;
const LOGIN_LOCK_PREFIX = 'loginlock_';

function authenticate(uid, pin) {
  if (!uid || !pin) return null;
  const users = readUsers();
  const target = users.find((u) => u.id === String(uid));
  if (!target) return null;

  const props = PropertiesService.getScriptProperties();
  const key = LOGIN_LOCK_PREFIX + target.id;
  let rec = null;
  try { rec = JSON.parse(props.getProperty(key) || 'null'); } catch (_) { rec = null; }
  const now = Date.now();
  if (rec && rec.until && now < rec.until) {
    const mins = Math.ceil((rec.until - now) / 60000);
    throw new Error('LOCKED: 輸入錯誤太多次，請 ' + mins + ' 分鐘後再試 / Too many wrong PINs. Try again in ' + mins + ' min.');
  }

  if (String(target.pin) === String(pin)) {
    if (rec) props.deleteProperty(key);
    return target;
  }

  rec = rec || { fails: 0, level: 0, until: 0 };
  rec.fails = Number(rec.fails || 0) + 1;
  if (rec.fails >= LOGIN_MAX_FAILS) {
    rec.level = Number(rec.level || 0) + 1;
    rec.until = now + Math.min(LOGIN_BASE_LOCK_MS * Math.pow(2, rec.level - 1), LOGIN_MAX_LOCK_MS);
    rec.fails = 0;
  }
  props.setProperty(key, JSON.stringify(rec));
  return null;
}

/** 老師在網頁後台按「解除本校學生登入鎖定」：只解除自己學校的帳號，回傳被解鎖的帳號 ID */
function handleUnlockSchoolLogins(teacher) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.USERS);
  const vals = sh.getDataRange().getValues();
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  const unlocked = [];
  for (let i = 1; i < vals.length; i++) {
    const id = String(vals[i][0] || '');
    if (!id || String(vals[i][2]) !== teacher.team) continue;
    const key = LOGIN_LOCK_PREFIX + id;
    if (!Object.prototype.hasOwnProperty.call(all, key)) continue;
    let rec = null;
    try { rec = JSON.parse(all[key]); } catch (_) {}
    if (rec && rec.until && Date.now() < rec.until) unlocked.push(id);
    props.deleteProperty(key);
  }
  return unlocked;
}

/** 老師手動用：在 Apps Script 編輯器執行，立即解除所有帳號的輸錯鎖定 */
function unlockAllLogins() {
  const props = PropertiesService.getScriptProperties();
  Object.keys(props.getProperties()).forEach((k) => {
    if (k.indexOf(LOGIN_LOCK_PREFIX) === 0) props.deleteProperty(k);
  });
}

function buildPublicState() {
  return {
    settings: readSettings(),
    users: readUsers().map((u) => stripPin(u, false)),
    intros: [],
    rounds: [],
    posts: [],
    comments: [],
    stamps: [],
    passports: []
  };
}

function buildFullState(me) {
  const isTeacher = me && me.role === 'teacher';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const readJsonCol = (sheetName, colIdx) => {
    const sh = ss.getSheetByName(sheetName);
    const vals = sh.getDataRange().getValues();
    const arr = [];
    for (let i = 1; i < vals.length; i++) {
      if (!vals[i][colIdx]) continue;
      try { arr.push(JSON.parse(vals[i][colIdx])); } catch (_) {}
    }
    return arr;
  };

  const shC = ss.getSheetByName(ACTIVE_SHEETS.COMMENTS).getDataRange().getValues();
  const comments = [];
  for (let i = 1; i < shC.length; i++) {
    if (!shC[i][0]) continue;
    comments.push({
      id: String(shC[i][0]),
      targetId: String(shC[i][1]),
      userId: String(shC[i][2]),
      text: String(shC[i][3]),
      createdAt: String(shC[i][4])
    });
  }

  const shS = ss.getSheetByName(ACTIVE_SHEETS.STAMPS).getDataRange().getValues();
  const stamps = [];
  for (let i = 1; i < shS.length; i++) {
    if (!shS[i][0]) continue;
    stamps.push({ targetId: String(shS[i][0]), stamp: String(shS[i][1]), userId: String(shS[i][2]) });
  }

  const shP = ss.getSheetByName(ACTIVE_SHEETS.PASSPORTS).getDataRange().getValues();
  const passports = [];
  for (let i = 1; i < shP.length; i++) {
    if (!shP[i][0]) continue;
    passports.push({ viewerId: String(shP[i][0]), targetUserId: String(shP[i][1]), stampedAt: String(shP[i][2]) });
  }

  return {
    settings: readSettings(),
    // 老師只能看到「自己學校學生與自己」的 PIN，看不到對方學校與對方老師的密碼！
    users: readUsers().map((u) => stripPin(u, isTeacher && u.team === me.team)),
    intros: readJsonCol(ACTIVE_SHEETS.INTROS, 2),
    rounds: readJsonCol(ACTIVE_SHEETS.ROUNDS, 1),
    posts: readJsonCol(ACTIVE_SHEETS.POSTS, 4),
    comments,
    stamps,
    passports
  };
}

/* ==================== 業務寫入處理（嚴格依學校隔離老師權限） ==================== */
function assertCanManageTargetUser(me, targetUid) {
  if (String(me.id) === String(targetUid)) return;
  if (me.role !== 'teacher') {
    throw new Error('沒有權限修改或刪除他人的檔案 / Permission denied');
  }
  const target = readUsers().find((u) => u.id === String(targetUid));
  if (!target || target.team !== me.team) {
    throw new Error('老師僅能修正或刪除自己學校學生的檔案 / Teachers can only edit or delete their own school students');
  }
}

function handleSaveIntro(me, item) {
  const uid = me.role === 'teacher' && item.userId ? String(item.userId) : me.id;
  assertCanManageTargetUser(me, uid);
  const id = 'intro_' + uid;
  validateMediaItems(item.photos,true);
  const photos = processPhotos(item.photos, id);
  const now = new Date().toISOString();

  const record = {
    id,
    userId: uid,
    style: item.style || 'airmail',
    layout: item.layout || 'right',
    effect: item.effect || 'cinema',
    speed: Number(item.speed) || 2200,
    bgm: item.bgm || 'musicbox',
    comment: String(item.comment || '').trim(),
    photos,
    createdAt: now
  };

  // 更新學生親手 key 的名字與興趣標籤
  const shU = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.USERS);
  const valsU = shU.getDataRange().getValues();
  for (let i = 1; i < valsU.length; i++) {
    if (String(valsU[i][0]) === uid) {
      if (item.displayName && String(item.displayName).trim()) {
        shU.getRange(i + 1, 2).setValue(String(item.displayName).trim().slice(0, 40));
      }
      if (Array.isArray(item.interests)) {
        shU.getRange(i + 1, 7).setValue(JSON.stringify(item.interests.slice(0, 3)));
      }
      break;
    }
  }

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.INTROS);
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][1]) === uid) {
      sh.getRange(i + 1, 1, 1, 4).setValues([[id, uid, JSON.stringify(record), now]]);
      return record;
    }
  }
  sh.appendRow([id, uid, JSON.stringify(record), now]);
  return record;
}

function requirePublishedIntroForDiary(me, kind) {
  if(me.role !== 'student' || kind === 'relay') return;
  const sheet=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.INTROS);
  const rows=sheet?sheet.getDataRange().getValues():[];
  const complete=rows.slice(1).some(row=>{
    if(String(row[1])!==String(me.id))return false;
    try{const intro=JSON.parse(row[2]);validateMediaItems(intro.photos,true);return true;}catch(_){return false;}
  });
  if(!complete)throw new Error('請先完成十個照片或 5 秒內影片片段並發布自我介紹，才能解鎖日記 / Publish your 10-moment introduction before posting a diary');
}

function handleSavePost(me, item) {
  requirePublishedIntroForDiary(me,item.kind);
  const id = item.id || `${item.kind || 'daily'}_${Date.now()}`;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.POSTS);
  const vals = sh.getDataRange().getValues();
  let existingRowIdx = -1;
  let ownerUid = me.id;

  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === id) {
      existingRowIdx = i;
      ownerUid = String(vals[i][3]);
      assertCanManageTargetUser(me, ownerUid);
      break;
    }
  }
  if (existingRowIdx < 0 && me.role === 'teacher' && item.userId && String(item.userId) !== me.id) {
    assertCanManageTargetUser(me, item.userId);
    ownerUid = String(item.userId);
  }

  const photos = processPhotos(item.photos, id);
  const now = item.createdAt || new Date().toISOString();

  const record = {
    id,
    kind: item.kind === 'relay' ? 'relay' : 'daily',
    roundNo: item.kind === 'relay' ? Number(item.roundNo || 1) : null,
    threadNo: item.kind === 'relay' ? Number(item.threadNo || 1) : null,
    replyToPostId: item.replyToPostId || null,
    replyToUserId: item.replyToUserId || null,
    replyToQuestion: String(item.replyToQuestion || ''),
    userId: ownerUid,
    style: item.style || 'airmail',
    layout: item.layout || 'right',
    effect: item.effect || 'cinema',
    speed: Number(item.speed) || 2200,
    bgm: item.bgm || 'musicbox',
    comment: String(item.comment || '').trim(),
    question: item.kind === 'relay' ? String(item.question || '').trim() : '',
    photos,
    createdAt: now
  };

  if (existingRowIdx >= 0) {
    sh.getRange(existingRowIdx + 1, 1, 1, 6).setValues([[id, record.kind, record.roundNo || '', record.userId, JSON.stringify(record), now]]);
    return record;
  }
  sh.appendRow([id, record.kind, record.roundNo || '', record.userId, JSON.stringify(record), now]);
  return record;
}

function handleDeletePost(me, postId) {
  const pid = String(postId || '');
  if (pid.indexOf('intro_') === 0) {
    const shI = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.INTROS);
    const valsI = shI.getDataRange().getValues();
    for (let i = 1; i < valsI.length; i++) {
      if (String(valsI[i][0]) === pid) {
        assertCanManageTargetUser(me, String(valsI[i][1]));
        shI.deleteRow(i + 1);
        return;
      }
    }
    return;
  }

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.POSTS);
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === pid) {
      assertCanManageTargetUser(me, String(vals[i][3]));
      sh.deleteRow(i + 1);
      return;
    }
  }
}

function handleAddComment(me, c) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.COMMENTS);
  const id = c.id || ('c_' + Date.now());
  sh.appendRow([id, String(c.targetId), me.id, String(c.text || '').trim().slice(0, 300), new Date().toISOString()]);
}

function handleToggleStamp(me, targetId, stamp) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.STAMPS);
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === String(targetId) && String(vals[i][1]) === String(stamp) && String(vals[i][2]) === me.id) {
      sh.deleteRow(i + 1);
      return;
    }
  }
  sh.appendRow([String(targetId), String(stamp), me.id]);
}

function handleStampPassport(me, comment, passport) {
  if (comment && comment.text) handleAddComment(me, comment);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.PASSPORTS);
  const vals = sh.getDataRange().getValues();
  const targetUid = String(passport.targetUserId);
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === me.id && String(vals[i][1]) === targetUid) return;
  }
  sh.appendRow([me.id, targetUid, new Date().toISOString()]);
}

function handleRevealMatch(me, roundNo) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.ROUNDS);
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (Number(vals[i][0]) === Number(roundNo)) {
      const obj = JSON.parse(vals[i][1]);
      (obj.assignments || []).forEach((a) => {
        if (a.userId === me.id) a.revealed = true;
      });
      sh.getRange(i + 1, 2).setValue(JSON.stringify(obj));
      return;
    }
  }
}

function handleClaimLetter(me, roundNo, targetPostId, threadNo, side, twGroup) {
  const rNo = Number(roundNo || 1);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.ROUNDS);
  const vals = sh.getDataRange().getValues();
  let rowIdx = -1;
  let obj = null;

  for (let i = 1; i < vals.length; i++) {
    if (Number(vals[i][0]) === rNo) {
      rowIdx = i;
      try { obj = JSON.parse(vals[i][1]); } catch (_) { obj = null; }
      break;
    }
  }
  if (!obj) {
    obj = { roundNo: rNo, side: side || me.team, twGroup: twGroup || '', startDate: '', dueDate: '', assignments: [] };
  }
  if (!Array.isArray(obj.assignments)) obj.assignments = [];

  // 若本人已經領過這一輪，直接回傳原本的配對
  const mine = obj.assignments.find((a) => a.userId === me.id && a.targetPostId);
  if (mine) return mine;

  // 若這封信剛好在 1 秒前被別的同學搶先領走，自動從同一上一輪挑另一封尚未被領的！
  let finalTargetId = String(targetPostId || '');
  let finalThread = Number(threadNo || 1);
  const taken = {};
  obj.assignments.forEach((a) => { if (a.targetPostId) taken[String(a.targetPostId)] = true; });
  if (taken[finalTargetId]) {
    const shP = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.POSTS);
    const pVals = shP.getDataRange().getValues();
    for (let i = 1; i < pVals.length; i++) {
      if (String(pVals[i][1]) === 'relay' && Number(pVals[i][2]) === rNo - 1 && !taken[String(pVals[i][0])]) {
        finalTargetId = String(pVals[i][0]);
        try {
          const po = JSON.parse(pVals[i][4]);
          finalThread = Number(po.threadNo || 1);
        } catch (_) {}
        break;
      }
    }
  }

  const assign = { userId: me.id, threadNo: finalThread, targetPostId: finalTargetId, revealed: true };
  obj.assignments.push(assign);
  if (rowIdx >= 0) {
    sh.getRange(rowIdx + 1, 2).setValue(JSON.stringify(obj));
  } else {
    sh.appendRow([rNo, JSON.stringify(obj)]);
  }
  return assign;
}

function handleStartNextRound(roundObj, scheduleMode) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.ROUNDS);
  sh.appendRow([Number(roundObj.roundNo), JSON.stringify(roundObj)]);
  const settings = readSettings();
  settings.currentRound = Number(roundObj.roundNo);
  if (scheduleMode) settings.scheduleMode = scheduleMode;
  saveSettingsObj(settings);
}

function handleSaveRoster(me, users, settings) {
  if (settings) saveSettingsObj(settings);
  if (!Array.isArray(users)) return;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ACTIVE_SHEETS.USERS);
  const vals = sh.getDataRange().getValues();
  const map = {};
  users.forEach((u) => { map[u.id] = u; });
  const existingIds = {};

  for (let i = 1; i < vals.length; i++) {
    const id = String(vals[i][0]);
    const rowTeam = String(vals[i][2]);
    existingIds[id] = true;
    const u = map[id];
    // 嚴格隔離：老師只能修正「自己學校」的學生與自己的帳號，絕不動到對方學校！
    if (u && rowTeam === me.team) {
      sh.getRange(i + 1, 2).setValue(String(u.name !== undefined ? u.name : vals[i][1]));
      sh.getRange(i + 1, 5).setValue(String(u.avatar || vals[i][4]));
      if (u.pin) sh.getRange(i + 1, 6).setValue(String(u.pin));
      sh.getRange(i + 1, 8).setValue(u.active !== false);
    }
  }

  // 若有新增「自己學校」的學生名額，安全補在下方
  users.forEach((u) => {
    if (!u || !u.id || existingIds[u.id]) return;
    if (String(u.team || '') !== me.team) return;
    sh.appendRow([
      String(u.id),
      String(u.name || ''),
      String(u.team),
      String(u.role || 'student'),
      String(u.avatar || u.id.slice(-2)),
      String(u.pin || '5000'),
      JSON.stringify(Array.isArray(u.interests) ? u.interests : []),
      u.active !== false
    ]);
  });
}
