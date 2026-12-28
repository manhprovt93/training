/** =========================
 *  CONFIG
 *  ========================= */
const SHEET_EMP   = 'Nhân sự';
const SHEET_PERM  = 'Phân Quyền';
const SHEET_TRAIN = 'Training';
const SHEET_DAYS  = 'Ngày đào tạo';
const SHEET_DATA  = 'DATA';
const SHEET_LEAVE = 'Nhân sự Nghỉ';

const LEAVE_STATUS_SET = new Set(['đã nghỉ', 'sắp nghỉ', 'nghỉ ngang']);

const CACHE_TTL_SEC = 180; // cache nhanh
const SCORE_PASS = 80;

// KPI label thresholds (percent)
const KPI_PASS = 80;
const KPI_GOOD = 94;
const KPI_EXCELLENT = 95;

// Highlight cam: join > 30 ngày và chưa tham gia các khóa này
const WARN_AFTER_DAYS = 30;
const WARN_COURSES = ['Hội nhập', 'CSKH', 'Cashier', 'Xử lý sự cố'];

// Cache versioning (invalidate cleanly)
const PROP_CACHE_VER = 'TRAINING_APP_CACHE_VER';

// Change token for instant refresh
const PROP_CHANGE_TOKEN = 'TRAINING_APP_CHANGE_TOKEN';

/** =========================
 *  API (chỉ Cloudflare Worker gọi)
 *  Script Properties cần có: API_SECRET
 *  ========================= */
const WEB_URL = 'https://training.manhnt-vh.workers.dev';

function doGet() {
  return HtmlService.createHtmlOutput(
    `<p>Ứng dụng đã chuyển sang <a href="${WEB_URL}" target="_top">${WEB_URL}</a></p>`
  );
}

function doPost(e){
  try{
    const body = JSON.parse(e.postData.contents);
    const secret = PropertiesService.getScriptProperties().getProperty('API_SECRET');
    if (!secret || body.secret !== secret) return _json_({ ok:false, message:'Unauthorized' });

    // email đã được Worker xác thực với Google, không nhận từ trình duyệt
    const email = _normEmail(body.email);
    if (!email) return _json_({ ok:false, message:'Thiếu email' });
    const payload = Object.assign({}, body.payload, { email });

    const api = {
      getBootstrap: () => getBootstrap(email),
      getTableData: () => getTableData(payload),
      getDashboardData: () => getDashboardData(payload),
      getChangeToken: () => getUserPermission(email).ok ? getChangeToken() : { ok:false },
      registerTraining: () => registerTraining(payload),
      updateScoreFast: () => updateScoreFast(payload),
      getLatestTrainingInfo: () => getLatestTrainingInfo(payload),
    };
    if (!Object.prototype.hasOwnProperty.call(api, body.fn)) return _json_({ ok:false, message:'Hàm không hợp lệ' });
    return _json_(api[body.fn]());
  }catch(err){
    console.error(err);
    return _json_({ ok:false, message:String(err && err.message || err) });
  }
}

function _json_(obj){
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// CacheService giới hạn 100KB/khóa: dữ liệu lớn thì bỏ qua cache, không báo lỗi
function _cachePut_(key, obj){
  try{ CacheService.getScriptCache().put(key, JSON.stringify(obj), CACHE_TTL_SEC); }catch(e){}
}

/** =========================
 *  CACHE DỮ LIỆU LỚN (nén + chia nhỏ, vì mỗi khóa tối đa 100KB)
 *  ========================= */
const CHUNK_SIZE = 90000;

function _cachePutBig_(key, obj){
  try{
    const blob = Utilities.newBlob(JSON.stringify(obj), 'application/json');
    const b64 = Utilities.base64Encode(Utilities.gzip(blob).getBytes());
    const parts = {};
    let n = 0;
    for (let i=0; i<b64.length; i+=CHUNK_SIZE) parts[`${key}__${n++}`] = b64.slice(i, i+CHUNK_SIZE);
    parts[key] = String(n);
    CacheService.getScriptCache().putAll(parts, CACHE_TTL_SEC);
  }catch(e){ console.warn(e); }
}

function _cacheGetBig_(key){
  try{
    const cache = CacheService.getScriptCache();
    const n = Number(cache.get(key) || 0);
    if (!n) return null;
    const keys = [];
    for (let i=0; i<n; i++) keys.push(`${key}__${i}`);
    const got = cache.getAll(keys);
    if (keys.some(k => !got[k])) return null;
    const bytes = Utilities.base64Decode(keys.map(k => got[k]).join(''));
    const blob = Utilities.newBlob(bytes, 'application/x-gzip');
    return JSON.parse(Utilities.ungzip(blob).getDataAsString('UTF-8'));
  }catch(e){ return null; }
}

/** =========================
 *  HELPERS
 *  ========================= */
function _ss(){ return SpreadsheetApp.getActive(); }

function _getSheet(name){
  const sh = _ss().getSheetByName(name);
  if (!sh) throw new Error(`Không tìm thấy sheet: ${name}`);
  return sh;
}

/** Read whole used range once (fast + safe) */
function _getValuesWithHeader(sheetName){
  const sh = _getSheet(sheetName);
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return { header: [], rows: [] };

  const values = sh.getRange(1, 1, lastRow, lastCol).getValues();
  if (!values || values.length < 2) return { header: (values[0] || []).map(String), rows: [] };

  const header = values[0].map(String);
  const rows = values.slice(1);
  return { header, rows };
}

function _idx(header, colName){
  const i = header.indexOf(colName);
  if (i === -1) throw new Error(`Thiếu cột "${colName}" trong sheet`);
  return i;
}

function _normEmail(e){ return String(e || '').trim().toLowerCase(); }

function _isLeaveStatus(s){
  return LEAVE_STATUS_SET.has(String(s || '').trim().toLowerCase());
}

function _getLeaveFilter_(){
  const ver = _getCacheVer();
  const cache = CacheService.getScriptCache();
  const key = `LEAVE_CODES__v${ver}`;
  const cached = cache.get(key);
  if (cached){
    try{
      const obj = JSON.parse(cached);
      const useCenter = !!(obj && obj.useCenter);
      const arr = (obj && Array.isArray(obj.set)) ? obj.set : [];
      return { useCenter, set: new Set(arr) };
    }catch(e){
      return { useCenter:false, set: new Set() };
    }
  }

  let data;
  try{
    data = _getValuesWithHeader(SHEET_LEAVE);
  }catch(err){
    return { useCenter:false, set: new Set() };
  }

  const header = data.header || [];
  const rows = data.rows || [];
  if (!header.length || !rows.length){
    try{ cache.put(key, JSON.stringify({ useCenter:false, set:[] }), CACHE_TTL_SEC); }catch(e){}
    return { useCenter:false, set: new Set() };
  }

  const iCenter = header.indexOf('Trung Tâm');
  const iCode = header.indexOf('Mã NV');
  const iStatus = header.indexOf('Trạng thái');
  if (iCode === -1 || iStatus === -1){
    try{ cache.put(key, JSON.stringify({ useCenter:false, set:[] }), CACHE_TTL_SEC); }catch(e){}
    return { useCenter:false, set: new Set() };
  }

  const useCenter = iCenter !== -1;
  const set = new Set();
  rows.forEach(r=>{
    const code = String(r[iCode] || '').trim();
    const status = r[iStatus];
    if (!code || !_isLeaveStatus(status)) return;
    if (useCenter){
      const center = String(r[iCenter] || '').trim();
      if (!center) return;
      set.add(`${center}|${code}`);
    } else {
      set.add(code);
    }
  });

  try{ cache.put(key, JSON.stringify({ useCenter, set:[...set] }), CACHE_TTL_SEC); }catch(e){}
  return { useCenter, set };
}

function _toISODate(d){
  if (!d) return '';
  if (Object.prototype.toString.call(d) === '[object Date]' && !isNaN(d)){
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const s = String(d).trim();
  const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s);
  if (m){
    const dt = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
    if (!isNaN(dt)) return Utilities.formatDate(dt, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return s;
}

function _toDisplayDate(d){
  if (!d) return '';
  if (Object.prototype.toString.call(d) === '[object Date]' && !isNaN(d)){
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  }
  const s = String(d).trim();
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (m){
    const dt = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    if (!isNaN(dt)) return Utilities.formatDate(dt, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  }
  return s;
}

function _todayISO_(){
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function _parseDateSafe(v){
  if (!v) return null;
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) return v;
  const s = String(v).trim();
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (m){
    const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    return isNaN(d) ? null : d;
  }
  const m2 = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(s);
  if (m2){
    const d = new Date(Number(m2[3]), Number(m2[2]) - 1, Number(m2[1]));
    return isNaN(d) ? null : d;
  }
  const d2 = new Date(s);
  return isNaN(d2) ? null : d2;
}

function _daysBetween(a, b){
  const ms = 24 * 60 * 60 * 1000;
  const aa = new Date(a.getFullYear(), a.getMonth(), a.getDate()).getTime();
  const bb = new Date(b.getFullYear(), b.getMonth(), b.getDate()).getTime();
  return Math.floor((bb - aa) / ms);
}

function _kpiLabel(pct){
  const p = Number(pct) || 0;
  if (p >= KPI_EXCELLENT) return 'Xuất sắc';
  if (p >= KPI_GOOD) return 'Tốt';
  if (p >= KPI_PASS) return 'Đạt';
  return 'Chưa đạt';
}

function _hashKey_(s){
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(s));
  return Utilities.base64EncodeWebSafe(raw).replace(/=+$/,'');
}

/** =========================
 *  CACHE VERSION + CHANGE TOKEN
 *  ========================= */
function _getCacheVer(){
  const p = PropertiesService.getScriptProperties();
  const v = Number(p.getProperty(PROP_CACHE_VER) || '1');
  return isNaN(v) ? 1 : v;
}

function _bumpCacheVer(){
  const p = PropertiesService.getScriptProperties();
  const v = _getCacheVer() + 1;
  p.setProperty(PROP_CACHE_VER, String(v));
  return v;
}

function _getChangeToken_(){
  const p = PropertiesService.getScriptProperties();
  const tok = p.getProperty(PROP_CHANGE_TOKEN);
  return tok || '0';
}

function _setChangeToken_(){
  const p = PropertiesService.getScriptProperties();
  const tok = String(Date.now());
  p.setProperty(PROP_CHANGE_TOKEN, tok);
  return tok;
}

function getChangeToken(){
  return { ok:true, token:_getChangeToken_(), ver:_getCacheVer() };
}

function adminClearCache(){
  _bumpCacheVer();
  _setChangeToken_();
  return { ok:true, ver:_getCacheVer(), token:_getChangeToken_() };
}

/** =========================
 *  AUTO INVALIDATE ON EDIT
 *  ========================= */
function onEdit(e){
  try{
    const sh = e && e.range && e.range.getSheet ? e.range.getSheet() : null;
    if (!sh) return;

    const name = sh.getName();
    const watch = new Set([SHEET_TRAIN, SHEET_DAYS, SHEET_EMP, SHEET_DATA, SHEET_PERM, SHEET_LEAVE]);
    if (!watch.has(name)) return;

    _bumpCacheVer();
    _setChangeToken_();
  }catch(err){}
}

/** =========================
 *  ALL CENTERS (cache)
 *  ========================= */
function _getAllCenters_(){
  const ver = _getCacheVer();
  const cache = CacheService.getScriptCache();
  const key = `ALL_CENTERS__v${ver}`;
  const cached = cache.get(key);
  if (cached) return JSON.parse(cached);

  const emp = _getValuesWithHeader(SHEET_EMP);
  const hE = emp.header;
  const iECenter = _idx(hE, 'Trung Tâm');

  const set = new Set();
  emp.rows.forEach(r=>{
    const c = String(r[iECenter]||'').trim();
    if (c) set.add(c);
  });

  if (set.size === 0){
    const data = _getValuesWithHeader(SHEET_DATA);
    const hD = data.header;
    const iDCenter = _idx(hD, 'Trung Tâm');
    data.rows.forEach(r=>{
      const c = String(r[iDCenter]||'').trim();
      if (c) set.add(c);
    });
  }

  const centers = [...set].sort();
  _cachePut_(key, centers);
  return centers;
}

/** =========================
 *  PERMISSIONS
 *  ========================= */
function getUserPermission(emailInput){
  const email = _normEmail(emailInput);
  if (!email) return { ok:false, email:'', centers:[], canEditScore:false, reason:'NO_EMAIL' };

  const { header, rows } = _getValuesWithHeader(SHEET_PERM);
  const iEmail = _idx(header, 'Email');
  const iCenter = _idx(header, 'Trung Tâm');

  const centersRaw = rows
    .filter(r => _normEmail(r[iEmail]) === email && String(r[iCenter] || '').trim() !== '')
    .map(r => String(r[iCenter]).trim());

  const unique = [...new Set(centersRaw)];
  const hasALL = unique.some(c => String(c).trim().toUpperCase() === 'ALL');
  const centers = hasALL ? _getAllCenters_() : unique;

  return { ok: centers.length>0, email, centers, canEditScore:true, hasALL };
}

/** =========================
 *  BOOTSTRAP
 *  ========================= */
function getBootstrap(emailInput){
  const perm = getUserPermission(emailInput);
  if (!perm.ok) return { ok:false, perm };

  const ver = _getCacheVer();
  const cache = CacheService.getScriptCache();
  const centersSig = _hashKey_(perm.centers.join('|'));
  const cacheKey = `BOOTSTRAP__v${ver}__${centersSig}`;
  const cached = cache.get(cacheKey);
  if (cached){
    const obj = JSON.parse(cached);
    return { ok:true, cached:true, ...obj, perm };
  }

  // RequiredByCenter (DATA)
  const data = _getValuesWithHeader(SHEET_DATA);
  const hD = data.header;
  const iDCenter = _idx(hD, 'Trung Tâm');
  const iDCourse = _idx(hD, 'Khóa đào tạo phải có');

  const requiredByCenter = {};
  data.rows.forEach(r=>{
    const c = String(r[iDCenter]||'').trim();
    const course = String(r[iDCourse]||'').trim();
    if (!c || !course) return;
    if (!perm.centers.includes(c)) return;
    if (!requiredByCenter[c]) requiredByCenter[c]=[];
    requiredByCenter[c].push(course);
  });
  Object.keys(requiredByCenter).forEach(c => requiredByCenter[c] = [...new Set(requiredByCenter[c])]);

  // Day options
  const days = _getValuesWithHeader(SHEET_DAYS);
  const hN = days.header;
  const iNDate  = _idx(hN, 'Ngày đào tạo');
  const iNTime  = _idx(hN, 'Thời gian');
  const iNCourse= _idx(hN, 'Khóa đào tạo');
  const iNLink  = _idx(hN, 'Links Đào tạo');

  const todayISO = _todayISO_();

  const dayOptions = days.rows
    .map(r => {
      const iso = _toISODate(r[iNDate]);
      const disp = _toDisplayDate(r[iNDate]);
      return {
        dateISO: iso,
        date: disp,
        time: String(r[iNTime] || '').trim(),
        course: String(r[iNCourse] || '').trim(),
        link: String(r[iNLink] || '').trim(),
      };
    })
    .filter(x => x.dateISO && x.course)
    .filter(x => x.dateISO >= todayISO);

  const out = {
    requiredByCenter,
    dayOptions,
    cfg: {
      SCORE_PASS,
      KPI_PASS,
      KPI_GOOD,
      KPI_EXCELLENT,
      WARN_AFTER_DAYS,
      WARN_COURSES
    }
  };

  _cachePut_(cacheKey, out);
  return { ok:true, cached:false, ...out, perm };
}

/** =========================
 *  TABLE DATA (supports multi centers)
 *  payload:
 *   { email, center:'__ALL__' | 'A', centers:['A','B',...] }
 * ========================= */
function getTableData(payload){
  const email = _normEmail(payload && payload.email);
  const perm = getUserPermission(email);
  if (!perm.ok) return { ok:false, perm, message:'Không có quyền truy cập' };

  let centers = [];
  if (payload && Array.isArray(payload.centers) && payload.centers.length){
    centers = payload.centers.map(x=>String(x||'').trim()).filter(Boolean);
  } else {
    const center = String(payload && payload.center || '').trim();
    centers = (center === '__ALL__' || !center) ? perm.centers : [center];
  }
  centers = [...new Set(centers)];
  if (!centers.length) return { ok:false, perm, message:'Không có Trung Tâm' };

  const allowed = new Set(perm.centers);
  const invalid = centers.filter(c => !allowed.has(c));
  const wanted = new Set(centers);
  if (invalid.length) return { ok:false, perm, message:`Trung Tâm không hợp lệ: ${invalid.join(', ')}` };

  const ver = _getCacheVer();
  const cache = CacheService.getScriptCache();
  const centersSig = _hashKey_(centers.join('|'));
  const cacheKey = `TABLE_DATA__v${ver}__${centersSig}`;
  const obj = _cacheGetBig_(cacheKey);
  if (obj) {
    return { ok:true, perm, ...obj, cached:true, ver, token:_getChangeToken_() };
  }

  /** ---- DATA: requiredByCenter + requiredCourses ---- */
  const data = _getValuesWithHeader(SHEET_DATA);
  const hD = data.header;
  const iDCenter = _idx(hD, 'Trung Tâm');
  const iDCourse = _idx(hD, 'Khóa đào tạo phải có');

  const requiredByCenter = {};
  data.rows.forEach(r=>{
    const c = String(r[iDCenter]||'').trim();
    const course = String(r[iDCourse]||'').trim();
    if (!c || !course) return;
    if (!wanted.has(c)) return;
    if (!requiredByCenter[c]) requiredByCenter[c]=[];
    requiredByCenter[c].push(course);
  });
  Object.keys(requiredByCenter).forEach(c => requiredByCenter[c] = [...new Set(requiredByCenter[c])]);

  let requiredCourses = [];
  centers.forEach(c=>{
    (requiredByCenter[c]||[]).forEach(k=>{
      if (!requiredCourses.includes(k)) requiredCourses.push(k);
    });
  });

  /** ---- Employees ---- */
  const emp = _getValuesWithHeader(SHEET_EMP);
  const hE = emp.header;
  const iECenter = _idx(hE, 'Trung Tâm');
  const iECode   = _idx(hE, 'Mã NV');
  const iEName   = _idx(hE, 'Họ tên');
  const iEGender = _idx(hE, 'Giới tính');
  const iEPos    = _idx(hE, 'Chức vụ');
  const iEJoin   = _idx(hE, 'Ngày gia nhập');
  const iEEmail  = _idx(hE, 'Email');

  let employees = emp.rows
    .map(r => ({
      center: String(r[iECenter]||'').trim(),
      code: String(r[iECode]||'').trim(),
      name: String(r[iEName]||'').trim(),
      gender: String(r[iEGender]||'').trim(),
      position: String(r[iEPos]||'').trim(),
      joinDate: _toDisplayDate(r[iEJoin]),
      joinDateISO: _toISODate(r[iEJoin]),
      empEmail: _normEmail(r[iEEmail]),
    }))
    .filter(x => wanted.has(x.center) && x.code && x.name);

  const leaveFilter = _getLeaveFilter_();
  if (leaveFilter.set.size){
    if (leaveFilter.useCenter){
      employees = employees.filter(e => !leaveFilter.set.has(`${e.center}|${e.code}`));
    } else {
      employees = employees.filter(e => !leaveFilter.set.has(e.code));
    }
  }

  /** ---- Training map ---- */
  const tr = _getValuesWithHeader(SHEET_TRAIN);
  const hT = tr.header;
  const iTCenter = _idx(hT, 'Trung Tâm');
  const iTCode   = _idx(hT, 'Mã NV');
  const iTDate   = _idx(hT, 'Ngày Đào Tạo');
  const iTCourse = _idx(hT, 'Khóa đào tạo');
  const iTScore  = _idx(hT, 'Điểm');
  const iTTime = (hT.indexOf('Thời gian') !== -1) ? (hT.indexOf('Thời gian')) : -1;

  const warnCourseSet = new Set(WARN_COURSES.map(x=>String(x).trim()));
  const participated = {};
  const cellMap = {};

  tr.rows.forEach((r, idx0)=>{
    const c = String(r[iTCenter]||'').trim();
    if (!wanted.has(c)) return;

    const code = String(r[iTCode]||'').trim();
    const course = String(r[iTCourse]||'').trim();
    if (!code || !course) return;

    if (warnCourseSet.has(course)) participated[`${c}|${code}`] = true;

    const dateObj = r[iTDate];
    const dateISO = _toISODate(dateObj);
    const dateDisp = _toDisplayDate(dateObj);
    const timeTxt = (iTTime >= 0) ? String(r[iTTime]||'').trim() : '';

    const scoreRaw = r[iTScore];
    const scoreNum = (scoreRaw === '' || scoreRaw === null || typeof scoreRaw === 'undefined') ? NaN : Number(scoreRaw);
    const hasScore = !isNaN(scoreNum);

    const rowIndex = idx0 + 2;
    const key = `${c}|${code}|${course}`;

    if (!cellMap[key]){
      cellMap[key] = {
        bestScore: hasScore ? scoreNum : '',
        bestDateISO: hasScore ? (dateISO || '') : '',
        bestDate: hasScore ? (dateDisp || '') : '',
        bestTime: hasScore ? (timeTxt || '') : '',
        bestRowIndex: hasScore ? rowIndex : null,

        reg: !hasScore && !!dateISO,
        regDateISO: (!hasScore && !!dateISO) ? dateISO : '',
        regDate: (!hasScore && !!dateISO) ? (dateDisp || '') : '',
        regTime: (!hasScore && !!dateISO) ? (timeTxt || '') : '',
        regRowIndex: (!hasScore && !!dateISO) ? rowIndex : null,
      };
      return;
    }

    const cur = cellMap[key];

    if (hasScore){
      const prevScore = (cur.bestScore === '' ? NaN : Number(cur.bestScore));
      const better =
        (cur.bestScore === '' || isNaN(prevScore)) ? true :
        (scoreNum > prevScore) ? true :
        (scoreNum === prevScore && dateISO && (!cur.bestDateISO || dateISO >= cur.bestDateISO));

      if (better){
        cur.bestScore = scoreNum;
        cur.bestDateISO = dateISO || '';
        cur.bestDate = dateDisp || '';
        cur.bestTime = timeTxt || '';
        cur.bestRowIndex = rowIndex;
      }
      return;
    }

    const hasAnyBest = !(cur.bestScore === '' || isNaN(Number(cur.bestScore)));
    if (!hasAnyBest && dateISO){
      if (!cur.regDateISO || dateISO >= cur.regDateISO){
        cur.reg = true;
        cur.regDateISO = dateISO;
        cur.regDate = dateDisp || '';
        cur.regTime = timeTxt || '';
        cur.regRowIndex = rowIndex;
      }
    }
  });

  /** ---- Eval ---- */
  const evalMap = {};
  employees.forEach(e=>{
    const req = requiredByCenter[e.center] || [];
    const total = req.length;
    let pass = 0;

    req.forEach(course=>{
      const cell = cellMap[`${e.center}|${e.code}|${course}`];
      const s = cell ? cell.bestScore : '';
      if (s !== '' && Number(s) >= SCORE_PASS) pass++;
    });

    const pct = total ? Math.round((pass/total)*100) : 0;
    evalMap[`${e.center}|${e.code}`] = {
      passCount: pass,
      totalCount: total,
      pct,
      label: _kpiLabel(pct),
    };
  });

  /** ---- warn highlight ---- */
  const now = new Date();
  employees = employees.map(e=>{
    const jd = _parseDateSafe(e.joinDateISO || e.joinDate);
    const joinedDays = jd ? _daysBetween(jd, now) : null;
    const olderThan = (joinedDays !== null && joinedDays > WARN_AFTER_DAYS);
    const did = !!participated[`${e.center}|${e.code}`];
    const warn = !!(olderThan && !did);
    return { ...e, warn, joinedDays: (joinedDays === null ? '' : joinedDays) };
  });

  /** ---- overall ---- */
  let overallNeed = 0, overallPass = 0;
  employees.forEach(e=>{
    const req = requiredByCenter[e.center] || [];
    overallNeed += req.length;
    req.forEach(course=>{
      const cell = cellMap[`${e.center}|${e.code}|${course}`];
      const s = cell ? cell.bestScore : '';
      if (s !== '' && Number(s) >= SCORE_PASS) overallPass++;
    });
  });
  const overallPct = overallNeed ? Math.round((overallPass/overallNeed)*100) : 0;

  // Bỏ trường rỗng để dữ liệu gửi về nhẹ hơn
  Object.keys(cellMap).forEach(k=>{
    const cell = cellMap[k];
    delete cell.bestDateISO;
    delete cell.regDateISO;
    Object.keys(cell).forEach(f=>{
      if (cell[f] === '' || cell[f] === null || cell[f] === false) delete cell[f];
    });
  });

  const out = {
    centers,
    employees,
    requiredByCenter,
    requiredCourses,
    cellMap,
    evalMap,
    overall: { need: overallNeed, pass: overallPass, pct: overallPct, label: _kpiLabel(overallPct) },
    warnMeta: { afterDays: WARN_AFTER_DAYS, courses: WARN_COURSES }
  };

  _cachePutBig_(cacheKey, out);
  return { ok:true, perm, ...out, cached:false, ver, token:_getChangeToken_() };
}

/** =========================
 *  DASHBOARD (ALL centers by permission)
 *  popup needs: center -> pct pass, overall system
 * ========================= */
function getDashboardData(payload){
  const email = _normEmail(payload && payload.email);
  const perm = getUserPermission(email);
  if (!perm.ok) return { ok:false, perm, message:'Không có quyền truy cập' };

  const centers = (perm.centers || []).slice();
  if (!centers.length) return { ok:false, perm, message:'Không có Trung Tâm' };

  const courseFilter = String(payload && payload.course || '__ALL__').trim();
  const passFilter = String(payload && payload.pass || '__ALL__').trim();

  const ver = _getCacheVer();
  const cache = CacheService.getScriptCache();
  const centersSig = _hashKey_(centers.join('|'));
  const filterSig = _hashKey_(`${courseFilter}|${passFilter}`);
  const cacheKey = `DASH__v${ver}__${centersSig}__${filterSig}`;
  const cached = cache.get(cacheKey);
  if (cached){
    const obj = JSON.parse(cached);
    return { ok:true, perm, cached:true, ver, token:_getChangeToken_(), ...obj };
  }

  // requiredByCenter
  const data = _getValuesWithHeader(SHEET_DATA);
  const hD = data.header;
  const iDCenter = _idx(hD, 'Trung Tâm');
  const iDCourse = _idx(hD, 'Khóa đào tạo phải có');

  const requiredByCenter = {};
  data.rows.forEach(r=>{
    const c = String(r[iDCenter]||'').trim();
    const course = String(r[iDCourse]||'').trim();
    if (!c || !course) return;
    if (!centers.includes(c)) return;
    if (!requiredByCenter[c]) requiredByCenter[c]=[];
    requiredByCenter[c].push(course);
  });
  Object.keys(requiredByCenter).forEach(c => requiredByCenter[c] = [...new Set(requiredByCenter[c])]);

  const coursesAll = [];
  Object.keys(requiredByCenter).forEach(c=>{
    (requiredByCenter[c] || []).forEach(k=>{
      if (!coursesAll.includes(k)) coursesAll.push(k);
    });
  });
  coursesAll.sort((a,b)=> a.localeCompare(b, 'vi'));

  // employees
  const emp = _getValuesWithHeader(SHEET_EMP);
  const hE = emp.header;
  const iECenter = _idx(hE, 'Trung Tâm');
  const iECode   = _idx(hE, 'Mã NV');
  const iEName   = _idx(hE, 'Họ tên');

  let employees = emp.rows
    .map(r => ({
      center: String(r[iECenter]||'').trim(),
      code: String(r[iECode]||'').trim(),
      name: String(r[iEName]||'').trim(),
    }))
    .filter(x => centers.includes(x.center) && x.code && x.name);

  const leaveFilter = _getLeaveFilter_();
  if (leaveFilter.set.size){
    if (leaveFilter.useCenter){
      employees = employees.filter(e => !leaveFilter.set.has(`${e.center}|${e.code}`));
    } else {
      employees = employees.filter(e => !leaveFilter.set.has(e.code));
    }
  }

  // bestScore map only (fast)
  const tr = _getValuesWithHeader(SHEET_TRAIN);
  const hT = tr.header;
  const iTCenter = _idx(hT, 'Trung Tâm');
  const iTCode   = _idx(hT, 'Mã NV');
  const iTCourse = _idx(hT, 'Khóa đào tạo');
  const iTScore  = _idx(hT, 'Điểm');

  const best = {}; // key center|code|course -> max score
  tr.rows.forEach(r=>{
    const c = String(r[iTCenter]||'').trim();
    if (!centers.includes(c)) return;

    const code = String(r[iTCode]||'').trim();
    const course = String(r[iTCourse]||'').trim();
    if (!code || !course) return;

    const scoreRaw = r[iTScore];
    const s = (scoreRaw === '' || scoreRaw === null || typeof scoreRaw === 'undefined') ? NaN : Number(scoreRaw);
    if (isNaN(s)) return;

    const k = `${c}|${code}|${course}`;
    if (typeof best[k] === 'undefined' || s > best[k]) best[k] = s;
  });

  // aggregate per center
  const agg = {};
  centers.forEach(c=> agg[c] = { center:c, need:0, pass:0 });

  const useCourse = (courseFilter && courseFilter !== '__ALL__') ? courseFilter : '';

  employees.forEach(e=>{
    const req = requiredByCenter[e.center] || [];
    if (useCourse){
      if (!req.includes(useCourse)) return;
      agg[e.center].need++;
      const s = best[`${e.center}|${e.code}|${useCourse}`];
      if (typeof s !== 'undefined' && Number(s) >= SCORE_PASS) agg[e.center].pass++;
      return;
    }

    req.forEach(course=>{
      agg[e.center].need++;
      const s = best[`${e.center}|${e.code}|${course}`];
      if (typeof s !== 'undefined' && Number(s) >= SCORE_PASS) agg[e.center].pass++;
    });
  });

  let rowsOut = Object.values(agg).map(x=>{
    const pct = x.need ? Math.round((x.pass/x.need)*100) : 0;
    return { center:x.center, need:x.need, pass:x.pass, pct, label:_kpiLabel(pct) };
  }).sort((a,b)=> a.center.localeCompare(b.center,'vi'));

  if (passFilter === 'PASS') rowsOut = rowsOut.filter(x => Number(x.pct) >= KPI_PASS);
  if (passFilter === 'FAIL') rowsOut = rowsOut.filter(x => Number(x.pct) < KPI_PASS);

  const overallNeed = rowsOut.reduce((s,x)=>s+x.need,0);
  const overallPass = rowsOut.reduce((s,x)=>s+x.pass,0);
  const overallPct = overallNeed ? Math.round((overallPass/overallNeed)*100) : 0;

  const out = {
    centers: rowsOut,
    overall: { need:overallNeed, pass:overallPass, pct:overallPct, label:_kpiLabel(overallPct) },
    coursesAll,
    filter: { course: courseFilter, pass: passFilter }
  };

  _cachePut_(cacheKey, out);
  return { ok:true, perm, cached:false, ver, token:_getChangeToken_(), ...out };
}

/** =========================
 *  ACTIONS
 *  ========================= */
function registerTraining(payload){
  const email = _normEmail(payload && payload.email);
  const perm = getUserPermission(email);
  if (!perm.ok) return { ok:false, perm, message:'Không có quyền truy cập' };

  const center = String(payload.center || '').trim();
  if (!perm.centers.includes(center)) return { ok:false, perm, message:'Không có quyền với Trung Tâm này' };

  const code = String(payload.code || '').trim();
  const trainDateISO = String(payload.trainDateISO || '').trim();
  const trainTime = String(payload.trainTime || '').trim();
  const course = String(payload.course || '').trim();
  let link = String(payload.link || '').trim();
  if (link && !/^https?:\/\//i.test(link)) link = '';

  // Họ tên, email, ngày gia nhập lấy từ sheet Nhân sự (không tin dữ liệu từ trình duyệt)
  const emp = _getValuesWithHeader(SHEET_EMP);
  const hE = emp.header;
  const iECenter = _idx(hE, 'Trung Tâm');
  const iECode = _idx(hE, 'Mã NV');
  const row = emp.rows.find(r =>
    String(r[iECenter]||'').trim() === center && String(r[iECode]||'').trim() === code);
  if (!row) return { ok:false, perm, message:'Không tìm thấy nhân sự' };

  const name = String(row[_idx(hE, 'Họ tên')] || '').trim();
  const joinDate = row[_idx(hE, 'Ngày gia nhập')];
  const empEmail = _normEmail(row[_idx(hE, 'Email')]);

  if (!code || !name || !trainDateISO || !course) return { ok:false, perm, message:'Thiếu dữ liệu' };

  const todayISO = _todayISO_();
  if (trainDateISO < todayISO) {
    return { ok:false, perm, message:'Không thể đăng ký ngày đào tạo nhỏ hơn ngày hôm nay.' };
  }

  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(trainDateISO);
  const dateOnly = m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : new Date(trainDateISO);

  const lock = LockService.getDocumentLock();
  lock.waitLock(15000);

  try{
    const sh = _getSheet(SHEET_TRAIN);
    const nextRow = sh.getLastRow() + 1;

    sh.getRange(nextRow, 1, 1, 6).setValues([[
      center,
      code,
      name,
      joinDate || '',
      dateOnly,
      course
    ]]);

    // Lưu giờ học nếu sheet Training có cột "Thời gian" nằm sau 6 cột trên
    const header = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
    const iTime = header.indexOf('Thời gian');
    if (iTime >= 6 && trainTime) sh.getRange(nextRow, iTime + 1).setValue(trainTime);
  } finally {
    lock.releaseLock();
  }

  _bumpCacheVer();
  _setChangeToken_();

  if (empEmail){
    const subject = `${name} – Đăng ký đào tạo – ${course} – ${_toDisplayDate(trainDateISO)}`;
    const whenLine = trainTime ? `${_toDisplayDate(trainDateISO)} ${trainTime}` : `${_toDisplayDate(trainDateISO)}`;
    const linkLine = link ? `Link đào tạo: ${link}\n` : '';

    const body =
`${name} – Mã CC ${code}
Đã Đăng ký Khóa Đào tạo – ${course}
Vào thời gian: ${whenLine}
${linkLine}Bạn vui lòng Chọn Đúng Trung Tâm, Tên Nhân Viên và làm bài kiểm tra trong buổi đào tạo.`;

    try{
      MailApp.sendEmail(empEmail, subject, body);
      return { ok:true, mail:'sent' };
    }catch(e){
      return { ok:true, mail:'failed', mailError:String(e) };
    }
  }

  return { ok:true, mail:'no_email' };
}

function updateScoreFast(payload){
  const email = _normEmail(payload && payload.email);
  const perm = getUserPermission(email);
  if (!perm.ok) return { ok:false, perm, message:'Không có quyền truy cập' };
  if (!perm.canEditScore) return { ok:false, perm, message:'Tài khoản không được phép sửa điểm.' };

  const items = (payload && payload.items) ? payload.items : [];
  if (!items || !items.length) return { ok:false, perm, message:'Thiếu items' };

  const cleaned = items
    .map(x => ({
      rowIndex: Number(x.rowIndex || 0),
      score: (x.score === '' || x.score === null || typeof x.score === 'undefined') ? '' : Number(x.score)
    }))
    .filter(x => x.rowIndex >= 2 && (x.score === '' || !isNaN(x.score)));

  if (!cleaned.length) return { ok:false, perm, message:'items không hợp lệ' };

  cleaned.sort((a,b)=>a.rowIndex-b.rowIndex);

  const sh = _getSheet(SHEET_TRAIN);
  const lastCol = sh.getLastColumn();
  const header = sh.getRange(1,1,1,lastCol).getValues()[0].map(String);

  const iCenter = _idx(header, 'Trung Tâm') + 1;
  const iScore  = _idx(header, 'Điểm') + 1;

  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);

  try{
    let blocks = [];
    let start = cleaned[0].rowIndex;
    let end = cleaned[0].rowIndex;
    let arr = [cleaned[0]];

    for (let i=1;i<cleaned.length;i++){
      const r = cleaned[i].rowIndex;
      if (r === end + 1){
        end = r;
        arr.push(cleaned[i]);
      } else {
        blocks.push({ start, end, arr });
        start = r; end = r; arr = [cleaned[i]];
      }
    }
    blocks.push({ start, end, arr });

    let updated = 0, denied = 0, notFound = 0;

    blocks.forEach(b=>{
      const numRows = b.end - b.start + 1;
      const centersVals = sh.getRange(b.start, iCenter, numRows, 1).getValues();
      const scoreVals = sh.getRange(b.start, iScore, numRows, 1).getValues();

      const desired = {};
      b.arr.forEach(it => desired[it.rowIndex] = it.score);

      let changed = false;
      for (let offset=0; offset<numRows; offset++){
        const row = b.start + offset;
        if (!(row in desired)) continue;

        const rowCenter = String(centersVals[offset][0] || '').trim();
        if (!rowCenter){
          notFound++;
          continue;
        }
        if (!perm.centers.includes(rowCenter)){
          denied++;
          continue;
        }

        scoreVals[offset][0] = desired[row];
        changed = true;
        updated++;
      }

      if (changed){
        sh.getRange(b.start, iScore, numRows, 1).setValues(scoreVals);
      }
    });

    _bumpCacheVer();
    _setChangeToken_();

    return { ok:true, updated, denied, notFound, ver:_getCacheVer(), token:_getChangeToken_() };
  } finally {
    lock.releaseLock();
  }
}

function getLatestTrainingInfo(payload){
  const email = _normEmail(payload && payload.email);
  const perm = getUserPermission(email);
  if (!perm.ok) return { ok:false, perm };

  const rowIndex = Number(payload.rowIndex || 0);
  if (rowIndex < 2) return { ok:false, perm, message:'Thiếu rowIndex' };

  const sh = _getSheet(SHEET_TRAIN);
  const header = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
  const iCenter = _idx(header, 'Trung Tâm') + 1;
  const iDate = _idx(header, 'Ngày Đào Tạo') + 1;
  const iScore = _idx(header, 'Điểm') + 1;
  const iTime = (header.indexOf('Thời gian') !== -1) ? (header.indexOf('Thời gian') + 1) : 0;

  const rowCenter = String(sh.getRange(rowIndex, iCenter).getValue() || '').trim();
  if (!perm.centers.includes(rowCenter)) return { ok:false, perm, message:'Không có quyền' };

  const d = sh.getRange(rowIndex, iDate).getValue();
  const sRaw = sh.getRange(rowIndex, iScore).getValue();
  const tRaw = iTime ? sh.getRange(rowIndex, iTime).getValue() : '';

  const s = (sRaw === '' || sRaw === null || typeof sRaw === 'undefined') ? '' : Number(sRaw);
  const t = String(tRaw || '').trim();

  return {
    ok:true,
    latestDate: _toDisplayDate(d),
    latestTime: t,
    latestScore: (s===''||isNaN(s))?'':s
  };
}
