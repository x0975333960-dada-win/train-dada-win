/**
 * 大大升學・新人培訓工作台（Google Sheets + Apps Script 版）
 * 檔案：Code.gs（後端 API）、Lib.gs（5 類角色 × 8 階段內容庫）。畫面在 https://train.dada-win.com（GitHub Pages）。
 * 登入一律使用 Google 帳號；人員編號（U001…）由系統自動產生。
 * 第一次使用：在編輯器上方選「setup」→ 執行。詳細步驟見「部署說明.md」。
 */

// ======================== 設定 ========================
const TZ = 'Asia/Taipei';
const CERT_TH = 80;          // 認證門檻：最終評分達 80
const OVERDUE_DAYS = 3;      // 派發後幾天未提交算逾期
const PASS_SCORE = 70;       // AI 評分達幾分算「通過」
const DEFAULT_MODEL = 'claude-sonnet-5-5';   // 可在「指令碼屬性」用 AI_MODEL 覆蓋
const SITE_URL = 'https://train.dada-win.com';  // 工作台網址（提醒信連結用）
// Google 登入用的 OAuth 用戶端 ID：存在「指令碼屬性」GOOGLE_CLIENT_ID

const SH = { P: '人員', T: '任務', L: '連結', D: '教材庫' };
const ST = { wait: '待提交', check: '待檢查', confirm: '待確認', pass: '已通過', grad: '已結業', redo: '打回重做' };
const IDENT = { mgr: '負責人', mentor: '導師', trainee: '新人', pending: '待審核', rejected: '已拒絕' };
const BRANCHES = ['總部', '善化', '新市', '麻豆', '新化', '德光', '大灣', '永康'];
const ACTIVE = p => p && p.ident !== IDENT.pending && p.ident !== IDENT.rejected;

// [程式用名稱, 試算表欄名]
const PCOLS = [['no','編號','工號'],['name','姓名'],['email','Google 帳號','Email'],['ident','身份'],['role','培訓角色'],['mentor','帶教導師編號','帶教導師工號'],
  ['joinDate','入職日期'],['stage','目前階段'],['status','狀態'],['note','備註'],['pin','PIN雜湊（已停用）','PIN雜湊'],['createdAt','建立時間'],['branch','分校']];
const TCOLS = [['code','任務編號','編號'],['no','新人編號','新人工號'],['role','角色'],['stage','階段'],['title','階段名稱'],['topic','訓練主題'],
  ['content','訓練內容'],['goal','學習目標'],['assigned','派發日期'],['status','狀態'],['subText','提交成果'],['subAt','提交時間'],
  ['aiConclusion','AI結論'],['aiScore','AI評分'],['aiComment','AI點評'],['aiBy','評分方式'],['note','負責人備註'],
  ['auditStatus','稽核狀態'],['auditScore','稽核評分'],['auditOpinion','稽核意見'],['auditBy','稽核人'],['auditAt','稽核時間'],
  ['doneAt','完成時間'],['createdAt','建立時間'],['by','派發人']];
const LCOLS = [['name','名稱'],['url','網址']];
const DATE_KEYS = { joinDate: 1, assigned: 1 };                       // 只存日期
const TIME_KEYS = { createdAt: 1, subAt: 1, auditAt: 1, doneAt: 1 };  // 存時間
const NUM_KEYS = { stage: 1, aiScore: 1, auditScore: 1 };

// ======================== 網頁入口 ========================
function doGet() {
  // 工作台已搬到 train.dada-win.com，舊網址自動帶過去
  return HtmlService.createHtmlOutput('<p style="font:16px sans-serif">工作台已搬到 <a href="' + SITE_URL + '" target="_top">' + SITE_URL + '</a></p><script>window.top.location.href=' + JSON.stringify(SITE_URL) + '</scr' + 'ipt>')
    .setTitle('大大升學新人培訓工作台');
}

/** 給 train.dada-win.com 呼叫的 API：POST {fn, args} */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = API_[req.fn];
    if (!fn) throw new Error('未知的操作');
    out = fn.apply(null, Array.isArray(req.args) ? req.args : []);
  } catch (err) { out = { error: (err && err.message) || String(err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// ======================== 試算表讀寫 ========================
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name) {
  const s = ss_().getSheetByName(name);
  if (!s) throw new Error('找不到工作表「' + name + '」，請先執行 setup');
  return s;
}
function fmtDate_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function today_() { return fmtDate_(new Date()); }

function colIdx_(head, c) { let i = head.indexOf(c[1]); if (i < 0 && c[2]) i = head.indexOf(c[2]); return i; }
function read_(name, cols) {
  const s = sheet_(name), v = s.getDataRange().getValues();
  if (v.length < 2) return [];
  const head = v[0].map(String), idx = cols.map(c => colIdx_(head, c));
  return v.slice(1).map((r, i) => {
    const o = { _row: i + 2 };
    cols.forEach((c, j) => {
      let x = idx[j] >= 0 ? r[idx[j]] : '';
      const k = c[0];
      if (x instanceof Date) x = DATE_KEYS[k] ? fmtDate_(x) : x.getTime();
      else if (TIME_KEYS[k]) x = x === '' ? 0 : (isNaN(+x) ? (Date.parse(x) || 0) : +x);
      else if (NUM_KEYS[k]) x = x === '' || x === null ? null : Number(x);
      else x = x === null ? '' : String(x).trim();
      o[k] = x;
    });
    return o;
  }).filter(o => cols === PCOLS ? o.no : cols === TCOLS ? o.code : o.name);
}
function toCell_(k, v) {
  if (v === null || v === undefined) return '';
  if (TIME_KEYS[k]) return v ? new Date(v) : '';
  return v;
}
function append_(name, cols, o) {
  const s = sheet_(name), head = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
  const row = head.map(h => { const c = cols.find(c => c[1] === h || c[2] === h); return c ? toCell_(c[0], o[c[0]]) : ''; });
  s.appendRow(row);
}
function update_(name, cols, rowNo, patch) {
  const s = sheet_(name), head = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
  Object.keys(patch).forEach(k => {
    const c = cols.find(c => c[0] === k); if (!c) return;
    const i = colIdx_(head, c); if (i < 0) return;
    s.getRange(rowNo, i + 1).setValue(toCell_(k, patch[k]));
  });
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function migrateHeaders_() {
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty('HDR_V4')) return;
  [[SH.P, PCOLS], [SH.T, TCOLS]].forEach(([n, cols]) => {
    const s = ss_().getSheetByName(n); if (!s || s.getLastColumn() < 1) return;
    const r = s.getRange(1, 1, 1, s.getLastColumn()), head = r.getValues()[0].map(String);
    const nh = head.map(h => { const c = cols.find(c => c[2] === h); return c ? c[1] : h; });
    if (nh.join('|') !== head.join('|')) r.setValues([nh]);
  });
  p.setProperty('HDR_V4', '1');
}
function nextId_(people) {
  let max = 0; people.forEach(p => { const m = /^U(\d+)$/.exec(p.no); if (m) max = Math.max(max, +m[1]); });
  return 'U' + String(max + 1).padStart(3, '0');
}

// ======================== 身份 ========================
function ownerEmail_() { return (Session.getEffectiveUser().getEmail() || '').toLowerCase(); }
function hash_(pin) {
  const p = PropertiesService.getScriptProperties();
  let salt = p.getProperty('PIN_SALT');
  if (!salt) { salt = Utilities.getUuid(); p.setProperty('PIN_SALT', salt); }
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pin, Utilities.Charset.UTF_8));
}
function who_(token) {
  const people = read_(SH.P, PCOLS);
  let email = (Session.getActiveUser().getEmail() || '').toLowerCase(), me = null;
  const v = token ? CacheService.getScriptCache().get('tk_' + token) : null;
  if (v) {
    if (v.indexOf('email:') === 0) email = v.slice(6);
    else me = people.find(p => p.no === v.replace(/^no:/, '')) || null;
  }
  if (!me && email) me = people.find(p => p.email.toLowerCase() === email) || null;
  if (!me && email && email === ownerEmail_()) me = { no: '', name: '工作台擁有者', email, ident: IDENT.mgr, role: '' };
  return { me, people, email };
}
function newToken_(value) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('tk_' + token, value, 21600);   // 6 小時
  return token;
}
function isMgr_(me) { return !!me && ACTIVE(me) && (me.ident === IDENT.mgr || (me.email && me.email.toLowerCase() === ownerEmail_())); }
function canManage_(me, person) {
  if (!me || !person) return false;
  if (isMgr_(me)) return true;
  return me.ident === IDENT.mentor && person.mentor === me.no;
}
function need_(token, level) {
  const w = who_(token);
  if (!w.me) throw new Error('請先登入');
  if (!ACTIVE(w.me)) throw new Error('帳號尚未核准');
  if (level === 'staff' && !(isMgr_(w.me) || w.me.ident === IDENT.mentor)) throw new Error('僅培訓負責人或職場導師可以執行');
  if (level === 'mgr' && !isMgr_(w.me)) throw new Error('僅培訓負責人可以執行');
  return w;
}
function pub_(p) { const o = Object.assign({}, p); delete o.pin; delete o._row; o.hasPin = !!p.pin; return o; }

// 回傳結果統一包裝：錯誤時給 {error}
function safe_(fn) {
  try { return fn(); } catch (e) { return { error: (e && e.message) || String(e) }; }
}

// ======================== 給前端的 API ========================
function login(no, pin) {
  return safe_(() => {
    no = String(no || '').trim(); pin = String(pin || '').trim();
    if (!no || !pin) throw new Error('請輸入工號與 PIN');
    const c = CacheService.getScriptCache(), failKey = 'fail_' + no, fails = +(c.get(failKey) || 0);
    if (fails >= 5) throw new Error('錯誤次數過多，請 15 分鐘後再試');
    const p = read_(SH.P, PCOLS).find(x => x.no === no);
    if (!p || !p.pin || p.pin !== hash_(pin)) { c.put(failKey, String(fails + 1), 900); throw new Error('工號或 PIN 不正確'); }
    c.remove(failKey);
    if (p.ident === IDENT.pending) throw new Error('你的申請還在審核中，核准後就能登入');
    if (p.ident === IDENT.rejected) throw new Error('你的申請未通過，請洽培訓負責人');
    return { token: newToken_('no:' + no) };
  });
}
/** 用 Google 登入：驗證 Google 發的 ID token，換成工作台自己的登入憑證 */
function googleLogin(idToken) {
  return safe_(() => {
    const cid = PropertiesService.getScriptProperties().getProperty('GOOGLE_CLIENT_ID');
    if (!cid) throw new Error('尚未設定 Google 登入');
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(String(idToken || '')), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('Google 登入驗證失敗，請再試一次');
    const t = JSON.parse(res.getContentText());
    if (t.aud !== cid) throw new Error('Google 登入來源不符');
    if (['accounts.google.com', 'https://accounts.google.com'].indexOf(t.iss) < 0) throw new Error('Google 登入來源不符');
    if (String(t.email_verified) !== 'true' || !t.email) throw new Error('這個 Google 帳號的 Email 尚未驗證');
    if (+t.exp * 1000 < Date.now()) throw new Error('登入已過期，請再試一次');
    const email = String(t.email).toLowerCase();
    const p = read_(SH.P, PCOLS).find(x => x.email.toLowerCase() === email);
    return { token: newToken_(p ? 'no:' + p.no : 'email:' + email), email };
  });
}

function logout(token) { if (token) CacheService.getScriptCache().remove('tk_' + token); return { ok: true }; }

function boot(token, withLib) {
  return safe_(() => {
    try { migrateHeaders_(); } catch (e) {}
    const w = who_(token), me = w.me;
    const props = PropertiesService.getScriptProperties();
    const roleLabels = {}; Object.keys(LIB.ROLE_META).forEach(r => roleLabels[r] = LIB.ROLE_META[r].label);
    const base = { aiReady: !!props.getProperty('ANTHROPIC_API_KEY'), googleClientId: props.getProperty('GOOGLE_CLIENT_ID') || '', roleLabels, today: today_() };
    if (!me) return Object.assign(base, { me: null, googleEmail: w.email, branches: BRANCHES, roles: Object.keys(LIB.STAGES_BY_ROLE) });
    if (!ACTIVE(me)) return Object.assign(base, { me: pub_(me), mode: me.ident === IDENT.pending ? 'pending' : 'rejected', people: [], tasks: [], mentors: [], names: {} });
    // 內容庫與連結只給已核准的人
    base.links = linksMap_();
    if (withLib) { base.lib = LIB; base.docs = docsIndex_(); }
    const mgr = isMgr_(me);
    const visP = w.people.filter(ACTIVE).filter(p => mgr || p.no === me.no || (me.ident === IDENT.mentor && p.mentor === me.no));
    const nos = {}; visP.forEach(p => nos[p.no] = 1);
    const tasks = read_(SH.T, TCOLS).filter(t => nos[t.no]).map(t => { delete t._row; return t; });
    // 導師名單（指派用）：身份為負責人或導師者
    const mentors = mgr ? w.people.filter(p => p.ident === IDENT.mentor || p.ident === IDENT.mgr).map(p => ({ no: p.no, name: p.name })) : [];
    const names = {}; w.people.forEach(p => { if (nos[p.no] || p.no === me.mentor || p.ident !== IDENT.trainee) names[p.no] = p.name; });
    const applicants = mgr ? w.people.filter(p => p.ident === IDENT.pending).map(pub_) : [];
    return Object.assign(base, { applicants, branches: BRANCHES, me: pub_(me), mode: mgr ? 'manager' : me.ident === IDENT.mentor ? 'mentor' : 'trainee', people: visP.map(pub_), tasks, mentors, names });
  });
}

function savePerson(token, o, isNew) {
  return safe_(() => withLock_(() => {
    const w = need_(token, 'mgr');
    o = o || {};
    const name = String(o.name || '').trim();
    const email = String(o.email || '').trim().toLowerCase();
    if (!name) throw new Error('姓名必填');
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('請填寫對方登入用的 Google 帳號（Email）');
    const ident = [IDENT.mgr, IDENT.mentor, IDENT.trainee].indexOf(o.ident) >= 0 ? o.ident : IDENT.trainee;
    const role = LIB.STAGES_BY_ROLE[o.role] ? o.role : '';
    if (ident === IDENT.trainee && !role) throw new Error('新人必須選擇培訓角色');
    const ex = isNew ? null : w.people.find(p => p.no === String(o.no || ''));
    if (!isNew && !ex) throw new Error('找不到這位人員');
    const dup = w.people.find(p => p.email.toLowerCase() === email && p.ident !== IDENT.rejected && (!ex || p.no !== ex.no));
    if (dup) throw new Error('這個 Google 帳號已經是「' + dup.name + '」（' + dup.ident + '）');
    if (o.mentor && !w.people.some(x => x.no === o.mentor && ACTIVE(x))) throw new Error('找不到這位導師');
    const rec = { name, email, ident, role, mentor: String(o.mentor || ''), joinDate: o.joinDate || '', note: String(o.note || ''), branch: String(o.branch || (ex && ex.branch) || '') };
    if (isNew) {
      const old = w.people.find(p => p.email.toLowerCase() === email && p.ident === IDENT.rejected);
      const no = old ? old.no : nextId_(w.people);
      Object.assign(rec, { no, stage: role ? 1 : null, status: role ? '培訓中' : '', createdAt: Date.now() });
      if (old) update_(SH.P, PCOLS, old._row, rec); else append_(SH.P, PCOLS, rec);
      if (role && o.first) addTask_(no, role, 1, {}, w.me);
    } else {
      if (role && !ex.role) { rec.stage = 1; rec.status = '培訓中'; }
      update_(SH.P, PCOLS, ex._row, rec);
    }
    return boot(token);
  }));
}

function setMentor(token, no, mentorNo) {
  return safe_(() => withLock_(() => {
    const w = need_(token, 'mgr'), p = w.people.find(x => x.no === no);
    if (!p) throw new Error('找不到這位新人');
    if (mentorNo && !w.people.some(x => x.no === mentorNo)) throw new Error('找不到這位導師');
    update_(SH.P, PCOLS, p._row, { mentor: mentorNo || '' });
    return boot(token);
  }));
}

/** 同仁自行申請加入：必須先用 Google 登入 */
function apply(o, token) {
  return safe_(() => withLock_(() => {
    o = o || {};
    const v = token ? (CacheService.getScriptCache().get('tk_' + token) || '') : '';
    let email = v.indexOf('email:') === 0 ? v.slice(6) : '';
    if (!email && v.indexOf('no:') === 0) { const q = read_(SH.P, PCOLS).find(p => p.no === v.slice(3)); email = q ? q.email.toLowerCase() : ''; }
    if (!email) throw new Error('請先用 Google 帳號登入，再申請加入');
    const c = CacheService.getScriptCache(), n = +(c.get('apply_count') || 0);
    if (n >= 60) throw new Error('目前申請人數過多，請 1 小時後再試');
    const name = String(o.name || '').trim();
    if (!name) throw new Error('姓名必填');
    const people = read_(SH.P, PCOLS);
    const ex = people.find(p => p.email.toLowerCase() === email);
    if (ex && ex.ident !== IDENT.rejected) throw new Error(ex.ident === IDENT.pending ? '你已經送出申請，請等待審核' : '這個 Google 帳號已經有權限，請重新整理');
    const no = ex ? ex.no : nextId_(people);
    const rec = { no, name, email, ident: IDENT.pending, role: '', mentor: '', joinDate: o.joinDate || '', stage: null, status: '待審核',
      note: String(o.note || '').slice(0, 200), pin: '', createdAt: Date.now(), branch: '' };
    if (ex) update_(SH.P, PCOLS, ex._row, rec); else append_(SH.P, PCOLS, rec);
    c.put('apply_count', String(n + 1), 3600);
    c.put('tk_' + token, 'no:' + no, 21600);
    return { ok: true };
  }));
}

/** 負責人審核申請 */
function review(token, no, approve, o) {
  return safe_(() => withLock_(() => {
    const w = need_(token, 'mgr'), p = w.people.find(x => x.no === no);
    if (!p || p.ident !== IDENT.pending) throw new Error('找不到這筆待審核申請');
    o = o || {};
    if (!approve) { update_(SH.P, PCOLS, p._row, { ident: IDENT.rejected, status: '已拒絕', note: p.note + (o.reason ? '｜拒絕原因：' + o.reason : '') }); return boot(token); }
    const ident = [IDENT.mgr, IDENT.mentor, IDENT.trainee].indexOf(o.ident) >= 0 ? o.ident : IDENT.trainee;
    const role = LIB.STAGES_BY_ROLE[o.role] ? o.role : '';
    if (ident === IDENT.trainee && !role) throw new Error('新人必須選擇培訓角色');
    if (o.mentor && !w.people.some(x => x.no === o.mentor && ACTIVE(x))) throw new Error('找不到這位導師');
    if (o.branch && BRANCHES.indexOf(o.branch) < 0) throw new Error('分校不在名單中');
    update_(SH.P, PCOLS, p._row, { ident, role, branch: o.branch || '', mentor: o.mentor || '', joinDate: o.joinDate || p.joinDate || today_(), stage: role ? 1 : null, status: role ? '培訓中' : '' });
    if (role && o.first) addTask_(no, role, 1, {}, w.me);
    return boot(token);
  }));
}

function addTask_(no, role, stageNo, o, by) {
  const lib = LIB.STAGES_BY_ROLE[role], m = lib.find(s => s.no === stageNo) || lib[0];
  const all = read_(SH.T, TCOLS);
  let max = 0; all.forEach(t => { const x = /^A-(\d+)$/.exec(t.code); if (x) max = Math.max(max, +x[1]); });
  const code = 'A-' + String(max + 1).padStart(3, '0');
  append_(SH.T, TCOLS, { code, no, role, stage: m.no, title: m.title, topic: o.topic || m.title, content: o.content || m.content,
    goal: o.goal || m.goal || '', assigned: o.assigned || today_(), status: ST.wait, createdAt: Date.now(), by: by ? by.name : '系統' });
  const p = read_(SH.P, PCOLS).find(x => x.no === no);
  if (p) update_(SH.P, PCOLS, p._row, { stage: m.no, status: '培訓中' });
  return code;
}

function assign(token, o) {
  return safe_(() => withLock_(() => {
    const w = need_(token, 'staff'), p = w.people.find(x => x.no === o.no);
    if (!p || !p.role) throw new Error('找不到這位新人');
    if (!canManage_(w.me, p)) throw new Error('只能派發給自己帶領的新人');
    addTask_(p.no, p.role, Math.max(1, Math.floor(+o.stage || 1)), o, w.me);
    return boot(token);
  }));
}

function task_(code) {
  const t = read_(SH.T, TCOLS).find(x => x.code === code);
  if (!t) throw new Error('找不到任務 ' + code);
  return t;
}

function submit(token, code, text) {
  return safe_(() => withLock_(() => {
    const w = need_(token), t = task_(code);
    if (t.no !== w.me.no) throw new Error('只能提交自己的任務');
    if ([ST.wait, ST.redo, ST.check].indexOf(t.status) < 0) throw new Error('這個任務目前不能提交（' + t.status + '）');
    text = String(text || '').trim();
    if (text.length < 10) throw new Error('成果太短，請至少寫 10 個字');
    if (text.length > 20000) throw new Error('成果太長，請精簡到 20000 字以內');
    update_(SH.T, TCOLS, t._row, { subText: text, subAt: Date.now(), status: ST.check });
    return boot(token);
  }));
}

function canTask_(w, t) {
  const p = w.people.find(x => x.no === t.no);
  if (!canManage_(w.me, p)) throw new Error('只能管理自己帶領的新人');
  return p;
}

function aiReview(token, code) {
  return safe_(() => {
    const w = need_(token, 'staff'), t = task_(code);
    canTask_(w, t);
    if (t.status !== ST.check) throw new Error('這個任務沒有待檢查的提交');
    runAi_(t, w.me.name);
    return boot(token);
  });
}

function manualScore(token, code, score, comment) {
  return safe_(() => withLock_(() => {
    const w = need_(token, 'staff'), t = task_(code);
    canTask_(w, t);
    if (t.status !== ST.check) throw new Error('這個任務沒有待檢查的提交');
    const sc = Math.round(+score);
    if (!(sc >= 0 && sc <= 100)) throw new Error('分數需為 0–100');
    update_(SH.T, TCOLS, t._row, { aiConclusion: sc >= PASS_SCORE ? '通過' : '需改進', aiScore: sc, aiComment: comment || '（手動評分）', aiBy: '手動：' + w.me.name, status: ST.confirm });
    return boot(token);
  }));
}

function decide(token, code, ok, note) {
  return safe_(() => withLock_(() => {
    const w = need_(token, 'staff'), t = task_(code), p = canTask_(w, t);
    if (t.status !== ST.confirm) throw new Error('這個任務不在待確認狀態');
    const lib = LIB.STAGES_BY_ROLE[t.role] || LIB.STAGES_BY_ROLE[p.role], last = t.stage >= lib.length;
    note = String(note || '').trim();
    if (!ok) {
      update_(SH.T, TCOLS, t._row, { status: ST.redo, note: note || '本階段需修改後再次提交', subText: '', subAt: '',
        aiConclusion: '', aiScore: null, aiComment: '', aiBy: '', auditStatus: '', auditScore: null, auditOpinion: '', auditBy: '', auditAt: '' });
    } else if (last) {
      update_(SH.T, TCOLS, t._row, { status: ST.grad, note: note || '全部階段完成，准予結業', doneAt: Date.now() });
      update_(SH.P, PCOLS, p._row, { status: '已結業' });
    } else {
      update_(SH.T, TCOLS, t._row, { status: ST.pass, note, doneAt: Date.now() });
      addTask_(t.no, t.role || p.role, t.stage + 1, {}, w.me);
    }
    return boot(token);
  }));
}

function audit(token, code, decision, score, opinion) {
  return safe_(() => withLock_(() => {
    const w = need_(token, 'staff'), t = task_(code);
    canTask_(w, t);
    if ([ST.confirm, ST.pass, ST.grad].indexOf(t.status) < 0 || t.aiScore === null) throw new Error('這個任務還沒有可稽核的評分');
    opinion = String(opinion || '').trim();
    if (decision === 'reopen') {
      if (t.status !== ST.confirm) throw new Error('已派發的任務不能打回重評');
      update_(SH.T, TCOLS, t._row, { status: ST.check, aiConclusion: '', aiScore: null, aiComment: '', aiBy: '', auditStatus: '打回重評', auditOpinion: opinion, auditBy: w.me.name, auditAt: Date.now(), auditScore: null });
    } else {
      let sc = t.aiScore;
      if (decision === 'override') { sc = Math.round(+score); if (!(sc >= 0 && sc <= 100)) throw new Error('分數需為 0–100'); }
      else if (decision !== 'confirm') throw new Error('無效的稽核決定');
      update_(SH.T, TCOLS, t._row, { auditStatus: decision === 'confirm' ? '已確認' : '已覆蓋', auditScore: sc,
        auditOpinion: opinion || (decision === 'confirm' ? '確認 AI 評分' : '主管覆蓋評分'), auditBy: w.me.name, auditAt: Date.now() });
    }
    return boot(token);
  }));
}

function linksMap_() {
  const m = {}; try { read_(SH.L, LCOLS).forEach(l => { if (/^https:\/\//.test(l.url)) m[l.name] = l.url; }); } catch (e) {}
  return m;
}
function saveLinks(token, links) {
  return safe_(() => withLock_(() => {
    need_(token, 'mgr');
    const s = sheet_(SH.L), rows = [];
    Object.keys(links || {}).forEach(n => { const u = String(links[n] || '').trim(); if (u) { if (!/^https:\/\//.test(u)) throw new Error('「' + n + '」的網址需以 https:// 開頭'); rows.push([n, u]); } });
    if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 2).clearContent();
    if (rows.length) s.getRange(2, 1, rows.length, 2).setValues(rows);
    return boot(token);
  }));
}

// ======================== Claude AI 檢查 ========================
function runAi_(t, byName) {
  const props = PropertiesService.getScriptProperties(), key = props.getProperty('ANTHROPIC_API_KEY');
  if (!key) throw new Error('尚未設定 ANTHROPIC_API_KEY，請改用手動評分或請負責人設定');
  const lib = LIB.STAGES_BY_ROLE[t.role] || [], m = lib.find(s => s.no === t.stage) || {}, label = (LIB.ROLE_META[t.role] || {}).label || t.role;
  const prompt = '你是補習班「大大升學」的' + label + '培訓導師，要檢查新人本階段的成果。請用繁體中文（台灣用語）。\n' +
    '評分 0–100：' + PASS_SCORE + ' 分以上為「通過」，未達為「需改進」。依據驗收標準、內容是否具體（有實際案例、做法、反思與改進），不要只看字數。\n\n' +
    '角色：' + label + '\n階段：' + t.stage + '｜' + t.title + '\n訓練主題：' + t.topic + '\n訓練內容：' + t.content +
    '\n學習目標：' + (t.goal || m.goal || '') + '\n驗收標準：' + (m.acceptance || '（未設定）') +
    '\n\n新人提交的成果：\n"""\n' + t.subText + '\n"""\n\n' +
    '只回傳 JSON，不要其他文字：{"conclusion":"通過"或"需改進","score":整數,"highlights":["亮點"],"suggestions":["具體建議"]}，亮點與建議各 1–3 點，每點一句話。';
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: props.getProperty('AI_MODEL') || DEFAULT_MODEL, max_tokens: 1200, messages: [{ role: 'user', content: prompt }] })
  });
  const code = res.getResponseCode(), body = res.getContentText();
  if (code === 429 || code === 529) throw new Error('AI 服務忙碌，請稍後再試');
  if (code !== 200) throw new Error('AI 服務回傳錯誤 ' + code + '：' + body.slice(0, 200));
  const text = (JSON.parse(body).content || []).filter(c => c.type === 'text').map(c => c.text).join('');
  const j = text.match(/\{[\s\S]*\}/);
  if (!j) throw new Error('AI 回覆格式不正確，請改用手動評分');
  const r = JSON.parse(j[0]);
  const sc = Math.max(0, Math.min(100, Math.round(+r.score || 0)));
  const comment = '【亮點】' + (r.highlights || []).join('；') + '\n【建議】' + (r.suggestions || []).join('；');
  withLock_(() => {
    const cur = task_(t.code);
    if (cur.status !== ST.check || cur.subAt !== t.subAt) return;   // 檢查期間新人又改了提交，就不覆蓋
    update_(SH.T, TCOLS, cur._row, { aiConclusion: sc >= PASS_SCORE ? '通過' : '需改進', aiScore: sc, aiComment: comment, aiBy: 'AI（' + byName + '）', status: ST.confirm });
  });
}

function batchAi(token) {
  return safe_(() => {
    const w = need_(token, 'staff');
    const ls = read_(SH.T, TCOLS).filter(t => t.status === ST.check && canManage_(w.me, w.people.find(p => p.no === t.no)));
    const r = aiLoop_(ls, w.me.name, 240000);
    return Object.assign(boot(token), { batch: r });
  });
}
function aiLoop_(ls, byName, budgetMs) {
  const start = Date.now(); let ok = 0, fail = 0, left = 0;
  for (let i = 0; i < ls.length; i++) {
    if (Date.now() - start > budgetMs) { left = ls.length - i; break; }
    try { runAi_(ls[i], byName); ok++; } catch (e) { fail++; if (/忙碌|API_KEY/.test(e.message)) { left = ls.length - i - 1; break; } }
  }
  return { ok, fail, left };
}

// ======================== 定時任務 ========================
/** 每天 00:30：檢查全部「待檢查」任務 */
function nightlyCheck() {
  const ls = read_(SH.T, TCOLS).filter(t => t.status === ST.check);
  const r = aiLoop_(ls, '夜間自動檢查', 300000);
  console.log('夜間 AI 檢查：完成 ' + r.ok + '、失敗 ' + r.fail + '、未處理 ' + r.left);
}

/** 每天 08:00：寄提醒信給負責人與導師（待確認、待檢查、逾期） */
function morningReminder() {
  const people = read_(SH.P, PCOLS), tasks = read_(SH.T, TCOLS), now = new Date();
  const name = no => (people.find(p => p.no === no) || {}).name || no;
  const age = t => { const d = t.assigned ? new Date(t.assigned + 'T00:00:00+08:00') : null; return d ? Math.floor((now - d) / 864e5) : 0; };
  const url = SITE_URL;
  people.filter(p => p.email && ACTIVE(p) && (p.ident === IDENT.mgr || p.ident === IDENT.mentor)).forEach(me => {
    const mine = tasks.filter(t => canManage_(me, people.find(p => p.no === t.no)));
    const c = mine.filter(t => t.status === ST.confirm), k = mine.filter(t => t.status === ST.check);
    const o = mine.filter(t => (t.status === ST.wait || t.status === ST.redo) && age(t) >= OVERDUE_DAYS);
    const ap = isMgr_(me) ? people.filter(p => p.ident === IDENT.pending).length : 0;
    if (!c.length && !k.length && !o.length && !ap) return;
    const line = t => '・' + name(t.no) + '　階段 ' + t.stage + '｜' + t.title + (t.aiScore !== null ? '（AI ' + t.aiScore + ' 分）' : '');
    const body = me.name + ' 早安：\n\n' +
      (c.length ? '【待確認派發 ' + c.length + ' 件】\n' + c.map(line).join('\n') + '\n\n' : '') +
      (k.length ? '【待檢查 ' + k.length + ' 件】\n' + k.map(line).join('\n') + '\n\n' : '') +
      (ap ? '【待審核申請 ' + ap + ' 位】請到工作台「訓練看板」審核\n\n' : '') +
      (o.length ? '【逾期未提交 ' + o.length + ' 件】\n' + o.map(t => line(t) + '，已 ' + age(t) + ' 天').join('\n') + '\n\n' : '') +
      '請在 09:00 前完成確認與派發：' + url + '\n\n（大大升學新人培訓工作台自動寄出）';
    MailApp.sendEmail(me.email, '【培訓工作台】今日待辦：' + (ap ? '待審核 ' + ap + '、' : '') + '待確認 ' + c.length + '、待檢查 ' + k.length + '、逾期 ' + o.length, body);
  });
}

// ======================== 初始化（執行一次） ========================
function setup() {
  const ss = ss_();
  ss.setSpreadsheetTimeZone(TZ);
  const mk = (name, cols, widths) => {
    let s = ss.getSheetByName(name);
    if (!s) s = ss.insertSheet(name);
    if (s.getLastRow() === 0) s.getRange(1, 1, 1, cols.length).setValues([cols.map(c => c[1])]);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, cols.length).setFontWeight('bold').setBackground('#111111').setFontColor('#ffffff');
    (widths || []).forEach((w, i) => s.setColumnWidth(i + 1, w));
    return s;
  };
  const P = mk(SH.P, PCOLS, [80, 90, 200, 70, 90, 100, 100, 80, 80, 200, 120, 140, 70]);
  mk(SH.T, TCOLS);
  const L = mk(SH.L, LCOLS, [320, 420]);
  // 工號、日期欄設為純文字，避免被自動轉格式
  P.getRange('A:A').setNumberFormat('@'); P.getRange('F:G').setNumberFormat('@');
  ss.getSheetByName(SH.T).getRange('B:B').setNumberFormat('@'); ss.getSheetByName(SH.T).getRange('I:I').setNumberFormat('@');
  // 隱藏 PIN 雜湊欄
  P.hideColumns(PCOLS.findIndex(c => c[0] === 'pin') + 1);
  // 預填待補連結名稱
  if (L.getLastRow() < 2) {
    const names = {};
    LIB.SYSTEM_LINKS.forEach(x => names[x.name] = 1);
    (LIB.RESOURCE_HUB.dashboardLinks || []).forEach(x => names[x.name] = /^https:/.test(x.link) ? x.link : (names[x.name] || 1));
    Object.keys(LIB.STAGES_BY_ROLE).forEach(r => LIB.STAGES_BY_ROLE[r].forEach(s => (s.resources || []).forEach(x => { if (/待補/.test(x.link || '')) names[x.name] = 1; })));
    const rows = Object.keys(names).map(n => [n, names[n] === 1 ? '' : names[n]]);
    if (rows.length) L.getRange(2, 1, rows.length, 2).setValues(rows);
  }
  // 擁有者加為負責人
  const me = ownerEmail_();
  if (me && !read_(SH.P, PCOLS).some(p => p.email.toLowerCase() === me)) {
    append_(SH.P, PCOLS, { no: 'ADMIN', name: '培訓負責人', email: me, ident: IDENT.mgr, role: '', createdAt: Date.now() });
  }
  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  // 定時任務：先清掉舊的再建立
  ScriptApp.getProjectTriggers().forEach(t => { if (['nightlyCheck', 'morningReminder'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('nightlyCheck').timeBased().everyDays(1).atHour(0).nearMinute(30).inTimezone(TZ).create();
  ScriptApp.newTrigger('morningReminder').timeBased().everyDays(1).atHour(8).nearMinute(0).inTimezone(TZ).create();
  console.log('完成：已建立工作表與定時任務。下一步：設定 ANTHROPIC_API_KEY，再部署成網頁應用程式。');
}

// ======================== 試算表選單（給負責人用） ========================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('培訓工作台')
    .addItem('① 初始化（第一次執行）', 'setup')
    .addItem('② 設定 Claude API 金鑰', 'menuApiKey')
    .addItem('③ 設定 Google 登入用戶端 ID', 'menuClientId')
    .addSeparator()
    .addItem('立即執行 AI 檢查（全部待檢查）', 'nightlyCheck')
    .addItem('立即寄出今日提醒信', 'morningReminder')
    .addToUi();
}
function menuApiKey() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('設定 Claude API 金鑰', '貼上 Anthropic API 金鑰（sk-ant- 開頭）。金鑰只存在指令碼屬性，不會出現在試算表。', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const k = r.getResponseText().trim();
  if (!/^sk-ant-/.test(k)) { ui.alert('格式不正確，金鑰應以 sk-ant- 開頭'); return; }
  PropertiesService.getScriptProperties().setProperty('ANTHROPIC_API_KEY', k);
  ui.alert('已儲存。工作台的「AI 檢查」按鈕和每晚 00:30 的自動檢查都會使用這把金鑰。');
}

// ======================== 教材庫 ========================
// 工作表「教材庫」：文件代號｜標題｜來源檔案｜排序｜段落｜內容（內容超過單格上限時分成多列）
function docRows_() {
  const s = ss_().getSheetByName(SH.D);
  if (!s || s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, 6).getValues().filter(r => r[0]);
}
function docsIndex_() {
  const m = {};
  docRows_().forEach(r => { const id = String(r[0]); if (!m[id]) m[id] = { id, title: String(r[1]), source: String(r[2]), order: +r[3] || 0, size: 0 }; m[id].size += String(r[5]).length; });
  return Object.keys(m).map(k => m[k]).sort((a, b) => a.order - b.order);
}
function getDoc(token, id) {
  return safe_(() => {
    need_(token);
    const rows = docRows_().filter(r => String(r[0]) === String(id)).sort((a, b) => (+a[4]) - (+b[4]));
    if (!rows.length) throw new Error('找不到這份教材');
    return { id: String(id), title: String(rows[0][1]), source: String(rows[0][2]), html: rows.map(r => String(r[5])).join('') };
  });
}

// ======================== API 對照表 ========================
const API_ = { boot, googleLogin, getDoc, logout, apply, review, savePerson, setMentor, assign, submit, aiReview, manualScore, decide, audit, saveLinks, batchAi };

function menuClientId() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('設定 Google 登入用戶端 ID', '貼上 Google Cloud「OAuth 用戶端 ID」（.apps.googleusercontent.com 結尾）。', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const v = r.getResponseText().trim();
  if (!/\.apps\.googleusercontent\.com$/.test(v)) { ui.alert('格式不正確'); return; }
  PropertiesService.getScriptProperties().setProperty('GOOGLE_CLIENT_ID', v);
  ui.alert('已儲存，train.dada-win.com 會出現「用 Google 登入」按鈕。');
}
