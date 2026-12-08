/* 以書映光《大醫院小醫師》｜有聲接力 × 徵件寫作 後端（Google Apps Script）
 * 部署：擴充功能 → Apps Script → 貼上本檔 → 改下面第 8 行密碼 → 部署 → 網頁應用程式
 *       （執行身分：我；存取權：所有人）→ 把 /exec 網址交給 Claude 填進 config.js
 * 學生資料存在這份試算表；錄音存在你的雲端硬碟資料夾「以書映光錄音」。
 * 密碼只在這裡，GitHub 上沒有。
 */
/* ====== 老師要改的設定 ====== */
const PASSWORD = "change-me"; // ← 第 8 行：改成 10 字以上、英數混合的教師密碼
const CLASSES = ["902"];      // ← 參加的班級，例如 ["901","902","903"]
const TEXT_FOLDER_ID = "1FHKJ-VfoLehM8IQbpjsAmT0bOqfoBtfk"; // 雲端「章節文字檔」資料夾
const AUDIO_FOLDER_NAME = "以書映光錄音";
const DRAW_CHAPTERS = [1,2,3,4,5,6,7,8,9,10]; // 抽籤範圍（只想抽第 7–9 章就改成 [7,8,9]）
/* =========================== */

const CHAPTERS = [null,"PMPMP症候群","官方說法","忙與盲","我們都愛這個錯","大國手","我不是菜鳥","遊戲規則","子不語","人子","遠方的燈"];
/* 故事代號（無劇透報幕用）：章 → 代號 */
const STORY_CODE = {1:"F",2:"C",3:"H",4:"A",5:"J",6:"D",7:"B",8:"G",9:"E",10:"I"};
/* 錄音段落：[章, 段, 起頁, 迄頁]，每段約 1,200 字、朗讀約 5 分鐘 */
const SEGS = [[1,1,8,11],[1,2,12,15],[1,3,16,19],[2,1,22,26],[2,2,27,31],[2,3,32,37],[3,1,40,43],[3,2,44,47],[3,3,48,51],[3,4,52,55],[3,5,56,61],[4,1,64,67],[4,2,68,71],[4,3,72,75],[4,4,76,80],[4,5,81,84],[5,1,86,90],[5,2,91,95],[5,3,96,100],[5,4,101,106],[6,1,108,112],[6,2,113,117],[6,3,118,122],[6,4,123,128],[7,1,130,134],[7,2,135,139],[7,3,140,143],[7,4,144,147],[7,5,148,152],[8,1,154,159],[8,2,160,164],[8,3,165,169],[8,4,170,175],[9,1,178,182],[9,2,183,188],[9,3,189,193],[9,4,194,198],[9,5,199,203],[9,6,204,209],[10,1,212,215],[10,2,216,219],[10,3,220,223]];

const SH_DATA = "資料（程式用）", SH_LOG = "紀錄（老師看）", SH_DRAFT = "雲端草稿", SH_SET = "設定";
const DATA_HEAD = ["key","班級","座號","姓名","draw","audio","vote","essay","upd"];
const LOG_HEAD = ["時間","班級","座號","姓名","項目","內容摘要","字數","用時(秒)","連結"];

function doGet() { return out_({ ok: true, app: "yishu-doctor", time: new Date().toISOString() }); }

function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents || "{}"); } catch (err) { return out_({ ok: false, error: "bad json" }); }
  const a = req.action;
  const readOnly = { pool: 1, info: 1, list: 1, me: 1, segText: 1, classAudio: 1, draftLoad: 1, login: 1 };
  const lock = LockService.getScriptLock();
  if (!readOnly[a]) { if (!lock.tryLock(20000)) return out_({ ok: false, error: "系統忙碌，請再按一次" }); }
  try {
    switch (a) {
      case "info": return out_(info_());
      case "login": return out_({ ok: checkPw_(req.password) });
      case "me": return out_(me_(req));
      case "draw": return out_(draw_(req));
      case "pool": return out_(pool_(req));
      case "segText": return out_(segText_(req));
      case "uploadAudio": return out_(uploadAudio_(req));
      case "vote": return out_(vote_(req));
      case "submitEssay": return out_(submitEssay_(req));
      case "classAudio": return out_(classAudio_(req));
      case "list": return out_(list_(req));
      case "setSetting": return out_(setSetting_(req));
      case "delStudent": return out_(delStudent_(req));
      case "resetDraw": return out_(resetDraw_(req));
      case "clearClass": return out_(clearClass_(req));
      case "draftSave": return out_(draftSave_(req));
      case "draftLoad": return out_(draftLoad_(req));
      default: return out_({ ok: false, error: "unknown action" });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally { try { lock.releaseLock(); } catch (x) {} }
}

/* ---------- 共用 ---------- */
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name, head) {
  let sh = ss_().getSheetByName(name);
  if (!sh) { sh = ss_().insertSheet(name); if (head) { sh.appendRow(head); sh.setFrozenRows(1); } }
  return sh;
}
function safe_(s) { s = String(s == null ? "" : s); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function clip_(s, n) { return String(s == null ? "" : s).slice(0, n); }
function now_() { return new Date(); }
function fmt_(d) { return Utilities.formatDate(d, "Asia/Taipei", "yyyy/MM/dd HH:mm:ss"); }

function checkPw_(pw) {
  const c = CacheService.getScriptCache();
  const fails = Number(c.get("pwfail") || 0);
  if (fails >= 5) return false;
  if (!pw || PASSWORD === "change-me" || pw !== PASSWORD) { c.put("pwfail", String(fails + 1), 600); return false; }
  c.remove("pwfail"); return true;
}
function who_(req) {
  const cls = String(req.cls || "").trim(), seat = Number(req.seat), name = clip_(String(req.name || "").trim(), 10);
  if (CLASSES.indexOf(cls) < 0) throw new Error("班級不在名單中");
  if (!(seat >= 1 && seat <= 60 && Math.floor(seat) === seat)) throw new Error("座號需為 1～60");
  if (!name) throw new Error("請填姓名");
  return { cls: cls, seat: seat, name: name, key: cls + "|" + seat };
}
function settings_() {
  const sh = sheet_(SH_SET, ["key", "value"]); const v = sh.getDataRange().getValues(); const o = {};
  for (let i = 1; i < v.length; i++) o[v[i][0]] = v[i][1];
  return o;
}
function setSetting_(req) {
  if (!checkPw_(req.password)) return { ok: false, error: "密碼錯誤" };
  const sh = sheet_(SH_SET, ["key", "value"]); const v = sh.getDataRange().getValues();
  const key = clip_(req.key, 40), val = clip_(req.value, 200);
  for (let i = 1; i < v.length; i++) if (v[i][0] === key) { sh.getRange(i + 1, 2).setValue(safe_(val)); return { ok: true }; }
  sh.appendRow([key, safe_(val)]); return { ok: true };
}

/* 資料列讀寫 */
function rows_() {
  const sh = sheet_(SH_DATA, DATA_HEAD); const v = sh.getDataRange().getValues(); const list = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    const r = { row: i + 1, key: v[i][0], cls: String(v[i][1]), seat: Number(v[i][2]), name: String(v[i][3]).replace(/^'/, "") };
    ["draw", "audio", "vote", "essay"].forEach(function (k, j) { try { r[k] = v[i][4 + j] ? JSON.parse(v[i][4 + j]) : null; } catch (x) { r[k] = null; } });
    r.upd = v[i][8]; list.push(r);
  }
  return list;
}
function find_(w) { const all = rows_(); for (let i = 0; i < all.length; i++) if (all[i].key === w.key) return all[i]; return null; }
function getOrCreate_(w) {
  let r = find_(w);
  if (r) { if (r.name !== w.name) throw new Error("這個座號已用「" + r.name.slice(0, 1) + "○○」登記，若登記錯了請找老師"); return r; }
  const sh = sheet_(SH_DATA, DATA_HEAD);
  sh.appendRow([w.key, w.cls, w.seat, safe_(w.name), "", "", "", "", fmt_(now_())]);
  return find_(w);
}
function put_(r, field, obj) {
  const col = DATA_HEAD.indexOf(field) + 1; const sh = sheet_(SH_DATA, DATA_HEAD);
  sh.getRange(r.row, col).setValue(obj ? JSON.stringify(obj) : "");
  sh.getRange(r.row, 9).setValue(fmt_(now_()));
}
function log_(w, item, summary, len, secs, link) {
  sheet_(SH_LOG, LOG_HEAD).appendRow([fmt_(now_()), w.cls, w.seat, safe_(w.name), item, safe_(clip_(summary, 300)), len || "", secs || "", link || ""]);
}
function segInfo_(idx) {
  const s = SEGS[idx]; const code = STORY_CODE[s[0]];
  return { idx: idx, no: idx + 1, chapter: s[0], title: CHAPTERS[s[0]], part: s[1], from: s[2], to: s[3], code: code,
    total: SEGS.filter(function (x) { return x[0] === s[0]; }).length };
}

/* ---------- 學生 ---------- */
function info_() {
  return { ok: true, classes: CLASSES, chapters: CHAPTERS.slice(1), drawChapters: DRAW_CHAPTERS,
    segCount: SEGS.filter(function (s) { return DRAW_CHAPTERS.indexOf(s[0]) >= 0; }).length };
}
function me_(req) {
  const w = who_(req); const r = find_(w);
  if (r && r.name !== w.name) return { ok: false, error: "這個座號已用「" + r.name.slice(0, 1) + "○○」登記，若登記錯了請找老師" };
  if (!r) return { ok: true, me: null };
  return { ok: true, me: { draw: r.draw ? segInfo_(r.draw.idx) : null, audio: r.audio, vote: r.vote,
    essay: r.essay ? { count: r.essay.count, time: r.essay.time, mode: r.essay.mode } : null } };
}
function draw_(req) {
  const w = who_(req); const r = getOrCreate_(w);
  if (r.draw) return { ok: true, draw: segInfo_(r.draw.idx), again: true };
  const taken = {}; rows_().forEach(function (x) { if (x.cls === w.cls && x.draw) taken[x.draw.idx] = 1; });
  const count = {}; DRAW_CHAPTERS.forEach(function (c) { count[c] = 0; });
  SEGS.forEach(function (s, i) { if (taken[i] && count[s[0]] != null) count[s[0]]++; });
  let cands = DRAW_CHAPTERS.filter(function (c) { return SEGS.some(function (s, i) { return s[0] === c && !taken[i]; }); });
  let idx;
  if (!cands.length) {
    return { ok: false, error: "籤筒裡的籤已經全部抽完了（每一段只分配給一位同學），請找老師。" };
  } else {
    const min = Math.min.apply(null, cands.map(function (c) { return count[c]; }));
    cands = cands.filter(function (c) { return count[c] === min; });
    const ch = cands[Math.floor(Math.random() * cands.length)];
    for (let i = 0; i < SEGS.length; i++) if (SEGS[i][0] === ch && !taken[i]) { idx = i; break; }
  }
  put_(r, "draw", { idx: idx, time: fmt_(now_()) });
  const s = segInfo_(idx);
  log_(w, "抽籤", "故事" + s.code + " 第" + s.part + "段（第" + s.chapter + "章〈" + s.title + "〉P." + s.from + "–" + s.to + "）");
  return { ok: true, draw: s };
}
/* 籤筒：本班哪些籤號已被抽走（不回傳姓名、不回傳篇名） */
function pool_(req) {
  const cls = String(req.cls || ""); if (CLASSES.indexOf(cls) < 0) return { ok: false, error: "班級不在名單中" };
  const taken = [];
  rows_().forEach(function (x) { if (x.cls === cls && x.draw) taken.push(x.draw.idx); });
  const all = SEGS.map(function (s, i) { return i; }).filter(function (i) { return DRAW_CHAPTERS.indexOf(SEGS[i][0]) >= 0; });
  return { ok: true, all: all, taken: taken };
}
function chapterPages_(ch) {
  const c = CacheService.getScriptCache(); const key = "ch" + ch; const hit = c.get(key);
  if (hit) return JSON.parse(hit);
  const tag = "第" + (ch < 10 ? "0" + ch : ch) + "章";
  const it = DriveApp.getFolderById(TEXT_FOLDER_ID).getFiles(); let txt = "";
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf(tag) >= 0 && /\.txt$/.test(f.getName())) { txt = f.getBlob().getDataAsString("UTF-8"); break; } }
  const pages = {}; const re = /【P\.(\d+)】\n([\s\S]*?)(?=\n*【P\.|$)/g; let m;
  while ((m = re.exec(txt))) pages[Number(m[1])] = m[2].trim();
  try { c.put(key, JSON.stringify(pages), 21600); } catch (x) {}
  return pages;
}
function segText_(req) {
  if (req.password != null && req.idx != null) {
    if (!checkPw_(req.password)) return { ok: false, error: "密碼錯誤" };
    const t = segInfo_(Number(req.idx)); const pg = chapterPages_(t.chapter); const ps = [];
    for (let p = t.from; p <= t.to; p++) if (pg[p]) ps.push({ page: p, text: pg[p] });
    return { ok: true, draw: t, pages: ps };
  }
  const w = who_(req); const r = find_(w);
  if (!r || r.name !== w.name || !r.draw) return { ok: false, error: "請先抽籤" };
  const s = segInfo_(r.draw.idx); const pages = chapterPages_(s.chapter); const parts = [];
  for (let p = s.from; p <= s.to; p++) if (pages[p]) parts.push({ page: p, text: pages[p] });
  return { ok: true, draw: s, pages: parts };
}
function audioFolder_() {
  const it = DriveApp.getFoldersByName(AUDIO_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(AUDIO_FOLDER_NAME);
}
function uploadAudio_(req) {
  const w = who_(req); const r = find_(w);
  if (!r || r.name !== w.name || !r.draw) return { ok: false, error: "請先抽籤" };
  const b64 = String(req.b64 || ""); if (!b64) return { ok: false, error: "沒有收到錄音" };
  if (b64.length > 34000000) return { ok: false, error: "檔案太大（上限約 25MB），請縮短或改用手機錄音 App 的壓縮格式" };
  const mime = /^audio\/[\w.+-]+/.test(req.mime || "") ? String(req.mime).split(";")[0] : "audio/webm";
  const ext = { "audio/webm": "webm", "audio/mp4": "m4a", "audio/x-m4a": "m4a", "audio/mpeg": "mp3", "audio/ogg": "ogg", "audio/wav": "wav", "audio/aac": "aac" }[mime] || "audio";
  const s = segInfo_(r.draw.idx);
  const fname = w.cls + "_" + (w.seat < 10 ? "0" + w.seat : w.seat) + "_" + w.name + "_第" + s.chapter + "章" + s.title + "_第" + s.part + "段." + ext;
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, fname);
  const folder = audioFolder_(); const file = folder.createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
  catch (x) { try { file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (y) {} }
  if (r.audio && r.audio.fileId) { try { DriveApp.getFileById(r.audio.fileId).setTrashed(true); } catch (z) {} }
  const a = { fileId: file.getId(), url: file.getUrl(), mime: mime, size: blob.getBytes().length, sec: Number(req.sec) || 0,
    time: fmt_(now_()), count: (r.audio && r.audio.count || 0) + 1 };
  put_(r, "audio", a);
  log_(w, "錄音上傳", "故事" + s.code + " 第" + s.part + "段（" + fname + "）", Math.round(a.size / 1024) + "KB", a.sec, a.url);
  return { ok: true, audio: a };
}
function vote_(req) {
  const w = who_(req); const r = getOrCreate_(w);
  const chs = (req.chapters || []).map(Number).filter(function (c, i, arr) { return c >= 1 && c <= 10 && arr.indexOf(c) === i; });
  if (chs.length < 1 || chs.length > 3) return { ok: false, error: "請勾選 1～3 篇" };
  const quote = clip_(String(req.quote || "").trim(), 60);
  const v = { chapters: chs, quote: quote, time: fmt_(now_()) };
  put_(r, "vote", v);
  log_(w, "推坑投票", chs.map(function (c) { return CHAPTERS[c]; }).join("、") + "｜" + quote);
  return { ok: true, vote: v };
}
function submitEssay_(req) {
  const w = who_(req); const r = getOrCreate_(w);
  const c = CacheService.getScriptCache(); const rk = "essay" + w.key;
  if (c.get(rk)) return { ok: false, error: "剛剛才送出過，請 20 秒後再送一次" };
  const e = req.essay || {};
  const ev = (e.events || []).slice(0, 3).map(function (x) {
    return { ch: Number(x.ch) || 0, scene: clip_(x.scene, 1500), learn: clip_(x.learn, 1500), example: clip_(x.example, 1500), reflect: clip_(x.reflect, 1500) };
  });
  const essay = { mode: e.mode === "B" ? "B" : "A", title: clip_(e.title, 40), sub: clip_(e.sub, 60), intro: clip_(e.intro, 800),
    events: ev, check: (e.check || []).slice(0, 4).map(Number), sec: Number(req.sec) || 0,
    count: (r.essay && r.essay.count || 0) + 1, time: fmt_(now_()) };
  const len = [essay.intro].concat(ev.map(function (x) { return x.scene + x.learn + x.example + x.reflect; })).join("").replace(/\s/g, "").length;
  essay.len = len;
  put_(r, "essay", essay);
  c.put(rk, "1", 20);
  log_(w, "心得送出（" + (essay.mode === "B" ? "進階投稿版" : "基礎版") + "第" + essay.count + "次）", essay.title + "｜" + essay.sub, len, essay.sec);
  return { ok: true, count: essay.count, time: essay.time, len: len };
}
function classAudio_(req) {
  const w = who_(req); const st = settings_();
  if (String(st["公開錄音_" + w.cls]) !== "1") return { ok: true, open: false, list: [] };
  const list = rows_().filter(function (x) { return x.cls === w.cls && x.audio && x.draw; }).map(function (x) {
    const s = segInfo_(x.draw.idx);
    return { chapter: s.chapter, part: s.part, code: s.code, title: s.title, from: s.from, to: s.to, seat: x.seat, name: x.name, fileId: x.audio.fileId };
  }).sort(function (a, b) { return a.chapter - b.chapter || a.part - b.part; });
  return { ok: true, open: true, list: list };
}

/* ---------- 老師／排行榜 ---------- */
function list_(req) {
  const teacher = checkPw_(req.password); const all = rows_(); const st = settings_();
  const tally = {}, quotes = [];
  all.forEach(function (x) {
    if (x.vote) { x.vote.chapters.forEach(function (c) { tally[c] = (tally[c] || 0) + 1; });
      if (x.vote.quote) quotes.push({ cls: x.cls, seat: x.seat, chapters: x.vote.chapters, quote: x.vote.quote, time: x.vote.time }); }
  });
  const classes = CLASSES.map(function (c) {
    const xs = all.filter(function (x) { return x.cls === c; });
    return { cls: c, people: xs.length, drawn: xs.filter(function (x) { return x.draw; }).length,
      recorded: xs.filter(function (x) { return x.audio; }).length, voted: xs.filter(function (x) { return x.vote; }).length,
      essays: xs.filter(function (x) { return x.essay; }).length, openAudio: String(st["公開錄音_" + c]) === "1",
      chapterDone: DRAW_CHAPTERS.map(function (ch) {
        const segs = SEGS.filter(function (s) { return s[0] === ch; }).length;
        const rec = {}; xs.forEach(function (x) { if (x.audio && x.draw && SEGS[x.draw.idx][0] === ch) rec[x.draw.idx] = 1; });
        return { chapter: ch, title: CHAPTERS[ch], segs: segs, recorded: Object.keys(rec).length };
      }) };
  });
  const res = { ok: true, teacher: teacher, tally: tally, quotes: quotes.slice(-80), classes: classes };
  if (teacher) {
    res.students = all.map(function (x) {
      return { cls: x.cls, seat: x.seat, name: x.name, draw: x.draw ? segInfo_(x.draw.idx) : null, audio: x.audio, vote: x.vote, essay: x.essay, upd: x.upd };
    });
  } else if (req.password) res.loginError = "密碼錯誤（連錯 5 次會暫停 10 分鐘）";
  return res;
}
function delStudent_(req) {
  if (!checkPw_(req.password)) return { ok: false, error: "密碼錯誤" };
  const key = String(req.cls) + "|" + Number(req.seat); const r = rows_().filter(function (x) { return x.key === key; })[0];
  if (!r) return { ok: false, error: "找不到" };
  if (req.field && ["draw", "audio", "vote", "essay"].indexOf(req.field) >= 0) {
    if (req.field === "audio" && r.audio) { try { DriveApp.getFileById(r.audio.fileId).setTrashed(true); } catch (x) {} }
    put_(r, req.field, null); return { ok: true };
  }
  if (r.audio) { try { DriveApp.getFileById(r.audio.fileId).setTrashed(true); } catch (x) {} }
  sheet_(SH_DATA, DATA_HEAD).deleteRow(r.row); return { ok: true };
}
function resetDraw_(req) { req.field = "draw"; return delStudent_(req); }
function clearClass_(req) {
  if (!checkPw_(req.password)) return { ok: false, error: "密碼錯誤" };
  const cls = String(req.cls); const sh = sheet_(SH_DATA, DATA_HEAD);
  rows_().filter(function (x) { return x.cls === cls; }).reverse().forEach(function (x) { sh.deleteRow(x.row); });
  const d = sheet_(SH_DRAFT, ["key", "姓名", "upd"]); const v = d.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]).indexOf(cls + "|") === 0) d.deleteRow(i + 1);
  return { ok: true };
}

/* ---------- 雲端草稿 ---------- */
function draftSave_(req) {
  const w = who_(req); const sh = sheet_(SH_DRAFT, ["key", "姓名", "upd"]);
  const json = String(req.json || ""); if (json.length > 40 * 45000) return { ok: false, error: "草稿太大" };
  const chunks = []; for (let i = 0; i < json.length; i += 45000) chunks.push("~" + json.slice(i, i + 45000));
  const upd = Number(req.upd) || Date.now(); const key = w.key + "|yishu";
  const v = sh.getDataRange().getValues(); let row = -1;
  for (let i = 1; i < v.length; i++) if (v[i][0] === key) { row = i + 1; break; }
  if (row > 0) {
    if (String(v[row - 1][1]).replace(/^'/, "") !== w.name) return { ok: false, error: "姓名不符" };
    if (Number(v[row - 1][2]) > upd) return { ok: true, skipped: true };
    sh.getRange(row, 1, 1, sh.getLastColumn()).clearContent();
  } else row = sh.getLastRow() + 1;
  if (sh.getMaxColumns() < 3 + chunks.length) sh.insertColumnsAfter(sh.getMaxColumns(), 3 + chunks.length - sh.getMaxColumns());
  sh.getRange(row, 1, 1, 3 + chunks.length).setValues([[key, safe_(w.name), upd].concat(chunks)]);
  return { ok: true, upd: upd };
}
function draftLoad_(req) {
  const w = who_(req); const sh = sheet_(SH_DRAFT, ["key", "姓名", "upd"]); const key = w.key + "|yishu";
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === key) {
    if (String(v[i][1]).replace(/^'/, "") !== w.name) return { ok: true, draft: null };
    let s = ""; for (let j = 3; j < v[i].length; j++) { if (!v[i][j]) break; s += String(v[i][j]).replace(/^~/, ""); }
    return { ok: true, upd: Number(v[i][2]), json: s };
  }
  return { ok: true, draft: null };
}
