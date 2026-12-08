/* 以書映光《大醫院小醫師》｜有聲接力 × 徵件寫作 後端（Google Apps Script）
 * 部署：擴充功能 → Apps Script → 貼上本檔 → 改下面第 8 行密碼 → 部署 → 網頁應用程式
 *       （執行身分：我；存取權：所有人）→ 把 /exec 網址交給 Claude 填進 config.js
 * 學生資料存在這份試算表；錄音存在你的雲端硬碟資料夾「以書映光錄音」；最終 PDF 作品存在「以書映光作品」。
 * 書本文字只從你的雲端「章節文字檔」讀取，只給本班登記的學生看他自己選的 3 篇；GitHub 上沒有。
 * 密碼只在這裡，GitHub 上沒有。
 */
/* ====== 老師要改的設定 ====== */
const PASSWORD = "change-me"; // ← 第 8 行：改成 10 字以上、英數混合的教師密碼
const CLASSES = ["701","902"];      // ← 參加的班級，例如 ["901","902","903"]
const AUDIO_FOLDER_NAME = "以書映光錄音";
const WORK_FOLDER_NAME = "以書映光作品";  // 學生上傳的最終 PDF 作品
const TEXT_FOLDER_ID = "1FHKJ-VfoLehM8IQbpjsAmT0bOqfoBtfk"; // 雲端「章節文字檔」資料夾（掃描轉成的文字，不放在 GitHub）
/* =========================== */

const CHAPTERS = [null,"PMPMP症候群","官方說法","忙與盲","我們都愛這個錯","大國手","我不是菜鳥","遊戲規則","子不語","人子","遠方的燈"];
/* 各章在書中的頁碼範圍（學生看實體書閱讀、錄音） */
const PAGES = [null,[8,19],[22,37],[40,61],[64,84],[86,106],[108,128],[130,152],[154,175],[178,209],[212,223]];

const SH_DATA = "資料（程式用）", SH_LOG = "紀錄（老師看）", SH_DRAFT = "雲端草稿", SH_SET = "設定";
const DATA_HEAD = ["key","班級","座號","姓名","pick","audio","essay","upd","work"];
const LOG_HEAD = ["時間","班級","座號","姓名","項目","內容摘要","字數","用時(秒)","連結"];

function doGet() { return out_({ ok: true, app: "yishu-doctor", time: new Date().toISOString() }); }

function doPost(e) {
  let req = {};
  try { req = JSON.parse(e.postData.contents || "{}"); } catch (err) { return out_({ ok: false, error: "bad json" }); }
  const a = req.action;
  const readOnly = { chText: 1, info: 1, list: 1, me: 1, classAudio: 1, draftLoad: 1, login: 1 };
  const lock = LockService.getScriptLock();
  if (!readOnly[a]) { if (!lock.tryLock(20000)) return out_({ ok: false, error: "系統忙碌，請再按一次" }); }
  try {
    switch (a) {
      case "info": return out_(info_());
      case "login": return out_({ ok: checkPw_(req.password) });
      case "me": return out_(me_(req));
      case "pick": return out_(pick_(req));
      case "chText": return out_(chText_(req));
      case "uploadAudio": return out_(uploadAudio_(req));
      case "uploadWork": return out_(uploadWork_(req));
      case "submitEssay": return out_(submitEssay_(req));
      case "classAudio": return out_(classAudio_(req));
      case "list": return out_(list_(req));
      case "setSetting": return out_(setSetting_(req));
      case "delStudent": return out_(delStudent_(req));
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
    ["pick", "audio", "essay"].forEach(function (k, j) { try { r[k] = v[i][4 + j] ? JSON.parse(v[i][4 + j]) : null; } catch (x) { r[k] = null; } });
    r.upd = v[i][7]; try { r.work = v[i][8] ? JSON.parse(v[i][8]) : null; } catch (x) { r.work = null; } list.push(r);
  }
  return list;
}
function find_(w) { const all = rows_(); for (let i = 0; i < all.length; i++) if (all[i].key === w.key) return all[i]; return null; }
function getOrCreate_(w) {
  let r = find_(w);
  if (r) { if (r.name !== w.name) throw new Error("這個座號已用「" + r.name.slice(0, 1) + "○○」登記，若登記錯了請找老師"); return r; }
  const sh = sheet_(SH_DATA, DATA_HEAD);
  sh.appendRow([w.key, w.cls, w.seat, safe_(w.name), "", "", "", fmt_(now_()), ""]);
  return find_(w);
}
function put_(r, field, obj) {
  const col = DATA_HEAD.indexOf(field) + 1; const sh = sheet_(SH_DATA, DATA_HEAD);
  if (sh.getMaxColumns() < col) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
  if (!sh.getRange(1, col).getValue()) sh.getRange(1, col).setValue(field);
  sh.getRange(r.row, col).setValue(obj ? JSON.stringify(obj) : "");
  sh.getRange(r.row, 8).setValue(fmt_(now_()));
}
function log_(w, item, summary, len, secs, link) {
  sheet_(SH_LOG, LOG_HEAD).appendRow([fmt_(now_()), w.cls, w.seat, safe_(w.name), item, safe_(clip_(summary, 300)), len || "", secs || "", link || ""]);
}
/* ---------- 學生 ---------- */
function info_() { return { ok: true, classes: CLASSES, chapters: CHAPTERS.slice(1), pages: PAGES.slice(1) }; }
function me_(req) {
  const w = who_(req); const r = find_(w);
  if (r && r.name !== w.name) return { ok: false, error: "這個座號已用「" + r.name.slice(0, 1) + "○○」登記，若登記錯了請找老師" };
  if (!r) return { ok: true, me: null };
  return { ok: true, me: { pick: r.pick, audio: r.audio, work: r.work, essay: r.essay ? { count: r.essay.count, time: r.essay.time } : null } };
}
function pick_(req) {
  const w = who_(req); const r = getOrCreate_(w);
  const chs = (req.chapters || []).map(Number).filter(function (c, i, arr) { return c >= 1 && c <= 10 && arr.indexOf(c) === i; });
  if (chs.length !== 3) return { ok: false, error: "請剛好選 3 篇" };
  const p = { chapters: chs, time: fmt_(now_()), count: (r.pick && r.pick.count || 0) + 1 };
  put_(r, "pick", p);
  log_(w, "選篇（第" + p.count + "次）", chs.map(function (c) { return CHAPTERS[c]; }).join("、"));
  return { ok: true, pick: p };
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
/* 篇章文字：老師（密碼）可看任一篇；學生只能看自己選的 3 篇，且老師沒有關閉本班閱讀 */
function chText_(req) {
  const ch = Number(req.ch); if (!(ch >= 1 && ch <= 10)) return { ok: false, error: "篇章不正確" };
  if (req.password != null) { if (!checkPw_(req.password)) return { ok: false, error: "密碼錯誤" }; }
  else {
    const w = who_(req); const r = find_(w);
    if (!r || r.name !== w.name || !r.pick || r.pick.chapters.indexOf(ch) < 0) return { ok: false, error: "只能閱讀自己選的 3 篇" };
    if (String(settings_()["關閉閱讀_" + w.cls]) === "1") return { ok: false, error: "老師目前關閉了線上閱讀" };
  }
  const pg = chapterPages_(ch); const pages = [];
  for (let p = PAGES[ch][0]; p <= PAGES[ch][1]; p++) if (pg[p]) pages.push({ page: p, text: pg[p] });
  return { ok: true, ch: ch, title: CHAPTERS[ch], pages: pages };
}
function audioFolder_() {
  const it = DriveApp.getFoldersByName(AUDIO_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(AUDIO_FOLDER_NAME);
}
function uploadAudio_(req) {
  const w = who_(req); const r = find_(w);
  if (!r || r.name !== w.name || !r.pick) return { ok: false, error: "請先選好 3 篇" };
  const ps = req.passage || {}; const ch = Number(ps.ch); const page = Number(ps.page);
  if (r.pick.chapters.indexOf(ch) < 0) return { ok: false, error: "錄音的段落要從你選的 3 篇裡挑" };
  if (!(page >= PAGES[ch][0] && page <= PAGES[ch][1])) return { ok: false, error: "頁碼不在這一篇的範圍（P." + PAGES[ch][0] + "–" + PAGES[ch][1] + "）" };
  const head = clip_(String(ps.head || "").trim(), 12), tail = clip_(String(ps.tail || "").trim(), 12);
  if (!head || !tail) return { ok: false, error: "請寫下段落的開頭和結尾幾個字" };
  const b64 = String(req.b64 || ""); if (!b64) return { ok: false, error: "沒有收到錄音" };
  if (b64.length > 34000000) return { ok: false, error: "檔案太大（上限約 25MB），請縮短或改用手機錄音 App 的壓縮格式" };
  const mime = /^audio\/[\w.+-]+/.test(req.mime || "") ? String(req.mime).split(";")[0] : "audio/webm";
  const ext = { "audio/webm": "webm", "audio/mp4": "m4a", "audio/x-m4a": "m4a", "audio/mpeg": "mp3", "audio/ogg": "ogg", "audio/wav": "wav", "audio/aac": "aac" }[mime] || "audio";
  const fname = w.cls + "_" + (w.seat < 10 ? "0" + w.seat : w.seat) + "_" + w.name + "_第" + ch + "章" + CHAPTERS[ch] + "_P" + page + "." + ext;
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, fname);
  const file = audioFolder_().createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
  catch (x) { try { file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (y) {} }
  if (r.audio && r.audio.fileId) { try { DriveApp.getFileById(r.audio.fileId).setTrashed(true); } catch (z) {} }
  const a = { fileId: file.getId(), url: file.getUrl(), mime: mime, size: blob.getBytes().length, sec: Number(req.sec) || 0,
    ch: ch, page: page, head: head, tail: tail, time: fmt_(now_()), count: (r.audio && r.audio.count || 0) + 1 };
  put_(r, "audio", a);
  log_(w, "錄音上傳", "〈" + CHAPTERS[ch] + "〉P." + page + "「" + head + "……" + tail + "」", Math.round(a.size / 1024) + "KB", a.sec, a.url);
  return { ok: true, audio: a };
}
/* 最終作品 PDF：存到老師雲端「以書映光作品」資料夾，重傳會取代舊檔 */
function uploadWork_(req) {
  const w = who_(req); const r = getOrCreate_(w);
  const b64 = String(req.b64 || ""); if (!b64) return { ok: false, error: "沒有收到檔案" };
  if (b64.length > 27000000) return { ok: false, error: "檔案太大（上限約 20MB），請在 Canva 下載時選「PDF 標準」或壓縮後再傳" };
  const bytes = Utilities.base64Decode(b64);
  if (!(bytes.length > 4 && bytes[0] === 37 && bytes[1] === 80 && bytes[2] === 68 && bytes[3] === 70)) return { ok: false, error: "請上傳 PDF 檔" };
  const title = clip_(String(req.title || "").replace(/[\\/:*?"<>|]/g, "").trim(), 30);
  const fname = w.cls + "_" + (w.seat < 10 ? "0" + w.seat : w.seat) + "_" + w.name + (title ? "_" + title : "") + ".pdf";
  const it = DriveApp.getFoldersByName(WORK_FOLDER_NAME); const folder = it.hasNext() ? it.next() : DriveApp.createFolder(WORK_FOLDER_NAME);
  const file = folder.createFile(Utilities.newBlob(bytes, "application/pdf", fname));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
  catch (x) { try { file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (y) {} }
  if (r.work && r.work.fileId) { try { DriveApp.getFileById(r.work.fileId).setTrashed(true); } catch (z) {} }
  const wk = { fileId: file.getId(), url: file.getUrl(), name: fname, size: bytes.length, time: fmt_(now_()), count: (r.work && r.work.count || 0) + 1 };
  put_(r, "work", wk);
  log_(w, "作品 PDF 上傳（第" + wk.count + "次）", fname, Math.round(wk.size / 1024) + "KB", "", wk.url);
  return { ok: true, work: wk };
}
function submitEssay_(req) {
  const w = who_(req); const r = getOrCreate_(w);
  const c = CacheService.getScriptCache(); const rk = "essay" + w.key;
  if (c.get(rk)) return { ok: false, error: "剛剛才送出過，請 20 秒後再送一次" };
  const e = req.essay || {};
  const ev = (e.events || []).slice(0, 3).map(function (x) {
    return { ch: Number(x.ch) || 0, scene: clip_(x.scene, 1500), learn: clip_(x.learn, 1500), link: clip_(x.link, 1500) };
  });
  const essay = { title: clip_(e.title, 40), sub: clip_(e.sub, 60), intro: clip_(e.intro, 800), ending: clip_(e.ending, 300),
    events: ev, sec: Number(req.sec) || 0, count: (r.essay && r.essay.count || 0) + 1, time: fmt_(now_()) };
  essay.len = [essay.intro, essay.ending].concat(ev.map(function (x) { return x.scene + x.learn + x.link; })).join("").replace(/\s/g, "").length;
  put_(r, "essay", essay);
  c.put(rk, "1", 20);
  log_(w, "寫作送出（第" + essay.count + "次）", essay.title + "｜" + ev.map(function (x) { return CHAPTERS[x.ch] || ""; }).join("、"), essay.len, essay.sec);
  return { ok: true, count: essay.count, time: essay.time, len: essay.len };
}
function classAudio_(req) {
  const w = who_(req); const st = settings_();
  if (String(st["公開錄音_" + w.cls]) !== "1") return { ok: true, open: false, list: [] };
  const list = rows_().filter(function (x) { return x.cls === w.cls && x.audio && x.audio.ch; }).map(function (x) {
    return { chapter: x.audio.ch, title: CHAPTERS[x.audio.ch], page: x.audio.page, head: x.audio.head, seat: x.seat, name: x.name, fileId: x.audio.fileId, sec: x.audio.sec };
  }).sort(function (a, b) { return a.chapter - b.chapter || a.page - b.page; });
  return { ok: true, open: true, list: list };
}

/* ---------- 老師／排行榜 ---------- */
function list_(req) {
  const teacher = checkPw_(req.password); const all = rows_(); const st = settings_();
  const tally = {};
  all.forEach(function (x) { if (x.pick) x.pick.chapters.forEach(function (c) { tally[c] = (tally[c] || 0) + 1; }); });
  const classes = CLASSES.map(function (c) {
    const xs = all.filter(function (x) { return x.cls === c; });
    return { cls: c, people: xs.length, picked: xs.filter(function (x) { return x.pick; }).length,
      recorded: xs.filter(function (x) { return x.audio; }).length, essays: xs.filter(function (x) { return x.essay; }).length, works: xs.filter(function (x) { return x.work; }).length,
      openAudio: String(st["公開錄音_" + c]) === "1", closeText: String(st["關閉閱讀_" + c]) === "1",
      chapters: CHAPTERS.slice(1).map(function (t, i) { const ch = i + 1;
        return { chapter: ch, title: t, picked: xs.filter(function (x) { return x.pick && x.pick.chapters.indexOf(ch) >= 0; }).length,
          recorded: xs.filter(function (x) { return x.audio && x.audio.ch === ch; }).length }; }) };
  });
  const res = { ok: true, teacher: teacher, tally: tally, classes: classes };
  if (teacher) {
    res.students = all.map(function (x) { return { cls: x.cls, seat: x.seat, name: x.name, pick: x.pick, audio: x.audio, essay: x.essay, work: x.work, upd: x.upd }; });
  } else if (req.password) res.loginError = "密碼錯誤（連錯 5 次會暫停 10 分鐘）";
  return res;
}
function delStudent_(req) {
  if (!checkPw_(req.password)) return { ok: false, error: "密碼錯誤" };
  const key = String(req.cls) + "|" + Number(req.seat); const r = rows_().filter(function (x) { return x.key === key; })[0];
  if (!r) return { ok: false, error: "找不到" };
  if (req.field && ["pick", "audio", "essay", "work"].indexOf(req.field) >= 0) {
    if (req.field === "audio" && r.audio) { try { DriveApp.getFileById(r.audio.fileId).setTrashed(true); } catch (x) {} }
    if (req.field === "work" && r.work) { try { DriveApp.getFileById(r.work.fileId).setTrashed(true); } catch (x) {} }
    put_(r, req.field, null); return { ok: true };
  }
  if (r.audio) { try { DriveApp.getFileById(r.audio.fileId).setTrashed(true); } catch (x) {} }
  sheet_(SH_DATA, DATA_HEAD).deleteRow(r.row); return { ok: true };
}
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
