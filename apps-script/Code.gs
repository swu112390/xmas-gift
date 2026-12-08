/**
 * 2026 忍不住跟風的注音交換禮物大會：後端
 * 貼到 Google 試算表的「擴充功能 → Apps Script」，再「部署 → 新增部署作業 → 網頁應用程式」
 *   執行身分：我　／　誰可以存取：所有人
 *
 * ⚠️ 部署前請先把下面的主辦人密碼改掉。
 */
const ADMIN_PASSWORD = "請改成你自己的密碼";
const NAMES = ["倢羽", "蛋殼", "莫", "紜", "青"];

const GIFTS = "gifts";   // 每人一列：idx, name, pinHash, answer, initials, hint, updatedAt
const META = "meta";     // key / value：phase, map（抽籤結果，JSON）
const SALT_KEY = "salt";

/* ---------------- 入口 ---------------- */
function doGet(e) {
  return run_(() => publicState_());
}
function doPost(e) {
  return run_(() => {
    const req = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    switch (req.action) {
      case "state": return publicState_();
      case "mine":  return mine_(req);
      case "save":  return save_(req);
      case "admin": return admin_(req);
      default: throw new UserError("未知的動作");
    }
  });
}

class UserError extends Error {}
function run_(fn) {
  let out;
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    out = { ok: true, data: fn() };
  } catch (err) {
    out = { ok: false, error: err instanceof UserError ? err.message : "伺服器出錯了，請稍後再試" };
    if (!(err instanceof UserError)) console.error(err);
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- 試算表存取 ---------------- */
function sheet_(name, header) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  return sh;
}
function giftsSheet_() { return sheet_(GIFTS, ["idx", "name", "pinHash", "answer", "initials", "hint", "updatedAt"]); }
function metaSheet_() { return sheet_(META, ["key", "value"]); }

function readGifts_() {
  const rows = giftsSheet_().getDataRange().getValues().slice(1);
  const g = {};
  rows.forEach((r, k) => {
    const i = Number(r[0]);
    if (Number.isInteger(i) && NAMES[i] !== undefined && r[0] !== "")
      g[i] = { row: k + 2, pinHash: String(r[2] || ""), answer: String(r[3] || ""), initials: String(r[4] || ""), hint: String(r[5] || "") };
  });
  return g;
}
function writeGift_(i, rec) {
  const sh = giftsSheet_(), g = readGifts_();
  const vals = [[i, NAMES[i], rec.pinHash, rec.answer, rec.initials, rec.hint, new Date()]];
  if (g[i]) sh.getRange(g[i].row, 1, 1, 7).setValues(vals);
  else sh.appendRow(vals[0]);
}
function getMeta_(key) {
  const rows = metaSheet_().getDataRange().getValues().slice(1);
  const r = rows.find(r => r[0] === key);
  return r ? String(r[1]) : "";
}
function setMeta_(key, value) {
  const sh = metaSheet_(), rows = sh.getDataRange().getValues();
  for (let k = 1; k < rows.length; k++) if (rows[k][0] === key) { sh.getRange(k + 1, 2).setValue(value); return; }
  sh.appendRow([key, value]);
}

const PHASES = ["collecting", "drawn", "claim", "revealed"];
function phase_() { const p = getMeta_("phase"); return PHASES.includes(p) && (p === "collecting" || getMeta_("map")) ? p : "collecting"; }
function map_() { try { return JSON.parse(getMeta_("map") || "null"); } catch (e) { return null; } }
const submitted_ = r => !!(r && r.answer && r.initials && r.hint);

/* ---------------- PIN ---------------- */
function hash_(s) {
  const props = PropertiesService.getScriptProperties();
  let salt = props.getProperty(SALT_KEY);
  if (!salt) { salt = Utilities.getUuid(); props.setProperty(SALT_KEY, salt); }
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + "|" + s, Utilities.Charset.UTF_8)
    .map(b => ((b + 256) % 256).toString(16).padStart(2, "0")).join("");
}
function checkPin_(i, pin, rec) {
  const cache = CacheService.getScriptCache(), k = "fail" + i;
  const fails = Number(cache.get(k) || 0);
  if (fails >= 5) throw new UserError("密碼錯太多次了，請 10 分鐘後再試，或請主辦人幫你重設");
  if (!rec || !rec.pinHash) return;              // 還沒設過密碼
  if (hash_(String(pin)) !== rec.pinHash) {
    cache.put(k, String(fails + 1), 600);
    throw new UserError("密碼不對喔");
  }
  cache.remove(k);
}
function person_(req) {
  const i = Number(req.who);
  if (!Number.isInteger(i) || NAMES[i] === undefined) throw new UserError("找不到這個人");
  if (!/^\d{4}$/.test(String(req.pin || ""))) throw new UserError("請輸入 4 位數字密碼");
  return i;
}

/* ---------------- 公開資訊（不含任何答案） ---------------- */
function publicState_() {
  const g = readGifts_(), p = phase_();
  const out = {
    names: NAMES,
    phase: p,
    submitted: NAMES.map((_, i) => submitted_(g[i])),
    hasPin: NAMES.map((_, i) => !!(g[i] && g[i].pinHash))
  };
  if (p === "revealed") {
    const m = map_();
    out.pairs = NAMES.map((_, giver) => {
      const r = m[giver], x = g[r] || {};
      return { giver, receiver: r, initials: x.initials || "", hint: x.hint || "", answer: x.answer || "" };
    });
  }
  return out;
}

/* ---------------- 個人 ---------------- */
function mine_(req) {
  const i = person_(req), g = readGifts_(), rec = g[i];
  if (!rec) throw new UserError("你還沒交過謎題，第一次儲存時會設定密碼");
  if (!rec.pinHash) {   // 主辦人幫忙重設過：這次輸入的就是新密碼
    rec.pinHash = hash_(String(req.pin));
    writeGift_(i, rec);
  }
  checkPin_(i, req.pin, rec);
  const out = { mine: { answer: rec.answer, initials: rec.initials, hint: rec.hint } };
  if (phase_() === "claim") {
    const t = map_()[i], x = g[t] || {};
    out.slip = { initials: x.initials || "", hint: x.hint || "" };   // 不告訴你是誰的
  }
  return out;
}

function clean_(s, max) { return String(s || "").replace(/[\u0000-\u001f]/g, " ").trim().slice(0, max); }
function save_(req) {
  const i = person_(req);
  if (phase_() !== "collecting") throw new UserError("已經抽籤了，謎題不能再改囉");
  const answer = clean_(req.answer, 30);
  const initials = [...String(req.initials || "")].filter(c => c >= "ㄅ" && c <= "ㄩ").slice(0, 30).join("");
  const hint = String(req.hint || "").trim().slice(0, 200);
  if (!answer || !initials || !hint) throw new UserError("禮物名稱、注音、提示都要填喔");
  const g = readGifts_(), rec = g[i];
  checkPin_(i, req.pin, rec);
  const pinHash = rec && rec.pinHash ? rec.pinHash : hash_(String(req.pin));
  writeGift_(i, { pinHash, answer, initials, hint });
  return { saved: true };
}

/* ---------------- 主辦人 ---------------- */
function drawMap_() {
  // 一個大循環：每個人送下一個人，不會抽到自己
  const o = NAMES.map((_, i) => i);
  for (let k = o.length - 1; k > 0; k--) { const j = Math.floor(Math.random() * (k + 1)); [o[k], o[j]] = [o[j], o[k]]; }
  const m = {};
  o.forEach((g, k) => { m[g] = o[(k + 1) % o.length]; });
  return JSON.stringify(m);
}
function admin_(req) {
  if (ADMIN_PASSWORD === "請改成你自己的密碼" || String(req.password || "") !== ADMIN_PASSWORD) {
    const cache = CacheService.getScriptCache(), n = Number(cache.get("adminfail") || 0);
    if (n >= 10) throw new UserError("錯太多次了，請 10 分鐘後再試");
    cache.put("adminfail", String(n + 1), 600);
    throw new UserError("主辦人密碼不對");
  }
  const p = phase_(), g = readGifts_();
  const allIn = NAMES.every((_, i) => submitted_(g[i]));
  const go = (ph, redraw) => { if (redraw) setMeta_("map", drawMap_()); if (ph === "collecting") setMeta_("map", ""); setMeta_("phase", ph); };
  switch (req.op) {
    case "status": break;
    case "draw":     if (p !== "collecting") throw new UserError("已經抽過了"); if (!allIn) throw new UserError("還有人沒交"); go("drawn", true); break;
    case "redraw":   if (p !== "drawn" && p !== "claim") throw new UserError("現在不能重抽"); go("drawn", true); break;
    case "open":     if (p !== "drawn") throw new UserError("現在不能開放"); go("claim"); break;
    case "close":    if (p !== "claim") throw new UserError("現在不能收回"); go("drawn"); break;
    case "reopen":   if (p !== "drawn") throw new UserError("現在不能回到收集階段"); go("collecting"); break;
    case "reveal":   if (p !== "claim") throw new UserError("要先開放領取才能公布"); go("revealed"); break;
    case "unreveal": if (p !== "revealed") throw new UserError("還沒公布"); go("claim"); break;
    case "resetpin": {
      const i = Number(req.who);
      if (!g[i]) throw new UserError("這個人還沒交過");
      writeGift_(i, { pinHash: "", answer: g[i].answer, initials: g[i].initials, hint: g[i].hint });
      CacheService.getScriptCache().remove("fail" + i);
      break;
    }
    default: throw new UserError("未知的操作");
  }
  return publicState_();
}
