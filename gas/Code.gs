/**
 * 高信任團隊實戰｜數據記錄後端（Google Apps Script）
 *
 * 用法：
 * 1. 新建一個 Google 試算表 → 擴充功能 → Apps Script，把這整份貼上（取代原本內容）
 * 2. 上方選擇函式 setup → 執行一次（完成授權，並自動產生儀表板密碼，放在「設定」分頁 B1，可自行修改）
 * 3. 部署 → 新增部署作業 → 類型「網頁應用程式」
 *    執行身分：我　／　誰可以存取：所有人 → 部署，複製「網頁應用程式網址」
 * 4. 把網址貼到網站的 assets/config.js
 *
 * 試算表會自動建立分頁：「事件紀錄」「讀者回饋」「設定」
 */

const TZ = 'Asia/Taipei';

const SHEETS = {
  ev: { name: '事件紀錄', head: ['時間', '日期', '訪客ID', '工作階段', '事件', '畫面', '項目', '停留秒數', '捲動%', '裝置', '來源'] },
  fb: { name: '讀者回饋', head: ['時間', '日期', '訪客ID', '評分', '收穫最多的一題', '想深入的主題', '留言', '稱呼／單位', '裝置'] }
};

function sheet_(k) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const def = SHEETS[k];
  let s = ss.getSheetByName(def.name);
  if (!s) {
    s = ss.insertSheet(def.name);
    s.getRange(1, 1, 1, def.head.length).setValues([def.head])
      .setFontWeight('bold').setBackground('#1A3D63').setFontColor('#FBF9F3');
    s.setFrozenRows(1);
  }
  return s;
}

/** 儀表板密碼：放在「設定」分頁 B1，第一次執行 setup 時自動產生 */
function key_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('設定');
  if (!s) {
    s = ss.insertSheet('設定');
    s.getRange('A1:A2').setValues([['儀表板密碼'], ['說明']]).setFontWeight('bold');
    s.getRange('B2').setValue('打開網站 stats.html 時輸入 B1 的密碼。想換密碼直接改 B1（至少 8 個字）。');
    s.setColumnWidth(1, 120); s.setColumnWidth(2, 420);
  }
  let k = String(s.getRange('B1').getValue() || '').trim();
  if (!k) { k = Utilities.getUuid().replace(/-/g, '').slice(0, 12); s.getRange('B1').setNumberFormat('@').setValue(k); }
  return k;
}

/** 在編輯器手動執行一次：建立分頁、產生密碼並完成授權 */
function setup() { sheet_('ev'); sheet_('fb'); key_(); }

// 文字清理：限制長度，並避免以 = + - @ 開頭被試算表當成公式
function txt_(v, n) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n || 200);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function num_(v, max) { const n = Math.round(+v); return isFinite(n) && n >= 0 ? Math.min(n, max) : ''; }
function day_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

const EVENTS = ['進站', '瀏覽', '停留', '點題目', '點關鍵字', '看收藏', '收藏金句', '取消收藏', '展開重點', '延伸閱讀', '開筆記章節', '切換分頁', '點報名課程'];

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false }); }
  const now = new Date();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (d.type === 'feedback') {
      const r = Math.round(+d.rate);
      if (!(r >= 1 && r <= 5)) return out_({ ok: false });
      sheet_('fb').appendRow([now, day_(now), txt_(d.vid, 40), r, txt_(d.q, 60), txt_(d.want, 300), txt_(d.msg, 1500), txt_(d.who, 80), txt_(d.dev, 10)]);
    } else if (Array.isArray(d.ev)) {
      const rows = d.ev.slice(0, 200).filter(x => x && EVENTS.indexOf(x.e) >= 0).map(x => {
        let t = new Date(+x.t);
        if (!isFinite(t) || Math.abs(t - now) > 864e5) t = now; // 用戶端時間異常就用伺服器時間
        return [t, day_(t), txt_(d.vid, 40), txt_(d.sid, 40), x.e, txt_(x.v, 60), txt_(x.i, 120), num_(x.s, 1800), num_(x.p, 100), txt_(d.dev, 10), txt_(d.src, 60)];
      });
      if (rows.length) { const s = sheet_('ev'); s.getRange(s.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows); }
    }
  } finally { lock.releaseLock(); }
  return out_({ ok: true });
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const k = key_();
  if (!p.key || k.length < 8 || p.key !== k) return out_({ ok: false, error: '密碼錯誤（密碼在試算表「設定」分頁 B1）' });
  const ev = sheet_('ev').getDataRange().getValues().slice(1);
  const fb = sheet_('fb').getDataRange().getValues().slice(1);
  const days = Math.max(0, Math.round(+p.days || 0));
  const res = stats_(ev, fb, days, new Date());
  res.sheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
  return out_(res);
}

/** 純計算：輸入兩個分頁的資料列，輸出儀表板需要的統計 */
function stats_(evRows, fbRows, days, now) {
  const since = days ? day_(new Date(now.getTime() - (days - 1) * 864e5)) : '';
  const ds = v => (v instanceof Date ? day_(v) : String(v));
  const inRange = r => !since || ds(r[1]) >= since;
  const ev = evRows.filter(inRange), fb = fbRows.filter(inRange);

  const visitors = new Set(), sessions = new Set();
  const byDay = {}, screens = {}, scroll = {}, count = {}, kw = {}, fav = {}, notes = {}, src = {}, dev = {}, sessSec = {};
  const inc = (o, k, n) => { o[k] = (o[k] || 0) + (n || 1); };
  let views = 0, totalSec = 0;

  ev.forEach(r => {
    const [, d, vid, sid, e, v, item, sec, pct, device, source] = r;
    const day = ds(d);
    visitors.add(vid); sessions.add(sid);
    byDay[day] = byDay[day] || { v: new Set(), views: 0 };
    byDay[day].v.add(vid);
    const sc = screens[v] = screens[v] || { views: 0, sec: 0 };
    if (e === '進站') { inc(src, source || '直接開啟'); inc(dev, device || '未知'); }
    else if (e === '瀏覽') { views++; byDay[day].views++; sc.views++; }
    else if (e === '停留') {
      const s = +sec || 0; sc.sec += s; totalSec += s; inc(sessSec, sid, s);
      const k = sid + '|' + v; scroll[k] = Math.max(scroll[k] || 0, +pct || 0);
    } else {
      inc(count, e);
      if (e === '點關鍵字') inc(kw, item);
      else if (e === '收藏金句') inc(fav, item);
      else if (e === '取消收藏') inc(fav, item, -1);
      else if (e === '開筆記章節' || e === '延伸閱讀') inc(notes, item);
    }
  });

  const scrollAvg = {};
  Object.keys(scroll).forEach(k => { const v = k.split('|').slice(1).join('|'); (scrollAvg[v] = scrollAvg[v] || []).push(scroll[k]); });
  const top = (o, n) => Object.keys(o).map(k => ({ k, n: o[k] })).filter(x => x.k && x.n > 0).sort((a, b) => b.n - a.n).slice(0, n || 20);

  const ratings = [0, 0, 0, 0, 0], favQ = {};
  let rSum = 0;
  fb.forEach(r => { const x = +r[3]; if (x >= 1 && x <= 5) { ratings[x - 1]++; rSum += x; } inc(favQ, r[4]); });

  const dayList = [];
  if (days) { for (let i = days - 1; i >= 0; i--) { const k = day_(new Date(now.getTime() - i * 864e5)); dayList.push(k); } }
  else dayList.push.apply(dayList, Object.keys(byDay).sort());

  return {
    ok: true, days,
    kpi: {
      visitors: visitors.size, sessions: sessions.size, views, signup: count['點報名課程'] || 0,
      avgSessionSec: sessions.size ? Math.round(Object.keys(sessSec).reduce((a, k) => a + sessSec[k], 0) / sessions.size) : 0,
      avgViewSec: views ? Math.round(totalSec / views) : 0,
      feedback: fb.length, avgRating: fb.length ? Math.round(rSum / fb.length * 10) / 10 : 0
    },
    trend: dayList.map(k => ({ d: k, visitors: byDay[k] ? byDay[k].v.size : 0, views: byDay[k] ? byDay[k].views : 0 })),
    screens: Object.keys(screens).filter(k => screens[k].views).map(k => ({
      k, views: screens[k].views, avgSec: Math.round(screens[k].sec / screens[k].views),
      scroll: scrollAvg[k] ? Math.round(scrollAvg[k].reduce((a, b) => a + b, 0) / scrollAvg[k].length) : 0
    })).sort((a, b) => b.views - a.views),
    clicks: top(count), keywords: top(kw), favQuotes: top(fav, 15), notes: top(notes),
    sources: top(src), devices: top(dev),
    ratings, favQ: top(favQ),
    messages: fb.filter(r => r[5] || r[6]).slice(-50).reverse().map(r => ({ d: ds(r[1]), rate: r[3], q: r[4], want: r[5], msg: r[6], who: r[7] }))
  };
}

