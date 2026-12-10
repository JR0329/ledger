// 自動記帳：Apple Pay（捷徑 POST 進來）＋ 國泰證券成交回報（每 15 分鐘掃 Gmail）
// 貼到 Google Sheet 的「擴充功能 → Apps Script」，專案時區設 Asia/Taipei。

const TOKEN = '換成你自己的一串亂碼';       // 捷徑要帶同一串，擋掉陌生人亂寫入
const FEE_RATE = 0.001425 * 0.28;          // 2.8 折，當日扣抵
const TAX_RATE = 0.003;                    // shortcut: 只用一般股票 3‰；ETF 1‰、當沖 1.5‰ 要用時再分
const DONE_LABEL = '記帳已處理';
const SPEND_HEAD = ['時間', '金額', '商店', '卡片', '來源', '類別'];
const SHEET_ID = '換成你的試算表ID';

function sheet_(name, header) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); }
  return sh;
}

// ── 1. Apple Pay：捷徑 POST {token, amount, merchant, card} ──
function doPost(e) {
  const raw = (e.postData && e.postData.contents) || '';
  let d; try { d = JSON.parse(raw); } catch (err) { d = e.parameter || {}; }  // 捷徑若送表單格式也收
  if (d.token !== TOKEN) return postLog_(raw, 'forbidden');
  if (d.action) { try { return json_(doAction_(d)); } catch (err) { return json_({ error: err.message }); } }
  const amount = Number(String(d.amount).replace(/[^\d.]/g, ''));  // "NT$69" → 69
  if (!amount) return postLog_(raw, 'bad amount');
  sheet_('消費', SPEND_HEAD)
    .appendRow([new Date(), amount, d.merchant || '', d.card || '', 'Apple Pay']);
  return postLog_(raw, 'ok');
}
// 捷徑送來的每一筆都留紀錄（遮掉金鑰），Apple Pay 沒進帳時可以查原因
function postLog_(raw, res) {
  sheet_('捷徑紀錄', ['時間', '結果', '內容']).appendRow([new Date(), res, String(raw).split(TOKEN).join('***').slice(0, 500)]);
  return ContentService.createTextOutput(res);
}

// ── 2. 股票：解析成交回報信，寫入後貼標籤避免重複 ──
function calc_(side, value) {
  const fee = Math.max(1, Math.floor(value * FEE_RATE));
  const isBuy = side.includes('買');
  const tax = isBuy ? 0 : Math.floor(value * TAX_RATE);
  // shortcut: 手續費逐筆算；券商是同日同股合併計算，同股分多筆成交時可能差 1~2 元，月底用日對帳單校正
  return { fee, tax, settle: isBuy ? -(value + fee) : value - fee - tax };
}

function parseTrades_(html) {
  const rows = [];
  html.split(/<\/tr>/i).forEach(tr => {
    const c = tr.split(/<\/td>/i).map(s => s.replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').trim());
    const i = c.findIndex(s => /^\d{2}:\d{2}:\d{2}$/.test(s));
    if (i < 0) return;
    const [time, , code, name, side, shares, price, value] = c.slice(i);
    rows.push({ time, code, name, side, shares: +shares.replace(/,/g, ''),
                price: +price.replace(/,/g, ''), value: +value.replace(/,/g, '') });
  });
  return rows;
}

function syncTrades() {
  const label = GmailApp.getUserLabelByName(DONE_LABEL) || GmailApp.createLabel(DONE_LABEL);
  const sh = sheet_('股票', ['日期', '成交時間', '股號', '名稱', '類別', '股數', '單價', '價金', '手續費', '證交稅', '交割金額(+入/-出)']);
  const threads = GmailApp.search(`from:cathaysec.com.tw subject:成交回報 -label:${DONE_LABEL}`, 0, 50);
  threads.forEach(t => {
    t.getMessages().forEach(m => {
      const date = Utilities.formatDate(m.getDate(), 'Asia/Taipei', 'yyyy/MM/dd');
      parseTrades_(m.getBody()).forEach(r => {
        const x = calc_(r.side, r.value);
        sh.appendRow([date, r.time, "'" + r.code,  // ' 保留 0050 開頭的 0
                    r.name, r.side, r.shares, r.price, r.value, x.fee, x.tax, x.settle]);
      });
    });
    t.addLabel(label);  // 寫完才貼，中途出錯下次會重跑這封
  });
  if (threads.length) fillPnl_();  // 有新成交才重算損益
}

// 執行一次：建立每 15 分鐘的排程
function setup() {
  ScriptApp.getProjectTriggers().forEach(tr => ScriptApp.deleteTrigger(tr));
  ScriptApp.newTrigger('syncAll').timeBased().everyMinutes(15).create();
}

// 自我檢查：用你 12/02 那封信的資料，交割應為 -2768（對上 LINE 的扣款）
function selfTest() {
  const html = '<tr><td>09:10:05</td><td>k00gG</td><td>6173</td><td>信昌電</td><td>現買</td><td>15</td><td>184.5</td><td>2,767</td><td></td></tr>';
  const r = parseTrades_(html)[0];
  const x = calc_(r.side, r.value);
  if (r.code !== '6173' || r.value !== 2767 || x.fee !== 1 || x.settle !== -2768) throw new Error('selfTest 失敗：' + JSON.stringify([r, x]));
  if (calc_('現賣', 100000).settle !== 100000 - 39 - 300) throw new Error('賣出計算錯誤');
  Logger.log('selfTest OK');
}

// ── 3. App：網址加 ?k=TOKEN 才看得到（不然任何拿到網址的人都看得到你的帳）──
const CATS = ['餐飲', '交通', '購物', '日用', '娛樂', '醫療', '帳單', '居住', '其他', '薪資', '獎金', '投資收益', '其他收入'];
// 預設分類規則：商店名稱含關鍵字就歸類。可在「分類規則」分頁增刪，越下面的規則越優先
const DEFAULT_RULES = {
  餐飲: '統一超商|7-ELEVEN|全家|萊爾富|OK超商|麥當勞|肯德基|摩斯|星巴克|路易莎|85度C|吉野家|MCD|ＭＯＳ|MOS|GONG CHA|壽司|Uber Eats|foodpanda|餐|飯|麵|食|咖啡|茶|飲',
  交通: '高鐵|台鐵|臺鐵|捷運|悠遊|一卡通|Uber|計程|中油|台塑|加油|停車|YouBike|Trip.com',
  購物: 'momo|蝦皮|Shopee|PChome|博客來|Amazon|UNIQLO|NET|屈臣氏|康是美|百貨|SOGO|遠東|迪卡儂|DECATHLON|ＤＥＣＡＴＨＬＯＮ|ＧｌｏｂａｌＭａｌｌ|Global Mall',
  日用: '全聯|家樂福|好市多|Costco|美廉社|寶雅|IKEA|特力屋|小北',
  娛樂: '威秀|國賓|秀泰|Netflix|Spotify|Steam|KTV|錢櫃|好樂迪|Apple.com',
  醫療: '醫院|診所|藥局|牙醫|大樹|丁丁',
  帳單: '中華電信|台灣大哥大|遠傳|台電|自來水|瓦斯|ANTHROPIC|保險',
};

function rules_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName('分類規則');
  if (!sh) {
    sh = ss.insertSheet('分類規則');
    const rows = [['關鍵字', '類別']];
    Object.keys(DEFAULT_RULES).forEach(c => DEFAULT_RULES[c].split('|').forEach(k => rows.push([k, c])));
    sh.getRange(1, 1, rows.length, 2).setValues(rows);
  }
  return sh;
}

function catOf_(merchant, rules) {
  const m = String(merchant).toLowerCase();
  for (let i = rules.length - 1; i >= 0; i--)  // 後加的規則（App 裡「記住這家」）優先
    if (rules[i][0] && m.includes(String(rules[i][0]).toLowerCase())) return rules[i][1];
  return '其他';
}

const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function data_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sp = sheet_('消費', SPEND_HEAD);
  if (sp.getRange(1, 6).getValue() !== '類別') sp.getRange(1, 6).setValue('類別');
  const rules = rules_().getDataRange().getValues().slice(1);
  const rows = n => { const sh = ss.getSheetByName(n); return sh ? sh.getDataRange().getValues().slice(1) : []; };
  const fmt = (v, f) => Utilities.formatDate(new Date(v), 'Asia/Taipei', f);
  return {
    spend: rows('消費').map((r, i) => ({ row: i + 2, d: fmt(r[0], 'yyyy-MM-dd'), t: fmt(r[0], 'HH:mm'),
      a: +r[1], m: String(r[2]), src: String(r[4]), c: CATS.includes(r[5]) ? r[5] : catOf_(r[2], rules) })),
    stock: rows('股票').map(r => ({ d: fmt(r[0], 'yyyy-MM-dd'), code: String(r[2]), name: String(r[3]), side: String(r[4]),
      sh: +r[5], p: +r[6], a: +r[10] })),
    budget: +(PropertiesService.getScriptProperties().getProperty('budget') || 0),
    catBudget: JSON.parse(PropertiesService.getScriptProperties().getProperty('catBudget') || '{}'),
    rules: rules.map((r, i) => ({ row: i + 2, k: String(r[0]), c: String(r[1]) })).filter(r => r.k),
  };
}

// App（GitHub Pages）讀資料：GET ?k=TOKEN
function doGet(e) {
  if ((e.parameter.k || '') !== TOKEN) return json_({ error: 'forbidden' });
  if (e.parameter.sync) try { syncAll(); } catch (err) {}  // App 下拉更新：先抓新信再回資料
  return json_(data_());
}

// App 寫資料：POST {token, action, ...}；沒有 action 的是捷徑送來的 Apple Pay
function doAction_(d) {
  const sh = sheet_('消費', SPEND_HEAD);
  if (d.action === 'add') {
    const a = Number(d.amount);
    if (!(a > 0) || !CATS.includes(d.cat) || !/^\d{4}-\d{2}-\d{2}$/.test(d.date)) throw new Error('資料不完整');
    sh.appendRow([new Date(d.date + 'T' + (/^\d\d:\d\d$/.test(d.time) ? d.time : '12:00') + ':00+08:00'), a, String(d.note || d.cat).slice(0, 50), '', '手動', d.cat]);
    return { row: sh.getLastRow() };
  }
  if (d.action === 'cat') {
    if (!CATS.includes(d.cat) || !(d.row >= 2)) throw new Error('資料不完整');
    sh.getRange(d.row, 6).setValue(d.cat);
    const m = String(sh.getRange(d.row, 3).getValue()).trim();
    if (d.remember && m) rules_().appendRow([m, d.cat]);
    return { ok: true };
  }
  if (d.action === 'del') {
    // 金額對得上才刪，避免 App 拿到舊列號（中間有人刪過列）刪錯筆
    if (!(d.row >= 2) || d.row > sh.getLastRow() || +sh.getRange(d.row, 2).getValue() !== Number(d.amount)) throw new Error('資料已變動，請重新整理');
    sh.deleteRow(d.row);
    return { ok: true };
  }
  if (d.action === 'catBudget') {
    if (!CATS.includes(d.cat)) throw new Error('資料不完整');
    const p = PropertiesService.getScriptProperties(), b = JSON.parse(p.getProperty('catBudget') || '{}'), n = Math.max(0, Math.round(Number(d.amount) || 0));
    if (n) b[d.cat] = n; else delete b[d.cat];
    p.setProperty('catBudget', JSON.stringify(b));
    return { ok: true };
  }
  if (d.action === 'ruleAdd') {
    const k = String(d.kw || '').trim().slice(0, 30);
    if (!k || !CATS.includes(d.cat)) throw new Error('資料不完整');
    rules_().appendRow(["'" + k, d.cat]);  // ' 避免 7-11 這類被試算表當成日期
    return { ok: true };
  }
  if (d.action === 'ruleDel') {
    const sh = rules_();  // 關鍵字對得上才刪，避免列號過期刪錯
    if (!(d.row >= 2) || d.row > sh.getLastRow() || String(sh.getRange(d.row, 1).getValue()) !== String(d.kw)) throw new Error('資料已變動，請重新整理');
    sh.deleteRow(d.row);
    return { ok: true };
  }
  if (d.action === 'budget') {
    PropertiesService.getScriptProperties().setProperty('budget', String(Math.max(0, Math.round(Number(d.budget) || 0))));
    return { ok: true };
  }
  throw new Error('未知的動作');
}

// ── 4. 國泰世華「消費彙整通知」信：每筆刷卡（含網購、非 Apple Pay）──
const BANK_CAT = [['餐飲', '餐飲'], ['超市', '日用'], ['量販', '日用'], ['交通', '交通'], ['加油', '交通'], ['百貨', '購物'], ['購物', '購物'],
  ['網路', '購物'], ['休閒', '購物'], ['娛樂', '娛樂'], ['醫療', '醫療'], ['電信', '帳單'], ['公用', '帳單'], ['保險', '帳單']];

function parseCard_(html) {
  const cells = html.split(/<\/t[dh]>/i).map(s => s.replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').trim());
  const rows = []; let date = '', time = '';
  cells.forEach((c, i) => {
    if (/^\d{4}\/\d{2}\/\d{2}$/.test(c) && /^\d{2}:\d{2}$/.test(cells[i + 1] || '')) { date = c; time = cells[i + 1]; }
    const m = c.match(/^NT\$([\d,]+)$/);  // shortcut: 只認新台幣；外幣卡消費要用時再加
    if (m && date) rows.push({ date, time, amount: +m[1].replace(/,/g, ''), merchant: cells[i + 1] || '', bankCat: cells[i + 2] || '' });
  });
  return rows;
}

function syncCard_(max, days = 60) {
  const label = GmailApp.getUserLabelByName(DONE_LABEL) || GmailApp.createLabel(DONE_LABEL);
  const sh = sheet_('消費', SPEND_HEAD);
  // 只跟 Apple Pay 記過的比對；刷卡通知信之間不互相去重（10 分鐘內兩筆同金額的真消費都要留）
  const have = sh.getDataRange().getValues().slice(1).filter(r => r[4] === 'Apple Pay').map(r => ({ t: new Date(r[0]).getTime(), a: +r[1] }));
  const out = [];
  GmailApp.search(`from:cathaybk.com.tw subject:消費彙整通知 newer_than:${days}d -label:${DONE_LABEL}`, 0, max).forEach(t => {
    t.getMessages().forEach(msg => parseCard_(msg.getBody()).forEach(r => {
      const when = new Date(r.date.replace(/\//g, '-') + 'T' + r.time + ':00+08:00');
      const i = have.findIndex(h => h.a === r.amount && Math.abs(h.t - when.getTime()) <= 10 * 60e3);
      if (i >= 0) { have.splice(i, 1); return; }  // 一筆 Apple Pay 只抵掉一筆通知
      const cat = r.merchant ? '' : ((BANK_CAT.find(([k]) => r.bankCat.includes(k)) || [, '其他'])[1]);
      const row = [when, r.amount, r.merchant || '（' + (r.bankCat || '未顯示商店') + '）', '國泰卡', '國泰信用卡', cat];
      sh.appendRow(row); out.push(row);
    }));
    t.addLabel(label);
  });
  Logger.log(JSON.stringify(out));
  return out;
}

// 同金額、時間差 10 分鐘內視為同一筆（Apple Pay 捷徑當下就記，信件晚一兩天才來）
const isDup_ = (have, t, a) => have.some(h => h.a === a && Math.abs(h.t - t) <= 10 * 60e3);

// 排程每 15 分鐘跑：股票成交 + 刷卡通知
function syncAll() { syncTrades(); syncCard(); syncCube_(); salary_(); }

function syncCardLatest() { return syncCard_(1); }   // 測試：只匯入最新一封
function syncCard() { return syncCard_(50); }
function backfillCard() { return syncCard_(100, 190); }  // 補匯入近半年；跑到回傳 0 為止

function cardSelfTest() {
  const html = '<tr><td>正卡</td><td>7100</td><td>2026/12/07</td><td>08:54</td><td>TW</td></tr><tr><th>消費金額</th><th>商店名稱</th><th>消費類別</th><th>備註</th></tr>' +
    '<tr><td>NT$45</td><td>統一超商－樂禹</td><td>超市∕量販</td><td></td></tr><tr><td>正卡</td><td>7100</td><td>2026/12/07</td><td>19:49</td><td>TW</td></tr>' +
    '<tr><td>NT$1,180</td><td></td><td>餐飲</td><td>註一</td></tr>';
  const r = parseCard_(html);
  if (r.length !== 2 || r[0].amount !== 45 || r[0].merchant !== '統一超商－樂禹' || r[1].amount !== 1180 || r[1].time !== '19:49' || r[1].bankCat !== '餐飲')
    throw new Error('cardSelfTest 失敗：' + JSON.stringify(r));
  const T = Date.parse('2026-12-07T08:54:00+08:00');
  if (!isDup_([{ t: T + 3 * 60e3, a: 45 }], T, 45) || isDup_([{ t: T + 30 * 60e3, a: 45 }], T, 45) || isDup_([{ t: T, a: 46 }], T, 45))
    throw new Error('isDup_ 判斷錯誤');
  Logger.log('cardSelfTest OK');
}

function showPostLog() { Logger.log('PLOG ' + JSON.stringify(sheet_('捷徑紀錄', ['時間', '結果', '內容']).getDataRange().getDisplayValues().slice(-10))); }

// 賣出損益：同一檔先進先出，寫到「股票」分頁的 L、M 欄（成本、損益）；每次匯入新成交後重算
function fillPnl_() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('股票');
  const n = sh ? sh.getLastRow() : 0; if (n < 2) return;
  const v = sh.getRange(2, 1, n - 1, 11).getValues(), out = v.map(() => ['', '']), lots = {};
  v.map((r, i) => i).sort((i, j) => (new Date(v[i][0]) - new Date(v[j][0])) || String(v[i][1]).localeCompare(String(v[j][1])) || i - j)
    .forEach(i => {
      const r = v[i], q = lots[String(r[2])] = lots[String(r[2])] || [], shares = +r[5], a = +r[10];
      if (a < 0) { q.push({ sh: shares, unit: -a / shares }); return; }
      let left = shares, cost = 0;
      while (left > 0 && q.length) { const l = q[0], k = Math.min(left, l.sh); cost += k * l.unit; l.sh -= k; left -= k; if (!l.sh) q.shift(); }
      out[i] = left > 0 ? ['無買進紀錄', ''] : [Math.round(cost), Math.round(a - cost)];
    });
  sh.getRange(1, 12, 1, 2).setValues([['成本', '損益']]);
  sh.getRange(2, 12, n - 1, 2).setValues(out);
}
function fillPnl() { fillPnl_(); }

// ── 5. 每月固定薪資：富邦沒有入帳 Email，發薪日自動記一筆（約略金額，有出入在 App 改）──
const SALARY = 48800, PAYDAY = 5;
function salary_() {
  const now = new Date(), ym = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM');
  const pay = new Date(ym + '-' + String(PAYDAY).padStart(2, '0') + 'T09:00:00+08:00');
  const wd = Utilities.formatDate(pay, 'Asia/Taipei', 'u');  // 6=六、7=日 → 提前到週五
  if (wd === '6') pay.setDate(pay.getDate() - 1); else if (wd === '7') pay.setDate(pay.getDate() - 2);
  if (now < pay) return;
  const sh = sheet_('消費', SPEND_HEAD);
  const has = sh.getDataRange().getValues().slice(1).some(r => r[5] === '薪資' && Utilities.formatDate(new Date(r[0]), 'Asia/Taipei', 'yyyy-MM') === ym);
  if (!has) sh.appendRow([pay, SALARY, '每月薪資（自動，約略）', '', '固定入帳', '薪資']);  // 這個月已有任何薪資紀錄（含手動）就不加
}

// ── 6. 國泰 CUBE App 轉帳通知：房租等轉帳支出 ──
function parseCube_(html) {
  const c = html.split(/<\/t[dh]>/i).map(x => x.replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').trim());
  const g = k => { const i = c.indexOf(k); return i >= 0 ? c[i + 1] || '' : ''; };
  const time = (html.replace(/<[^>]+>/g, ' ').match(/您於\s*(\d{4}\/\d{2}\/\d{2} \d{2}:\d{2}:\d{2})/) || [])[1];
  const amount = +g('轉帳金額').replace(/[^\d]/g, '');
  return time && amount ? { time, amount, fee: +g('手續費').replace(/[^\d]/g, '') || 0, bank: g('轉入銀行'), acct: g('轉入帳號'), note: g('備註'), ok: g('轉帳結果') } : null;
}
// 自己的帳戶（交割戶、數位帳戶、LINE Bank）之間互轉不算支出；認得的收款帳號直接歸類
const OWN_ACCTS = ['39808', '93967', '72378'];
const PAYEES = [['21395', '居住', '房租＋電費']];
function syncCube_(max = 50, days = 60) {
  const label = GmailApp.getUserLabelByName(DONE_LABEL) || GmailApp.createLabel(DONE_LABEL);
  const sh = sheet_('消費', SPEND_HEAD), out = [];
  GmailApp.search(`from:cathaybk.com.tw subject:CUBE App轉帳通知 newer_than:${days}d -label:${DONE_LABEL}`, 0, max).forEach(t => {
    t.getMessages().forEach(msg => {
      const r = parseCube_(msg.getBody());
      if (!r || !/成功/.test(r.ok)) return;
      const tail = r.acct.slice(-5); if (OWN_ACCTS.includes(tail)) return;
      const p = PAYEES.find(([a]) => a === tail);
      const row = [new Date(r.time.replace(/\//g, '-').replace(' ', 'T') + '+08:00'), r.amount + r.fee,  // 手續費一起算
        p ? p[2] : '轉帳 ' + r.bank + ' *' + tail, '國泰帳戶', '轉帳', p ? p[1] : '其他'];
      sh.appendRow(row); out.push(row);
    });
    t.addLabel(label);
  });
  Logger.log('CUBEIMP ' + out.length);
  return out;
}
function backfillCube() { return syncCube_(100, 200); }
