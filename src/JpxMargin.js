// JPX週次「信用取引現在高」(YYYYMMDD_mtcurrent.xlsx) の自動取得と履歴シート。
// ページ margin/04.html のリンクから最新週を辿る（GASから取得できることを2026-10-24に確認）。
// 東京市場の合計（売残・買残・前週比）を読み、「2市場信用倍率」シートに週ごとに1行ずつ貯める（旧「信用残推移」は2026-11-19に統合・削除）。
const JPX_MARGIN = {
  BASE: 'https://www.jpx.co.jp',
  PAGE: '/markets/statistics-equities/margin/04.html',
  WEEKS: 8,           // ページに載っている直近週のうち、取り込む上限
  STALE_DAYS: 14,     // 申込み日からこの日数を超えたら「古い」と警告
  TAB_COLOR: '#795548',
  SHEET2: '2市場信用倍率',
  HEADER2: ['日付', '売り残(百万円)', '買い残(百万円)', '信用倍率', '信用評価損益率', '1570信用倍率', 'SQ', '月内の週'],
  TW_URL: 'https://www.traders.co.jp/margin_derivatives/margin_transition',  // 信用評価損益率の取得元（JPXには無い）
  RED_SELL_MAX: 800000,   // 売り残がこの値(百万円＝8000億円)以下なら赤字
};

// 変換済みグリッドから「信用取引残高合計」の東京市場の値を読む。
// 株数行: [見出し, '株数', 二市場(売,前週比,買,前週比), 東京(売,前週比,買,前週比)] / 直下の金額行（百万円）。
// 返り値 { date:'yyyy/MM/dd'|'', sellOku, sellChgOku, buyOku, buyChgOku, ratioShares, ratioVal } / 読めなければ null
function parseJpxMtcurrentGrid_(grid) {
  const num = v => {
    if (typeof v === 'number') return v;
    const n = parseFloat(String(v == null ? '' : v).replace(/[,\s　]/g, '').replace(/▲/, '-'));
    return isFinite(n) ? n : NaN;
  };
  const filled = row => (row || []).filter(c => c !== '' && c != null);
  let date = '';
  for (let i = 0; i < Math.min(grid.length, 4) && !date; i++) {
    const c = filled(grid[i])[0];
    if (c instanceof Date) date = Utilities.formatDate(c, 'Asia/Tokyo', 'yyyy/MM/dd');
    else if (/^20\d{2}[\/-]\d{1,2}[\/-]\d{1,2}/.test(String(c || ''))) date = String(c).slice(0, 10).replace(/-/g, '/');
  }
  for (let i = 0; i < grid.length; i++) {
    const sh = filled(grid[i]);
    if (!/^信用取引残高合計/.test(String(sh[0] || ''))) continue;
    const val = filled(grid[i + 1]);
    const shs = sh.slice(2).map(num), mil = val.slice(1).map(num);
    if (shs.length < 8 || mil.length < 8 || !/金額|Val/i.test(String(val[0] || ''))) return null;
    if (![shs[4], shs[6], mil[4], mil[5], mil[6], mil[7]].every(isFinite) || shs[4] <= 0 || mil[4] <= 0) return null;
    const r2 = x => Math.round(x * 100) / 100;
    return {
      date: date,
      sellOku: Math.round(mil[4] / 100), sellChgOku: Math.round(mil[5] / 100),
      buyOku: Math.round(mil[6] / 100), buyChgOku: Math.round(mil[7] / 100),
      ratioShares: r2(shs[6] / shs[4]), ratioVal: r2(mil[6] / mil[4]),
      // 二市場（東京＋名古屋）合計・百万円。「2市場信用倍率」シート用（mil[0]=売, mil[2]=買）
      sell2M: mil[0], buy2M: mil[2], ratio2M: isFinite(mil[0]) && mil[0] > 0 ? r2(mil[2] / mil[0]) : NaN,
    };
  }
  return null;
}

// ページHTMLから _mtcurrent.xlsx のリンクを新しい順に返す（ファイル名の日付で並べ直す）。
function parseJpxMtcurrentLinks_(html) {
  const links = [];
  String(html || '').replace(/href="([^"]*?(20\d{6})_mtcurrent\.xlsx)"/g, (m, href, ymd) => { links.push({ href: href, ymd: ymd }); return m; });
  const seen = {};
  return links.filter(l => !seen[l.ymd] && (seen[l.ymd] = true)).sort((a, b) => b.ymd.localeCompare(a.ymd));
}

// xlsx を一時的にスプレッドシートへ変換して読み、一時ファイルは必ず消す。
function readJpxMtcurrentXlsx_(url) {
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
  if (res.getResponseCode() !== 200) throw new Error('JPX xlsx HTTP ' + res.getResponseCode());
  const blob = res.getBlob().setName('__tmp_jpx_mtcurrent.xlsx');
  let id = null;
  try {
    id = Drive.Files.create({ name: '__tmp_jpx_mtcurrent', mimeType: 'application/vnd.google-apps.spreadsheet' }, blob, { supportsAllDrives: true }).id;
    return parseJpxMtcurrentGrid_(SpreadsheetApp.openById(id).getSheets()[0].getDataRange().getValues());
  } finally {
    if (id) { try { Drive.Files.remove(id); } catch (e) { /* 一時ファイルの掃除失敗は無視 */ } }
  }
}

// 最新週の値だけを読んで返す（相場マクロ用）。履歴は「2市場信用倍率」シートに集約したので、ここではシートに書かない（2026-11-19 旧「信用残推移」を統合）。
function syncJpxMarginHistory_() {
  const page = UrlFetchApp.fetch(JPX_MARGIN.BASE + JPX_MARGIN.PAGE, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
  if (page.getResponseCode() !== 200) throw new Error('JPXページ HTTP ' + page.getResponseCode());
  const links = parseJpxMtcurrentLinks_(page.getContentText());
  if (!links.length) throw new Error('JPXページに _mtcurrent.xlsx のリンクがありません');
  const l = links[0];
  const r = readJpxMtcurrentXlsx_(JPX_MARGIN.BASE + l.href);
  if (!r) throw new Error('mtcurrent のパース失敗: ' + l.ymd);
  r.date = r.date || (l.ymd.slice(0, 4) + '/' + l.ymd.slice(4, 6) + '/' + l.ymd.slice(6, 8));
  return r;
}

// 「2市場信用倍率」シート：二市場合計の売り残・買い残・信用倍率を週1行で貯める。
// 売り残 8000億円(=800,000百万円)以下は赤字（条件付き書式。追記行にも効く）。
// 信用評価損益率は JPX の mtcurrent に無いので E列は手入力（空欄のまま）。
function ensureJpx2MarketSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(JPX_MARGIN.SHEET2);
  if (sh) {
    // 既存シートに F列（1570信用倍率）が無ければ、見出しだけ足す（既存の行・書式には触れない）
    const nh = JPX_MARGIN.HEADER2.length;
    if (sh.getRange(1, nh).getValue() !== JPX_MARGIN.HEADER2[nh - 1]) {
      if (typeof ensureSheetSize_ === 'function') ensureSheetSize_(sh, Math.max(sh.getLastRow(), 2), nh);
      sh.getRange(1, nh).setValue(JPX_MARGIN.HEADER2[nh - 1]);
      sh.setColumnWidth(nh, 130);   // 幅固定:既存の他列（130）と揃える
    }
    return sh;
  }
  sh = ss.insertSheet(JPX_MARGIN.SHEET2);
  const H = JPX_MARGIN.HEADER2;
  sh.getRange(1, 1, 1, H.length).setValues([H]);
  sh.setColumnWidths(1, H.length, 130);
  sh.setTabColor(JPX_MARGIN.TAB_COLOR);
  if (typeof trimSheet_ === 'function') trimSheet_(sh);   // 空白の行・列はカット（SheetSize.js）。以降の書き込みは ensureSheetSize_ を通す
  return sh;
}

// 表示ルール（毎回当て直す。行が増えても範囲がずれない）:
//  ・新しい順（日付の降順）・行列の固定なし・金額は3桁カンマ・ヘッダ＋行バンディング（styleSheet_）
//  ・売り残 8000億円(=800,000百万円)以下は赤字、信用倍率は紫、評価損益率は符号色（正=赤 #db1616 / 負=青 #003cbe）
function formatJpx2MarketSheet_(sh) {
  const n = sh.getLastRow();
  if (n < 2) return;
  const r = n - 1;
  sh.getRange(2, 1, r, 8).sort({ column: 1, ascending: false });   // 範囲指定の sort（固定行に頼らない）
  if (typeof styleSheet_ === 'function') styleSheet_(sh, 8, '#37474F', '#FDF3D8');
  const body = sh.getRange(2, 1, r, 8);
  body.setHorizontalAlignment('center').setFontWeight('bold').setFontColor('#000000');
  sh.getRange(2, 1, r, 1).setNumberFormat('yyyy/m/d');
  sh.getRange(2, 2, r, 2).setNumberFormat('#,##0');
  sh.getRange(2, 4, r, 2).setNumberFormat('0.00');
  sh.getRange(2, 4, r, 1).setFontColor('#7030A0');
  sh.getRange(2, 7, r, 1).setNumberFormat('@').setFontColor('#B71C1C');   // SQ週（文字）
  sh.getRange(2, 8, r, 1).setNumberFormat('@').setFontColor('#37474F');   // 月内の週（文字）
  sh.getRange(2, 6, r, 1).setNumberFormat('0.00').setFontColor('#7030A0');   // 1570信用倍率（信用倍率と同じ紫）
  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND(ISNUMBER($B2),$B2<=' + JPX_MARGIN.RED_SELL_MAX + ')')
      .setFontColor('#FF0000').setRanges([sh.getRange(2, 2, r, 1)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0)
      .setFontColor('#DB1616').setRanges([sh.getRange(2, 5, r, 1)]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0)
      .setFontColor('#003CBE').setRanges([sh.getRange(2, 5, r, 1)]).build(),
  ];
  sh.setConditionalFormatRules(rules);
}

// 直近週を取り込み、2市場信用倍率シートに無い日付だけ追記する（日付昇順）。追記した件数を返す。
function syncJpx2MarketSheet_() {
  const page = UrlFetchApp.fetch(JPX_MARGIN.BASE + JPX_MARGIN.PAGE, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
  if (page.getResponseCode() !== 200) throw new Error('JPXページ HTTP ' + page.getResponseCode());
  const links = parseJpxMtcurrentLinks_(page.getContentText()).slice(0, JPX_MARGIN.WEEKS);
  if (!links.length) throw new Error('JPXページに _mtcurrent.xlsx のリンクがありません');
  const sh = ensureJpx2MarketSheet_();
  const have = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().forEach(r => { have[r[0].replace(/\//g, '/')] = true; });
  let added = 0;
  links.slice().reverse().forEach(l => {
    const ymd = l.ymd.slice(0, 4) + '/' + l.ymd.slice(4, 6) + '/' + l.ymd.slice(6, 8);
    const key = ymd.replace(/\/0(\d)/g, '/$1');   // 表示は 2026/11/13 → yyyy/m/d の 2026/11/13、月日の0は落ちる
    if (have[key] || have[ymd]) return;
    const r = readJpxMtcurrentXlsx_(JPX_MARGIN.BASE + l.href);
    if (!r || !isFinite(r.sell2M)) throw new Error('二市場の値を読めません: ' + l.ymd);
    const d = new Date(Number(l.ymd.slice(0, 4)), Number(l.ymd.slice(4, 6)) - 1, Number(l.ymd.slice(6, 8)));
    if (sh.getLastRow() < 2) { if (typeof ensureSheetSize_ === 'function') ensureSheetSize_(sh, 2, 8); }
    else sh.insertRowBefore(2);                       // 新しい週を一番上へ（新しい順）
    sh.getRange(2, 1, 1, 5).setValues([[d, r.sell2M, r.buy2M, r.ratio2M, '']]);
    have[key] = true; added++;
  });
  return added;
}

// 週次ジョブ：JPXの新しい週が出ていたら2市場信用倍率シートに追記し、追記があった時だけメールする。
// 毎日1回走らせて（JPXの公開日は週によりずれる）、新データが無い日は何も送らない。
function jpxWeeklyJob() {
  const added = syncJpx2MarketSheet_();
  const pl = fillJpx2MarketPl_();   // 空きの評価損益率は毎回埋め直す
  if (pl.note) Logger.log(pl.note);
  const r1570 = fillJpx2Market1570_();   // 1570信用倍率（Yahoo。公表週が一致する行だけ）
  if (r1570.note) Logger.log(r1570.note);
  const sh = SpreadsheetApp.getActive().getSheetByName(JPX_MARGIN.SHEET2);
  if (!sh || sh.getLastRow() < 2) return 0;
  formatJpx2MarketSheet_(sh);                       // 表示ルールを毎回当て直す（並び・書式・条件付き書式）
  try { fillJpx2MarketCycle_(sh); } catch (e) { Logger.log('月内の週の書き込みに失敗（2市場信用倍率の本体は正常）: ' + e.message); }
  try { fillJpx2MarketSq_(sh); } catch (e) { Logger.log('SQ表示の書き込みに失敗（2市場信用倍率の本体は正常）: ' + e.message); }
  try { writeBriefingMargin_(sh); } catch (e) { Logger.log('MarketBriefingへの信用倍率の書き込みに失敗（2市場信用倍率シートは正常）: ' + e.message); }
  const last = sh.getRange(2, 1, 1, 6).getValues()[0];   // 新しい順なので2行目が最新週
  const key = Utilities.formatDate(new Date(last[0]), 'Asia/Tokyo', 'yyyy/MM/dd');
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('JPX2M_MAILED') === key) { Logger.log('JPX 2市場信用倍率: ' + key + ' は送信済み'); return 0; }
  // 更新時刻の実測：JPXは第2営業日16:00(JST)、評価損益率(トレーダーズ・ウェブ)は第3営業日まで。
  // 評価損益率が入るまで待って1通だけ送る。申込日から7日たっても入らなければ、欠けたまま送る。
  const ready = last[4] !== '' && last[4] != null;
  const overdue = (Date.now() - new Date(last[0]).getTime()) / 86400000 >= 7;
  if (!ready && !overdue) { Logger.log('JPX 2市場信用倍率: ' + key + ' は評価損益率待ち'); return added; }
  const date = Utilities.formatDate(new Date(last[0]), 'Asia/Tokyo', 'yyyy/M/d');
  const low = last[1] <= JPX_MARGIN.RED_SELL_MAX;
  const body = [
    date + ' 申込み週の信用取引現在高（二市場合計）を「' + JPX_MARGIN.SHEET2 + '」に追記しました。',
    '',
    '売り残: ' + Number(last[1]).toLocaleString('en-US') + ' 百万円' + (low ? '  ★8000億円以下（赤）' : ''),
    '買い残: ' + Number(last[2]).toLocaleString('en-US') + ' 百万円',
    '信用倍率: ' + last[3],
    '1570信用倍率: ' + (last[5] !== '' && last[5] != null ? last[5] : '未取得'),
    '信用評価損益率: ' + (ready ? last[4] + '%' : '未取得（トレーダーズ・ウェブ未掲載のまま7日経過）'),
    pl.note ? '※' + pl.note : '',
    '',
    SpreadsheetApp.getActive().getUrl(),
  ].join('\n');
  sendMail_('【信用残】' + date + ' 売り残' + Math.round(last[1] / 100) + '億円・倍率' + last[3] + (ready ? '・評価損益率' + last[4] + '%' : '') + (low ? '（8000億円以下）' : ''), body);
  props.setProperty('JPX2M_MAILED', key);
  return added;
}

// 毎日19時に jpxWeeklyJob を走らせるトリガーを張り直す（メニューまたは clasp run から1回実行）。
function installJpxWeeklyTrigger() {
  clearTriggersFor_('jpxWeeklyJob');
  ScriptApp.newTrigger('jpxWeeklyJob').timeBased().everyDays(1).atHour(19).create();
}

// トレーダーズ・ウェブ「信用残の推移」のHTMLから 申込日 → {sellOku, buyOku, pl, ratio} を読む（純関数）。
// 列: 申込日, 売(株数,前週比,金額億円,前週比), 買(株数,前週比,金額億円,前週比), 評価損益率(%), 信用倍率
function parseTradersWebMargin_(html) {
  const out = {};
  const num = v => { const n = parseFloat(String(v).replace(/[,\s]/g, '')); return isFinite(n) ? n : NaN; };
  (String(html || '').match(/<tr[^>]*>[\s\S]*?<\/tr>/g) || []).forEach(tr => {
    const cells = (tr.match(/<td[^>]*>[\s\S]*?<\/td>/g) || []).map(c => c.replace(/<[^>]+>/g, '').replace(/\s+/g, ' ').trim());
    if (cells.length < 11 || !/^20\d\d\/\d\d\/\d\d$/.test(cells[0])) return;
    const v = { sellOku: num(cells[3]), buyOku: num(cells[7]), pl: num(cells[9]), ratio: num(cells[10]) };
    if ([v.sellOku, v.buyOku, v.pl, v.ratio].every(isFinite)) out[cells[0]] = v;
  });
  return out;
}

// 2市場信用倍率シートの空いている E列（信用評価損益率）を、トレーダーズ・ウェブの値で埋める。
// 利用規約が複製を禁じているため、取得は1回につき1ページ・評価損益率の列だけ。
// JPX側の売残・買残・倍率と突き合わせ、合わない行（列ずれ・別週）は埋めない。
// 返り値 { filled: 埋めた件数, note: 失敗・不一致の説明（無ければ ''） }
function fillJpx2MarketPl_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(JPX_MARGIN.SHEET2);
  if (!sh || sh.getLastRow() < 2) return { filled: 0, note: '' };
  let map;
  try {
    const res = UrlFetchApp.fetch(JPX_MARGIN.TW_URL, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
    if (res.getResponseCode() !== 200) return { filled: 0, note: '信用評価損益率: トレーダーズ・ウェブ HTTP ' + res.getResponseCode() };
    map = parseTradersWebMargin_(res.getContentText());
  } catch (e) { return { filled: 0, note: '信用評価損益率: 取得失敗 ' + (e && e.message || e) }; }
  if (!Object.keys(map).length) return { filled: 0, note: '信用評価損益率: 表を読めませんでした（ページ形式が変わった可能性）' };
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  let filled = 0; const bad = [];
  rows.forEach((r, i) => {
    if (r[4] !== '' && r[4] != null) return;
    const key = Utilities.formatDate(new Date(r[0]), 'Asia/Tokyo', 'yyyy/MM/dd');
    const t = map[key];
    if (!t) return;                                   // まだ載っていない週は次回に回す
    const okSell = Math.abs(t.sellOku * 100 - Number(r[1])) <= 100;   // 億円丸め
    const okRatio = Math.abs(t.ratio - Number(r[3])) <= 0.02;
    if (!okSell || !okRatio) { bad.push(key); return; }
    sh.getRange(i + 2, 5).setValue(t.pl);
    filled++;
  });
  return { filled: filled, note: bad.length ? '信用評価損益率: JPXの値と合わず未入力 ' + bad.join(',') : '' };
}

// 2市場信用倍率シートの F列（1570信用倍率）を、Yahoo Finance Japan の値で埋める。
// Yahoo は「最新の公表回」の値と更新日(MM/DD＝申込日)しか持たないので、過去の週は遡れない（空欄のまま）。
// 更新日が行の日付(MM/dd)と一致する、F列が空の行だけに書く（別の週の値を入れない）。
// 返り値 { filled: 0|1, note: 失敗・不一致の説明（無ければ ''） }
function fillJpx2Market1570_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(JPX_MARGIN.SHEET2);
  if (!sh || sh.getLastRow() < 2) return { filled: 0, note: '' };
  const f = fetch1570MarginRatio_();
  if (f.error) return { filled: 0, note: '1570信用倍率: ' + f.error };
  if (!f.date) return { filled: 0, note: '1570信用倍率: Yahooの更新日を読めず未入力' };
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
  for (let i = 0; i < rows.length; i++) {
    const key = Utilities.formatDate(new Date(rows[i][0]), 'Asia/Tokyo', 'MM/dd');
    if (key !== f.date) continue;
    if (rows[i][5] !== '' && rows[i][5] != null) return { filled: 0, note: '' };
    sh.getRange(i + 2, 6).setValue(f.ratio);
    return { filled: 1, note: '' };
  }
  return { filled: 0, note: '1570信用倍率: Yahooの更新日 ' + f.date + ' に当たる週がシートに無く未入力' };
}

// ---------------------------------------------------------------------------
//  MarketBriefingへの連動（2市場信用倍率）。専用シートは本スクリプトだけが書く（MarketBriefing 側は触らない）。
//  元は「2市場信用倍率」シート。新しい順に直近 BRIEFING_MARGIN_WEEKS_ 週ぶんを写す（単位・列は元のまま）。
// ---------------------------------------------------------------------------
const BRIEFING_MARGIN_SHEET_ = '日本株_2市場信用倍率';
const BRIEFING_MARGIN_WEEKS_ = 12;

// 元シートの本体行（見出しを除く・新しい順）から、MarketBriefing に出す行を作る（純関数）。日付の無い行は除く。
function briefingMarginRows_(values, n) {
  return (values || []).filter(r => r && r[0] !== '' && r[0] != null).slice(0, n || BRIEFING_MARGIN_WEEKS_).map(r => r.slice(0, 8));
}

function writeBriefingMargin_(src) {
  const id = briefingSpreadsheetId_();
  if (!id || !src || src.getLastRow() < 2) return;
  const rows = briefingMarginRows_(src.getRange(2, 1, src.getLastRow() - 1, 8).getValues());
  if (!rows.length) return;
  const ss = SpreadsheetApp.openById(id);
  let sh = ss.getSheetByName(BRIEFING_MARGIN_SHEET_);
  const isNewSheet = !sh;
  if (!sh) sh = ss.insertSheet(BRIEFING_MARGIN_SHEET_);
  sh.clear();
  sh.clearConditionalFormatRules();
  const H = JPX_MARGIN.HEADER2;
  ensureSheetSize_(sh, 3 + rows.length + 1, H.length);   // 新規作成時に空白を削るので、書く前に行・列を確保
  sh.getRange(1, 1).setValue('更新: ' + Utilities.formatDate(new Date(), 'JST', 'yyyy/MM/dd HH:mm') + ' JST（' + APP_NAME_ + '／JPX週次・二市場合計。新しい順に直近' + rows.length + '週）');
  sh.getRange(2, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground('#37474F').setFontColor('#ffffff');
  sh.getRange(3, 1, rows.length, H.length).setValues(rows).setHorizontalAlignment('center');
  sh.getRange(3, 1, rows.length, 1).setNumberFormat('yyyy/m/d');
  sh.getRange(3, 2, rows.length, 2).setNumberFormat('#,##0');
  sh.getRange(3, 4, rows.length, 3).setNumberFormat('0.00');
  sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(ISNUMBER($B3),$B3<=' + JPX_MARGIN.RED_SELL_MAX + ')')
    .setFontColor('#FF0000').setRanges([sh.getRange(3, 2, rows.length, 1)]).build()]);
  sh.getRange(3 + rows.length + 1, 1).setValue('【免責】情報提供目的です。投資助言ではありません。売り残8000億円以下は赤字。');
  sh.setTabColor(JPX_MARGIN.TAB_COLOR);
  if (isNewSheet) trimSheet_(sh);   // 新規作成時だけ空白の行・列を削る
}

// ---------------------------------------------------------------------------
//  SQ日の表示。申込日（金曜）の週にSQ日がある行へ「メジャーSQ 12/11」「ミニSQ 1/9」と書く（G列）。
//  SQ日＝毎月第2金曜。3・6・9・12月がメジャー、ほかはミニ。第2金曜が東証の休場日なら前営業日。
// ---------------------------------------------------------------------------
// 指定月のSQ日（Date）。isOpen は営業日判定（既定は MarketCalendar の isBusinessDay_）。純関数（営業日判定は引数で受け取る）。
function sqDayOfMonth_(year, month, isOpen) {
  const open = isOpen || (typeof isBusinessDay_ === 'function' ? isBusinessDay_ : () => true);
  const first = new Date(year, month - 1, 1);
  const toFri = (5 - first.getDay() + 7) % 7;               // 1日から最初の金曜まで
  let d = new Date(year, month - 1, 1 + toFri + 7);          // 第2金曜
  for (let i = 0; i < 7 && !open(d); i++) d = new Date(d.getFullYear(), d.getMonth(), d.getDate() - 1);
  return d;
}

// 申込日 date（Date）の週にSQ日があればラベルを返す。無ければ ''。
// 週の範囲は「前の申込日の翌日〜date」（prev があるとき。休場日で申込日が木曜になる週や、データの欠けた週でも重複・取りこぼしがない）。prev が無ければ date の6日前から。
function sqLabelForWeek_(date, isOpen, prev) {
  const end = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  const start = (prev instanceof Date) ? new Date(prev.getFullYear(), prev.getMonth(), prev.getDate() + 1) : new Date(end.getFullYear(), end.getMonth(), end.getDate() - 6);
  const months = [[end.getFullYear(), end.getMonth() + 1], [start.getFullYear(), start.getMonth() + 1]];
  for (let i = 0; i < months.length; i++) {
    const sq = sqDayOfMonth_(months[i][0], months[i][1], isOpen);
    if (sq >= start && sq <= end) return ([3, 6, 9, 12].indexOf(sq.getMonth() + 1) >= 0 ? 'メジャーSQ ' : 'ミニSQ ') + (sq.getMonth() + 1) + '/' + sq.getDate();
  }
  return '';
}

// 2市場信用倍率シートの全行について G列（SQ）を書き直す。日付の読めない行は触らない。
function fillJpx2MarketSq_(sh) {
  if (!sh || sh.getLastRow() < 2) return 0;
  const n = sh.getLastRow() - 1;
  const dates = sh.getRange(2, 1, n, 1).getValues();
  // 新しい順なので、1つ下の行が「前の申込日」
  const out = dates.map((r, i) => [r[0] instanceof Date ? sqLabelForWeek_(r[0], undefined, i + 1 < dates.length ? dates[i + 1][0] : undefined) : '']);
  sh.getRange(2, 7, n, 1).setValues(out);
  return out.filter(r => r[0]).length;
}

// ---------------------------------------------------------------------------
//  過去分の取り込み（一度きり）。JPX「信用取引現在高 過去推移表」（margin/05.html の mtsk.xls／mtcurrent_hist.xlsx）から、
//  2市場信用倍率シートに無い週だけを足す。既存の行は触らない。
// ---------------------------------------------------------------------------
// hist: [[ 'yyyy/MM/dd', 売残(百万円), 買残(百万円) ], …]、haveKeys: シートにある日付 'yyyy/M/d' の集合、from: 'yyyy/MM/dd'。
// シートに無く from 以降の週を、古い順の行 [Date, 売, 買, 信用倍率(小数2桁)] で返す（純関数）。
function planJpx2MarketBackfill_(hist, haveKeys, from) {
  const have = haveKeys || {};
  return (hist || []).filter(h => h[0] >= from && h[1] > 0 && h[2] > 0).filter(h => {
    const p = h[0].split('/').map(Number);
    return !have[p[0] + '/' + p[1] + '/' + p[2]];
  }).sort((a, b) => a[0] < b[0] ? -1 : 1).map(h => {
    const p = h[0].split('/').map(Number);
    return [new Date(p[0], p[1] - 1, p[2]), h[1], h[2], Math.round(h[2] / h[1] * 100) / 100];
  });
}

// ---------------------------------------------------------------------------
//  月内の週（H列）。売り残は月内で周期的に動く（2015〜2026年・約600週で検定、並べ替えp<0.0001、12年とも同じ向き）:
//  第2〜4週は前週比+2〜3%増え、第1週（−3.6%）と第5週（−6.5%）に減る。申込日の「日」で第N週を決める。
//  原因は未確認（月末・月初の決済・期日が関係する、は推測）。
// ---------------------------------------------------------------------------
// 申込日 date（Date）の月内の週ラベル。例: '第1週 減りやすい' '第3週 増えやすい'（純関数）
function monthWeekLabel_(date) {
  const n = Math.floor((date.getDate() - 1) / 7) + 1;
  return '第' + n + '週 ' + ((n === 1 || n === 5) ? '減りやすい' : '増えやすい');
}

function fillJpx2MarketCycle_(sh) {
  if (!sh || sh.getLastRow() < 2) return 0;
  const n = sh.getLastRow() - 1;
  const out = sh.getRange(2, 1, n, 1).getValues().map(r => [r[0] instanceof Date ? monthWeekLabel_(r[0]) : '']);
  sh.getRange(2, 8, n, 1).setValues(out);
  return n;
}
