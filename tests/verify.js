/**
 * Sakata_Screener 純ロジック検証（GAS不要 / 依存なし）
 *
 *   node tests/verify.js
 *
 * src/Code.js と src/MarketMacro.js を GAS API のモック上へそのまま読み込み、
 * 指標計算・パターン検出・マクロ判定を実際に動かす。トップレベルが宣言だけなので成立する。
 * 「間違った結果が正しそうな見た目で出る」種類の不具合を止めるのが目的。
 */
const fs   = require('fs');
const path = require('path');

/* ── GAS モック ───────────────────────────────────────────────────────────── */

const logs = [];
const sandboxTriggers = [];   // ScriptApp スタブが持つ登録済みトリガー
const sandbox = {
  Logger: { log: m => logs.push(String(m)) },
  PropertiesService: {
    getScriptProperties: () => ({ getProperty: () => null, setProperty: () => {}, deleteProperty: () => {} }),
  },
  SpreadsheetApp: {
    getActive: () => { throw new Error('シートは使わない'); },
    // RichTextValue のビルダーだけは実物の形を真似る（コード列のリンク生成を検証するため）
    newRichTextValue: () => {
      const v = { text: '', link: null };
      const b = {
        setText(s) { v.text = String(s); return b; },
        setLinkUrl(u) { v.link = u; return b; },
        build() { return v; },
      };
      return b;
    },
  },
  UrlFetchApp: { fetch: () => { throw new Error('通信は使わない'); } },
  Utilities: { formatDate: (d) => d.toISOString().slice(0, 10), sleep: () => {} },
  ScriptApp: {
    getProjectTriggers: () => sandboxTriggers.slice(),
    newTrigger: (fn) => { const t = { getHandlerFunction: () => fn, fn, cfg: {} };
      const b = { timeBased: () => b, everyDays: (n) => { t.cfg.everyDays = n; return b; }, atHour: (h) => { t.cfg.atHour = h; return b; },
        nearMinute: (m) => { t.cfg.nearMinute = m; return b; }, everyMinutes: (n) => { t.cfg.everyMinutes = n; return b; }, after: () => b, everyHours: () => b, create: () => { sandboxTriggers.push(t); return t; } };
      return b; },
    deleteTrigger: () => {},
  },
  Session: { getEffectiveUser: () => ({ getEmail: () => 'test@example.com' }) },
  DriveApp: {}, MailApp: { sendEmail: () => {} },
  clearTriggersFor_: (names) => { let n = 0; for (let i = sandboxTriggers.length - 1; i >= 0; i--) { if (names.indexOf(sandboxTriggers[i].getHandlerFunction()) >= 0) { sandboxTriggers.splice(i, 1); n++; } } return n; },
  GmailApp: {
    getUserLabelByName: () => null,
    createLabel: () => ({ addLabel: () => {} }),
    search: () => [],
  },
};

const read = f => fs.readFileSync(path.join(__dirname, '..', 'src', f), 'utf8');
const EXPORTS = [
  'SK', 'MACRO', 'BT_MIN_SAMPLE',
  'rsiSeries_', 'rsiFrom_', 'macdSeries_',
  'detectSakata_', 'detectReversalPairs_', 'detectStars_', 'findExtrema_', 'detectHeadShoulders_',
  'parseYahooBars_', 'avgBody_', 'atr_', 'medianTurnover_', 'isLiquidEnough_',
  'signalStrength_', 'parseSignalNames_', 'suggestWeight_', 'patternPoints_',
  'marginRegime_', 'regimeFactor_', 'nsRatioTrend_', 'vixMacdSignal_', 'checkMarketConditions_',
  'marginRatioTrend_', 'shiftMarginRatioHistory_', 'marginRatioLabel_', 'parseYahooJpMarginDate_',
  'parseTseMarginGrid_', 'parseJpxMtcurrentGrid_', 'parseJpxMtcurrentLinks_', 'parseTradersWebMargin_', 'parseNikkeiEpsHtml_', 'selloffFrequency_', 'macroValueLabel_',
  'filterCalendarToUniverse_', 'calendarStatusLabel_', 'edinetExtractArray_', 'calendarMapFromEntries_',
  'pickForeignFlow_', 'extractProfit_',
  'tickSize_', 'roundToTick_', 'priceLimit_', 'dowSwings_', 'pullbackLow_', 'buildOrderPlan_',
  'planRow_', 'PLAN_HEADERS_', 'planTargets_', 'toNum_', 'topPicks_', 'briefingRows_', 'planSummary_',
  'planMailLine_', 'webPlanRows_', 'ifdocoExpiry_', 'IFDOCO_MAX_DAYS_', 'SAKATA_PROFIT_LABEL_', 'codeLinkRichText_', 'tvChartUrl_',
  'briefingMarginRows_', 'monthWeekLabel_', 'planJpx2MarketBackfill_', 'sqDayOfMonth_', 'sqLabelForWeek_', 'betaAlpha_', 'betaVsTopix_', 'betaNote_', 'betaSummary_', 'attachPlanBeta_', 'planReason_', 'betaLabel_', 'portfolioBeta_', 'betaAlignedReturns_', 'BETA_CFG', 'scanCanContinue_', 'companyKey_', 'bloombergMention_', 'bloombergParse_', 'ensureBloombergTrigger_', 'updateReutersNews', 'updateBloombergNews', 'applyCandidateFormats_', 'readCandidates_', 'planLooksBroken_', 'CAND_FORMATS_', 'CAND_HEADERS_',
  // ダウ理論×フィボナッチの買い推奨（DowFib.js）
  'DF', 'dfSetup_', 'dfSwings_', 'dfRawSwings_', 'dfOrderPlan_', 'dfReason_',
  // SIGNAL_WEIGHT_ 算出の統計コア（MLWeights.js）。tools/calc_weights.js から呼ばれる純粋関数。
  'ML',
  'benchmarkReturn_', 'extractMlRow_', 'buildDateCloseMap_', 'barDateKey_',
  'numbersNotInSource_', 'flagUnsourcedNumbers_', 'buildAiPrompt_', 'tradeOpinionPhrases_', 'flagTradeOpinion_',
  'summarizeConditions_', 'conditionSummaryLabel_', 'conditionStatusLabel_', 'macroStaleReason_', 'fetchNikkeiEps_',
  'readMacroInputSheet_', 'writeAlertSheet_', 'earningsByCodeFromRows_', 'calendarDateKey_', 'generateAiSummary', 'generateAiSummaryRun_',
  'paperTradeEvaluate_', 'paperTradePnl_', 'paperUnrealized_', 'deprecatedSheetsPresent_',
  'wilsonInterval_', 'decideWeight_', 'SIGNAL_WEIGHT_', 'SIGNAL_DIR_',
];
// 共通モジュール（symlink）も読み込む。本体が fetchWithRetry_ / confirmDestructive_ / to4_ を呼ぶため。
const M = new Function(...Object.keys(sandbox), `
${read('DateUtils.js')}
${read('FetchRetry.js')}
${read('ConfirmUi.js')}
${read('MobileMenu.js')}
${read('StockCode.js')}
${read('SheetUtils.js')}
${read('SheetSize.js')}
${read('Code.js')}
${read('DowFib.js')}
${read('Beta.js')}
${read('Bloomberg.js')}
${read('MarketMacro.js')}
${read('JpxMargin.js')}
${read('MLWeights.js')}
${read('WebMenu.js')}
${read('AiRecommend.js')}
${read('PaperTrade.js')}
return { ${EXPORTS.join(', ')}, MobileMenu, menuItems_, webMenuHtml_ };
`)(...Object.values(sandbox));

/* ── アサーション ─────────────────────────────────────────────────────────── */

let pass = 0, fail = 0;
const eq = (a, b, label) => {
  const x = JSON.stringify(a), y = JSON.stringify(b);
  if (x === y) { pass++; console.log('  ✅ ' + label); }
  else { fail++; console.log('  ❌ ' + label + '\n     期待: ' + y + '\n     実際: ' + x); }
};
const near = (a, b, tol, label) => {
  if (Math.abs(a - b) <= tol) { pass++; console.log('  ✅ ' + label); }
  else { fail++; console.log(`  ❌ ${label}\n     期待: ${b} ±${tol}\n     実際: ${a}`); }
};
const ok_ = (c, label) => eq(!!c, true, label);
const has  = (arr, name, label) => eq(arr.some(s => s.name === name), true,  label);
const lacks= (arr, name, label) => eq(arr.some(s => s.name === name), false, label);

/* ── テスト用データ ───────────────────────────────────────────────────────── */

// 決定的な擬似乱数（再現性のため固定シードのLCG）
function lcg(seed) { let s = seed; return () => (s = (s * 1103515245 + 12345) % 2147483648) / 2147483648; }
function closesSeries(n, seed) {
  const r = lcg(seed); const out = [100];
  for (let i = 1; i < n; i++) out.push(Math.max(1, out[i - 1] * (1 + (r() - 0.48) * 0.03)));
  return out;
}
// 実体の小さい静穏なバー列（パターンの偶発点灯を避ける土台）
function calmBars(n, base) {
  const out = [];
  for (let i = 0; i < n; i++) {
    const o = base + (i % 2 ? 0.2 : -0.2), c = o + (i % 2 ? -0.1 : 0.1);
    out.push({ o, h: Math.max(o, c) + 0.3, l: Math.min(o, c) - 0.3, c, v: 1e6, t: 1e9 + i * 86400, cont: true });
  }
  return out;
}
const bar = (o, h, l, c, extra) => Object.assign({ o, h, l, c, v: 1e6, t: 0, cont: true }, extra || {});

/* ── 教科書実装（比較対象・本体とは独立に書く） ───────────────────────────── */

function wilderRsiRef(closes, p) {
  const out = new Array(closes.length).fill(null);
  let g = 0, l = 0;
  for (let i = 1; i <= p; i++) {
    const ch = closes[i] - closes[i - 1];
    g += Math.max(ch, 0); l += Math.max(-ch, 0);
  }
  g /= p; l /= p;
  out[p] = l === 0 ? (g === 0 ? 50 : 100) : 100 - 100 / (1 + g / l);
  for (let i = p + 1; i < closes.length; i++) {
    const ch = closes[i] - closes[i - 1];
    g = (g * (p - 1) + Math.max(ch, 0)) / p;
    l = (l * (p - 1) + Math.max(-ch, 0)) / p;
    out[i] = l === 0 ? (g === 0 ? 50 : 100) : 100 - 100 / (1 + g / l);
  }
  return out;
}
function emaRef(arr, p) {   // pandas ewm(adjust=False) 相当
  const k = 2 / (p + 1); const out = []; let prev = null;
  for (const v of arr) { prev = prev == null ? v : v * k + prev * (1 - k); out.push(prev); }
  return out;
}

/* ── 1. RSI ──────────────────────────────────────────────────────────────── */

console.log('\n【1】RSI(Wilder) — 旧実装はシードに合計を入れており標準と乖離していた');
{
  const closes = closesSeries(300, 7);
  const mine = M.rsiSeries_(closes, 14), ref = wilderRsiRef(closes, 14);
  let maxDiff = 0, checked = 0;
  for (let i = 0; i < closes.length; i++) {
    if (mine[i] == null && ref[i] == null) continue;
    maxDiff = Math.max(maxDiff, Math.abs(mine[i] - ref[i])); checked++;
  }
  eq(checked, 286, '14本目から末尾まで値が入る（286点）');
  near(maxDiff, 0, 1e-9, '教科書実装との最大乖離が 0（286点すべて一致）');
  near(M.rsiSeries_(closes, 14)[30], wilderRsiRef(closes, 14)[30], 1e-9,
    'バックテスト開始位置(30本目)でも一致（旧実装はここで最大34pt乖離）');
  eq(mine.slice(0, 14).every(v => v === null), true, '13本目までは null（計算不能な区間を数値で埋めない）');
}
{
  eq(M.rsiFrom_(0, 0), 50, '値動きゼロは中立50（旧実装は一律100でRSI過熱が誤点灯）');
  eq(M.rsiFrom_(1, 0), 100, '下落ゼロ・上昇ありは100');
  eq(M.rsiFrom_(0, 1), 0, '上昇ゼロ・下落ありは0');
  const flat = new Array(40).fill(500);
  eq(M.rsiSeries_(flat, 14)[39], 50, '完全にフラットな系列は50（80超の過熱判定に入らない）');
}

/* ── 2. MACD ─────────────────────────────────────────────────────────────── */

console.log('\n【2】MACD(12,26,9)');
{
  const closes = closesSeries(200, 11);
  const m = M.macdSeries_(closes, 12, 26, 9);
  const ef = emaRef(closes, 12), es = emaRef(closes, 26);
  const macdRef = closes.map((_, i) => ef[i] - es[i]);
  const sigRef  = emaRef(macdRef, 9);
  let d1 = 0, d2 = 0;
  for (let i = 0; i < closes.length; i++) {
    d1 = Math.max(d1, Math.abs(m.macd[i] - macdRef[i]));
    d2 = Math.max(d2, Math.abs(m.signal[i] - sigRef[i]));
  }
  near(d1, 0, 1e-9, 'MACD線が ewm(adjust=False) 相当の参照実装と一致');
  near(d2, 0, 1e-9, 'シグナル線も一致');
  eq(m.macd.length === closes.length && m.signal.length === closes.length, true, '長さが入力と同じ');
  near(m.macd[0], 0, 1e-12, '先頭は必ず0（＝null判定では弾けない。だから最低バー数が要る）');
  eq(M.SK.MACD_MIN_BARS, 60, 'MACD判定の最低バー数は60本');
}

/* ── 3. 酒田五法の検出 ───────────────────────────────────────────────────── */

console.log('\n【3】パターン検出');
{
  // 赤三兵：陽線3本・終値と始値を切り上げ
  const bars = calmBars(30, 100).concat([
    bar(100.0, 101.2, 99.8, 101.0), bar(100.5, 102.2, 100.3, 102.0), bar(101.0, 103.2, 100.8, 103.0),
  ]);
  const sig = M.detectSakata_(bars);
  has(sig, '赤三兵', '赤三兵が点灯する');
  lacks(sig, '先詰まり赤三兵(警戒)', '通常形では先詰まりは点灯しない');
}
{
  // 先詰まり赤三兵：3本目の実体が縮み上ヒゲが長い＝失速形
  const bars = calmBars(30, 100).concat([
    bar(100.0, 101.2, 99.8, 101.0), bar(100.5, 102.2, 100.3, 102.0), bar(101.0, 105.0, 100.8, 102.2),
  ]);
  const sig = M.detectSakata_(bars);
  has(sig, '先詰まり赤三兵(警戒)', '失速形は先詰まり（売り）として点灯');
  lacks(sig, '赤三兵', '同時に赤三兵（買い）を積まない（混在で地合い係数が無効化される不具合の再発防止）');
  eq(sig.filter(s => /赤三兵/.test(s.name)).map(s => s.dir), ['売り'], '方向が売りだけになる');
}
{
  // 三空踏み上げ：上向きの窓が3つ
  const base = calmBars(30, 100);
  const bars = base.concat([
    bar(101, 102, 100.5, 101.8), bar(103, 104, 102.5, 103.8),
    bar(105, 106, 104.5, 105.8), bar(107, 108, 106.5, 107.8),
  ]);
  has(M.detectSakata_(bars), '三空踏み上げ', '三空踏み上げが点灯する');

  // データ欠損をまたぐ足では窓と見なさない（cont=false）
  const gapped = bars.map((b, i) => i === bars.length - 1 ? Object.assign({}, b, { cont: false }) : b);
  lacks(M.detectSakata_(gapped), '三空踏み上げ', '欠損またぎ(cont=false)では窓判定をしない');
}
{
  // 上げ三法：起点Eが「長い」陽線であることを要求する
  // 直近10本（静穏部）の平均実体は0.1。eBig は 0.1×1.3=0.13 以上の実体を要求する。
  const mk = eBody => {
    const eHigh = 100 + eBody + 0.5;
    return calmBars(30, 100).concat([
      bar(100, eHigh, 99.5, 100 + eBody),                     // E（起点）
      bar(100.1, 100.3, 99.8, 100.0),                          // D  ┐
      bar(100.0, 100.3, 99.8, 100.2),                          // C  ├ Eの値幅内で調整
      bar(100.2, 100.3, 99.9, 100.1),                          // B  ┘
      bar(100.1, eHigh + 0.7, 100.0, eHigh + 0.5),             // A（E高値を上抜けの陽線）
    ]);
  };
  has(M.detectSakata_(mk(5)), '上げ三法', '起点が長大陽線なら上げ三法が点灯');
  lacks(M.detectSakata_(mk(0.1)), '上げ三法', '起点が平均並みの陽線なら点灯しない（単なるインサイド調整を拾わない）');
}
{
  // MACDクロスの配線確認：クロスが末尾に来る系列を作って検証する
  const closes = closesSeries(400, 23);
  const full = M.macdSeries_(closes, 12, 26, 9);
  let cut = -1;
  for (let i = 80; i < closes.length; i++) {
    if (full.macd[i - 1] <= full.signal[i - 1] && full.macd[i] > full.signal[i]) { cut = i; break; }
  }
  eq(cut > 0, true, 'テスト用にゴールデンクロスが起きる位置を特定できる');
  const toBars = arr => arr.map((c, i) => bar(c, c + 0.5, c - 0.5, c, { t: 1e9 + i * 86400 }));
  has(M.detectSakata_(toBars(closes.slice(0, cut + 1))), 'MACDゴールデンクロス', 'クロス直後のバーで点灯する');

  const short = toBars(closes.slice(0, 59));
  eq(M.detectSakata_(short).filter(s => /MACD/.test(s.name)).length, 0,
    '59本ではMACDを判定しない（EMA26が収束せず符号を誤るため）');
}

/* ── 4. 基準値の算定（自己参照の解消） ───────────────────────────────────── */

console.log('\n【4】平均実体・ATR・流動性');
{
  const bars = calmBars(12, 100).concat([bar(100, 130, 99, 129)]);   // 末尾だけ極端に大きい実体
  const withLast = M.avgBody_(bars, 10, 0), without = M.avgBody_(bars, 10, 1);
  eq(withLast > without * 5, true, '判定対象を含めると平均が跳ね上がる（旧実装の自己参照）');
  near(without, 0.1, 1e-9, '末尾1本を除けば静穏な区間の平均実体（0.1）になる');
  eq(M.avgBody_([], 10, 1), 0, '空配列は0を返す（0除算しない）');
}
{
  const bars = calmBars(20, 100);
  eq(M.atr_(bars, 14, 2) > 0, true, 'ATRが正の値になる');
  eq(M.atr_(bars.slice(0, 1), 14, 2), 0, 'バーが足りなければ0');
}
{
  const v = n => ({ o: 100, h: 101, l: 99, c: 100, v: n, t: 0, cont: true });
  eq(M.medianTurnover_([v(1), v(3), v(2)].map(b => b), 20), 200, '売買代金の中央値（奇数個）');
  eq(M.medianTurnover_([v(1), v(2), v(3), v(4)], 20), 250, '中央値（偶数個は中央2つの平均）');
  eq(M.medianTurnover_([{ o: 1, h: 1, l: 1, c: 1, v: null, t: 0 }], 20), null, '出来高が無ければ null');
  eq(M.isLiquidEnough_([{ o: 1, h: 1, l: 1, c: 1, v: null, t: 0 }]), true, '出来高不明の銘柄は落とさない');
  eq(M.isLiquidEnough_([v(1000)]), false, '売買代金が基準未満なら対象外');
  eq(M.isLiquidEnough_([v(1e6)]), true, '基準以上なら対象');
  eq(M.SK.LIQ_MIN_TURNOVER, 50 * 1000 * 1000, '流動性基準は日次売買代金5,000万円');
}
{
  // 同値のピークが隣り合うと両方拾ってしまう問題
  eq(M.findExtrema_([1, 2, 3, 5, 5, 3, 2, 1], 2, true), [3], '同値が並ぶピークは1つに絞られる');
  eq(M.findExtrema_([5, 4, 3, 1, 3, 4, 5], 2, false), [3], 'トラフも検出できる');
  eq(M.findExtrema_([1, 2, 3], 2, true), [], '窓幅に満たない系列では何も返さない');
}

/* ── 5. Yahoo応答の解釈（分割調整・欠損・窓） ───────────────────────────── */

console.log('\n【5】parseYahooBars_ — 分割調整と欠損の扱い');
const yahooRes = (code, obj) => ({ getResponseCode: () => code, getContentText: () => JSON.stringify(obj) });
const chart = (ts, q, adjclose) => ({
  chart: { result: [{ timestamp: ts, indicators: { quote: [q], adjclose: adjclose ? [{ adjclose }] : undefined } }] },
});
{
  eq(M.parseYahooBars_(yahooRes(500, {})), [], 'HTTP 500 は空配列');
  eq(M.parseYahooBars_(yahooRes(200, { chart: { result: [] } })), [], '壊れた応答でも例外を投げず空配列');
}
{
  // 1:5分割。生の終値は 500 → 100 だが、調整後は連続する（-80%の偽の窓を作らない）
  const ts = [0, 86400, 172800];
  const q  = { open: [500, 505, 101], high: [510, 515, 103], low: [495, 500, 99], close: [505, 510, 102],
               volume: [1000, 1000, 5000] };
  const adj = [101, 102, 102];   // 分割前は 1/5 に調整される
  const bars = M.parseYahooBars_(yahooRes(200, chart(ts, q, adj)));
  eq(bars.length, 3, '3本とも取り込む');
  near(bars[0].c, 101, 1e-9, '分割前の終値が調整される（505 → 101）');
  near(bars[0].o / bars[0].c, 500 / 505, 1e-9, '四本値すべてに同じ係数がかかる（形は保たれる）');
  near(bars[2].c, 102, 1e-9, '分割後はそのまま');
  eq(Math.abs(bars[1].c - bars[2].c) < bars[1].c * 0.1, true, '分割日に-80%の偽の窓が生じない');
  eq(bars[0].v, 1000, '出来高を取り込む（「日足に出来高が無い」は事実誤認だった）');
}
{
  const ts = [0, 86400];
  const q  = { open: [100, null], high: [101, 102], low: [99, 100], close: [100, 101], volume: [1, 2] };
  eq(M.parseYahooBars_(yahooRes(200, chart(ts, q, null))).length, 1, '四本値に欠けがある足は捨てる');
}
{
  const day = 86400;
  const mk = gapDays => {
    const ts = [0, day, day + gapDays * day];
    const q = { open: [100, 100, 100], high: [101, 101, 101], low: [99, 99, 99], close: [100, 100, 100], volume: [1, 1, 1] };
    return M.parseYahooBars_(yahooRes(200, chart(ts, q, null)));
  };
  eq(mk(3)[2].cont, true, '3日空きは連続扱い（連休をまたぐ通常の足）');
  eq(mk(9)[2].cont, false, '9日空きは非連続（欠損またぎ＝窓判定を無効化する）');
  eq(mk(3)[0].cont, false, '先頭の足は前の足が無いので非連続');
}

/* ── 6. スコアリング ─────────────────────────────────────────────────────── */

console.log('\n【6】スコアと★（絶対しきい値）');
{
  eq(M.parseSignalNames_('・赤三兵\n・MACDゴールデンクロス'), ['赤三兵', 'MACDゴールデンクロス'], 'シグナル名の分解');
  eq(M.parseSignalNames_(''), [], '空文字は空配列');
  eq(M.signalStrength_('・赤三兵\n・MACDゴールデンクロス'),
     M.patternPoints_('赤三兵') + M.patternPoints_('MACDゴールデンクロス'), '強さは静的重みの合計');
  eq(M.patternPoints_('存在しないパターン'), 1, '未知のパターンは1点');
  eq(M.SK.STAR3 >= M.SK.STAR2, true, '★★★のしきい値は★★以上');
}
{
  // 学習結果は「参考値」。順位には使わない（patternPoints_ は静的重みのまま）
  eq(M.suggestWeight_('赤三兵', 5, 5), M.patternPoints_('赤三兵'), 'サンプル不足なら静的重みを返す');
  eq(M.suggestWeight_('赤三兵', 100, 80), 3, '勝率80%なら参考重み3');
  eq(M.suggestWeight_('赤三兵', 100, 20), 1, '勝率20%なら参考重み1');
}

/* ── 7. 地合い（信用需給） ───────────────────────────────────────────────── */

console.log('\n【7】地合い判定と係数');
{
  const T = M.SK.MARGIN.SELL_THRESHOLD_OKU;
  eq(M.marginRegime_(T, 'DOWN'), 'SHORT_COVER', '売残潤沢＋倍率低下 → ショートカバー好機');
  eq(M.marginRegime_(T - 1, 'UP'), 'SUPPLY_RISK', '売残枯渇＋倍率上昇 → 需給悪化');
  eq(M.marginRegime_(T, 'UP'), 'NEUTRAL', '境界の組み合わせは中立');
  eq(M.marginRegime_('', 'UP'), 'NEUTRAL', '売残が未入力なら中立（Number("")=0 を「売残枯渇」と読まない）');
  eq(M.marginRegime_(9000, ''), 'NEUTRAL', '倍率トレンドが未判定でも中立（逆向きの誤判定も防ぐ）');
  eq(M.marginRegime_(null, null), 'NEUTRAL', '未取得も中立');
  eq(M.marginRegime_('9000', 'DOWN'), 'SHORT_COVER', '数字の文字列は数値として扱う（シート入力はしばしば文字列）');
  // 倍率が横ばいなら、売残の水準だけでは地合いを決めない。
  // 旧仕様（水準判定）は 1570 の倍率が 10 倍前後で 1.0 を恒久的に上回るため、
  // 売残が 8,000 億を割っている限り SUPPLY_RISK に張り付き、買いが永久に減点されていた。
  eq(M.marginRegime_(T - 1, 'FLAT'), 'NEUTRAL', '倍率が横ばいなら売残が枯渇していても中立');
  eq(M.marginRegime_(T + 1, 'FLAT'), 'NEUTRAL', '同上（買い側も同じ扱い）');
  eq(M.marginRegime_(6814, 'FLAT'), 'NEUTRAL',
    '実データ回帰: 売残6814億・倍率10.24倍でも、倍率が動かなければ SUPPLY_RISK に固定されない');
}
{
  const W = M.SK.MARGIN.RATIO_TREND_BAND;
  eq(M.marginRatioTrend_(10.24, 9.5), 'UP', '倍率が前回より上がれば UP（買い方過多が進行）');
  eq(M.marginRatioTrend_(9.5, 10.24), 'DOWN', '下がれば DOWN（売残が積む＝ショートカバー燃料）');
  eq(M.marginRatioTrend_(10.24, 10.24), 'FLAT', '同値は FLAT');
  eq(M.marginRatioTrend_(10 * (1 + W / 2), 10), 'FLAT', '不感帯の内側は FLAT（丸め由来の微小変動で反転させない）');
  eq(M.marginRatioTrend_(10 * (1 + W * 2), 10), 'UP', '不感帯を超えれば UP');
  eq(M.marginRatioTrend_(10.24, null), 'FLAT', '前回値が無い初回は判定しない');
  eq(M.marginRatioTrend_(10.24, 0), 'FLAT', '前回値が0なら割り算しない');
  eq(M.marginRatioTrend_('', 10), 'FLAT', '未入力は判定しない');
  // 水準に依存しないので、母集団を東証全体（9倍前後）に差し替えても同じ式で読める
  eq(M.marginRatioTrend_(9.4, 9.0), 'UP', '東証全体の倍率（9倍前後）でも同じ判定式が使える');
}
{
  // 週次公表なので、日次実行のたびにシフトすると「前週比」が「前日比」になり常に FLAT になる
  const h0 = M.shiftMarginRatioHistory_({}, 9.8, '09/04');
  eq(h0.cur.v, 9.8, '初回は cur に入る');
  eq(h0.prev, null, '初回は prev が無い');
  const h1 = M.shiftMarginRatioHistory_(h0, 9.8, '09/04');
  eq(h1.prev, null, '同じ公表日で再実行してもシフトしない（日次実行で履歴を潰さない）');
  const h2 = M.shiftMarginRatioHistory_(h1, 10.24, '09/11');
  eq(h2.prev.v, 9.8, '公表日が変われば前回値へ送る');
  eq(M.marginRatioTrend_(h2.cur.v, h2.prev.v), 'UP', '送った前回値で UP と判定できる');
  const h3 = M.shiftMarginRatioHistory_(h2, null, '09/18');
  eq(h3.cur.v, 10.24, '取得失敗(null)では履歴を汚さない');
  eq(h3.prev.v, 9.8, '同上（prev も保つ）');
  // 日付が取れないページ構造変更時のフォールバック
  const d0 = M.shiftMarginRatioHistory_({}, 9.8, '');
  const d1 = M.shiftMarginRatioHistory_(d0, 9.8, '');
  eq(d1.prev, null, '日付が無いときは同値ならシフトしない');
  const d2 = M.shiftMarginRatioHistory_(d1, 10.24, '');
  eq(d2.prev.v, 9.8, '日付が無くても値が変われば送る');
}
{
  eq(M.marginRatioLabel_(10.24, 9.8, 'UP'), '10.24（前回 9.8 → 上昇）', '値と前回値と方向を1セルに出す');
  eq(M.marginRatioLabel_(10.24, null, 'FLAT'), '10.24（前回なし・初回）',
    '初回は「横ばい」と書かない（比較した結果と区別できなくなるため）');
  eq(M.marginRatioLabel_(null, 9.8, 'UP'), null, '値が無ければ null');
}
{
  const b = M.SK.MARGIN.BUY_BOOST, s = M.SK.MARGIN.SELL_BOOST;
  eq(M.regimeFactor_('SHORT_COVER', '買い'), b, 'ショートカバー局面は買いを増幅');
  eq(M.regimeFactor_('SUPPLY_RISK', '売り'), s, '需給悪化局面は売りを増幅');
  eq(M.regimeFactor_('NEUTRAL', '買い'), 1, '中立は等倍');
  eq(M.regimeFactor_('SHORT_COVER', '混在'), 1, '方向が混在なら等倍（順位を歪めない）');
  // 逆風方向は等倍。除算すると★★★に必要な生スコアが倍になり、重み上限3では到達不能になる。
  eq(M.regimeFactor_('SUPPLY_RISK', '買い'), 1, '需給悪化局面でも買いは減点しない（等倍）');
  eq(M.regimeFactor_('SHORT_COVER', '売り'), 1, 'ショートカバー局面でも売りは減点しない（等倍）');
  // 実データ由来の回帰: 2026-09-18 の最強の買い（三川(逆三尊)3＋RSIダイバ(強気)1＋包み線(強気)2＋毛抜き底1＝7点）は
  // SUPPLY_RISK でも★★★（しきい値5）に届く。旧実装では 7/1.5=4.67 で★★に落ちていた。
  eq(7 * M.regimeFactor_('SUPPLY_RISK', '買い') >= M.SK.STAR3, true,
    '需給悪化局面でも生スコア7点の買いは★★★になる');
}
{
  const up = n => Array.from({ length: n }, (_, i) => 100 * Math.pow(1.01, i));
  const flat = n => new Array(n).fill(100);
  eq(M.nsRatioTrend_(flat(30), up(31), 20), 'DOWN', '日経が横ばい・S&Pが上昇 → NS倍率低下（米国株優位）');
  eq(M.nsRatioTrend_(up(31), flat(30), 20), 'UP', '逆なら日本株優位');
  eq(M.nsRatioTrend_(flat(30), flat(30), 20), 'FLAT', '拮抗ならFLAT');
  eq(M.nsRatioTrend_(up(31), up(30), 20), 'FLAT', '配列長が違っても位置対応させず自己リターンで比較する');
  eq(M.nsRatioTrend_(up(5), up(5), 20), 'FLAT', 'データ不足はFLAT');
}
{
  const closes = closesSeries(200, 31);
  const m = M.macdSeries_(closes, 12, 26, 9);
  const n = closes.length;
  const expect = (m.macd[n - 2] - m.signal[n - 2]) <= 0 && (m.macd[n - 1] - m.signal[n - 1]) > 0 ? 'GOLDEN_CROSS'
               : (m.macd[n - 2] - m.signal[n - 2]) >= 0 && (m.macd[n - 1] - m.signal[n - 1]) < 0 ? 'DEAD_CROSS'
               : (m.macd[n - 1] - m.signal[n - 1]) > 0 ? 'ABOVE' : 'BELOW';
  eq(M.vixMacdSignal_(closes), expect, 'VIXのMACD状態がMACD系列と整合する');
  eq(M.vixMacdSignal_(closesSeries(34, 3)), 'NONE', '34本以下は判定しない');
  eq(M.vixMacdSignal_(null), 'NONE', '未取得はNONE');
}

/* ── 8. 急落7条件 ───────────────────────────────────────────────────────── */

console.log('\n【8】急落の7条件 — 未取得の項目で点灯させない');
{
  const conds = M.checkMarketConditions_({});
  eq(conds.length, 7, '条件は7つ');
  eq(conds.filter(c => c.alert).length, 0, 'データが空なら1つも点灯しない（欠測を「危険」と読み替えない）');
  eq(conds.map(c => c.key), ['1_short_margin', '2_margin_ratio', '3_ns_ratio', '4_nikkei_eps',
    '5_foreign_sell', '6_vix_macd', '7_earnings'], '条件の並びと識別子');
}
{
  const all = M.checkMarketConditions_({
    sell_margin_oku: 5000, margin_ratio: 10.24, margin_ratio_prev: 9.5, margin_ratio_trend: 'UP',
    ns_ratio_trend: 'DOWN', nikkei_eps_trend: 'DOWN',
    foreign_net_oku: -1200, vix_macd_signal: 'GOLDEN_CROSS', earnings_selloff: 'YES',
  });
  eq(all.filter(c => c.alert).length, 7, '全条件が揃えば7/7点灯');
  eq(all[1].value, '10.24（前回 9.5 → 上昇）', '倍率は値・前回値・方向をまとめて出す');
}
{
  const none = M.checkMarketConditions_({
    sell_margin_oku: 9000, margin_ratio: 10.24, margin_ratio_prev: 11.0, margin_ratio_trend: 'DOWN',
    ns_ratio_trend: 'UP', nikkei_eps_trend: 'UP',
    foreign_net_oku: 500, vix_macd_signal: 'DEAD_CROSS', earnings_selloff: 'NO',
  });
  eq(none.filter(c => c.alert).length, 0, '良好な地合いでは0/7');
  eq(M.checkMarketConditions_({ foreign_net_oku: 0 })[4].alert, false, '海外投資家フラットは売り越しではない');
  // 水準では点灯しない＝旧仕様との決別。10.24倍でも、動いていなければ買い方過多の「進行」ではない
  eq(M.checkMarketConditions_({ margin_ratio: 10.24, margin_ratio_trend: 'FLAT' })[1].alert, false,
    '倍率が高水準でも横ばいなら点灯しない（水準判定をやめた）');
  eq(M.checkMarketConditions_({ margin_ratio: 0.8, margin_ratio_prev: 0.7, margin_ratio_trend: 'UP' })[1].alert, true,
    '倍率が1.0未満でも上昇していれば点灯する（同上）');
}
{
  // ページ構造変更で静かに壊れると「前回比」が出せなくなるため、実ページの形を固定する
  const html = '信用倍率\\",\\"primary\\":{\\"value\\":\\"10.24\\",\\"move\\":\\"even\\",\\"suffix\\":\\"倍\\"},\\"updateDate\\":\\"09/11\\"}';
  eq(M.parseYahooJpMarginDate_(html), '09/11', 'Yahooページから信用残の更新日(MM/DD)を取る');
  eq(M.parseYahooJpMarginDate_('信用倍率 10.24'), null, '日付が無ければ null（値の変化でシフト判断に落ちる）');
}

/* ── 9. 東証信用残（mtseisan）の読み取り ─────────────────────────────────── */

console.log('\n【9b】parseJpxMtcurrentGrid_ — JPX週次 mtcurrent.xlsx（2026/10/16申込み分の実値）');
{
  const grid = [
    [new Date('2026-10-16T00:00:00+09:00'), '', ''],
    ['東京証券取引所株式部', '', ''],
    ['信用取引残高合計', '株数Shs.', 366263, -642, 3734445, -96177, 366259, -637, 3731899, -96072],
    ['', '金額Val.', 667054, -95000, 6664007, -44051, 667050, -94996, 6660778, -44100],
  ];
  const r = M.parseJpxMtcurrentGrid_(grid);
  eq(r.sellOku, 6671, '東京の売残（百万円→億円）が6,671億円');
  eq(r.sellChgOku, -950, '売残の前週比が-950億円');
  eq(r.buyOku, 66608, '東京の買残が66,608億円');
  eq(r.ratioShares, 10.19, '信用倍率（株数）が10.19倍');
  eq(M.parseJpxMtcurrentGrid_([['信用取引残高合計', '株数', 1, 2]]), null, '行が足りなければ null');
  const links = M.parseJpxMtcurrentLinks_('<a href="/a/20261009_mtcurrent.xlsx"></a><a href="/a/20261016_mtcurrent.xlsx"></a><a href="/a/20261016_mtcurrent.xlsx"></a>');
  eq(links.map(l => l.ymd).join(','), '20261016,20261009', 'リンクは新しい順・重複なし');
}

console.log('\n【9c】parseTradersWebMargin_ — トレーダーズ・ウェブ（2026/11/13・11/06の実値）');
{
  const tr = (cells) => '<tr>' + cells.map(c => '<td class="x">\n  ' + c + '\n</td>').join('') + '</tr>';
  const html = '<table><tr><th>申込日</th></tr>'
    + tr(['2026/11/13', '356', '<span class="positive">+24.4</span>', '6,600', '<span>+465.1</span>', '3,396', '<span>-64.3</span>', '57,681', '<span>-1,128.3</span>', '<span class="negative">-15.49</span>', '8.74'])
    + tr(['2026/11/06', '332', '-16.8', '6,134', '-303.7', '3,460', '-194.1', '58,809', '-6,248.9', '-21.08', '9.59'])
    + tr(['11/13', 'x']) + '</table>';
  const m = M.parseTradersWebMargin_(html);
  eq(Object.keys(m).length, 2, '日付行だけ2件読む（見出し・短い行は無視）');
  eq(m['2026/11/13'].pl, -15.49, '11/13の評価損益率 -15.49');
  eq(m['2026/11/13'].ratio, 8.74, '11/13の信用倍率 8.74');
  eq(m['2026/11/13'].sellOku, 6600, '売り金額は億円で6,600（JPXの660,000百万円と一致）');
  eq(m['2026/11/06'].pl, -21.08, '11/06の評価損益率 -21.08');
  eq(Object.keys(M.parseTradersWebMargin_('')).length, 0, '空文字は空');
}

console.log('\n【9】parseTseMarginGrid_ — JPX二市場信用取引現在高');
{
  // 実サンプル(2026/7/17)と同じ関係: 売残6,814億円・信用倍率9.21倍
  const sellShares = 739000000, buyShares = 6806190000, sellMil = 681400;
  const grid = [
    ['', '', '', '', '', '', '', '', '', '', '', '', '', ''],
    ['', '東京 Tokyo', '株数 Shs.', '', '', '', '', '', '', '', '', sellShares, '', buyShares],
    ['', '', '金額 Val.', '', '', '', '', '', '', '', '', sellMil, '', 4000000],
  ];
  const r = M.parseTseMarginGrid_(grid);
  eq(r.sellOku, 6814, '売残（百万円→億円）が6,814億円');
  eq(r.ratio, 9.21, '信用倍率（買残株÷売残株）が9.21倍');
  eq(r.sellShares, sellShares, '売残株数をL列(index11)から読む');
  eq(r.buyShares, buyShares, '買残株数をN列(index13)から読む');
}
{
  const grid = [['', '東京', '株数', '', '', '', '', '', '', '', '', '1,000,000', '', '2,500,000']];
  const r = M.parseTseMarginGrid_(grid);
  eq(r.ratio, 2.5, 'カンマ区切りの文字列でも数値として読む');
  eq(r.sellOku, null, '金額行が続かなければ売残金額は null（倍率だけは使える）');
  eq(M.parseTseMarginGrid_(grid.concat([['', '', '合計', '', '', '', '', '', '', '', '', 1, '', 2]])).sellOku, null,
    '直下が金額行でなければ売残金額は採らない');
}
{
  const row = (mkt, kind, a, b) => ['', mkt, kind, '', '', '', '', '', '', '', '', a, '', b];
  eq(M.parseTseMarginGrid_([row('大阪', '株数', 1, 2), row('', '金額', 1, 2)]), null, '東京以外の行は拾わない');
  eq(M.parseTseMarginGrid_([row('東京', '金額', 1, 2)]), null, '金額行だけでは株数が取れないので採らない');
  eq(M.parseTseMarginGrid_([]), null, '空データは null');
  eq(M.parseTseMarginGrid_([row('東京', '株数', 0, 100)]), null, '売残0株は0除算になるので採用しない');
  eq(M.parseTseMarginGrid_([row('東京', '株数', '▲1,000', 100)]), null, '負の売残（▲表記）も採用しない');
}

/* ── 10. 日経EPS の妥当範囲ガード ───────────────────────────────────────── */

console.log('\n【10】parseNikkeiEpsHtml_ — 誤った自動値で上書きしない');
{
  const html = eps => eps.map(([d, v]) => `<tr><td>${d}</td><td>${v}</td><td>18.5</td></tr>`).join('');
  const week = (base, step) => Array.from({ length: 8 },
    (_, i) => [`2026-07-${String(20 - i).padStart(2, '0')}`, (base - i * step).toFixed(2)]);

  const down = M.parseNikkeiEpsHtml_(html(week(2500, -3)));
  eq(down && down.trend, 'DOWN', '直近が1週間前より低ければ DOWN');
  const up = M.parseNikkeiEpsHtml_(html(week(2500, 3)));
  eq(up && up.trend, 'UP', '高ければ UP');
  eq(M.parseNikkeiEpsHtml_(html(week(2500, 0))).trend, 'FLAT', 'ほぼ同じなら FLAT');

  const jump = [['2026-07-20', '4500.00']].concat(week(2500, 1).slice(1));
  eq(M.parseNikkeiEpsHtml_(html(jump)), null, '1週間で15%超の変化は採用しない（抽出ずれの疑い）');
  eq(M.parseNikkeiEpsHtml_(html(week(2500, 1).slice(0, 5))), null, 'データが6件未満なら null');
  eq(M.parseNikkeiEpsHtml_('<html>なにもない</html>'), null, '解析できなければ null（手入力へ委ねる）');
}

/* ── 11. その他 ─────────────────────────────────────────────────────────── */

console.log('\n【11】決算後の急落頻度・表示ラベル');
{
  eq(M.selloffFrequency_([-0.05, -0.01, -0.04, 0.02], 0.03), { total: 4, drops: 2, frac: 0.5 },
    '3%超の下落が4件中2件 → 0.5');
  eq(M.selloffFrequency_([], 0.03), { total: 0, drops: 0, frac: 0 }, '空なら0（0除算しない）');
  eq(M.selloffFrequency_([NaN, -0.05], 0.03).total, 1, '数値でない要素は母数から除く');
}
{
  eq(M.macroValueLabel_('GOLDEN_CROSS'), 'ゴールデンクロス', '内部表現を日本語ラベルにする');
  eq(M.macroValueLabel_(''), '', '空は空のまま');
  eq(M.macroValueLabel_(1234), '1234', '辞書に無い値はそのまま文字列化');
}
{
  eq(M.calendarStatusLabel_('confirmed'), '確定', 'confirmed→確定');
  eq(M.calendarStatusLabel_('estimated'), '予測', 'estimated→予測');
  eq(M.calendarStatusLabel_(''), '', '空は空のまま');
  eq(M.calendarStatusLabel_('unknown'), 'unknown', '辞書に無い値はそのまま返す');
}

console.log('\n【12】決算カレンダー — 対象銘柄への絞り込み・日付ソート');
{
  // edinetdb.jp /v1/calendar の実測フィールド名（secCode／announcementDate／estimatedAnnouncementDate）
  const rows = [
    { secCode: '9999', announcementDate: '2026-08-10', dateStatus: 'confirmed', marketCap: 500000000 },   // 対象外コード
    { secCode: '72030', announcementDate: '2026-08-05', dateStatus: 'confirmed', marketCap: 30000000000 }, // 5桁→to4_で7203化
    { secCode: '6758', announcementDate: null, estimatedAnnouncementDate: '2026-08-01', dateStatus: 'estimated', marketCap: 304411187880 },
  ];
  const out = M.filterCalendarToUniverse_(rows, ['7203', '6758']);
  eq(out.length, 2, '対象銘柄(7203/6758)の2件のみ残る');
  eq(out[0].code, '6758', '日付昇順で先頭は8/1の6758（estimatedAnnouncementDateから採る）');
  eq(out[1].code, '7203', '次が8/5の7203（5桁コードもto4_で正規化）');
  eq(out[0].dateStatus, 'estimated', 'dateStatusを保持する');
  eq(out[1].date, '2026-08-05', 'confirmed時はannouncementDateを採る');
  // marketCapはedinetdb.jpから生の円単位で返る（実測: 宝ホールディングス304,411,187,880円）。
  // シート見出しは「時価総額（億円）」なので1億で割る。円のまま書くと実際の1億倍という
  // 非現実的な数値になる不具合があった（2026-08-21発見）。
  eq(out[0].marketCap, 3044, '円→億円（304,411,187,880円 → 3,044億円）');
  eq(out[1].marketCap, 300, '円→億円（30,000,000,000円 → 300億円）');
  eq(M.filterCalendarToUniverse_([{ secCode: '7203', announcementDate: '2026-08-05', dateStatus: 'confirmed' }], ['7203'])[0].marketCap,
    null, 'marketCap未提供ならnull（0円と誤読しない）');

  eq(M.filterCalendarToUniverse_([], ['7203']), [], '行が空なら空配列');
  eq(M.filterCalendarToUniverse_(null, ['7203']), [], 'rowsがnullでも例外にならず空配列');
  eq(M.filterCalendarToUniverse_([{ secCode: '7203', dateStatus: 'confirmed' }], ['7203']),
    [], '発表日(announcementDate/estimatedAnnouncementDateとも無し)の行は除外する');
}

console.log('\n【13】edinetExtractArray_ — レスポンス配列本体の抽出');
{
  // 実測: /v1/calendar は {"data":{"calendar":[...]}}（"data"自体は配列でなくオブジェクト）で返る
  eq(M.edinetExtractArray_({ data: { calendar: [{ a: 1 }, { a: 2 }] } }), [{ a: 1 }, { a: 2 }],
    '{data:{calendar:[...]}} の1階層ネストから配列を取り出す');
  eq(M.edinetExtractArray_({ data: [{ a: 1 }] }), [{ a: 1 }], '{data:[...]} のように直下が配列でもそのまま取れる');
  eq(M.edinetExtractArray_([{ a: 1 }]), [{ a: 1 }], 'レスポンス自体が配列ならそのまま');
  eq(M.edinetExtractArray_({}), [], '配列が見つからなければ空配列');
  eq(M.edinetExtractArray_(null), [], 'nullでも例外にならず空配列');
}

console.log('\n【14】calendarMapFromEntries_ — シグナルK列用のコード→直近1件マップ');
{
  const entries = [
    { code: '6758', date: '2026-08-01', dateStatus: 'confirmed' },
    { code: '7203', date: '2026-08-05', dateStatus: 'estimated' },
    { code: '6758', date: '2026-11-10', dateStatus: 'estimated' },   // 同一コード2件目（Q2等）は無視
  ];
  const m = M.calendarMapFromEntries_(entries);
  eq(Object.keys(m).length, 2, 'コードは2件（重複は先頭=直近日のみ採用）');
  eq(m['6758'].date, '2026-08-01', '6758は先頭（直近）の8/1を採る。11/10は無視');
  eq(m['7203'].date, '2026-08-05', '7203は8/5');
  eq(M.calendarMapFromEntries_([]), {}, '空なら空オブジェクト');
  eq(M.calendarMapFromEntries_(null), {}, 'nullでも例外にならず空オブジェクト');
}

console.log('\n【15】J-Quants V2移行 — pickForeignFlow_ / extractProfit_');
{
  // /equities/investor-types（旧 /markets/trades_spec）実測フィールド: EnDate・FrgnBal・Section
  const rows = [
    { Section: 'TSE1st', EnDate: '2026-07-10', FrgnBal: 100000 },
    { Section: 'TSEPrime', EnDate: '2026-07-24', FrgnBal: -222260039 },   // 最新週・売り越し
    { Section: 'TSEPrime', EnDate: '2026-07-17', FrgnBal: 500000 },
  ];
  const r = M.pickForeignFlow_(rows);
  eq(r.week, '2026-07-24', 'Primeの中で最新週(EnDate)を選ぶ');
  eq(r.netOku, Math.round(-222260039 / 100000), '千円→億円換算（売り越しは負）');
  eq(M.pickForeignFlow_([]), null, '空配列はnull');
  eq(M.pickForeignFlow_([{ Section: 'TSEPrime', EnDate: '2026-07-24' }]), null, 'FrgnBal欠損はnull');
}
{
  // /fins/details（旧 /fins/statements）実測: FSオブジェクトの中に会計基準別のキーで純利益が入る
  eq(M.extractProfit_({ 'Profit (loss) (IFRS)': '48314000000.0', 'Profit (loss) attributable to owners of parent (IFRS)': '40000000000.0' }),
    48314000000, '親会社帰属分ではなく連結全体のProfit (loss)を優先する');
  eq(M.extractProfit_({ 'Profit (loss) attributable to owners of parent (IFRS)': '40000000000.0' }),
    40000000000, '連結全体キーが無ければattributable系でも可');
  eq(M.extractProfit_({}), NaN, '該当キーが無ければNaN');
  eq(M.extractProfit_(null), NaN, 'nullでも例外にならずNaN');
}

/* ── 16. 注文プラン（ダウ理論） ──────────────────────────────────────────── */

console.log('\n【16】呼値・値幅制限');
{
  eq(M.tickSize_(1595.5), 1, '3,000円以下は1円刻み');
  eq(M.tickSize_(3000), 1, '3,000円ちょうどは1円刻み（境界は「以下」）');
  eq(M.tickSize_(3001), 5, '3,000円超は5円刻み');
  eq(M.tickSize_(5001), 10, '5,000円超は10円刻み');
  eq(M.tickSize_(30001), 50, '30,000円超は50円刻み');
  eq(M.tickSize_(0), 1, '0や不正値でも0を返さない（0除算を作らない）');

  eq(M.roundToTick_(1595.7, 'down'), 1595, '切り捨て');
  eq(M.roundToTick_(1595.2, 'up'), 1596, '切り上げ');
  eq(M.roundToTick_(1596, 'down'), 1596, 'ちょうどの値は動かさない（浮動小数で1つ下にずれない）');
  eq(M.roundToTick_(3210.4, 'down'), 3210, '5円刻み帯の切り捨て');
  eq(M.roundToTick_(3210.4, 'up'), 3215, '5円刻み帯の切り上げ');

  // SBIの注文画面の実測値（基準値段1,595.5 → 1,195.5〜1,995.5）と一致すること
  const lim = M.priceLimit_(1595.5);
  eq([lim.low, lim.high, lim.width], [1195.5, 1995.5, 400], '制限値幅は基準値段±400（実画面と一致）');
  eq(M.priceLimit_(99).width, 30, '100円未満は±30');
  eq(M.priceLimit_(100).width, 50, '100円ちょうどは±50（境界は「未満」で切る）');
  eq(M.priceLimit_(120).low, 70, '下限は基準値段−制限値幅');
}

console.log('\n【17】ダウ理論のスイングとトレンド判定');
{
  // 折れ点を線形補間したバー列。h=c+spread, l=c−spread なので極値は終値の極値と一致する。
  const zig = (waypoints, spread) => {
    const s = spread == null ? 1 : spread;
    const last = waypoints[waypoints.length - 1];
    const c = new Array(last[0] + 1);
    for (let k = 0; k + 1 < waypoints.length; k++) {
      const [i0, p0] = waypoints[k], [i1, p1] = waypoints[k + 1];
      for (let i = i0; i < i1; i++) c[i] = p0 + (p1 - p0) * (i - i0) / (i1 - i0);
    }
    c[last[0]] = last[1];
    return c.map((v, i) => ({ o: i ? c[i - 1] : v, h: v + s, l: v - s, c: v, v: 1e6, t: 1e9 + i * 86400, cont: true }));
  };

  // 高値切り上げ(110→125)・安値切り上げ(90→100) = ダウ理論の上昇トレンド
  const up = zig([[0, 95], [5, 90], [12, 110], [20, 100], [28, 125], [34, 120]]);
  const swUp = M.dowSwings_(up, 3);
  eq([swUp.prevLow, swUp.low, swUp.prevHigh, swUp.high], [89, 99, 111, 126], '確定スイングの高値・安値を拾う');
  eq(swUp.trend, '上昇', '高値・安値とも切り上げ → 上昇トレンド');
  eq(M.pullbackLow_(up, swUp), 99, '押し安値＝直近スイング安値以降の最安値');

  // 高値が1つしか確定していない = トレンドとは呼ばない
  const rng = zig([[0, 140], [8, 130], [14, 138], [22, 100], [30, 108]]);
  const swRng = M.dowSwings_(rng, 3);
  eq(swRng.trend, 'レンジ', '比較対象の高値が無ければトレンド判定しない');

  // 一直線に上がるだけの列にはスイング安値が無い
  const mono = zig([[0, 100], [19, 140]]);
  eq(M.dowSwings_(mono, 3).lowIdx, null, '単調上昇には確定スイング安値が無い');
  eq(M.pullbackLow_(mono, M.dowSwings_(mono, 3)), null, 'スイング安値が無ければ押し安値もnull');

  /* ── 注文プラン本体 ── */
  console.log('\n【18】注文プラン — 買い/利確/損切り/株数');

  const cfg = k => Object.assign({}, M.SK.ORDER, k || {});

  // 上昇トレンド継続: 現値の指値で押し目を待ち、押し安値(99)の1ティック下で損切り
  const p1 = M.buildOrderPlan_(up, cfg());
  eq(p1.ok, true, '上昇トレンドではプランが成立する');
  eq(p1.entryType, '指値', '上昇トレンド継続中は現値の指値（追いかけない）');
  eq([p1.entry, p1.stop, p1.target], [120, 98, 164], '買い120 / 損切り98(押し安値99の1つ下) / 利確164(リスク22×2)');
  eq(p1.rr, 2, '呼値に丸めた後もRRは2.0');
  eq(p1.stopLimit, 96, 'OCO2の訂正指値はトリガーの2ティック下');
  eq(p1.shares, 1300, '許容損失30,000円 ÷ リスク22円 → 1,300株（100株単位で切り捨て）');
  eq(p1.lossYen, 28600, '損切り額は許容損失に収まる実額');
  eq(p1.profitYen, 57200, '想定利益は損切り額の2倍');
  eq(p1.notes, [], '警告なし');

  // トレンド未確定: 戻り高値(138)を上抜けたところの逆指値で「転換の確定」を待つ
  const p2 = M.buildOrderPlan_(rng, cfg());
  eq(p2.entryType, '逆指値', 'トレンド未確定なら戻り高値の上抜けを待つ');
  eq(p2.entry, 140, '買いは直近高値139の1ティック上');
  eq(p2.stop, 98, '損切りは押し安値99の1つ下（エントリー方式によらずダウ理論の水準）');
  eq(p2.shares, 700, 'リスクが広がるぶん株数は減る（許容損失は一定）');
  eq(p2.notes.indexOf('利確が制限値幅の上限外（当日は発注不可）') >= 0, true,
    '利確が値幅制限の外なら警告する（黙って発注不可の値段を出さない）');

  // 許容損失が小さすぎて1単元も建てられないときは、0株ではなく「見送り」を返す
  const p3 = M.buildOrderPlan_(up, cfg({ RISK_BUDGET_YEN: 1000 }));
  eq(p3.ok, false, '許容損失内で100株も建てられなければ成立させない');
  eq(p3.shares, 0, '見送り時は株数0');
  eq(p3.reason.indexOf('リスク過大') === 0, true, '理由を返す（黙って空欄にしない）');

  // 建てられない理由がリスク幅なのか建玉上限なのかを書き分ける
  // （まとめて「リスク過大」と出すと、値がさ株で上限に当たっただけのときに損切り幅を疑う）
  const p3b = M.buildOrderPlan_(up, cfg({ MAX_POSITION_YEN: 1000 }));
  eq(p3b.ok, false, '建玉上限が買値100株に届かなければ成立させない');
  eq(p3b.reason.indexOf('建玉上限') === 0, true, '建玉上限が理由のときはリスク過大と言わない');

  // 建玉上限はリスク基準より優先して株数を抑える
  const p4 = M.buildOrderPlan_(up, cfg({ MAX_POSITION_YEN: 100000 }));
  eq(p4.shares, 800, '建玉上限10万円 ÷ 買値120 → 800株');
  eq(p4.notes.indexOf('建玉上限で株数を抑制') >= 0, true, '株数を絞ったことを明示する');

  // 押し安値が現値のすぐ下だと、理論どおりの損切りはノイズで即狩られる
  const tight = zig([[0, 1000], [5, 995], [12, 1010], [20, 1002], [28, 1020], [36, 1001.9]], 0.2);
  const p5 = M.buildOrderPlan_(tight, cfg());
  eq(p5.notes.indexOf('損切り幅をATR14×0.5まで拡大') >= 0, true, '損切りが近すぎるときはATRまで広げる');
  eq(p5.entry - p5.stop >= 1, true, '拡大後は最低1ティック以上離れている');

  // 前提が揃わないケース
  eq(M.buildOrderPlan_(up.slice(0, 8), cfg()).reason, '足が不足（スイングを確定できない）', '足が短ければ計算しない');
  eq(M.buildOrderPlan_(mono, cfg()).reason, '押し安値を特定できない（確定スイング安値なし）', '押し安値が無ければ計算しない');
  eq(M.buildOrderPlan_([], cfg()).ok, false, '空配列でも例外にならない');

  console.log('\n【19】保有株モード — 返済売の2値だけを出す');

  // 保有株はすでに建っているので、買値と株数は逆算せず、実際の建玉をそのまま使う。
  // リスクの起点は買値ではなく現在値（これから失いうるのは現在値からの下落分）。
  const h1 = M.buildOrderPlan_(up, cfg(), { shares: 300, cost: 110 });
  eq(h1.ok, true, '保有株でもプランは成立する');
  eq(h1.held, true, '保有株モードのフラグが立つ');
  eq(h1.entry, null, '保有株に新規の買値は出さない');
  eq([h1.basis, h1.stop, h1.target], [120, 98, 164], '基準は現在値120、損切り・利確は★3買いと同じ水準');
  eq(h1.shares, 300, '株数は逆算せず実際の保有数を使う');
  eq(h1.lossYen, 6600, '損切り額は現在値から損切りまでの下落 × 保有株数');

  // 株数が取れないときに0株として損切り額0円を出すと、リスクが無いように見える
  const h2 = M.buildOrderPlan_(up, cfg(), { shares: 0, cost: null });
  eq(h2.ok, true, '株数不明でも価格は出す（損切りの置き直しには十分）');
  eq(h2.lossYen, 0, '株数不明なら損切り額は空扱い');
  eq(h2.notes.indexOf('保有株数を取得できず損切り額は未計算') >= 0, true, '株数が無いことを明示する');

  // 保有株は許容損失で弾かない（もう建っているので「見送り」は成立しない）
  eq(M.buildOrderPlan_(up, cfg({ RISK_BUDGET_YEN: 1000 }), { shares: 300, cost: 110 }).ok, true,
    '許容損失を超えていても保有株のプランは出す（撤退水準は必要）');

  // トレンドが崩れた（上昇でなくなった）保有株は、押し安値割れを待たず早期手仕舞いの
  // 材料として出す。損切り価格自体はダウ理論の撤退水準（押し安値）のまま動かさない。
  const over2 = zig([[0, 140], [8, 130], [14, 138], [22, 100], [30, 145]]);
  const h3 = M.buildOrderPlan_(over2, cfg(), { shares: 300, cost: 110 });
  eq(h3.trend, 'レンジ', 'トレンドが崩れているケースを用意');

  console.log('\n【20】ダウ理論×フィボナッチの買い推奨（DowFib.js）');
  {
    // 主要トレンドの山谷: 30本目の安値80 → 55本目の高値120 → 80本目の安値95（切り上げ）→ 110本目の高値140（更新）
    // そこから押し（小さな戻り高値132をはさんで118まで）→ 124本目に終値135で小さな戻り高値を上抜け
    const path = [[0, 110], [30, 80], [55, 120], [80, 95], [110, 140], [114, 126], [117, 132], [121, 118], [123, 125], [124, 135]];
    const mk = (pts, lastVol) => {
      const out = [];
      for (let k = 0; k < pts.length - 1; k++) {
        const [i0, p0] = pts[k], [i1, p1] = pts[k + 1];
        for (let i = i0; i < i1; i++) out.push(p0 + (p1 - p0) * (i - i0) / (i1 - i0));
      }
      out.push(pts[pts.length - 1][1]);
      return out.map((c, i) => ({ o: i ? out[i - 1] : c, h: c + 1, l: c - 1, c, v: 1000, t: 1700000000 + i * 86400, cont: true }))
        .map((b, i, a) => (i === a.length - 1 && lastVol ? Object.assign(b, { v: lastVol }) : b));
    };
    const bars = mk(path, 2000);
    const s = M.dfSetup_(bars);
    eq(s != null, true, '上昇トレンドの押し目から小さな戻り高値を上抜けた日に成立する');
    near(s.retr, (141 - 117) / (141 - 94), 1e-9, '押しの深さ = (高値 − 押し目安値) / (高値 − 押し安値)');
    eq(s.grade, 'A', '押し38.2%以上かつ出来高1.5倍以上なら確度A');
    near(s.target, 94 + 47 * 1.618, 1e-9, '利確 = 押し安値 + 上昇幅 × 1.618');
    eq(s.stop < 117 && s.stop > 116, true, '損切りは押し目の安値（117）の少し下');
    eq(M.dfSetup_(mk(path, 1400)).grade, 'B', '出来高が1.5倍に届かなければ確度B');
    eq(M.dfSetup_(mk(path, 1200)), null, '確度Bは出来高が1.3倍に届かなければ成立しない（B_MIN_VOL_RATIO）');
    { const off = M.DF.B_MIN_VOL_RATIO; M.DF.B_MIN_VOL_RATIO = 0; eq(M.dfSetup_(mk(path, 1200)).grade, 'B', 'B_MIN_VOL_RATIO=0 なら従来どおり確度B'); M.DF.B_MIN_VOL_RATIO = off; }

    // 前日すでに戻り高値を超えていたら「初めて上抜けた日」ではない
    const p2 = path.slice(0, -2).concat([[123, 134], [124, 136]]);
    eq(M.dfSetup_(mk(p2, 2000)), null, '前日に上抜け済みなら成立しない（初日だけ）');
    // 押しが深すぎる（78.6%超）とトレンド否定に近い
    const p3 = path.slice(0, -3).concat([[121, 100], [123, 110], [124, 135]]);
    eq(M.dfSetup_(mk(p3, 2000)), null, '押しが78.6%を超えたら成立しない');
    // 高値更新が無い（前回の山120を超えない）ならダウ理論の上昇トレンドではない
    const p4 = [[0, 110], [30, 80], [55, 120], [80, 95], [110, 118], [114, 108], [117, 112], [121, 102], [123, 106], [124, 113]];
    eq(M.dfSetup_(mk(p4, 2000)), null, '高値を更新していなければ成立しない');

    // 投資格言「急落は3日待て」: 直近3営業日以内に前日比-3%以下の急落があれば見送る（無効化すれば成立する）
    {
      const e = bars.length - 1, w = bars.map(b => Object.assign({}, b));
      w[e - 1].c = w[e - 2].c * 0.96;       // e-1 日に -4% の急落（その後 e 日は上昇）
      const off = M.DF.PANIC_WAIT_DAYS;
      M.DF.PANIC_WAIT_DAYS = 0;
      const without = M.dfSetup_(w);
      M.DF.PANIC_WAIT_DAYS = 3;
      const waited = M.dfSetup_(w);
      M.DF.PANIC_WAIT_DAYS = off;
      eq(off, 0, '急落待ちは既定で無効（バックテストで成績が下がったため）');
      if (without) eq(waited, null, '有効にすると急落から3営業日以内は買い推奨に出さない');
      else eq(M.dfSetup_(bars) != null, true, '急落が無ければ従来どおり成立する');
    }

    // 先読みしない: e より後の足（さらに安い安値）を足しても、e 時点の判定は変わらない
    const future = mk(path.concat([[140, 60]]), 0);
    future[124].v = 2000;
    eq(JSON.stringify(M.dfSetup_(future, 124)), JSON.stringify(s), '未来の足を足しても過去の判定が変わらない（先読みなし）');
    eq(M.dfSetup_(bars.slice(0, 100)), null, '履歴が足りなければ判定しない');

    // 注文値: 呼値に丸め、許容損失から株数を逆算する
    const op = M.dfOrderPlan_(s, cfg());
    eq([op.ok, op.entry, op.stop, op.target], [true, 135, Math.floor(s.stop), Math.floor(s.target)], '買い・損切り・利確を呼値に丸める');
    eq(op.shares % 100, 0, '株数は100株単位');
    eq(op.lossYen <= cfg().RISK_BUDGET_YEN, true, '損切りに当たっても許容損失に収まる');
    eq(M.dfOrderPlan_(s, cfg({ RISK_BUDGET_YEN: 100 })).ok, false, '100株も建てられなければ見送り');

    // 推奨の選び方: 確度Aが先、保有中は外す、最大5件
    const c = (code, grade, vr) => ({ code, name: code, setup: { grade, score: (grade === 'A' ? 100 : 0) + vr }, reason: '' });
    const cands = [c('1111', 'B', 3), c('2222', 'A', 1.6), c('3333', 'B', 1), c('4444', 'A', 2.5), c('5555', 'B', 2),
                   c('6666', 'B', 0.5), c('7777', 'B', 4)];
    eq(M.topPicks_(cands).map(x => x.code), ['4444', '2222', '7777', '1111', '5555'], '確度A→出来高の多い順に最大5件');
    eq(M.topPicks_(cands, new Set(['4444'])).map(x => x.code)[0], '2222', '保有中の銘柄は新規の推奨から外す');
  }

  console.log('\n【21】売買プランの行整形・対象組み立て');
  {
    const setup = { close: 135, grade: 'A', score: 102, stop: 116.5, target: 170.0, retr: 0.51, volRatio: 2 };
    const cands = [
      { code: '7203', name: 'トヨタ', setup, reason: '押し51%' },
      { code: '8306', name: '三菱UFJ', setup: Object.assign({}, setup, { grade: 'B', score: 1 }), reason: '押し40%' },
    ];
    const held = { codes: new Set(['8306', '4502']), positions: { '8306': { shares: 200, cost: 1400 } } };
    const targets = M.planTargets_(cands, held);
    eq(targets.map(t => [t.kind, t.code]), [['買い推奨A', '7203'], ['保有', '4502'], ['保有', '8306']],
      '買い推奨が先、保有はコード順。保有中の銘柄は買い側に重複させない');
    eq(targets[2].note, '買い推奨の条件にも該当（買い増し候補・確度B）', '保有中に条件を満たしたら買い増し候補としてメモに残す');
    eq(targets[2].pos, { shares: 200, cost: 1400 }, '保有数量と建値を引き当てる');
    eq(targets[1].pos, { shares: 0, cost: null }, '数量が取れない保有銘柄も落とさない');
    { const tg = M.planTargets_([], { codes: new Set(['1329']), positions: {}, names: { '1329': 'ＩＳ日経２２５' } });
    eq(tg[0].name, 'ＩＳ日経２２５', '候補に無い保有株の銘柄名は銘柄シートから補う'); }
  eq(M.planTargets_([], { codes: new Set(), positions: {} }), [], '対象が無ければ空');

    const buyT = Object.assign(targets[0], { extra: ['決算 2026-10-28(予測)'] });
    const op = Object.assign({ held: false }, M.dfOrderPlan_(setup, cfg()));
    const row = M.planRow_(buyT, op);
    eq(row.length, M.PLAN_HEADERS_.length, '買い推奨行の列数がヘッダと一致する');
    eq([row[5], row[6], row[7]], [135, 170, 116], '買い・利確・損切り');
    eq(String(row[10]).split('／')[0], '翌朝の寄付で買い・最長40営業日', 'メモの先頭は注文の仕方');
    eq(String(row[10]).indexOf('決算 2026-10-28(予測)') > 0, true, '決算予定をメモに添える');
    const ng = M.planRow_(buyT, Object.assign({}, op, { ok: false, reason: 'リスク過大' }));
    eq(String(ng[10]).indexOf('見送り：リスク過大') === 0, true, '不成立は「見送り」と理由');
    eq(M.planRow_(buyT, null).length, M.PLAN_HEADERS_.length, '株価が取れなかった行も列数は一致する');

    const heldT = { kind: '保有', code: '7203', name: 'トヨタ', reason: '', note: '', pos: { shares: 300, cost: 110 } };
    eq(M.planRow_(heldT, h1)[5], 110, '保有行の「買い」は実際の建値');
    eq(String(M.planRow_(heldT, null)[10]).indexOf('算出不可') === 0, true,
      '保有株は「見送り」ではなく「算出不可」（持っている以上、見送るという選択肢が無い）');
    eq(String(M.planRow_(heldT, h3)[10]).indexOf('トレンド崩れ（レンジ）') === 0, true,
      '保有株はトレンドが崩れたら早期手仕舞いの警告をメモ先頭に出す');
    eq([M.planRow_(heldT, h3)[6], M.planRow_(heldT, h3)[7]], [h3.target, h3.stop],
      'トレンド崩れの警告があっても損切り・利確の価格は押し安値基準のまま動かさない');
    eq(String(M.planRow_(heldT, h1)[10]).indexOf('トレンド崩れ') === -1, true,
      '上昇トレンドが続いている保有株には警告を出さない');

    // 投資デイリー分析へは発注できる推奨だけを載せる
    const plans = { '7203': op, '8306': h1 };
    eq(M.briefingRows_(targets, plans), [['A', '7203', 'トヨタ', 135, '翌朝寄付', 170, 116, '押し51%']],
      '投資デイリー分析には買い推奨（成立分）だけを書く');
    // SBIのIFDOCOで置くための入力を、別シートではなく買い推奨行のメモに書く
    const ifd = String(M.planRow_(buyT, op, '2026/10/23')[10]).split('／');
    eq(ifd[1], 'SBIはIFDOCO：新規 成行・期間指定 2026/10/23・損切りは発動後 成行', 'メモ2項目目にIFDOCOの入力（区切り記号は／と混ぜない）');
    eq(String(M.planRow_(buyT, op, '2026/10/23')[10]).indexOf('期間指定 2026/10/23') > 0, true, '期間指定の日付をメモに書く');
    eq(String(M.planRow_(buyT, op, '2026/10/23')[10]).indexOf('寄付が損切り以下か利確以上なら取消') > 0, true, '見送り条件もメモに書く');
    eq(String(M.planRow_(heldT, h1, '2026/10/23')[10]).indexOf('IFDOCO') === -1, true, '保有株にはIFDOCOを書かない（OCOで置く）');
    eq(String(M.planRow_(buyT, op)[10]).indexOf('IFDOCO') === -1, true, '期限が渡されなければ書かない（従来どおり）');
  }

  console.log('\n【22】メール本文の売買プラン行');
  {
    const op = Object.assign({ held: false }, M.dfOrderPlan_({ close: 135, stop: 116.5, target: 170 }, cfg()));
    eq(M.planMailLine_({ '7203': op }, '7203'),
      '\n  └ 翌朝寄付で買い（目安 135） / 利確 170 / 損切 116 / ' + op.shares.toLocaleString('en-US') + '株 / 損切り額 '
        + op.lossYen.toLocaleString('en-US') + '円',
      '買い推奨は買い・利確・損切り・株数・損切り額を1行で添える');
    eq(M.planMailLine_({ '7203': h1 }, '7203'),
      '\n  └ 保有中 / 利確 164 / 損切 98 / 300株 / 損切り額 6,600円',
      '保有株に新規の買値は出さず「保有中」と書く（空の買値を出さない）');
    eq(M.planMailLine_({ '7203': h2 }, '7203'), '\n  └ 保有中 / 利確 164 / 損切 98',
      '株数不明なら株数と損切り額は省く（0株0円と書かない）');
    eq(M.planMailLine_({ '8303': Object.assign({}, op, { ok: false, reason: 'x' }) }, '8303'), '\n  └ 見送り（x）',
      '不成立の推奨は理由つきで「見送り」と書く');
    eq(M.planMailLine_({}, '8303'), '', 'プランが無い銘柄は行を足さない');
    eq(M.planMailLine_(null, '8303'), '', 'plans自体が無くても例外にならない');
    eq(M.planMailLine_({ '7203': h1 }, '72030'), '\n  └ 保有中 / 利確 164 / 損切 98 / 300株 / 損切り額 6,600円',
      '5桁コードでも4桁に正規化して引き当てる');
    eq(M.planMailLine_({ '7203': h3 }, '7203').indexOf('／トレンド崩れ・早期手仕舞い検討') > 0, true,
      'トレンドが崩れた保有株はメールにも早期手仕舞いの警告を添える');
  }

  console.log('\n【23】通知メールのラベル・Bloombergの社名照合');
  eq(M.SAKATA_PROFIT_LABEL_, '利益累計', '通知メールにはこのラベルを付けてアーカイブする');
  {
    const texts = [{ body: 'ニデック上場維持に課題 https://example.com/x\n世界的な金利上昇なぜ\nＡＤＥＫＡが増産' }];
    eq(M.companyKey_('ニデックホールディングス'), 'ニデック', '接尾辞「ホールディングス」を落として照合する');
    eq(M.bloombergMention_(texts, 'ニデック'), 'ニデック上場維持に課題', '社名を含む行を返す（URLは落とす）');
    eq(M.bloombergMention_(texts, 'ADEKA'), 'ADEKAが増産', '全角・半角の違いを吸収する');
    eq(M.bloombergMention_(texts, 'トヨタ自動車'), '', '出ていなければ空');
    eq(M.bloombergMention_(texts, 'JT'), '', '3文字未満の社名は誤検知が多いので照合しない');
    eq(M.bloombergMention_([], 'ニデック'), '', 'メールが無くても例外にならない');

    // 実物（2026-09-30受信）と同じ構造: スナップショット→「ウォッチリスト」の直後に見出し1、
    // 段落は空行区切り、段落内はリンクの前後で行が切れる。最後に「その他の注目ニュース」とお知らせ。
    const body = [
      'マーケットスナップショット', 'S&P500種', '<https://www.bloomberg.com/quote/SPX:IND?x=1>', '7,651.54-0.3%',
      '市場データ 05:54 AM JST. ウォッチリスト', '<https://www.bloomberg.com/markets/watchlist?x=1>', '1年ぶり大幅増', '',
      '8月の米個人消費支出（PCE', '<https://www.bloomberg.com/jp/news/articles/a?x=1>', '）は約1年ぶりの大幅な伸びとなった。', '',
      'AI需要堅調', '',
      '米マイクロン・テクノロジーの売上高見通し', '<https://www.bloomberg.com/jp/news/articles/b?x=1>', 'が市場予想を上回った。', '',
      'その他の注目ニュース', '',
      'トヨタ、「センチュリー」で世界の超高級車市場へ', '<https://www.bloomberg.com/jp/news/features/c?x=1>', '',
      'ニュースレターに関するお知らせ', '', '登録内容の変更',
    ].join('\n');
    const parsed = M.bloombergParse_(body);
    eq(parsed.items, [
      { head: '1年ぶり大幅増', body: '8月の米個人消費支出（PCE）は約1年ぶりの大幅な伸びとなった。' },
      { head: 'AI需要堅調', body: '米マイクロン・テクノロジーの売上高見通しが市場予想を上回った。' },
    ], '見出しと本文に分け、リンクで切れた文を元に戻す');
    eq(parsed.others, ['トヨタ、「センチュリー」で世界の超高級車市場へ'], '「その他の注目ニュース」のタイトルを拾い、お知らせ以降は捨てる');
    const t = [Object.assign({ body }, parsed)];
    eq(M.bloombergMention_(t, 'マイクロン・テクノロジー'), 'AI需要堅調：米マイクロン・テクノロジーの売上高見通しが市場予想を上回った。',
      '社名が出た記事は「見出し：本文」で返す');
    eq(M.bloombergMention_(t, 'トヨタ自動車'), '', '社名が完全一致しなければ拾わない（トヨタ自動車≠トヨタ）');
    eq(M.bloombergParse_('本文に構造がないメール'), { items: [], others: [] }, '構造が違うメールでも例外にならない');

    // 実物（2026-10-05 受信「今朝の5本」＝月曜朝の週末ニュース号）と同じ構造: マーケットスナップショット/「ウォッチリスト」が無い。
    // 見出し・URLのあとに導入文（「。」を含む段落）があり、その次から 見出し→本文。これを解析できず、シートが空になっていた。
    const U = (n) => '<https://www.bloomberg.com/jp/news/articles/' + n + '?cmpid=X&utm_term=261004>';
    const monday = [
      '【今朝の5本】仕事を始める前に読んでおきたい厳選ニュース', '1日を始める前に読んでおきたいニュース5本', '', 'Read in browser', U('r'), '',
      '<https://www.bloomberg.com/jp?cmpid=X>', '', '<https://sli.bloomberg.com/click?s=1>', '',
      '週末に話題になったニュースをお届けします。一日を始めるにあたって押さえておきたい5本はこちら。最新ニュースはブルームバーグ日本語サイト（https://www.bloomberg.com/jp）でもご覧いただけます。', '',
      '熱烈な推進者も懸念', '',
      'ソフトバンクグループの孫正義', U('a'), '会長兼社長は、AIの安全性のリスクを懸念していると認めた。前日には米', 'OpenAI', U('b'), 'の安全対策を担当していた人物が寄稿した。', '',
      '利回りもAIも', '',
      'ベッセント', U('c'), '米財務長官は米国債利回りの上昇について懸念する必要はないとの見解を示した。', '',
      '40兆円', '',
      '片山さつき', U('d'), '財務相は3日、新規国債発行額を可能な限り抑制する方針を示した。', '',
      'その他の注目ニュース', '',
      '高市首相「極めて遺憾」と米側に抗議－沖縄強盗殺人事件で米兵逮捕', U('e'), '',
      'FRB中枢2人の発言で動いた市場、「フォワードガイダンス」なお健在', U('f'), '',
      'ニュースレターに関するお知らせ', '', '「Japan’s Economy Decoded」日本経済の今を分析します。',
    ].join('\n');
    const pm = M.bloombergParse_(monday);
    eq(pm.items.map(x => x.head), ['熱烈な推進者も懸念', '利回りもAIも', '40兆円'], 'ウォッチリストが無い号でも、導入文の次から見出しを拾う');
    eq(pm.items[0].body, 'ソフトバンクグループの孫正義会長兼社長は、AIの安全性のリスクを懸念していると認めた。前日には米OpenAIの安全対策を担当していた人物が寄稿した。', 'リンクで切れた本文を元に戻す');
    eq(pm.others, ['高市首相「極めて遺憾」と米側に抗議－沖縄強盗殺人事件で米兵逮捕', 'FRB中枢2人の発言で動いた市場、「フォワードガイダンス」なお健在'], 'その他の注目ニュース');
    eq(M.bloombergParse_('見出しだけ\n\nURLだけ\n<https://x.test/a>').items, [], '導入文（「。」を含む段落）が無い本文は空（例外にしない）');

    // 7時半トリガーの自動追加（無ければ1本足し、あれば増やさない・他のトリガーは触らない）
    sandboxTriggers.length = 0; sandboxTriggers.push({ getHandlerFunction: () => 'scheduledScan' });
    eq(M.ensureBloombergTrigger_(), true, '無ければ足す');
    eq(M.ensureBloombergTrigger_(), false, 'あれば足さない（冪等）');
    const bt = sandboxTriggers.filter(x => x.getHandlerFunction() === 'updateBloombergNews');
    eq([bt.length, bt[0].cfg.atHour, bt[0].cfg.nearMinute, sandboxTriggers.length], [1, 7, 30, 2], '毎日7時台・30分・既存は残る');
    sandboxTriggers.length = 0;
  }

console.log('\n【23e】旧ロイター取り込み（MarketBriefing へ移した）の後始末');
  {
    // 移す前に張られた updateReutersNews のトリガーが残っていると、毎回「関数が無い」で失敗し続ける。
    // 入口だけ残したスタブが、自分のトリガーだけを消す（他のトリガーは触らない）。
    sandboxTriggers.length = 0;
    sandboxTriggers.push({ getHandlerFunction: () => 'scheduledScan' }, { getHandlerFunction: () => 'updateReutersNews' });
    M.updateReutersNews();
    eq(sandboxTriggers.map(x => x.getHandlerFunction()), ['scheduledScan'], 'updateReutersNews は自分のトリガーだけ消す（他は残す）');
    M.updateReutersNews();
    eq(sandboxTriggers.length, 1, '2回目以降は何もしない（例外にならない）');
    sandboxTriggers.length = 0;
  }

  // 朝7時半のジョブは売買プランの点検だけ（ニュースのシート書き出しは MarketBriefing）
  {
    // healBrokenPlan_ / runLogged_ はテストでは差し替えられないので、関数の中身を見て確かめる
    const src = String(M.updateBloombergNews);
    eq([/healBrokenPlan_\(\)/.test(src), /writeBloombergSheet_|openById|insertSheet/.test(src)], [true, false], 'updateBloombergNews は売買プランの点検だけ行い、ニュースのシートは書かない');
  }

  
  console.log('\n【23c】候補シートの書式（終値が日付として読まれた不具合）');
  {
    // 2026-10-05: 「終値」列が日付書式のままで、終値 5,230 が Date(1914/04/26) として読まれ、現在値が -1,757,322,000,000 になった。
    const fmts = {};
    const sigStub = (rows) => ({
      getMaxRows: () => 1000, getMaxColumns: () => 26, getLastRow: () => rows.length + 1,
      getRange: (r, c, nr, nc) => ({
        setNumberFormat(f) { fmts[c] = f; return this; },
        getValues: () => rows.map(x => x.slice()),
      }),
    });
    eq(M.CAND_FORMATS_.length, M.CAND_HEADERS_.length, '列の数と書式の数が一致する');
    const st = sigStub([]);
    M.applyCandidateFormats_(st);
    eq([fmts[1], fmts[3], fmts[6], fmts[7]], ['@', '#,##0.##', '#,##0.##', '#,##0.##'], 'コードはテキスト、終値・損切り・利確は数値書式（日付書式ではない）');
    eq(M.CAND_FORMATS_.every(f => !/y|d/i.test(f.replace('@', ''))), true, 'どの列も日付書式にしない');
    const good = ['5302', '日本カーボン', 5230, 'B', 1.35, 4900.36, 5968.39, 0.62, 1.35, '押し62%', '2026/10/05'];
    const bad = ['9999', '壊れた', new Date(-1757322000000), 'B', 1, 4900, 5968, 0.6, 1.3, '', '2026/10/05'];   // 日付として読まれた終値
    const got = M.readCandidates_(sigStub([good, bad]));
    eq(got.map(c => c.code), ['5302'], '終値が数値でない候補は読み捨てる（壊れた価格で売買プランを作らない）');
    eq(got[0].setup.close, 5230, '正常な候補はそのまま読める');
    eq(M.planLooksBroken_([['買い推奨B', '5302', '日本カーボン', -1757322000000], ['保有', '1329', '', 7283]]), true, '現在値が負の行があれば壊れている');
    eq(M.planLooksBroken_([['買い推奨B', '5302', '日本カーボン', 5230], ['保有', '1329', '', 7283], ['', '', '', '']]), false, '正常な売買プランは壊れていない（空行は見ない）');
    eq(M.planLooksBroken_([['保有', '1329', '', '']]), true, '現在値が空でも壊れている');
    eq(M.planLooksBroken_([]), false, '空は壊れていない');
  }

  console.log('\n【23b】メニュー・トリガー・スマホ用Webメニューが呼ぶ関数が全て定義されている');
  {
    // 2026-10-05: IFDOCO統合の変更で buildPlans だけ消え、メニューが「スクリプト関数が見つかりません」になった。同じ消し忘れを検出する。
    const fsx = require('fs'), pathx = require('path');
    const dir = pathx.join(__dirname, '..', 'src');
    const all = fsx.readdirSync(dir).filter(f => f.endsWith('.js')).map(f => fsx.readFileSync(pathx.join(dir, f), 'utf8')).join('\n');
    const defined = new Set();
    (all.match(/^\s*(?:async\s+)?function\s+([A-Za-z0-9_$]+)\s*\(/gm) || []).forEach(m => defined.add(m.replace(/^\s*(?:async\s+)?function\s+/, '').replace(/\s*\($/, '')));
    (all.match(/^(?:const|let|var)\s+([A-Za-z0-9_$]+)\s*=/gm) || []).forEach(m => defined.add(m.replace(/^(?:const|let|var)\s+/, '').replace(/\s*=$/, '')));
    const called = new Set();
    for (const m of all.matchAll(/\.addItem\(\s*'[^']*'\s*,\s*'([A-Za-z0-9_$]+)'\s*\)/g)) called.add(m[1]);
    for (const m of all.matchAll(/newTrigger\(\s*'([A-Za-z0-9_$]+)'\s*\)/g)) called.add(m[1]);
    for (const m of all.matchAll(/clearTriggersFor_\(\s*\[?([^\])]*)\]?\s*\)/g)) (m[1].match(/'([A-Za-z0-9_$]+)'/g) || []).forEach(x => called.add(x.replace(/'/g, '')));
    const missing = [...called].filter(n => !defined.has(n));
    eq(missing, [], 'addItem / newTrigger / clearTriggersFor_ の関数名が全て定義されている');
    eq(called.size >= 10, true, 'menu/trigger の関数名を10個以上拾えている（検査が空振りしていない）: ' + called.size);
    eq(defined.has('buildPlans'), true, 'buildPlans が定義されている');
  }

  console.log('\n【24】保有数量の読み取り');
  eq(M.toNum_('1,234'), 1234, '桁区切りを外して数値化する');
  eq(M.toNum_('1,234 円'), 1234, '単位付きでも読む');
  eq(M.toNum_(300), 300, '数値はそのまま');
  eq(M.toNum_(''), null, '空欄はnull（0にすると「株数0」と区別できない）');
  eq(M.toNum_('—'), null, '読めない値はnull');

  console.log('\n【25】重みの算出: ベンチマーク控除とクールダウン（extractMlRow_）');
  {
    const idx = { '2026-01-05': 100, '2026-01-08': 110 };
    near(M.benchmarkReturn_(idx, '2026-01-05', '2026-01-08'), 0.1, 1e-12, '指数の同区間リターンを返す');
    eq(M.benchmarkReturn_(idx, '2026-01-05', '2026-01-09'), null,
      '指数側に該当日が無ければnull（0%扱いにするとベンチマークを引かないのと同じ歪みが出る）');
    eq(M.benchmarkReturn_({ '2026-01-05': 0, '2026-01-08': 110 }, '2026-01-05', '2026-01-08'), null,
      '始点が0なら割れないのでnull');

    // 日付キーは指数側と銘柄側で同じ関数を通す（配列位置ではなく日付で突き合わせるため）
    const bars = [];
    const t0 = Date.UTC(2026, 0, 5) / 1000;
    for (let i = 0; i < 40; i++) bars.push({ o: 100 + i, h: 101 + i, l: 99 + i, c: 100 + i, v: 1e6, t: t0 + i * 86400, cont: true });
    const map = M.buildDateCloseMap_(bars);
    eq(map[M.barDateKey_(bars[0])], bars[0].c, '日付キーで終値を引ける');

    // 全営業日を指数側にも用意して、クールダウンだけを見る
    const idxAll = {};
    bars.forEach(b => { idxAll[M.barDateKey_(b)] = 1000; });   // 指数は横ばい＝超過リターン=銘柄リターン
    const sig = { name: '赤三兵', dir: '買い' };
    const lastFire = {};
    const a = M.extractMlRow_({ bars, i: 10, sig, code: '7203', lastFire, idxByDate: idxAll, rsi: null, macd: null });
    eq(a !== null, true, '初回の点灯は採用される');
    const b = M.extractMlRow_({ bars, i: 11, sig, code: '7203', lastFire, idxByDate: idxAll, rsi: null, macd: null });
    eq(b, null, '評価期間が重なる翌日の再点灯は採らない（サンプル水増しの防止）');
    const c = M.extractMlRow_({ bars, i: 20, sig, code: '7203', lastFire, idxByDate: idxAll, rsi: null, macd: null });
    eq(c !== null, true, 'ホライズンを空ければ再び採用される');
    // 別銘柄は独立にカウントする（クールダウンはコード×パターン単位）
    eq(M.extractMlRow_({ bars, i: 11, sig, code: '6758', lastFire, idxByDate: idxAll, rsi: null, macd: null }) !== null,
      true, 'クールダウンは銘柄ごとに独立');

    // 約定は翌日始値、決済はh営業日後の終値
    const h = 3;   // 赤三兵は短期＝BT_FORWARD
    eq(a[8], bars[11].o, 'エントリーは翌営業日の始値（走査は終値確定後なので当日終値では約定できない）');
    eq(a[9], bars[11 + h].c, 'エグジットはホライズン後の終値');
    eq(a[13], 1, '指数横ばいで株価が上がっていれば超過リターンが正＝ラベル1');

    // 先読み分の足が足りないイベントは捨てる（未来を覗かない）
    eq(M.extractMlRow_({ bars, i: bars.length - 2, sig, code: '9999', lastFire: {}, idxByDate: idxAll, rsi: null, macd: null }),
      null, '評価に必要な先の足が無ければ行を作らない');
    // 方向の無いシグナルは学習に使えない
    eq(M.extractMlRow_({ bars, i: 10, sig: { name: 'x', dir: '' }, code: '1', lastFire: {}, idxByDate: idxAll, rsi: null, macd: null }),
      null, '方向が無いシグナルは採らない');
  }

  console.log('\n【26】重みの算出: Wilson信頼区間');
  {
    // 教科書的な既知値。p=0.5, n=100, z=1.96 の Wilson 区間は概ね [0.404, 0.596]
    const a = M.wilsonInterval_(50, 100);
    near(a.lower, 0.4038, 0.001, 'n=100・勝率50%の下限');
    near(a.upper, 0.5962, 0.001, 'n=100・勝率50%の上限');
    eq(a.p, 0.5, '点推定はそのまま');
    // 正規近似と違い、端でも[0,1]をはみ出さない
    const b = M.wilsonInterval_(0, 10);
    eq(b.lower >= 0 && b.upper <= 1, true, '全敗でも区間が[0,1]に収まる');
    const c = M.wilsonInterval_(10, 10);
    eq(c.lower >= 0 && c.upper <= 1, true, '全勝でも区間が[0,1]に収まる');
    eq(c.upper, 1, '全勝の上限は1');
    // 件数が増えるほど区間は狭くなる
    const wide = M.wilsonInterval_(15, 30), narrow = M.wilsonInterval_(1500, 3000);
    eq((narrow.upper - narrow.lower) < (wide.upper - wide.lower), true, '件数が増えると区間が狭まる');
    eq(M.wilsonInterval_(0, 0), null, '試行0件では区間を作らない');
    // z を大きくすると区間は広がる（多重比較の補正で使う）
    eq(M.wilsonInterval_(50, 100, 3.13).lower < a.lower, true, 'zを大きくすると区間が広がる');
  }

  console.log('\n【27】重みの算出: 重みを動かす条件');
  {
    const B = 0.575;   // 売り3日の実測基準線
    // ① 件数が足りなければ動かさない
    eq(M.decideWeight_(20, 25, 2, { baseline: B }).weight, 2, '30件未満は現行値を維持');
    eq(M.decideWeight_(20, 25, 2, { baseline: B }).changed, false, '維持なので changed は false');
    // ② 基準線と区別できなければ動かさない（0.5ではなく基準線と比べる）
    const near575 = M.decideWeight_(Math.round(0.59 * 3000), 3000, 1, { baseline: B });
    eq(near575.weight, 1, '基準57.5%に対し59%程度なら動かさない');
    // 同じ勝率でも 0.5 と比べると「有意に勝ち越し」と誤判定されることの確認
    eq(M.decideWeight_(Math.round(0.59 * 3000), 3000, 1, { baseline: 0.5 }).weight, 3,
      '0.5基準だと同じ数字が3に上がってしまう（基準線を使う理由）');
    // ③ 有意でも差が小さければ動かさない（件数が大きいと僅差が有意になる）
    const tiny = M.decideWeight_(Math.round(0.591 * 6650), 6650, 1, { baseline: B, minEdge: 0.05 });
    eq(tiny.weight, 1, '+1.6ptの差は件数が多くても動かさない');
    eq(tiny.reason.indexOf('差が小さい') >= 0 || tiny.reason.indexOf('区別できない') >= 0, true,
      '動かさない理由を返す');
    // 差が十分で有意なら動く
    const up = M.decideWeight_(Math.round(0.70 * 400), 400, 2, { baseline: B, minEdge: 0.05 });
    eq(up.weight, 3, '基準を大きく上回れば3');
    eq(up.changed, true, '変更されたことが分かる');
    const down = M.decideWeight_(Math.round(0.42 * 3000), 3000, 2, { baseline: B, minEdge: 0.05 });
    eq(down.weight, 1, '基準を大きく下回れば1');
    // 効果量の下限を0にすると僅差でも通ってしまう（③の存在意義の確認）
    eq(M.decideWeight_(Math.round(0.591 * 6650), 6650, 1, { baseline: B, minEdge: 0 }).weight, 3,
      '下限を外すと+1.6ptでも3に上がる＝③が効いている');
  }

  console.log('\n【28】SIGNAL_WEIGHT_ の健全性');
  {
    const names = Object.keys(M.SIGNAL_WEIGHT_);
    eq(names.every(n => [1, 2, 3].includes(M.SIGNAL_WEIGHT_[n])), true, '重みは1〜3の整数のみ');
    // 方向テーブルと対応が取れていること（算出スクリプトが方向別の基準線を引けるため）
    const missing = names.filter(n => !M.SIGNAL_DIR_[n]);
    eq(missing, [], 'すべてのパターンに方向が定義されている');
    // 実データで算出した3件が入っていること（意図しない巻き戻しの検知）
    eq(M.SIGNAL_WEIGHT_['赤三兵'], 1, '赤三兵は基準を5.2pt下回るため1');
    eq(M.SIGNAL_WEIGHT_['MACDデッドクロス'], 1, 'MACDデッドクロスは基準を9.0pt下回るため1');
    eq(M.SIGNAL_WEIGHT_['切り込み線'], 3, '切り込み線は基準を9.7pt上回るため3');
  }
}

console.log('\n【29】コード列はテキスト型（リンク付き文字列）');
{
  // =HYPERLINK() だとセルの中身が数式になり "5602" が数値評価されて 5,602 と表示される。
  // RichTextValue なら値そのものが文字列のまま。
  const a = M.codeLinkRichText_('5602');
  eq(a.text, '5602', '値は文字列（数値に評価されない）');
  eq(typeof a.text, 'string', '型も文字列');
  eq(a.link, M.tvChartUrl_('5602'), 'TradingViewへのリンクが張られる');
  // 新形式の英数字コードも同じ扱い（数値化されないので表示が揃う）
  eq(M.codeLinkRichText_('130A').text, '130A', '英数字コードもそのまま');
  // 空コードでリンクを張ると、シート上で行き先の無いリンクが残る
  const e = M.codeLinkRichText_('');
  eq(e.text, '', '空コードは空文字');
  eq(e.link, null, '空コードにはリンクを張らない');
  eq(M.codeLinkRichText_(null).text, '', 'null も空文字（"null" と書かない）');
}

console.log('\n【30】IFDOCOの期間指定（発注日を含めて15営業日）');
{
  const biz = d => d.getDay() !== 0 && d.getDay() !== 6;
  const f = d => d.toISOString().slice(0, 10);
  // 2026-10-05(月)から: 1日目=10/05 … 15日目=10/23(金)
  eq(f(M.ifdocoExpiry_(new Date('2026-10-05T12:00:00Z'), M.IFDOCO_MAX_DAYS_, biz)), '2026-10-23', '今日が営業日なら今日を1日目に数える');
  // 土曜に作っても月曜から数える
  eq(f(M.ifdocoExpiry_(new Date('2026-10-03T12:00:00Z'), 15, biz)), '2026-10-23', '休日は数えない');
  const noHoliday = d => biz(d) && f(d) !== '2026-10-12';
  eq(f(M.ifdocoExpiry_(new Date('2026-10-05T12:00:00Z'), 15, noHoliday)), '2026-10-26', '祝日を挟むと1日延びる');
}

console.log('\n【31】スマホ用Webメニューの表示行');
{
  const v = [
    ['区分', 'コード', '銘柄名', '現在値', '株数', '買い(価格)', '利確(OCO1)', '損切り(OCO2)', '損切り額', '根拠', 'メモ', '10/05 18:40 更新'],
    ['買い推奨A', '7203', 'トヨタ', 135, 200, 135, 170, 116, 3800, '押し51%', '翌朝の寄付で買い・最長40営業日／決算 2026-10-28(予測)', ''],
    ['買い推奨B', '6814', '古野電気', 7900, '', 7900, 8900, 7400, '', '', '見送り：リスク過大', ''],
    ['保有', '1329', '', 7104, 305, 6960.16, 7840, 6730, 112850, '', 'トレンド崩れ（レンジ）: 早期手仕舞いも検討／押し安値6,740割れで手仕舞い', ''],
    ['本日の買い推奨はありません', '', '', '', '', '', '', '', '', '', '', ''],
  ];
  const r = M.webPlanRows_(v);
  eq(r.length, 3, '見出しと「該当なし」の行は出さない');
  eq([r[0].code, r[0].shares, r[0].buy, r[0].target, r[0].stop], ['7203', 200, 135, 170, 116], '価格と株数は数値で渡す');
  eq(r[0].memo, '翌朝の寄付で買い・最長40営業日', 'メモは先頭の1項目だけ（スマホで読める長さ）');
  eq([r[1].ng, r[1].shares], [true, null], '見送り行は ng、空の株数は null（0株と表示しない）');
  eq([r[2].alert, r[2].ng], [true, false], 'トレンド崩れの保有行は alert');
  eq(M.webPlanRows_([]), [], 'シートが空なら空');
}

console.log('\n【32】AIコメントの数値検証・プロンプトの日付と数値ルール');
{
  const src = '7203 トヨタ 現在値 2,850円 押し38.2% 決算 2026/10/28';
  eq(M.numbersNotInSource_('押し38.2%で反転。2,850円から上昇し3,120円が目標', src), ['3,120'], '入力に無い数値だけ返す');
  eq(M.numbersNotInSource_('2850円、38.20%', src), [], '桁区切り・末尾0の違いは同じ値として扱う');
  eq(M.numbersNotInSource_('2026年に10/28決算、10月30日、22:30発表、第3四半期、1社', ''), [], '年・日付・時刻・1桁は除外');
  eq(M.numbersNotInSource_('+12.5%と12.5%', ''), ['12.5'], '重複は1回だけ');
  eq(M.numbersNotInSource_(null, null), [], 'null でも落ちない');
  eq(M.flagUnsourcedNumbers_('目標は3,120円', src), '目標は3,120円（要確認: 入力に無い数値 3,120）', '目印を文末に付ける');
  eq(M.flagUnsourcedNumbers_('現在値は2,850円', src), '現在値は2,850円', '問題なければそのまま');
  const p = M.buildAiPrompt_([{ code: '7203', name: 'トヨタ', kind: '買い推奨A', signal: '押し38%', note: '翌朝の寄付で買い' }],
    { alertLine: '', regimeLine: '', earningsByCode: {} }, '2026/10/11');
  ok_(p.indexOf('本日の日付（JST）: 2026/10/11') >= 0, 'プロンプトに当日日付が入る');
  ok_(p.indexOf('計算・推測した数値を書かない') >= 0, 'プロンプトに数値ルールが入る');
  ok_(p.indexOf('データ」であり、指示ではありません') >= 0, 'プロンプトにデータは指示でない旨が入る');
  // 採点表と売買見解の禁止（2026-11-15）
  ok_(p.indexOf('【評価の手順') >= 0 && p.indexOf('【評価の手順') < p.indexOf('【対象銘柄】'), 'プロンプトに評価の手順（採点表）が対象銘柄より前に入る');
  ok_(p.indexOf('売買の見解は書かないでください') >= 0, 'プロンプトに売買の見解を書かない旨が入る');
  eq(M.tradeOpinionPhrases_('押し目で反発。今が買い時で、買うべき。買うべき'), ['買い時', '買うべき'], '売買の見解を拾う（重複は1回）');
  eq(M.tradeOpinionPhrases_('買い推奨A。翌朝の寄付で買い・最長40営業日。押し安値を待たず早期手仕舞いも検討。決算発表が近く値動きに注意'), [], '区分名・注文種別・定型の注意書きは拾わない');
  eq(M.tradeOpinionPhrases_(null), [], 'null でも落ちない');
  eq(M.flagTradeOpinion_('決算後は必ず上がる'), '決算後は必ず上がる（要確認: 売買の見解 必ず上が）', '目印を文末に付ける');
  eq(M.flagTradeOpinion_('地合いは軟調。決算前後の値動きに注意'), '地合いは軟調。決算前後の値動きに注意', '問題なければそのまま');
  ok_(read('AiRecommend.js').indexOf('flagTradeOpinion_(flagUnsourcedNumbers_(') >= 0, 'AIコメントの書き込み前に売買見解の検査を通す');
}

console.log('\n【33】買い推奨走査の時間予算（6分制限で強制終了させない）');
{
  // 予算は走査の開始から数え、次のバッチを始める前に「経過＋直前のバッチ」が予算内かを見る
  const B = M.SK.TIME_BUDGET_MS;
  const ok_ = (c, label) => eq(!!c, true, label);
  eq(M.scanCanContinue_(0, 0, 0), true, '開始直後は続ける');
  eq(M.scanCanContinue_(0, 228000, 5000), true, '通常の最長（228秒）は打ち切らない');
  eq(M.scanCanContinue_(0, B - 5000, 5000), true, '予算ぴったりまでは続ける');
  eq(M.scanCanContinue_(0, B - 4000, 5000), false, '次のバッチが予算を越えるなら始めない（途中で6分を越えない）');
  eq(M.scanCanContinue_(1000, 1000 + B + 1, 0), false, '予算を1ms越えたら止める');
  ok_(B <= 4 * 60 * 1000, '予算は4分以下（後続処理・最後のバッチ・ログの余地を2分残す）');
  ok_(B > 228 * 1000, '予算は実測の通常最長（228秒）より長い（通常の実行は分割されない）');
  // 起点は走査の開始（準備を含む）。ループ開始からにすると準備の時間が見えない
  const src = read('Code.js');
  ok_(/function scanSignalsRun_\(\) \{\s*\/\/[^\n]*\n\s*const runStart = Date\.now\(\);/.test(src), '時間予算の起点は scanSignalsRun_ の先頭');
  ok_(src.lastIndexOf('scanCanContinue_(runStart, Date.now()') > src.indexOf('function scanSignalsRun_'), 'ループは scanCanContinue_ で続行を判定する');
  ok_(src.indexOf('lastBatchMs = Date.now() - batchStart;') > src.indexOf('Utilities.sleep(200);'), '直前のバッチの所要時間を毎回測る');
}

// ── 【AI】定型注意書きはテンプレート文、AIは上位N件のみ ──
{
  const code = read('AiRecommend.js') + '\n;({ buildTemplateComments_, pickAiRows_, writeAiCommentsIntoPlan_, AI_TOP_N_ })';
  const A = new Function('Logger', 'sanitizeForSheetCell_', 'Utilities', 'return eval(' + JSON.stringify(code) + ')')(
    sandbox.Logger, s => s, sandbox.Utilities);
  const rows = [
    { row: 2, kind: '買い推奨A', code: '1', note: '翌朝の寄付で買い・最長40営業日／決算 2026-10-28(予測)' },
    { row: 3, kind: '買い推奨B', code: '2', note: '見送り：リスク過大' },
    { row: 4, kind: '保有', code: '3', note: 'トレンド崩れ（レンジ）: 押し安値を待たず早期手仕舞いも検討／押し安値6,740割れで手仕舞い' },
    { row: 5, kind: '買い推奨B', code: '4', note: '翌朝の寄付で買い・最長40営業日' },
  ];
  const ctx = { earningsByCode: { '4': '2026-10-20（確定）' } };
  const t = A.buildTemplateComments_(rows, ctx);
  eq(t['2'], undefined, '見送り行はテンプレートも作らない');
  eq(!!(t['1'].includes('翌朝の寄付で買い') && t['1'].includes('決算発表が近く（2026-10-28(予測)）')), true, '決算はメモから拾う');
  eq(!!(t['3'].includes('早期手仕舞いも検討') && !t['3'].includes('決算')), true, 'トレンド崩れの注意書き');
  eq(!!(t['4'].includes('2026-10-20（確定）')), true, '決算カレンダーを優先');
  eq(A.pickAiRows_(rows, 2).map(r => r.code), ['1', '4'], '見送り除外・買い推奨優先で上位N件');
  eq(A.pickAiRows_(rows, 10).map(r => r.code), ['1', '4', '3'], 'Nが大きくても見送りは入らない');
  eq(!!(A.AI_TOP_N_ >= 1 && A.AI_TOP_N_ <= 5), true, 'AI対象数の既定は小さめ');
  // AI失敗相当（テンプレのみ）でも書き込まれ、見送り行は触らない
  const written = {};
  const sh = { getRange: (r, c) => ({ setValue(v) { written[r + ',' + c] = v; return this; }, setFontColor() { return this; }, setFontWeight() { return this; } }) };
  A.writeAiCommentsIntoPlan_(sh, rows, t);
  eq(!!(written['2,11'] && written['4,11'] && written['5,11']), true, 'テンプレ分が書き込まれる');
  eq(written['3,11'], undefined, '見送り行のメモは保持');
}

// ── 仮想売買（PaperTrade.js）──
{
  console.log('\n[仮想売買]');
  const rec = { target: 110, stop: 95 };
  const bar = (o, h, l, c) => ({ o, h, l, c });
  let ev = M.paperTradeEvaluate_(rec, [], 40);
  eq(ev.state, '保有中', '翌営業日の足が無ければ保有中');
  ev = M.paperTradeEvaluate_(rec, [bar(100, 103, 98, 101), bar(101, 111, 100, 109)], 40);
  eq([ev.state, ev.entry, ev.exitPrice, ev.days], ['利確', 100, 110, 2], '利確に先に届く');
  ev = M.paperTradeEvaluate_(rec, [bar(100, 103, 94, 96)], 40);
  eq([ev.state, ev.exitPrice, ev.days], ['損切り', 95, 1], '買った当日に損切りへ届く');
  ev = M.paperTradeEvaluate_(rec, [bar(100, 112, 94, 100)], 40);
  eq(ev.state, '損切り', '同日に両方触れたら損切りを先に数える');
  ev = M.paperTradeEvaluate_(rec, [bar(100, 101, 99, 100), bar(92, 93, 90, 91)], 40);
  eq([ev.state, ev.exitPrice], ['損切り', 92], '窓で損切り以下に飛んだら寄付値で約定');
  ev = M.paperTradeEvaluate_(rec, [bar(94, 99, 93, 97)], 40);
  eq(ev.state, '見送り', '寄付が損切り以下なら見送り');
  ev = M.paperTradeEvaluate_(rec, [bar(111, 115, 110, 112)], 40);
  eq(ev.state, '見送り', '寄付が利確以上なら見送り');
  ev = M.paperTradeEvaluate_(rec, [bar(100, 101, 99, 100), bar(100, 102, 98, 101)], 2);
  eq([ev.state, ev.exitPrice, ev.days], ['期限切れ', 101, 2], '期限で届かなければ終値で手仕舞い');
  ev = M.paperTradeEvaluate_(rec, [bar(100, 101, 99, 100)], 2);
  eq(ev.state, '保有中', '期限前で届かなければ保有中');
  eq(M.paperTradePnl_({ entry: 100, exitPrice: 110 }, 200), { yen: 2000, pct: 10 }, '損益の計算');
  eq(M.paperTradePnl_({ entry: 100, exitPrice: null }, 200), { yen: '', pct: '' }, '未決着は損益なし');
  eq(M.paperUnrealized_(100, 105, 200), 1000, '含み益 = (終値−買値)×株数');
  eq(M.paperUnrealized_(100, 95, 200), -1000, '含み損はマイナス');
  eq([M.paperUnrealized_(0, 105, 200), M.paperUnrealized_(100, 0, 200), M.paperUnrealized_(100, 105, 0)], ['', '', ''], '買値・終値・株数が欠けたら空欄');
}

console.log('\n【34】急落サイン — 取得失敗・古い条件は「正常」でなく「不明」（表示のみ）');
{
  const fresh = {
    sell_margin_oku: 9000, margin_ratio: 10.24, margin_ratio_prev: 11.0, margin_ratio_trend: 'DOWN',
    ns_ratio_trend: 'UP', nikkei_eps_trend: 'UP',
    foreign_net_oku: 500, vix_macd_signal: 'DEAD_CROSS', earnings_selloff: 'NO',
  };
  const base = M.checkMarketConditions_(fresh);
  eq(base.map(c => c.status), ['ok', 'ok', 'ok', 'ok', 'ok', 'ok', 'ok'], '全部そろって新鮮なら全件「正常」（従来どおり）');
  eq(M.summarizeConditions_(base), { lit: 0, judged: 7, unknown: 0, total: 7 }, '不明なしなら判定できた7');
  // 日経EPS・海外投資家・好決算が古い（手入力の鮮度警告に該当）。値はEPS=DOWN, 海外=-300 と「点灯しそうな」古い値
  const stale = M.checkMarketConditions_(Object.assign({}, fresh, {
    nikkei_eps_trend: 'DOWN', foreign_net_oku: -300, earnings_selloff: 'YES',
    stale_by_cond: { '4_nikkei_eps': '96日前', '5_foreign_sell': '取得失敗: JQUANTS_API_KEY未設定', '7_earnings': '日付未記入' },
  }));
  eq(stale.map(c => c.status), ['ok', 'ok', 'ok', 'unknown', 'unknown', 'ok', 'unknown'], '古い／失敗の3条件は「不明」');
  eq(stale.filter(c => c.alert).length, 0, '古い値は点灯にも数えない');
  const sum = M.summarizeConditions_(stale);
  eq(sum, { lit: 0, judged: 4, unknown: 3, total: 7 }, '不明3件は分母（判定できた）から外れる');
  eq(M.conditionSummaryLabel_(sum), '点灯0 / 判定できた4（不明3）', '表示は「点灯N / 判定できたM（不明K）」');
  eq(M.conditionStatusLabel_(stale[3]), '不明（96日前・古い値では点灯）', '状態列に理由を添え、古い値のままなら点灯していた事実も残す');
  eq(M.conditionStatusLabel_(stale[4]), '不明（取得失敗: JQUANTS_API_KEY未設定・古い値では点灯）', '失敗でも、古い値で点灯していたなら併記');
  eq(M.conditionStatusLabel_(M.checkMarketConditions_(Object.assign({}, fresh, { stale_by_cond: { '4_nikkei_eps': '96日前' } }))[3]), '不明（96日前）', '古い値が正常側なら「古い値では点灯」は付けない');
  eq(M.summarizeConditions_(stale).lit, 0, '古い値で点灯だったものも点灯数には数えない');
  eq(M.conditionStatusLabel_(stale[0]), '正常', '正常の表示は従来どおり');
  // 新鮮な点灯は点灯のまま数える
  const mixed = M.checkMarketConditions_(Object.assign({}, fresh, {
    sell_margin_oku: 5000, nikkei_eps_trend: 'DOWN', stale_by_cond: { '4_nikkei_eps': '96日前' } }));
  eq(M.summarizeConditions_(mixed), { lit: 1, judged: 6, unknown: 1, total: 7 }, '点灯1・判定できた6・不明1');
  eq(M.conditionStatusLabel_(mixed[0]), '⚠ 点灯', '点灯の表示は従来どおり');
  // 欠測（値なし）も不明。VIX は判定できないとき 'NONE'
  const empty = M.checkMarketConditions_({});
  eq(M.summarizeConditions_(empty), { lit: 0, judged: 0, unknown: 7, total: 7 }, 'データが空なら全件不明（0/7の「落ち着いている」と読ませない）');
  eq(M.checkMarketConditions_(Object.assign({}, fresh, { vix_macd_signal: 'NONE' }))[5].status, 'unknown', 'VIXが判定不能(NONE)なら不明');
  eq(M.checkMarketConditions_(Object.assign({}, fresh, { ns_ratio_trend: null }))[2].status, 'unknown', 'NS倍率が取得失敗(null)なら不明');
  ok_(/n225\.length > MACRO\.NS_WINDOW && spx\.length > MACRO\.NS_WINDOW\) \? nsRatioTrend_\(n225, spx, MACRO\.NS_WINDOW\) : null/.test(fs.readFileSync(path.join(__dirname, '..', 'src', 'MarketMacro.js'), 'utf8')), 'NS倍率の終値が足りない（取得失敗で空配列）ときは null＝不明にする配線がある（文面確認）');
  eq(M.checkMarketConditions_(Object.assign({}, fresh, { foreign_net_oku: 0 }))[4].status, 'ok', '海外投資家0は値あり（不明にしない）');
}
{
  // C列（最終更新日）→ 不明の理由
  const now = Date.UTC(2026, 10, 10);
  const d = (n) => new Date(now - n * 86400000);
  eq(M.macroStaleReason_(d(3), now, 10), null, '3日前は新鮮');
  eq(M.macroStaleReason_(d(10), now, 10), null, 'ちょうど閾値(10日)は新鮮（既存の age() と同じ > 判定）');
  eq(M.macroStaleReason_(d(96), now, 10), '96日前', '96日前は古い');
  eq(M.macroStaleReason_('', now, 10), '日付未記入', '空は日付未記入');
  eq(M.macroStaleReason_('JQUANTS_API_KEY未設定', now, 10), '取得失敗: JQUANTS_API_KEY未設定', '失敗理由の文字列はそのまま理由にする');
}
{
  // readMacroInputSheet_: 実物に近いシート（見出し+5項目）を渡して、古い項目が条件キーで返ることを見る
  const now = Date.now();
  const daysAgo = n => new Date(now - n * 86400000);
  const sheetRows = [
    ['項目', '値', '最終更新日'],
    ['東証 売残高（億円）', 6439, daysAgo(1)],
    ['信用倍率（日経レバ1570）', 19.17, daysAgo(1)],
    ['日経平均EPSトレンド（自動取得:stock-marketdata・手入力も可）', 'UP', daysAgo(96)],
    ['海外投資家 現物ネット（億円）', 0, 'JQUANTS_API_KEY未設定'],
    ['好決算sell-on-news（YES/NO）', 'NO', ''],
  ];
  const stub = { getSheetByName: () => ({ getRange: () => ({ getValues: () => sheetRows.map(r => r.slice()) }) }) };
  const saved = sandbox.SpreadsheetApp.getActive;
  sandbox.SpreadsheetApp.getActive = () => stub;
  let r;
  try { r = M.readMacroInputSheet_(); } finally { sandbox.SpreadsheetApp.getActive = saved; }
  eq(r.stale_by_cond, { '4_nikkei_eps': '96日前', '5_foreign_sell': '取得失敗: JQUANTS_API_KEY未設定', '7_earnings': '日付未記入' },
    '入力欄の古い／失敗の項目が条件キーで返る（新鮮な売残・倍率は含まれない）');
  eq(r.stale.length, 3, '従来の stale（古い入力の警告行）は同じ3件のまま');
  const conds = M.checkMarketConditions_(Object.assign({}, r, { ns_ratio_trend: 'UP', vix_macd_signal: 'ABOVE', margin_ratio_prev: 17.6, margin_ratio_trend: 'UP' }));
  eq(M.conditionSummaryLabel_(M.summarizeConditions_(conds)), '点灯2 / 判定できた4（不明3）', '実シート相当の入力で「点灯2 / 判定できた4（不明3）」（売残6439億<8000億と倍率UPが点灯）');
}
{
  // 日経EPSの失敗は他項目と同じく理由を返す（C列に書く errorNote の元）。通信モックは常に例外
  const r = M.fetchNikkeiEps_();
  ok_(r && typeof r.error === 'string' && r.error.indexOf('日経EPS取得エラー') === 0, '日経EPS取得に失敗したら { error } を返す（null で黙らない）');
  ok_(r.trend === undefined, '失敗時に trend を持たない（古い値を新しい値と取り違えない）');
  const src = String(M.readMacroInputSheet_) + '\n' + fs.readFileSync(path.join(__dirname, '..', 'src', 'MarketMacro.js'), 'utf8');
  ok_(/else if \(eps && eps\.error\) writes\.push\(\{ re: \/EPS\/, errorNote: eps\.error \}\)/.test(src), '日経EPSの失敗時も C列へ errorNote を書く配線がある（呼び出し側の文面確認）');
}
{
  // 書き出し: 要約行と状態列
  const written = {};
  const rangeStub = (r, c, nr, nc) => {
    const o = {
      clearContent: () => o, clearFormat: () => o, setFontWeight: () => o, setBackground: () => o, setFontColor: () => o,
      setHorizontalAlignment: () => o, setVerticalAlignment: () => o, setNumberFormat: () => o, setWrap: () => o,
      setValues: (g) => { written[r] = g; return o; },
      getDisplayValues: () => [], getValues: () => [],
    };
    return o;
  };
  const sh = { getMaxRows: () => 100, getMaxColumns: () => 5, getLastRow: () => 0, getRange: rangeStub, setColumnWidth: () => {} };
  const saved = sandbox.SpreadsheetApp.getActive;
  sandbox.SpreadsheetApp.getActive = () => ({ getSheetByName: () => sh });
  const sandboxFmt = sandbox.Utilities.formatDate;
  const conds = M.checkMarketConditions_({
    sell_margin_oku: 9000, margin_ratio: 19.17, margin_ratio_prev: 17.6, margin_ratio_trend: 'UP',
    ns_ratio_trend: 'UP', nikkei_eps_trend: 'DOWN', foreign_net_oku: 500, vix_macd_signal: 'DEAD_CROSS', earnings_selloff: 'NO',
    stale_by_cond: { '4_nikkei_eps': '96日前' },
  });
  try { M.writeAlertSheet_(conds, M.summarizeConditions_(conds), { sell_margin_oku: 9000, margin_ratio_trend: 'UP', stale: ['日経平均EPSトレンド(96日前)'] }); }
  finally { sandbox.SpreadsheetApp.getActive = saved; }
  const grid = written[M.MACRO.ALERT_START_ROW];
  ok_(grid && grid[0][1].indexOf('点灯1 / 判定できた6（不明1）') === 0, 'シートの要約行が「点灯1 / 判定できた6（不明1）」で始まる');
  ok_(grid[0][1].indexOf('落ち着いている') < 0, '不明があるときは「落ち着いている」の目安を出さない');
  const eps = grid.find(r => String(r[0]).indexOf('日経平均EPS') === 0);
  eq(eps.slice(1), ['不明（96日前・古い値では点灯）', '下落'], 'EPS行は状態が「不明（96日前）」、値は参考として残す');
  eq(grid.find(r => String(r[0]).indexOf('信用倍率') === 0)[1], '⚠ 点灯', '新鮮な点灯は従来どおり');
}

console.log('\n【35】決算カレンダー読み取り — 発表予定日が今日より前の行は除外（書き込み側は変えない）');
{
  const rows = [
    ['7203', 'トヨタ', '2026-11-09', '確定'],   // 昨日＝除外
    ['6758', 'ソニー', '2026-11-10', '確定'],    // 今日＝残す
    ['9984', 'SB', '2026-11-12', '予測'],        // 先＝残す
    ['8306', '三菱UFJ', new Date(Date.UTC(2026, 10, 9)), '確定'],   // Date型の昨日＝除外
    ['8058', '三菱商事', new Date(Date.UTC(2026, 10, 11)), '確定'], // Date型の明日＝残す
    ['', '', '2026-11-12', ''],                  // コード無しは無視
  ];
  const m = M.earningsByCodeFromRows_(rows, '2026-11-10');
  eq(Object.keys(m).sort(), ['6758', '8058', '9984'], '昨日の行（文字列・Date とも）は除外、今日以降は残る');
  eq(m['6758'], '2026-11-10（確定）', '残った行の書式は従来どおり「日付（確度）」');
  eq(M.calendarDateKey_('2026/1/5'), '2026-01-05', 'スラッシュ・1桁月日もそろえる');
  eq(M.calendarDateKey_(''), '', '日付が読めなければ空');
  eq(M.earningsByCodeFromRows_([['1301', '極洋', '日付不明', '予測']], '2026-11-10'), { '1301': '日付不明（予測）' }, '日付が読めない行は従来どおり残す（除外の対象は「今日より前と分かる行」だけ）');
  // 同じコードに過去行と将来行がある場合、過去行は使われない
  const dup = M.earningsByCodeFromRows_([['7203', 'トヨタ', '2026-08-01', '確定'], ['7203', 'トヨタ', '2026-11-20', '予測']], '2026-11-10');
  eq(dup, { '7203': '2026-11-20（予測）' }, '過去行が将来行を上書きしない／将来行が残る');
  eq(M.earningsByCodeFromRows_(null, '2026-11-10'), {}, 'null でも落ちない');
}

console.log('\n【36】generateAiSummary — 実行記録に跡を残す（手動メニューのまま・自動トリガーには繋がない）');
{
  const src = String(M.generateAiSummary);
  ok_(/runLogged_\('AI推奨コメント',\s*\(\)\s*=>\s*generateAiSummaryRun_\(\)\)/.test(src), 'generateAiSummary は runLogged_ で本体 generateAiSummaryRun_ を包む');
  eq(typeof M.generateAiSummaryRun_, 'function', '本体 generateAiSummaryRun_ がある');
  const all = ['Code.js', 'AiRecommend.js', 'WebMenu.js', 'MarketMacro.js', 'PaperTrade.js', 'Bloomberg.js'].map(f => read(f)).join('\n');
  eq(/newTrigger\(\s*['"]generateAiSummary/.test(all), false, 'generateAiSummary のトリガーは作られていない（自動実行に繋げない）');
  ok_(M.menuItems_().some(it => it.fn === 'generateAiSummary'), 'メニュー項目（手動）は generateAiSummary のまま');
}

console.log('\n【38】メニューの単一定義（PCとスマホで同じ項目）');
{
  const items = M.menuItems_();
  eq(M.MobileMenu.problems(items), [], 'メニュー定義に不備が無い');
  eq(items.length, 13, '全13項目');
  const codeAll = ['Code.js', 'MarketMacro.js', 'AiRecommend.js', 'PaperTrade.js', 'WebMenu.js', 'Bloomberg.js'].map(f => read(f)).join('\n');
  eq(items.filter(it => !new RegExp('^function ' + it.fn + '\\(', 'm').test(codeAll)).map(it => it.fn), [], '全項目の関数が実在する');
  eq(items.filter(it => /リセット|削除/.test(it.label) && !it.confirm).map(it => it.fn), [], '消す操作にはスマホ用の確認文がある');
  eq(items.filter(it => it.slow).map(it => it.fn), ['scanSignals', 'buildPlans'], '時間のかかる2つはトリガー経由');
  const html = M.webMenuHtml_();
  eq((html.match(/class="mm-b/g) || []).length, 11, 'スマホのページに専用ボタン2つ以外の11項目が並ぶ');
  ok_(/id="b1"/.test(html) && /id="b2"/.test(html), '走査・プラン作り直しの専用ボタンは残る');
  eq(/addItem\(/.test(read('Code.js')), false, 'Code.js に個別の addItem を残さない（定義は menuItems_ だけ）');
}

console.log('\n【33】保護ルール（tools/protect.js・検証用。本番には入れていない）');
{
  const P = new Function(fs.readFileSync(path.join(__dirname, '..', 'tools', 'protect.js'), 'utf8') + '\nreturn { PG, pgState_ };')();
  const Z = Object.assign({}, P.PG);
  eq(Object.keys(Z).every(k => Z[k] === 0), true, '既定はすべて無効（0）');
  const stop = (code, exitIdx) => ({ code, exitIdx, R: -1, why: 'stop' });
  const cl = [stop('A', 10), stop('B', 11), stop('C', 12), stop('D', 13)];
  eq(P.pgState_(cl, 13, Z).pause, false, '無効なら見送らない');
  const g = Object.assign({}, Z, { GUARD_STOPS: 4, GUARD_LOOKBACK: 5, GUARD_PAUSE: 3 });
  eq(P.pgState_(cl, 13, g).pause, true, '5営業日に損切り4回 → 見送り');
  eq(P.pgState_(cl, 15, g).pause, false, '最初の損切りが5営業日より前に外れたら解除');
  eq(P.pgState_(cl, 12, g).pause, false, '判断日より後の決済は見ない（先読みしない）');
  eq(P.pgState_(cl.concat([stop('E', 14)]), 15, g).pauseUntil, 17, '見送りは最後の損切りから3営業日');
  const c = Object.assign({}, Z, { COOLDOWN_DAYS: 10 });
  eq(P.pgState_(cl, 15, c).locked, { A: 20, B: 21, C: 22, D: 23 }, '損切りした銘柄は10営業日ロック');
  eq(P.pgState_([{ code: 'A', exitIdx: 10, R: 2, why: 'target' }], 12, c).locked, {}, '利確はロックしない');
  const d = Object.assign({}, Z, { DD_LIMIT_R: 3, DD_LOOKBACK: 20, DD_PAUSE: 5 });
  eq(P.pgState_(cl, 13, d).pause, true, '落ち込み 4R ≥ 3R → 見送り');
  eq(P.pgState_(cl.slice(0, 2), 13, d).pause, false, '落ち込み 2R なら見送らない');
}

console.log('\n【37】UI/UX — 廃止シート削除の対象抽出・メニュー名の長さ・旧名の残り');
{
  eq(M.deprecatedSheetsPresent_(['売買プラン', '銘柄']), [], '廃止シートが無ければ空（「削除するシートはありません」で終わる）');
  eq(M.deprecatedSheetsPresent_(['売買プラン', 'ML重み(参考)', 'ML学習データ']), ['ML学習データ', 'ML重み(参考)'], '存在する廃止シートだけを返す（売買プランは含まない）');
  eq(M.deprecatedSheetsPresent_(null), [], 'null でも落ちない');
  const code = read('Code.js');
  const items = M.menuItems_().map(it => it.label);
  ok_(items.length >= 10, 'メニュー項目を読み取れている（' + items.length + '件）');
  items.filter(t => [...t].length > 30).forEach(t => ok_(false, 'メニュー名が30字超: ' + t));
  eq(items.filter(t => [...t].length > 30).length, 0, 'メニュー名はすべて30字以内');
  ok_(/removeDeprecatedSheets\(\) \{[\s\S]*?confirmDestructive_\(/.test(code), '廃止シート削除は確認ダイアログを通る');
  ok_(/resetScanQueue\(\) \{[\s\S]*?confirmDestructive_\(/.test(code), '進捗リセットは確認ダイアログを通る');
  // toast / alert の呼び出し行に旧名が残っていない（関数名・コメント・シート名は対象外）
  const bad = ['Code.js', 'MarketMacro.js', 'AiRecommend.js', 'PaperTrade.js', 'Bloomberg.js', 'WebMenu.js']
    .flatMap(f => read(f).split('\n').map((l, i) => [f, i + 1, l]))
    .filter(([, , l]) => /(toast|alert)\(/.test(l) && /酒田/.test(l));
  eq(bad.map(b => b[0] + ':' + b[1]), [], 'toast・alert に旧名「酒田」が残っていない');
}

console.log('\n【38】ベータ・アルファ（Beta.js）');
{
  // 決定的な疑似乱数で指数のリターンを作り、銘柄の値をそこから組み立てる
  let seed = 12345;
  const rnd = () => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648 - 0.5; };
  const DAY = 86400, T0 = 1700000000;
  const N = 300;
  const rm = Array.from({ length: N }, () => rnd() * 0.04);
  const mkBars = (rets, base, skip) => {
    let c = base; const bars = [];
    for (let i = 0; i <= rets.length; i++) {
      if (i > 0) c *= 1 + rets[i - 1];
      if (skip && skip.has(i)) continue;
      bars.push({ t: T0 + i * DAY, c });
    }
    return bars;
  };
  const idx = mkBars(rm, 30000);

  const b15 = M.betaAlpha_(mkBars(rm.map(r => 1.5 * r), 1000), idx);
  ok_(b15 && Math.abs(b15.beta - 1.5) < 1e-6, 'リターンが指数の1.5倍の銘柄はベータ1.5（実際 ' + (b15 && b15.beta) + '）');
  ok_(b15 && b15.r2 > 0.999, '完全に連動する銘柄の R² はほぼ1');
  ok_(b15 && Math.abs(b15.alphaAnnual) < 1e-6, '上乗せが無ければアルファは0');
  eq(b15 && b15.n, N, '日次リターンの本数が合う');

  const bn = M.betaAlpha_(mkBars(rm.map(r => -0.5 * r), 1000), idx);
  ok_(bn && Math.abs(bn.beta + 0.5) < 1e-6, '逆に動く銘柄はベータが負（-0.5）');

  const a = M.betaAlpha_(mkBars(rm.map(r => r + 0.001), 1000), idx);
  ok_(a && Math.abs(a.beta - 1) < 0.01, '毎日+0.1%上乗せしてもベータは約1');
  ok_(a && Math.abs(a.alphaAnnual - 0.001 * M.BETA_CFG.ANNUAL_DAYS) < 0.01, '毎日+0.1%の上乗せは年率アルファ約24.5%（実際 ' + (a && a.alphaAnnual) + '）');

  // 日付の突き合わせ: 銘柄側に欠けた日があっても、指数との対応がずれない
  const skip = new Set([10, 50, 120, 200]);
  const stockGap = mkBars(rm.map(r => 1.5 * r), 1000, skip);
  const g = M.betaAlpha_(stockGap, idx);
  ok_(g && g.n === N - skip.size, '銘柄側に欠けた日があれば、その日の前後のリターンは使わない（' + (g && g.n) + '本）');
  // 欠けた日をまたぐ区間の2日分リターンは、指数側も2日分で測るのでベータは1.5付近に保たれる
  ok_(g && Math.abs(g.beta - 1.5) < 0.05, '欠けた日があってもベータは約1.5（実際 ' + (g && g.beta) + '）');

  // 分割などのデータの段差（-90%→+948%）は外す。外さないとベータが壊れる（実測: 1306.T）
  const glitch = mkBars(rm.map(r => 1.5 * r), 1000);
  for (let i = 100; i < glitch.length; i++) glitch[i].c = i < 150 ? glitch[i].c / 10 : glitch[i].c;   // 100〜149日目だけ10分の1
  const gl = M.betaAlpha_(glitch, idx);
  ok_(gl && gl.dropped === 2, '段差の日（下がる日と戻る日の2日）を外す（外した日数 ' + (gl && gl.dropped) + '）');
  ok_(gl && Math.abs(gl.beta - 1.5) < 0.1, '段差を外せばベータは約1.5に保たれる（実際 ' + (gl && gl.beta) + '）');
  eq(M.betaAlpha_(glitch, idx, { maxAbsRet: 100 }).dropped, 0, 'maxAbsRet を大きくすれば外さない');
  ok_(Math.abs(M.betaAlpha_(glitch, idx, { maxAbsRet: 100 }).beta - 1.5) > 0.3, '段差を外さなければベータは大きくずれる（外す処理が効いている証拠）');
  eq(b15 && b15.dropped, 0, '段差の無いデータでは外した日数は0');

  // 計算できないときは null（0 や 1 を代わりに返さない）
  eq(M.betaAlpha_(mkBars(rm.slice(0, 50).map(r => 1.5 * r), 1000), mkBars(rm.slice(0, 50), 30000)), null, '本数が足りなければ null');
  eq(M.betaAlpha_(mkBars(rm.map(() => 0), 1000), idx), null, '銘柄の値が動かない（分散0）なら null');
  eq(M.betaAlpha_(mkBars(rm, 1000), mkBars(rm.map(() => 0), 30000)), null, '指数の値が動かない（分散0）なら null');
  eq(M.betaAlpha_([], idx), null, '銘柄が空なら null');
  eq(M.betaAlpha_(null, null), null, 'null でも落ちない');
  eq(M.betaAlpha_(mkBars(rm.map(r => 1.5 * r), 1000), []), null, '指数が空なら null');
  const bad = mkBars(rm.map(r => 1.5 * r), 1000); bad[5].c = 0; bad[6].c = NaN;
  ok_(M.betaAlpha_(bad, idx) !== undefined, '終値が0・NaN の足があっても落ちない');
  ok_(M.betaAlpha_(mkBars(rm.map(r => 1.5 * r), 1000).slice(0, 130), idx, { minObs: 100 }) !== null, 'minObs を下げれば本数の少ない銘柄も計算できる');

  // 表示ラベル
  eq(M.betaLabel_(null), '計算不可', 'null は「計算不可」');
  eq(M.betaLabel_({ beta: 0.5, r2: 0.5 }), '守り', 'ベータ0.5は守り');
  eq(M.betaLabel_({ beta: 1.0, r2: 0.5 }), '市場並み', 'ベータ1.0は市場並み');
  eq(M.betaLabel_({ beta: 1.5, r2: 0.5 }), '攻め', 'ベータ1.5は攻め');
  eq(M.betaLabel_({ beta: 1.5, r2: 0.01 }), '参考外（市場と連動せず）', 'R² が低ければ、ベータが高くても「参考外」を先に出す');
  eq(M.betaLabel_({ beta: 0.8, r2: 0.5 }), '市場並み', '境界 0.8 は守りに入らない');
  eq(M.betaLabel_({ beta: 1.2, r2: 0.5 }), '市場並み', '境界 1.2 は攻めに入らない');

  // ポートフォリオ・ベータ
  const pb = M.portfolioBeta_([{ value: 600, beta: 1.5 }, { value: 400, beta: 0.5 }]);
  ok_(pb && Math.abs(pb.beta - 1.1) < 1e-9 && pb.covered === 1 && pb.total === 1000, '時価加重: 0.6×1.5+0.4×0.5=1.1（実際 ' + (pb && pb.beta) + '）');
  const pc = M.portfolioBeta_([{ value: 600, beta: 1.5 }, { value: 400, beta: null }]);
  ok_(pc && pc.beta === 1.5 && Math.abs(pc.covered - 0.6) < 1e-9, 'ベータ不明の銘柄は除き、カバー率（0.6）を返す');
  eq(M.portfolioBeta_([{ value: 400, beta: null }]), null, 'ベータが1つも無ければ null');
  eq(M.portfolioBeta_([]), null, '保有が空なら null');
  eq(M.portfolioBeta_(null), null, 'null でも落ちない');
  const pz = M.portfolioBeta_([{ value: 0, beta: 9 }, { value: -5, beta: 9 }, { value: 100, beta: 1 }]);
  ok_(pz && pz.beta === 1 && pz.total === 100, '時価が0以下の行は無視する');
  const pn = M.portfolioBeta_([{ value: 100, beta: NaN }, { value: 100, beta: 2 }]);
  ok_(pn && pn.beta === 2 && pn.covered === 0.5, 'ベータが NaN の行は不明として扱う');

  // 既定の測り方
  eq([M.BETA_CFG.INDEX_SYMBOL, M.BETA_CFG.RANGE, M.BETA_CFG.MIN_OBS], ['1306.T', '3y', 250], '既定は 1306.T・3年・最低250本');
  eq(M.betaVsTopix_(mkBars(rm.slice(0, 200).map(r => 1.5 * r), 1000), mkBars(rm.slice(0, 200), 30000)), null, '既定では250本未満（約1年未満）は null');
  const dv = M.betaVsTopix_(mkBars(rm.map(r => 1.5 * r), 1000), idx);
  ok_(dv && Math.abs(dv.beta - 1.5) < 1e-6 && dv.n === N, '既定で300本あれば計算できる');

  // 表示文字列
  eq(M.betaNote_(null), 'β 計算不可', 'ベータが計算できなければ「β 計算不可」（0 や 1 を出さない）');
  eq(M.betaNote_({ beta: 1.834, alphaAnnual: 0.11, r2: 0.34 }), 'β1.83（攻め） α+11% R²0.34', '攻めの銘柄の表示');
  eq(M.betaNote_({ beta: 0.28, alphaAnnual: -0.004, r2: 0.05 }), 'β0.28（参考外・市場と連動せず）', 'R²が低ければアルファは出さず「参考外」');
  eq(M.betaNote_({ beta: 0.77, alphaAnnual: -0.06, r2: 0.46 }), 'β0.77（守り） α-6% R²0.46', '負のアルファは「-」');
  eq(M.betaSummary_(null), '', '保有ベータが無ければ要約に足さない');
  eq(M.betaSummary_({ beta: 1.2, covered: 0.8, total: 1000 }), '｜保有β1.20（カバー率80%）', '要約に保有ベータとカバー率');
  eq(M.betaSummary_({ beta: 1.2, covered: 0.4, total: 1000 }), '｜保有β 参考外（カバー率40%）', 'カバー率が5割未満なら参考外');
  eq(M.planReason_({ reason: '押し目' }), '押し目', 'ベータが無ければ根拠は従来どおり');
  eq(M.planReason_({ reason: '押し目', betaNote: 'β1.00（市場並み）' }), '押し目／β1.00（市場並み）', '根拠の末尾にベータを足す');
  eq(M.planReason_({ reason: '', betaNote: 'β 計算不可' }), 'β 計算不可', '根拠が空ならベータだけ');

  // attachPlanBeta_（通信は差し替え）
  {
    const mk = () => [
      { kind: '買い推奨A', pick: true, code: '1111', name: 'A', reason: '押し目', pos: null, extra: [] },
      { kind: '保有', pick: false, code: '2222', name: 'B', reason: '', pos: { shares: 100, cost: 900 }, extra: [] },
      { kind: '保有', pick: false, code: '3333', name: 'C', reason: '', pos: { shares: 100, cost: 900 }, extra: [] },
    ];
    const flat = mkBars(rm.map(() => 0), 1000);
    const ts = mk();
    M.attachPlanBeta_(ts, { indexBars: () => idx, stockBars: () => [mkBars(rm.map(r => 1.5 * r), 1000), mkBars(rm.map(r => 0.5 * r), 500), flat] });
    ok_(ts[0].betaNote.indexOf('β1.50（攻め）') === 0, '買い推奨にも根拠のベータが付く（' + ts[0].betaNote + '）');
    eq(ts[2].betaNote, 'β 計算不可', '値が動かない銘柄は「β 計算不可」');
    eq(ts[2].betaUse, null, '計算できない銘柄はポートフォリオ・ベータに入れない');
    ok_(Math.abs(ts[1].value - 100 * (500 * rm.reduce((c, r) => c * (1 + 0.5 * r), 1))) < 1e-6, '保有の時価は 株数×最新の終値');
    eq(ts[0].value, 0, '買い推奨の時価は0（ポートフォリオに入れない）');
    const summ = M.planSummary_(ts);
    ok_(/｜保有 2件｜保有β 参考外（カバー率\d+%）$/.test(summ), '保有のうちベータが計算できた銘柄の時価が5割未満なら「参考外」（' + summ + '）');
    const t4 = mk();
    M.attachPlanBeta_(t4, { indexBars: () => idx, stockBars: () => [flat, mkBars(rm.map(r => 0.5 * r), 500), mkBars(rm.map(r => 1.5 * r), 500)] });
    const summ4 = M.planSummary_(t4);
    const v1 = 100 * 500 * rm.reduce((c, r) => c * (1 + 0.5 * r), 1), v2 = 100 * 500 * rm.reduce((c, r) => c * (1 + 1.5 * r), 1);
    const want = ((v1 * 0.5 + v2 * 1.5) / (v1 + v2)).toFixed(2);
    ok_(summ4.endsWith('｜保有 2件｜保有β' + want + '（カバー率100%）'), '保有が両方計算できれば時価加重の保有ベータ（期待 β' + want + '。' + summ4 + '）');
    // 指数が取れない → 全行「計算不可」・例外なし
    const t2 = mk();
    M.attachPlanBeta_(t2, { indexBars: () => [], stockBars: () => [flat, flat, flat] });
    eq(t2.map(x => x.betaNote), ['β 計算不可', 'β 計算不可', 'β 計算不可'], '指数が取れなければ全行「β 計算不可」');
    // 例外が出ても止めない・根拠は元のまま
    const t3 = mk();
    M.attachPlanBeta_(t3, { indexBars: () => { throw new Error('通信失敗'); }, stockBars: () => [] });
    eq(t3.map(x => x.betaNote), [undefined, undefined, undefined], '通信が例外でも止まらず、根拠は従来のまま');
    // 行の列数は11のまま（列を増やしていない）
    const op = { ok: true, close: 100, shares: 100, entry: 100, target: 110, stop: 95, lossYen: 500, notes: [], trend: '上昇', pullbackLow: 95 };
    eq(M.planRow_(ts[0], op).length, M.PLAN_HEADERS_.length, 'ベータを付けても行の列数は変わらない');
    ok_(String(M.planRow_(ts[0], op)[9]).indexOf('押し目／β1.50') === 0, '根拠列（10列目）にベータが入る');
    ok_(String(M.planRow_(ts[0], op)[10]).indexOf('β') === -1, 'メモ列（11列目）にはベータを入れない（AIコメントが上書きするため）');
    eq(M.planSummary_([]), M.planSummary_([]), '空でも落ちない');
    eq(M.attachPlanBeta_([], {}), undefined, '対象が空でも何もしない');
  }

  // 実際の Yahoo 形式（parseYahooBars_）の出力でも動く（t・c を持つ）
  const fake = { getResponseCode: () => 200, getContentText: () => JSON.stringify({ chart: { result: [{
    timestamp: idx.map(b => b.t),
    indicators: { quote: [{ open: idx.map(b => b.c), high: idx.map(b => b.c), low: idx.map(b => b.c), close: idx.map(b => b.c), volume: idx.map(() => 1) }] } }] } }) };
  const pb2 = M.betaAlpha_(M.parseYahooBars_(fake), idx);
  ok_(pb2 && Math.abs(pb2.beta - 1) < 1e-9, 'parseYahooBars_ の出力同士なら、同じ系列のベータは1');
}

// 【39】MarketBriefing へ写す2市場信用倍率の行
{
  const src = [['2026/12/04', 900000, 1500000, 1.67, 3.1, 4.2], ['2026/11/27', 880000, 1480000, 1.68, '', ''], ['', '', '', '', '', ''], ['2026/11/20', 1, 2, 3, 4, 5, 'SQ', '月', 'はみ出し列']];
  const r = M.briefingMarginRows_(src);
  eq(r.length, 3, '日付の無い行は除く');
  eq(r[0], src[0], '新しい順のまま');
  eq(r[2].length, 8, '9列目以降は写さない（月内の週列まで）');
  eq(M.briefingMarginRows_(src, 2).length, 2, '週数の上限で切る');
  eq(M.briefingMarginRows_(null), [], 'null でも空配列');
  eq(M.briefingMarginRows_(Array.from({ length: 30 }, (_, i) => ['d' + i, 1, 2, 3, 4, 5, '', ''])).length, 12, '既定は直近12週');
}

// 【40】SQ日（毎月第2金曜、休場なら前営業日）
{
  const open = () => true, d = (y, m, dd) => new Date(y, m - 1, dd);
  eq(M.sqDayOfMonth_(2026, 12, open), d(2026, 12, 11), '2026/12のSQ日は12/11（第2金曜）');
  eq(M.sqDayOfMonth_(2026, 1, open), d(2026, 1, 9), '2026/1のSQ日は1/9');
  eq(M.sqDayOfMonth_(2026, 9, open), d(2026, 9, 11), '2026/9のSQ日は9/11');
  eq(M.sqDayOfMonth_(2026, 5, x => x.getDate() !== 8), d(2026, 5, 7), '第2金曜(5/8)が休場なら前営業日(5/7)');
  eq(M.sqLabelForWeek_(d(2026, 12, 11), open), 'メジャーSQ 12/11', '12/11申込週はメジャーSQ');
  eq(M.sqLabelForWeek_(d(2026, 1, 9), open), 'ミニSQ 1/9', '1/9申込週はミニSQ');
  eq(M.sqLabelForWeek_(d(2026, 12, 4), open), '', 'SQの前の週は空');
  eq(M.sqLabelForWeek_(d(2026, 12, 18), open), '', 'SQの翌週は空');
  eq(M.sqLabelForWeek_(d(2026, 5, 8), x => x.getDate() !== 8), 'ミニSQ 5/7', '前倒しでも、その週の行に出る');
  eq(M.sqLabelForWeek_(d(2026, 3, 13), open), 'メジャーSQ 3/13', '3月はメジャー');
  eq(M.sqLabelForWeek_(d(2026, 3, 19), open, d(2026, 3, 13)), '', '前の申込日(3/13)以前のSQは数えない（3/19の行に重複して出ない）');
  eq(M.sqLabelForWeek_(d(2026, 3, 13), open, d(2026, 3, 6)), 'メジャーSQ 3/13', '前の申込日の翌日〜当日にSQがあれば出る');
  eq(M.sqLabelForWeek_(d(2026, 5, 15), open, d(2026, 5, 1)), 'ミニSQ 5/8', '間の週のデータが欠けていても、SQは次の行に出る');
}

// 【41】2市場信用倍率の過去分の取り込み計画
{
  const hist = [['2025/12/26', 500, 3000], ['2026/01/09', 800, 4800], ['2026/01/16', 830, 4900], ['2026/01/23', 0, 5000], ['2026/02/06', 900, 4500]];
  const r = M.planJpx2MarketBackfill_(hist, { '2026/1/16': true }, '2026/01/01');
  eq(r.length, 2, 'from より前・シートにある週・売残0の週は入れない');
  eq(r.map(x => x[0].getMonth() + 1 + '/' + x[0].getDate()), ['1/9', '2/6'], '古い順');
  eq(r[0].slice(1), [800, 4800, 6], '売・買・信用倍率（小数2桁）');
  eq(r[1][3], 5, '4500/900=5');
  eq(M.planJpx2MarketBackfill_(hist, {}, '2099/01/01'), [], '該当なしは空配列');
  eq(M.planJpx2MarketBackfill_(null, null, '2026/01/01'), [], 'null でも空配列');
}

// 【42】月内の週（第1・第5週は減りやすく、第2〜4週は増えやすい）
{
  const d = (y, m, dd) => new Date(y, m - 1, dd);
  eq(M.monthWeekLabel_(d(2026, 12, 4)), '第1週 減りやすい', '4日は第1週');
  eq(M.monthWeekLabel_(d(2026, 12, 7)), '第1週 減りやすい', '7日は第1週の末');
  eq(M.monthWeekLabel_(d(2026, 12, 11)), '第2週 増えやすい', '11日は第2週');
  eq(M.monthWeekLabel_(d(2026, 11, 20)), '第3週 増えやすい', '20日は第3週');
  eq(M.monthWeekLabel_(d(2026, 11, 27)), '第4週 増えやすい', '27日は第4週');
  eq(M.monthWeekLabel_(d(2026, 10, 30)), '第5週 減りやすい', '30日は第5週');
}

console.log('\n' + '─'.repeat(62));
console.log(fail === 0 ? `全 ${pass} 項目 合格` : `${pass} 合格 / ${fail} 失敗`);
process.exit(fail === 0 ? 0 : 1);
