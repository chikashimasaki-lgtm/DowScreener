/**
 * 実株価（Yahoo Finance）で src/Beta.js のベータ・アルファ・R² を再計測する検証用ツール。
 * シート・GAS 本番には触れない。
 *
 *   node tools/beta_check.js                       # 既定（3年・日次・1306.T基準）を代表銘柄で計測
 *   node tools/beta_check.js --all                 # 主要20銘柄（1y vs 3y 比較つき）
 *   node tools/beta_check.js --compare             # 5年・月次で ^GSPC / ^N225 / 1306.T と公開値を比較
 *   node tools/beta_check.js --codes 7203.T,9984.T
 */
const fs = require('fs'), path = require('path');

const src = fs.readFileSync(path.join(__dirname, '..', 'src', 'Beta.js'), 'utf8');
const B = new Function(`${src}\nreturn { BETA_CFG, betaAlpha_, betaLabel_, betaVsTopix_, betaNote_ };`)();

const DEFAULT_CODES = [
  ['7203.T', 'トヨタ'],
  ['8306.T', '三菱UFJ'],
  ['9432.T', 'NTT'],
  ['9984.T', 'ソフトバンクG'],
];

const PRIME_20 = [
  ['7203.T', 'トヨタ'], ['9984.T', 'ソフトバンクG'], ['8306.T', '三菱UFJ'], ['9432.T', 'NTT'],
  ['6758.T', 'ソニーG'], ['8035.T', '東京エレクトロン'], ['2914.T', 'JT'], ['4502.T', '武田薬品'],
  ['9501.T', '東京電力HD'], ['6501.T', '日立'], ['8058.T', '三菱商事'], ['9983.T', 'ファストリ'],
  ['4063.T', '信越化学'], ['7974.T', '任天堂'], ['8001.T', '伊藤忠'], ['9433.T', 'KDDI'],
  ['8316.T', '三井住友FG'], ['6861.T', 'キーエンス'], ['7267.T', 'ホンダ'], ['1605.T', 'INPEX'],
];

const args = process.argv.slice(2);
const hasFlag = k => args.includes(k);
const argVal = (k, d) => { const i = args.indexOf(k); return i >= 0 ? args[i + 1] : d; };
const sleep = ms => new Promise(r => setTimeout(r, ms));

async function fetchChart(sym, range, interval = '1d') {
  const url = `https://query1.finance.yahoo.com/v8/finance/chart/${encodeURIComponent(sym)}?range=${range}&interval=${interval}&events=div,splits`;
  const res = await fetch(url, { headers: { 'User-Agent': 'Mozilla/5.0' } });
  if (!res.ok) return { err: res.status };
  const j = await res.json();
  const r = j.chart && j.chart.result && j.chart.result[0];
  if (!r) return { err: 'noresult' };
  const q = r.indicators.quote[0];
  const adj = r.indicators.adjclose && r.indicators.adjclose[0] && r.indicators.adjclose[0].adjclose;
  const bars = [];
  (r.timestamp || []).forEach((t, i) => {
    const c = q.close[i];
    if (c != null && c > 0) bars.push({ t, rawC: c, c: (adj && adj[i] != null && adj[i] > 0) ? adj[i] : c });
  });
  return { bars, meta: r.meta, splits: (r.events && r.events.splits) || {} };
}

// 各バーを現地取引日ベース（exchangeTimezoneName があればそれに準拠、無ければ JST）の月キー (YYYY-MM) に丸めて月末終値を残す
function toMonthly(bars, tzOffsetSec) {
  const m = new Map();
  bars.forEach(b => {
    const d = new Date((b.t + tzOffsetSec) * 1000);
    const key = d.getUTCFullYear() * 12 + d.getUTCMonth();
    m.set(key, { key, t: b.t, c: b.c, rawC: b.rawC });
  });
  return [...m.values()].sort((a, b) => a.key - b.key);
}

// 月次配列同士を YYYY-MM キーで突き合わせ、betaAlpha_ に渡せる疑似日次バーへ正規化する
function alignMonthly(stockM, idxM) {
  const map = new Map(idxM.map(x => [x.key, x]));
  const a = [], b = [];
  stockM.forEach(x => {
    const y = map.get(x.key);
    if (!y) return;
    const fakeT = 1700000000 + a.length * 86400;
    a.push({ t: fakeT, c: x.c, _ym: `${Math.floor(x.key / 12)}-${String((x.key % 12) + 1).padStart(2, '0')}` });
    b.push({ t: fakeT, c: y.c, _ym: `${Math.floor(y.key / 12)}-${String((y.key % 12) + 1).padStart(2, '0')}` });
  });
  return [a, b];
}

async function runDefault(list) {
  const ranges = hasFlag('--all') ? ['1y', '3y'] : [B.BETA_CFG.RANGE];
  const out = {};
  for (const range of ranges) {
    const idx = await fetchChart(B.BETA_CFG.INDEX_SYMBOL, range);
    if (idx.err) { console.error(`指数 ${B.BETA_CFG.INDEX_SYMBOL} (${range}) 取得失敗: ${idx.err}`); continue; }
    console.log(`\n== ${B.BETA_CFG.INDEX_SYMBOL} 基準 / range=${range} (${idx.bars.length}本) ==`);
    out[range] = {};
    for (const [code, name] of list) {
      const st = await fetchChart(code, range);
      await sleep(250);
      if (st.err) { console.log(`${code} ${name}: HTTP ${st.err}`); continue; }
      const b = range === B.BETA_CFG.RANGE
        ? B.betaVsTopix_(st.bars, idx.bars)
        : B.betaAlpha_(st.bars, idx.bars, { minObs: 120 });
      out[range][code] = b;
      const splitInfo = Object.values(st.splits).map(s => `${s.numerator}:${s.denominator}`).join(',');
      console.log(
        `${code.padEnd(7)} ${name.padEnd(9, '　')} | ` +
        (b ? `β${b.beta.toFixed(2)} α${(b.alphaAnnual * 100).toFixed(0)}% R²${b.r2.toFixed(2)} n=${b.n} 除外=${b.dropped} ${B.betaLabel_(b)}` : 'null') +
        (splitInfo ? ` [splits: ${splitInfo}]` : '')
      );
    }
  }
  if (ranges.length === 2) {
    console.log('\n== 1年 → 3年 ベータ比較 ==');
    for (const [code, name] of list) {
      const a = out['1y'] && out['1y'][code], b = out['3y'] && out['3y'][code];
      if (a && b) console.log(`${code.padEnd(7)} ${name.padEnd(9, '　')} ${a.beta.toFixed(2)} → ${b.beta.toFixed(2)}`);
    }
  }
}

async function runCompare(list) {
  const spDaily = await fetchChart('^GSPC', '5y', '1d');
  const spMo = await fetchChart('^GSPC', '5y', '1mo');
  const n225Daily = await fetchChart('^N225', '5y', '1d');
  const tpDaily = await fetchChart(B.BETA_CFG.INDEX_SYMBOL, '5y', '1d');
  const fxDaily = await fetchChart('JPY=X', '5y', '1d');
  if (spDaily.err || tpDaily.err) { console.error('指数取得失敗'); return; }

  const spM = toMonthly(spDaily.bars, spDaily.meta.gmtoffset ?? -18000);
  // 1mo バーは現地0時がタイムスタンプになるため、正のUTCオフセット（日本等）だけ加算し、負（米国DST混在）はUTCのまま扱う
  const moOff = m => (m && m.gmtoffset > 0) ? m.gmtoffset : 0;
  const spMoM = toMonthly(spMo.bars || [], moOff(spMo.meta));
  const n225M = toMonthly(n225Daily.bars || [], n225Daily.meta.gmtoffset ?? 32400);
  const tpM = toMonthly(tpDaily.bars, tpDaily.meta.gmtoffset ?? 32400);
  const fxM = toMonthly(fxDaily.bars || [], 0);
  const fxMap = new Map(fxM.map(x => [x.key, x.c]));

  console.log(`\n== 5年・月次比較 (n_sp=${spM.length}, n_sp1mo=${spMoM.length}, n_1306=${tpM.length}) ==`);
  for (const [code, name] of list) {
    const stD = await fetchChart(code, '5y', '1d');
    const stMo = await fetchChart(code, '5y', '1mo');
    await sleep(250);
    if (stD.err) { console.log(`${code}: HTTP ${stD.err}`); continue; }
    const stM = toMonthly(stD.bars, stD.meta.gmtoffset ?? 32400);
    const stMoM = toMonthly(stMo.bars || [], moOff(stMo.meta));

    const [aSp, iSp] = alignMonthly(stM, spM);
    const [aSpMo, iSpMo] = alignMonthly(stMoM, spMoM);
    const [aN225, iN225] = alignMonthly(stM, n225M);
    const [aTp, iTp] = alignMonthly(stM, tpM);

    // USD建て換算（円建て価格 / USDJPY）
    const stUsdM = stM.filter(x => fxMap.has(x.key)).map(x => ({ ...x, c: x.c / fxMap.get(x.key) }));
    const [aUsd, iUsd] = alignMonthly(stUsdM, spM);

    const rSp = B.betaAlpha_(aSp, iSp, { minObs: 36, maxAbsRet: 0.5 });
    const rSpMo = B.betaAlpha_(aSpMo, iSpMo, { minObs: 36, maxAbsRet: 0.5 });
    const rSpUsd = B.betaAlpha_(aUsd, iUsd, { minObs: 36, maxAbsRet: 0.5 });
    const rN225 = B.betaAlpha_(aN225, iN225, { minObs: 36, maxAbsRet: 0.5 });
    const rTp = B.betaAlpha_(aTp, iTp, { minObs: 36, maxAbsRet: 0.5 });

    const fmt = r => r ? `β${r.beta.toFixed(2)}(R²${r.r2.toFixed(2)},n=${r.n},drop=${r.dropped})` : 'null';
    const splits = Object.values(stD.splits).map(s => `${new Date(s.date * 1000).toISOString().slice(0, 10)} ${s.numerator}:${s.denominator}`).join(', ');
    console.log(`${code} ${name}${splits ? ` [splits: ${splits}]` : ''}`);
    console.log(`  vs S&P500(1d->mo): ${fmt(rSp)} | vs S&P500(1mo): ${fmt(rSpMo)} | USD建て: ${fmt(rSpUsd)}`);
    console.log(`  vs N225(1d->mo)  : ${fmt(rN225)} | vs 1306.T(1d->mo): ${fmt(rTp)}`);
  }
}

(async () => {
  const custom = argVal('--codes', null);
  const list = custom
    ? custom.split(',').map(c => [c.trim(), c.trim()])
    : (hasFlag('--all') ? PRIME_20 : DEFAULT_CODES);
  if (hasFlag('--compare')) await runCompare(list);
  else await runDefault(list);
})();
