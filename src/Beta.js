/**
 * ベータ・アルファ（CAPM の回帰）— 純関数のみ。シートにも通信にも触れない。
 *
 * 日次リターン r_s = α_d + β × r_m + ε を最小二乗で当てはめる。
 *   β  : 市場（指数）が1%動いたとき、その銘柄が平均して何%動くか
 *   α  : ベータで説明できない上乗せ（年率換算）。無リスク金利は 0 とみなす（日次の差し引きは小さい）
 *   R² : 市場の動きで説明できる割合。低いとベータは当てにならない
 *
 * 銘柄と指数は日付（JST の日）で突き合わせる。休場や欠損で配列長が揃わないため。
 * 返り値が null のときは「計算できない」。0 や 1 を代わりに返さない（誤って使われるのを防ぐ）。
 */
const BETA_CFG = {
  // 既定の測り方（2026-12-06 決定）: 日次・直近3年・TOPIX連動ETF基準。
  // 1年は R² が低く不安定、Yahoo の公開ベータは S&P500 基準の月次5年で別物（実測は docs/specs/DowScreener.md）。
  INDEX_SYMBOL: '1306.T',  // TOPIX連動ETF。TOPIX本体(^TOPX)は Yahoo で取得できない（HTTP 404）
  RANGE: '3y',             // Yahoo の取得期間（日足で約730本）
  MIN_OBS: 250,            // 最低の日次リターン本数（約1年）。これ未満は null
  ANNUAL_DAYS: 245,      // 東証の年間営業日のおおよそ
  LOW: 0.8,              // これ未満は「守り」
  HIGH: 1.2,             // これ超は「攻め」
  MIN_R2: 0.1,           // これ未満はベータが当てにならない
  MAX_ABS_RET: 0.5,      // 1日の変化がこれを超える日は分割・併合などのデータの段差とみなして外す（実測: 1306.T が分割で -90%/+948%）
};

// UNIX秒 → JST の日付キー（YYYY-MM-DD）
function betaDayKey_(t) {
  const d = new Date((t + 9 * 3600) * 1000);
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}

/**
 * 両方に存在する日だけを並べ、連続する共通日の単純リターンを返す。
 * @param {{t:number,c:number}[]} stockBars 銘柄の日足（古い順）
 * @param {{t:number,c:number}[]} indexBars 指数の日足（古い順）
 * @returns {{rs:number[], rm:number[]}}
 */
function betaAlignedReturns_(stockBars, indexBars, maxAbsRet) {
  const cap = maxAbsRet || BETA_CFG.MAX_ABS_RET;
  const idx = new Map();
  (indexBars || []).forEach(b => { if (b && b.c > 0) idx.set(betaDayKey_(b.t), b.c); });
  const rs = [], rm = [];
  let dropped = 0, prevS = null, prevM = null;
  (stockBars || []).forEach(b => {
    if (!b || !(b.c > 0)) return;
    const m = idx.get(betaDayKey_(b.t));
    if (m == null) return;                       // 指数に無い日は飛ばす
    if (prevS != null) {
      const a = b.c / prevS - 1, c = m / prevM - 1;
      if (Math.abs(a) > cap || Math.abs(c) > cap) dropped++;   // 段差の日は使わない（基準は次の日へ進める）
      else { rs.push(a); rm.push(c); }
    }
    prevS = b.c; prevM = m;
  });
  return { rs, rm, dropped };
}

/**
 * @returns {{beta:number, alphaAnnual:number, r2:number, n:number, dropped:number}|null}
 *   dropped は、1日の変化が大きすぎて外した日数（分割などの段差）。多いときはデータを疑う
 *   alphaAnnual は小数（0.05 = 年率5%）。計算できなければ null
 */
function betaAlpha_(stockBars, indexBars, opts) {
  const minObs = (opts && opts.minObs) || BETA_CFG.MIN_OBS;
  const { rs, rm, dropped } = betaAlignedReturns_(stockBars, indexBars, opts && opts.maxAbsRet);
  const n = rs.length;
  if (n < minObs) return null;
  let sm = 0, ss = 0;
  for (let i = 0; i < n; i++) { sm += rm[i]; ss += rs[i]; }
  const mm = sm / n, ms = ss / n;
  let cov = 0, varM = 0, varS = 0;
  for (let i = 0; i < n; i++) {
    const a = rm[i] - mm, b = rs[i] - ms;
    cov += a * b; varM += a * a; varS += b * b;
  }
  if (!(varM > 0) || !(varS > 0)) return null;   // 値が動いていない（分散0）
  const beta = cov / varM;
  const alphaDaily = ms - beta * mm;
  const r2 = (cov * cov) / (varM * varS);
  return { beta, alphaAnnual: alphaDaily * BETA_CFG.ANNUAL_DAYS, r2, n, dropped };
}

// 表示用のラベル。当てにならないときは理由を先に出す。
function betaLabel_(res) {
  if (!res) return '計算不可';
  if (res.r2 < BETA_CFG.MIN_R2) return '参考外（市場と連動せず）';
  if (res.beta < BETA_CFG.LOW) return '守り';
  if (res.beta > BETA_CFG.HIGH) return '攻め';
  return '市場並み';
}

/**
 * 保有のポートフォリオ・ベータ。ベータは時価で加重平均する。
 * @param {{value:number, beta:number|null}[]} holdings
 * @returns {{beta:number, covered:number, total:number}|null}
 *   covered は、ベータを計算できた銘柄の時価の割合（0〜1）。低いときは使わない
 */
function portfolioBeta_(holdings) {
  let total = 0, used = 0, sum = 0;
  (holdings || []).forEach(h => {
    if (!h || !(h.value > 0)) return;
    total += h.value;
    if (h.beta != null && isFinite(h.beta)) { used += h.value; sum += h.value * h.beta; }
  });
  if (!(used > 0)) return null;
  return { beta: sum / used, covered: used / total, total };
}

/**
 * 既定の測り方（日次・3年・TOPIX基準）で、銘柄のベータを計算する。通信は呼び出し側が済ませた配列を受け取る。
 * 指数は呼び出しの外で1回だけ取得して使い回す（全銘柄で同じ指数を何度も取らない）。
 * 取得は GAS 側で fetchIndexBars_(BETA_CFG.INDEX_SYMBOL, BETA_CFG.RANGE) と、銘柄ごとの同じ range の日足。
 */
function betaVsTopix_(stockBars, topixBars) {
  return betaAlpha_(stockBars, topixBars, { minObs: BETA_CFG.MIN_OBS });
}

// 根拠列の末尾に足す短い文字列。計算できないときは理由を出す（0 や 1 を出さない）。
function betaNote_(res) {
  if (!res) return 'β 計算不可';
  const b = 'β' + res.beta.toFixed(2);
  if (res.r2 < BETA_CFG.MIN_R2) return b + '（参考外・市場と連動せず）';
  const a = res.alphaAnnual * 100;
  return b + '（' + betaLabel_(res) + '） α' + (a >= 0 ? '+' : '-') + Math.abs(a).toFixed(0) + '% R²' + res.r2.toFixed(2);
}

// 売買プラン1行目の要約に足す、保有のポートフォリオ・ベータ。pb は portfolioBeta_ の返り値（null なら何も足さない）。
function betaSummary_(pb) {
  if (!pb) return '';
  const cov = Math.round(pb.covered * 100);
  if (pb.covered < 0.5) return '｜保有β 参考外（カバー率' + cov + '%）';
  return '｜保有β' + pb.beta.toFixed(2) + '（カバー率' + cov + '%）';
}
