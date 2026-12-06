/**
 * ベータの実機確認（DowScreener 専用・シートには何も書かない）。
 * 実行: clasp --user runner run claspBetaDiag --params '[["7203","8306"]]'
 * 本番と同じ attachPlanBeta_ を、GAS の実環境（UrlFetchApp・Yahoo）で動かし、根拠に足す文字列と要約を返す。
 * 先頭の1銘柄を買い推奨、残りを保有（100株）として扱う。
 * 共有モジュール ClaspDiag.js（全案件で共有）には足さない。
 */
function claspBetaDiag(codes) {
  const list = (codes && codes.length) ? codes : ['7203', '8306'];
  const targets = list.map((code, i) => ({
    kind: i === 0 ? '買い推奨A' : '保有', pick: i === 0, code: String(code), name: '', reason: '',
    pos: i === 0 ? null : { shares: 100, cost: 0 }, extra: [],
  }));
  const t0 = Date.now();
  attachPlanBeta_(targets);
  return {
    ms: Date.now() - t0,
    range: BETA_CFG.RANGE, index: BETA_CFG.INDEX_SYMBOL,
    notes: targets.map(t => ({ code: t.code, note: t.betaNote, n: t.betaRes ? t.betaRes.n : null, dropped: t.betaRes ? t.betaRes.dropped : null, value: t.value })),
    summary: planSummary_(targets),
  };
}
