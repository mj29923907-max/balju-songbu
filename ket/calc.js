// KET 추가발주 계산. 화면과 무관한 순수 계산이라 Node에서도 불러 시험할 수 있습니다.
(function (root) {
  const MON = "JAN FEB MAR APR MAY JUN JUL AUG SEP OCT NOV DEC".split(" ");
  const FACTORY = { 1010: "F1", 1060: "F2", 1150: "F5" };
  const str = v => String(v ?? "").trim();
  const num = v => typeof v === "number" ? v : (/^-?[\d,]+(\.\d+)?$/.test(str(v)) ? Number(str(v).replace(/,/g, "")) : 0);
  // 엑셀 날짜 번호로 통일. 날짜가 없으면 맨 뒤로 보냄
  function serial(v) {
    if (typeof v === "number" && v > 0) return v;
    const m = str(v).match(/^(\d{4})\D(\d{1,2})\D(\d{1,2})/);
    return m ? Date.UTC(+m[1], m[2] - 1, +m[3]) / 864e5 + 25569 : 99999;
  }
  function headerRow(rows, need) {
    for (let i = 0; i < Math.min(rows.length, 20); i++) {
      const h = (rows[i] || []).map(x => str(x).replace(/[△▽▲▼]/g, "").replace(/\s+/g, " ").trim());
      if (need(h)) return [i, h];
    }
    return null;
  }

  // sheets: [{name, rows}] (rows는 2차원 배열)
  function parseNeed(sheets) {
    for (const s of sheets) {
      const f = headerRow(s.rows, h => h.includes("ITEM CD") || (h.some(x => /^item cd$/i.test(x)) && h.some(x => /^ETD/i.test(x))));
      if (!f) continue;
      const [i, h] = f, col = re => h.findIndex(x => re.test(x));
      const cd = col(/^item cd$/i), nm = col(/^item nm$/i), fac = col(/^fac$/i), stock = col(/^stock$/i), bal = col(/^balance$/i);
      const etd = [], gi = [];
      h.forEach((x, c) => {
        if (/^ETD/i.test(x)) etd.push({ c, name: x, month: MON.findIndex(m => x.toUpperCase().includes(m)) + 1 });
        else if (x.startsWith("기") || x.includes("기발주")) { const m = x.match(/(\d{1,2})\s*월/); gi.push({ c, name: x, month: m ? +m[1] : 0 }); }
      });
      if (!etd.length) continue;
      if (fac < 0 || nm < 0) throw new Error("필요수량 파일에서 Fac 또는 ITEM NM 열을 찾지 못했습니다.");
      if (stock < 0) throw new Error("필요수량 파일에서 STOCK 열을 찾지 못했습니다.");
      if (!gi.length) throw new Error("필요수량 파일에서 기발주 열을 찾지 못했습니다. 제목이 '1월 기발주' 또는 '기 1월'인지 확인하세요.");
      const bad = etd.find(e => !e.month);
      if (bad) throw new Error(`"${bad.name}" 제목에서 달을 읽지 못했습니다.`);
      const items = [], seen = new Set(), dup = [];
      for (const r of s.rows.slice(i + 1)) {
        const code = str(r[cd]), fc = str(r[fac]).toUpperCase();
        if (!code || !fc) continue;
        const key = fc + "|" + code;
        if (seen.has(key)) dup.push(key);
        seen.add(key);
        items.push({ key, fac: fc, code, name: str(r[nm]).replace(/\s*\(KET\)\s*/g, " ").trim(), need: etd.map(e => num(r[e.c])), stock: num(r[stock]), bal: bal < 0 ? 0 : num(r[bal]), gi: gi.map(g => num(r[g.c])) });
      }
      if (!items.length) throw new Error("필요수량 파일에 품목이 없습니다.");
      if (dup.length) throw new Error(`같은 공장과 M코드가 두 번 나옵니다: ${dup.slice(0, 3).join(", ")}. 한 줄로 합친 뒤 다시 넣으세요.`);
      return { sheet: s.name, etd: etd.map(({ name, month }) => ({ name, month })), gi: gi.map(({ name, month }) => ({ name, month })), items };
    }
    throw new Error("ITEM CD와 ETD 제목이 있는 시트를 찾지 못했습니다. KET 필요수량 파일인지 확인하세요.");
  }

  function parseErp(sheets) {
    for (const s of sheets) {
      const f = headerRow(s.rows, h => h.includes("수주수량") && h.includes("거래처품목코드"));
      if (!f) continue;
      const [i, h] = f, at = n => h.indexOf(n);
      const miss = ["거래처코드", "수주일자", "납기일자", "수주번호", "수주순번"].filter(n => at(n) < 0);
      if (miss.length) throw new Error(`ERP 수주 파일에 ${miss.join(", ")} 열이 없습니다.`);
      const out = [];
      for (const r of s.rows.slice(i + 1)) {
        const qty = r[at("수주수량")], so = str(r[at("수주번호")]);
        if (typeof qty !== "number" && !num(qty)) continue;
        if (!so) continue; // 합계 줄
        const cust = str(r[at("거래처코드")]), code = str(r[at("거래처품목코드")]), fac = FACTORY[+cust] || so.slice(0, 2).toUpperCase();
        out.push({ no: str(r[at("No")]), fac, cust, code, key: fac + "|" + code, name: str(r[at("품목명")]), qty: num(qty), date: serial(r[at("수주일자")]), due: serial(r[at("납기일자")]), so, seq: str(r[at("수주순번")]), raw: r });
      }
      if (!out.length) throw new Error("ERP 수주 파일에 수주가 없습니다.");
      out.head = h; // 색칠한 엑셀을 만들 때 원래 열 제목으로 씀
      return out;
    }
    throw new Error("수주수량과 거래처품목코드 제목이 있는 시트를 찾지 못했습니다. ERP 수주 목록인지 확인하세요.");
  }

  // 발주한 뒤 ERP에서 받은 발주 내역. 공장 정보가 없어 부르는 쪽에서 공장을 정함
  function parsePo(sheets) {
    for (const s of sheets) {
      const f = headerRow(s.rows, h => h.includes("발주수량") && h.some(x => /^ord item cd$/i.test(x)));
      if (!f) continue;
      const [i, h] = f, at = n => h.indexOf(n), cd = h.findIndex(x => /^ord item cd$/i.test(x));
      if (at("납기일자") < 0) throw new Error("발주 내역 파일에 납기일자 열이 없습니다.");
      const out = []; let cancel = 0;
      for (const r of s.rows.slice(i + 1)) {
        const code = str(r[cd]), qty = num(r[at("발주수량")]);
        if (!code || !qty) continue; // 합계 줄
        const st = str(r[at("발주상태")]), pr = str(r[at("구매요청번호")]);
        if (st.includes("취소")) { cancel++; continue; }
        out.push({ code, name: str(r[at("품목명")]), qty, due: serial(r[at("납기일자")]), st, pr, id: pr ? pr + "|" + str(r[at("구매요청순번")]) : "" });
      }
      if (!out.length) throw new Error("발주 내역 파일에 발주한 줄이 없습니다.");
      out.cancel = cancel;
      return out;
    }
    throw new Error("발주수량과 Ord Item Cd 제목이 있는 시트를 찾지 못했습니다. ERP 발주 내역인지 확인하세요.");
  }

  const gap = (m, base) => { const d = (m - base + 12) % 12; return d < 6 ? d : -1; }; // 첫 ETD 달과의 차이, 지난 달은 -1
  function autoPeriods(etd) {
    const b = etd[0].month, idx = d => etd.map((e, i) => gap(e.month, b) === d ? i : -1).filter(i => i >= 0);
    const a = idx(0), c = idx(1);
    return { p1: [a[0], a.at(-1)], p2: c.length ? [c[0], c.at(-1)] : null };
  }
  function checkPeriods(p1, p2) {
    if (p1[0] > p1[1]) return "1차 끝이 시작보다 빠릅니다.";
    if (p2 && p2[0] > p2[1]) return "2차 끝이 시작보다 빠릅니다.";
    if (p2 && p2[0] <= p1[1]) return "2차는 1차보다 뒤여야 합니다.";
    return "";
  }

  // 발주 내역을 납기 달로 1차와 2차에 나눔. mode가 1이나 2면 모두 그 차수로 봄
  function splitPo(need, p1, p2, po, mode) {
    const b = need.etd[0].month, end = p => gap(need.etd[p[1]].month, b), e1 = end(p1), e2 = p2 ? end(p2) : -9;
    const known = new Set(need.items.map(i => i.key)), actual = {}, step = new Map(), outside = [], unknown = [];
    for (const o of po) {
      const d = o.due > 90000 ? -1 : gap(new Date((o.due - 25569) * 864e5).getUTCMonth() + 1, b);
      const k = mode ? (mode === 2 && !p2 ? 0 : mode) : d < 0 ? 0 : d <= e1 ? 1 : d <= e2 ? 2 : 0;
      if (!k) { outside.push(o); continue; }
      step.set(o, k);
      if (!known.has(o.key)) { unknown.push(o); continue; }
      (actual[o.key] ??= [[], []])[k - 1].push(o.qty);
    }
    return { actual, step, outside, unknown, same: !mode && !!p2 && e1 === e2 };
  }

  // 발주 내역만으로 만드는 보고 자료. 납기 달마다 품목별로 합침
  function poOnly(po) {
    const ym = o => o.due > 90000 ? "9999-99" : new Date((o.due - 25569) * 864e5).toISOString().slice(0, 7);
    const months = [...new Set(po.map(ym))].sort(), years = new Set(months.map(m => m.slice(0, 4)).filter(y => y !== "9999")), by = new Map();
    const labels = months.map(m => m === "9999-99" ? "납기 없음" : (years.size > 1 ? m.slice(0, 4) + "년 " : "") + +m.slice(5) + "월");
    for (const o of po) {
      if (!by.has(o.key)) by.set(o.key, { fac: o.fac, code: o.code, name: o.name, qty: months.map(() => 0), lines: 0 });
      const r = by.get(o.key); r.qty[months.indexOf(ym(o))] += o.qty; r.lines++;
    }
    const rows = [...by.values()].sort((a, b) => a.fac.localeCompare(b.fac) || a.name.localeCompare(b.name));
    return { labels, rows, month: o => months.indexOf(ym(o)) };
  }

  // actual: {key: [[1차에 발주한 수량들], [2차에 발주한 수량들]]}. 이미 발주한 줄은 다시 고르지 않음
  // manual: {key: [1차 수량 또는 null, 2차 수량 또는 null]}
  function compute(need, orders, p1, p2, manual = {}, actual = {}) {
    const err = checkPeriods(p1, p2);
    if (err) throw new Error(err);
    const { etd, gi, items } = need, b = etd[0].month;
    const inP = (i, p) => p && i >= p[0] && i <= p[1];
    const group = etd.map((_, i) => inP(i, p1) ? 1 : inP(i, p2) ? 2 : 0);
    const e1 = gap(etd[p1[1]].month, b), e2 = p2 ? gap(etd[p2[1]].month, b) : -9;
    const giGroup = gi.map(g => { const d = g.month ? gap(g.month, b) : -1; return d <= e1 ? 1 : d <= e2 ? 2 : 0; });
    const sum = (a, g, k) => a.reduce((x, v, i) => x + (g[i] === k ? v : 0), 0);
    const byKey = new Map();
    for (const o of orders) { if (!o.code) continue; if (!byKey.has(o.key)) byKey.set(o.key, []); byKey.get(o.key).push(o); }
    for (const l of byKey.values()) l.sort((x, y) => x.date - y.date || x.due - y.due || 0);
    const facs = new Set(orders.map(o => o.fac)), pick = new Map(), got = new Map(), miss = [];
    const state = (t, avail, got, fac) => t <= 0 ? "발주 불필요" : !facs.has(fac) ? "이 공장 ERP 자료 없음" : avail <= 0 ? "ERP 수주 없음" : avail < t ? "ERP 수주 부족" : got === t ? "딱 맞음" : "초과 선택";
    const rows = items.map(it => {
      const n1 = sum(it.need, group, 1), n2 = sum(it.need, group, 2), g1 = sum(it.gi, giGroup, 1), g2 = sum(it.gi, giGroup, 2);
      const s1 = Math.max(0, n1 - it.stock - g1), s2 = p2 ? Math.max(0, n1 + n2 - it.stock - g1 - g2 - s1) : 0;
      const man = manual[it.key] || [], act = actual[it.key] || [[], []], list = byKey.get(it.key) || [];
      const t1 = man[0] ?? s1, total = a => a.reduce((x, q) => x + q, 0), a1 = total(act[0]), a2 = total(act[1]);
      let avail = total(list.map(o => o.qty));
      // 발주 내역에는 수주번호가 없어 수량이 같은 줄을 찾음. 계획했던 줄을 먼저 봄
      const planned = new Set();
      for (let i = 0, x = 0; i < list.length && x < t1; x += list[i++].qty) planned.add(list[i]);
      act.forEach((qs, i) => qs.forEach(q => {
        const same = list.filter(o => o.qty === q && !pick.has(o)), o = same.find(o => planned.has(o) === (i === 0)) || same[0];
        if (o) { pick.set(o, i + 1); got.set(o, i + 1); } else { miss.push({ key: it.key, step: i + 1, qty: q }); avail += q; }
      }));
      const take = (t, step) => { let x = 0; for (const o of list) { if (x >= t) break; if (pick.has(o)) continue; x += o.qty; pick.set(o, step); } return x; };
      const o1 = a1 + take(t1 - a1, 1), carry = Math.min(s2, Math.max(0, o1 - s1));
      const t2 = p2 ? (man[1] ?? s2 - carry) : 0, o2 = a2 + take(t2 - a2, 2);
      const st = (t, av, o, a) => { const x = state(t, av, o, it.fac); return !a || (/^ERP/.test(x) && facs.has(it.fac)) ? x : a >= t ? "발주 완료" : "일부 발주"; };
      return { ...it, n1, n2, gi1: g1, gi2: g2, s1, s2, carry, t1, t2, o1, o2, a1, a2, avail, st1: st(t1, avail, o1, a1), st2: st(t2, avail - o1, o2, a2) };
    });
    const whole = etd[p1[0]].month === etd[p1[1]].month && (!p2 || (etd[p2[0]].month === etd[p2[1]].month && etd[p2[0]].month !== etd[p1[0]].month));
    const range = p => p ? `${etd[p[0]].name} ~ ${etd[p[1]].name}` : "";
    return {
      rows, group, pick, got, miss, labels: whole ? [etd[p1[0]].month + "월", p2 ? etd[p2[0]].month + "월" : "2차"] : ["1차", "2차"], ranges: [range(p1), range(p2)],
      outEtd: etd.filter((_, i) => !group[i]).map(e => e.name), outGi: gi.filter((_, i) => !giGroup[i]).map(g => g.name), skippedFirst: p1[0] > 0,
    };
  }
  const api = { parseNeed, parseErp, parsePo, splitPo, poOnly, autoPeriods, checkPeriods, compute };
  if (typeof module !== "undefined") module.exports = api; else root.KET = api;
})(this);
