// 연차 계산 핵심 로직 (근로기준법 제60조, 입사일 기준)
const pad = n => String(n).padStart(2, '0');
const dim = (y, m) => new Date(Date.UTC(y, m, 0)).getUTCDate();
const fmt = o => `${o.y}-${pad(o.m)}-${pad(o.d)}`;
const cmp = (a, b) => (a.y - b.y) || (a.m - b.m) || (a.d - b.d);
function parseDate(s) {
  const m = /^(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?$/.exec(String(s ?? '').trim());
  if (!m) return null;
  const y = +m[1], mo = +m[2], d = +m[3];
  if (y < 1900 || mo < 1 || mo > 12 || d < 1 || d > dim(y, mo)) return null;
  return { y, m: mo, d };
}
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const toSerial = o => (Date.UTC(o.y, o.m - 1, o.d) - EXCEL_EPOCH) / 86400000;
function fromSerial(n) {
  const t = new Date(EXCEL_EPOCH + Math.round(n) * 86400000);
  return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate() };
}
const daysBetween = (a, b) => (Date.UTC(b.y, b.m - 1, b.d) - Date.UTC(a.y, a.m - 1, a.d)) / 86400000;
// 엑셀 DATEDIF(h,t,"m")와 같은 규칙: 해당 일자가 오지 않았으면 한 달을 채우지 못한 것
function monthsBetween(h, t) {
  let n = (t.y - h.y) * 12 + (t.m - h.m);
  if (t.d < h.d) n--;
  return n;
}
// 입사 후 n개월을 채운 다음 날 = 발생일. 해당 일자가 없는 달이면 다음 달 1일
function occurDate(h, n) {
  let tot = h.y * 12 + (h.m - 1) + n;
  let y = Math.floor(tot / 12), m = tot % 12 + 1;
  if (h.d <= dim(y, m)) return { y, m, d: h.d };
  tot++;
  return { y: Math.floor(tot / 12), m: tot % 12 + 1, d: 1 };
}
const annualDays = y => Math.min(25, 15 + Math.floor((y - 1) / 2));
function calcLeave(h, t) {
  if (cmp(h, t) > 0) {
    return { future: true, years: 0, months: 0, total: 0, days: 0, label: '입사 예정',
      dday: daysBetween(t, h), next: occurDate(h, 1), nextDays: 1 };
  }
  const M = monthsBetween(h, t), years = Math.floor(M / 12), months = M % 12;
  const days = years < 1 ? Math.min(M, 11) : annualDays(years);
  const nIdx = years < 1 ? M + 1 : (years + 1) * 12;
  const nextDays = years < 1 ? (M + 1 >= 12 ? 15 : M + 1) : annualDays(years + 1);
  return { future: false, years, months, total: M, days,
    label: years ? `${years}년 ${months}개월` : `${months}개월`,
    workDays: daysBetween(h, t) + 1, next: occurDate(h, nIdx), nextDays };
}
function upcoming(h, t, count) {
  const c = calcLeave(h, t), out = [];
  let k;
  if (c.future || c.years < 1) {
    const M = c.future ? 0 : c.total;
    if (M + 1 < 12) out.push({ date: occurDate(h, M + 1), days: M + 1, kind: 'month', year: 0 });
    out.push({ date: occurDate(h, 12), days: 15, kind: 'year', year: 1 });
    k = 2;
  } else k = c.years + 1;
  while (out.length < count) { out.push({ date: occurDate(h, 12 * k), days: annualDays(k), kind: 'year', year: k }); k++; }
  return out;
}
if (typeof module !== 'undefined') module.exports = { parseDate, fmt, calcLeave, upcoming, monthsBetween, occurDate, toSerial, fromSerial, annualDays };
