/**
 * ==========================================================================
 *  아산 시트관리팀 - MQ4 PE 과부족 파일 자동 작성 (Google Apps Script 버전)
 *
 *  PowerShell 프로그램(gapauto.ps1)과 같은 규칙:
 *   0) 입력 폴더의 '입고', '출하일지' 시트 → 일일재고 사본에 날짜 시트 만들고 입고·출고 입력
 *      (입고 상태 '예정' → 과부족 1·2·3열 그 날짜 '생산' 칸)
 *   1) RPS 생산계획(D0~D12)  → 고객사계획 2~310행
 *   2) 28일 계획(D12~D27)    → 고객사계획 401~734행 (1열=Serial 120, 2·3열=122, 차종 합산)
 *   3) 일일재고 금일재고      → 재고현황 E~H (같은 행·같은 품목코드만), 1열 F1 기준일
 *      1열 2행 날짜 = WORKDAY(토·일·고객사 휴일 제외)
 *   4) 과부족 마이너스 빨간 음영 + [소요량요약] + [작업기록] 시트
 *  ※ 원본은 읽기만 하고, 결과는 '사본'으로 결과 폴더에 저장합니다.
 *   5) [자동_발주제안] 일평균 소요·안전재고·권장 발주일·발주 필요수량 (참고용, 최종 판단은 담당자)
 *      과부족 칸 노란 음영 = 0 이상이지만 안전재고 미만
 * ==========================================================================
 */

// ---------------- 설정 (폴더 ID는 드라이브 주소창 folders/ 뒤의 글자) ----------------
const CONFIG = {
  SOURCE_FOLDER_ID: '여기에_원본폴더_ID',   // 일일재고·과부족·RPS·28일 계획 (구글 시트로 변환해 둔 파일)
  RESULT_FOLDER_ID: '여기에_결과폴더_ID',   // 결과 사본이 저장될 폴더
  INPUT_FOLDER_ID: '',                       // '입고', '출하일지' 구글 시트가 있는 폴더 (없으면 비워 둠)
  DAY_SHEET: '',                             // 비우면 일일재고의 가장 최근 MM-DD 시트
  HOLIDAYS: ['2026-11-03', '2026-11-04'],    // 고객사 휴일
  KEEP_DATES: false,                         // true면 1열 2행 날짜 수식을 그대로 둠
  // 발주제안 기준값 (품번별로 다르면 입력 폴더의 '발주기준' 시트: PART | 리드타임 | 안전재고일수 | 최소발주량)
  AVG_DAYS: 20,        // 일평균 소요 = 최근 N개 일일재고 시트 출고 합 ÷ N
  SAFETY_DAYS: 1,      // 안전재고 = 일평균 소요 × 며칠 치
  LEAD_TIME: 3,        // 권장 발주일 = 첫 부족일 − 리드타임(작업일)
  MOQ: 1,              // 발주 필요수량은 이 단위로 올림
  FILES: {                                   // 파일 이름 앞부분 (가장 최근 수정한 파일 사용)
    daily: 'MQ4 PE 일일재고현황',
    gap: 'MQ4 PE 1열 일별과부족현황',
    rps: 'MQ4 생산계획',
    plan: 'MQ4 자동차 생산계획'
  }
};

const RPS_FIRST = 2, RPS_LAST = 310, BLK_FIRST = 401, BLK_LAST = 734;
const SERIAL = { '1FRT': '120', '2ND': '122', '3RD': '122' };
const TZ = Session.getScriptTimeZone();
let LOG = [];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('과부족 자동화')
    .addItem('과부족 계산 실행', '과부족실행')
    .addToUi();
}

// ---------------- 작은 도우미 ----------------
function say(m) { LOG.push(m); console.log(m); }
function num(v) { if (v === null || v === '' || v === undefined) return 0; if (v instanceof Date) return 0; const n = Number(v); return isNaN(n) ? 0 : n; }
function s(v) { return (v === null || v === undefined) ? '' : String(v).trim(); }
function fmt(n) { return Number(n).toLocaleString('ko-KR'); }
function same(a, b) { return Math.abs(a - b) < 1e-6 ? '일치' : '불일치! 확인 필요'; }
function ymd(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function colName(n) { let r = ''; while (n > 0) { const m = (n - 1) % 26; r = String.fromCharCode(65 + m) + r; n = Math.floor((n - 1) / 26); } return r; }
function isFormula(f) { return typeof f === 'string' && f.charAt(0) === '='; }
// 문자열이 숫자·날짜로 바뀌지 않게 (예: '6E3' → 6000 방지)
function safe(v) {
  if (typeof v !== 'string' || v === '') return v;
  if (/^[=+\-@']/.test(v) || !isNaN(Number(v)) || /^\d{1,4}[\/\-.]\d{1,2}([\/\-.]\d{1,4})?$/.test(v)) return "'" + v;
  return v;
}
function toDate(v) {
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  const t = s(v); if (!t) return null;
  const m = t.match(/^(\d{4})[\-\/.](\d{1,2})[\-\/.](\d{1,2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
}
function sheetDate(name, ref) {
  const d = new Date(ref.getFullYear(), +name.substr(0, 2) - 1, +name.substr(3, 2));
  if (d.getTime() > ref.getTime() + 60 * 864e5) d.setFullYear(d.getFullYear() - 1);
  return d;
}
function findFile(folder, prefix) {
  const it = folder.getFilesByType(MimeType.GOOGLE_SHEETS); let best = null;
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf(prefix) === 0 && (!best || f.getLastUpdated() > best.getLastUpdated())) best = f; }
  if (!best) throw new Error('구글 시트 파일을 찾지 못했습니다: ' + prefix + '… (엑셀 파일은 구글 시트로 변환해 두세요)');
  return best;
}
function sheetOf(ss, name) { const sh = ss.getSheetByName(name); if (!sh) throw new Error(ss.getName() + ' 에 [' + name + '] 시트가 없습니다'); return sh; }
// 일일재고 데이터 행(1부터): '품목코드' 머리글 2행 아래 ~ 'TOTAL' 전
function dataRows(v) {
  const rows = []; let inb = false;
  for (let r = 0; r < v.length; r++) {
    const a = s(v[r][0]).toUpperCase(), c = s(v[r][2]);
    if (c === '품목코드') { inb = true; r++; }
    else if (a.indexOf('TOTAL') >= 0) inb = false;
    else if (inb && c !== '') rows.push(r + 1);
  }
  return rows;
}
function readRange(sh, r, c, nr, nc) {
  nc = Math.min(nc, sh.getMaxColumns() - c + 1); nr = Math.min(nr, sh.getMaxRows() - r + 1);
  return sh.getRange(r, c, nr, nc).getValues();
}

// ==========================================================================
function 과부족실행() {
  LOG = [];
  const start = new Date(), today = new Date(start.getFullYear(), start.getMonth(), start.getDate());
  say('■ 과부족 자동 작성 시작: ' + Utilities.formatDate(start, TZ, 'yyyy-MM-dd HH:mm'));
  let gapSS = null;
  try {
    const src = DriveApp.getFolderById(CONFIG.SOURCE_FOLDER_ID), out = DriveApp.getFolderById(CONFIG.RESULT_FOLDER_ID);
    const fD = findFile(src, CONFIG.FILES.daily), fG = findFile(src, CONFIG.FILES.gap), fR = findFile(src, CONFIG.FILES.rps), fP = findFile(src, CONFIG.FILES.plan);
    say('  사용 파일: ' + [fD, fG, fR, fP].map(f => f.getName()).join(' / '));
    const stamp = Utilities.formatDate(start, TZ, 'HHmmss');

    // ===== 0) 입고·출고 입력 =====
    const tx = readInputs();
    const actual = tx.filter(t => t.kind !== '예정'), planned = tx.filter(t => t.kind === '예정');
    let dailySS;
    if (actual.length > 0) {
      const maxD = actual.reduce((m, t) => t.date > m ? t.date : m, actual[0].date);
      const copy = fD.makeCopy('MQ4 PE 일일재고현황_자동_' + Utilities.formatDate(maxD, TZ, 'MMdd') + '_' + stamp, out);
      dailySS = SpreadsheetApp.openById(copy.getId());
      const dates = [...new Set(actual.map(t => t.date.getTime()))].sort((a, b) => a - b).map(t => new Date(t));
      dates.forEach(d => fillDailySheet(dailySS, d, actual.filter(t => t.date.getTime() === d.getTime()), today));
      say('   일일재고 결과 파일: ' + copy.getUrl());
    } else {
      dailySS = SpreadsheetApp.openById(fD.getId());   // 읽기만 함
    }

    // 기준 일일재고 시트
    let wsDay = null, dayDate = null;
    dailySS.getSheets().forEach(w => {
      const n = w.getName(); if (!/^\d\d-\d\d$/.test(n)) return;
      const d = sheetDate(n, today);
      if (CONFIG.DAY_SHEET) { if (n === CONFIG.DAY_SHEET) { wsDay = w; dayDate = d; } }
      else if (!dayDate || d > dayDate) { wsDay = w; dayDate = d; }
    });
    if (!wsDay) throw new Error('일일재고현황에서 날짜 시트(MM-DD)를 찾지 못했습니다.');
    say('  기준 일일재고 시트: [' + wsDay.getName() + '] (' + ymd(dayDate) + ')');

    // 결과 파일: 과부족 원본 사본
    const gCopy = fG.makeCopy('MQ4 PE 1열 일별과부족현황_자동_' + Utilities.formatDate(dayDate, TZ, 'MMdd') + '_' + stamp, out);
    gapSS = SpreadsheetApp.openById(gCopy.getId());
    const wsPlan = sheetOf(gapSS, '고객사계획'), wsStock = sheetOf(gapSS, '재고현황'), ws1 = sheetOf(gapSS, '1열');

    // ===== 1) RPS → 고객사계획 A2:BR =====
    {
      const sh = sheetOf(SpreadsheetApp.openById(fR.getId()), '생산계획');
      const colC = sh.getRange(1, 3, sh.getLastRow(), 1).getValues();
      let last = colC.length; while (last > 1 && s(colC[last - 1][0]) === '') last--;
      const n = last - 1;
      if (n < 1) throw new Error('RPS 생산계획 시트가 비어 있습니다.');
      if (n > RPS_LAST - RPS_FIRST + 1) throw new Error('RPS 행 수(' + n + ')가 고객사계획 영역보다 많습니다.');
      const data = sh.getRange(2, 1, n, 70).getValues();
      const rng = wsPlan.getRange(RPS_FIRST, 1, RPS_LAST - RPS_FIRST + 1, 70);
      const f = rng.getFormulas();
      const grid = f.map((row, i) => row.map((fx, c) => i < n ? safe(data[i][c]) : (isFormula(fx) ? fx : '')));
      rng.setValues(grid);
      SpreadsheetApp.flush();
      const chk = wsPlan.getRange(RPS_FIRST, 1, n, 70).getValues();
      let a = 0, b = 0; for (let i = 0; i < n; i++) { a += num(data[i][16]) + num(data[i][27]); b += num(chk[i][16]) + num(chk[i][27]); }
      say('1) RPS 생산계획: ' + n + ' 행 → 고객사계획 2~' + (n + 1) + '행');
      say('   대조: D0+D1 합계 원본 ' + fmt(a) + ' / 결과 ' + fmt(b) + ' → ' + same(a, b));
    }

    // ===== 2) 28일 계획 → 고객사계획 401~734행 =====
    {
      const sh = sheetOf(SpreadsheetApp.openById(fP.getId()), '28일 계획');
      const v = sh.getRange(1, 1, sh.getLastRow(), 51).getValues();
      const agg = new Map(); let used = 0, skip = 0, sSrc = 0;
      for (let r = 2; r < v.length; r++) {
        if (s(v[r][1]) !== 'MQ4') continue;
        const alc = s(v[r][8]); if (!alc) continue;
        const yeol = s(v[r][2]).toUpperCase(); let ser = s(v[r][5]).replace(/\.0+$/, '');
        if (SERIAL[yeol] !== ser) { skip++; continue; }
        if (!agg.has(alc)) agg.set(alc, { d: new Array(16).fill(0), cl: 0, co: 0, cp: 0, cq: 0, reg: s(v[r][50]) });
        const rec = agg.get(alc);
        for (let k = 0; k < 16; k++) { const x = num(v[r][25 + k]); rec.d[k] += x; sSrc += x; }
        rec.cl += num(v[r][42]); rec.co += num(v[r][45]); rec.cp += num(v[r][46]); rec.cq += num(v[r][47]);
        if (!rec.reg) rec.reg = s(v[r][50]);
        used++;
      }
      const cnt = agg.size;
      if (cnt > BLK_LAST - BLK_FIRST + 1) throw new Error('28일 계획 ALC 수(' + cnt + ')가 영역보다 많습니다.');
      wsPlan.getRange(BLK_FIRST, 2, BLK_LAST - BLK_FIRST + 1, 2).clearContent();
      const rngV = wsPlan.getRange(BLK_FIRST, 73, BLK_LAST - BLK_FIRST + 1, 25);   // BU..CS
      const fV = rngV.getFormulas();
      const grid = fV.map(row => row.map(fx => isFormula(fx) ? fx : ''));
      const gB = [], gC = []; let sDst = 0, i = 0;
      agg.forEach((rec, alc) => {
        gB.push(['=LEFT(C' + (BLK_FIRST + i) + ',1)']); gC.push([safe(alc)]);
        for (let k = 0; k < 16; k++) { grid[i][k] = rec.d[k] !== 0 ? rec.d[k] : ''; sDst += rec.d[k]; }
        grid[i][17] = rec.cl || ''; grid[i][20] = rec.co || ''; grid[i][21] = rec.cp || ''; grid[i][22] = rec.cq || '';
        grid[i][24] = safe(rec.reg);
        i++;
      });
      if (cnt > 0) { wsPlan.getRange(BLK_FIRST, 2, cnt, 1).setFormulas(gB); wsPlan.getRange(BLK_FIRST, 3, cnt, 1).setValues(gC); }
      rngV.setValues(grid);
      say('2) 28일 계획: ALC ' + cnt + ' 개 → 고객사계획 ' + BLK_FIRST + '~' + (BLK_FIRST + cnt - 1) + ' 행');
      say('   사용 ' + used + ' 줄 / 다른 Code Serial이라 제외 ' + skip + ' 줄 (1열=120, 2·3열=122, 차종 합산)');
      say('   대조: D12~D27 합계 원본(사용 줄) ' + fmt(sSrc) + ' / 결과 ' + fmt(sDst) + ' → ' + same(sSrc, sDst));
    }

    // ===== 3) 금일재고 → 재고현황 E:H =====
    {
      const dv = readRange(wsDay, 1, 1, 300, 28), rows = dataRows(dv);
      const sv = readRange(wsStock, 1, 1, 300, 3);
      const rng = wsStock.getRange(1, 5, 300, 4), sf = rng.getFormulas(), cur = rng.getValues();
      const grid = sf.map((row, r) => row.map((fx, c) => isFormula(fx) ? fx : cur[r][c]));
      let ok = 0, mis = 0, fx = 0, sSrc = 0;
      rows.forEach(r => {
        const cD = s(dv[r - 1][2]), cS = s((sv[r - 1] || [])[2]);
        if (cD !== cS) { mis++; say('   확인 필요: ' + r + ' 행 품목코드 다름 (일일재고 ' + cD + ' / 재고현황 ' + cS + ') → 옮기지 않음'); return; }
        for (let c = 0; c < 4; c++) {
          if (isFormula(sf[r - 1][c])) { fx++; continue; }
          const val = dv[r - 1][24 + c]; grid[r - 1][c] = (val === null ? '' : val); sSrc += num(val);
        }
        ok++;
      });
      rng.setValues(grid);
      ws1.getRange('F1').setValue(dayDate);
      if (!CONFIG.KEEP_DATES) {
        const hol = CONFIG.HOLIDAYS.map(toDate).filter(d => d).map(d => 'DATE(' + d.getFullYear() + ',' + (d.getMonth() + 1) + ',' + d.getDate() + ')');
        let nFix = 0;
        for (let c = 14; c <= 44; c += 3) {
          const cell = ws1.getRange(2, c), want = '=WORKDAY(' + colName(c - 3) + '2,1' + (hol.length ? ',{' + hol.join(',') + '}' : '') + ')';
          if (isFormula(cell.getFormula()) && cell.getFormula() !== want) { cell.setFormula(want); nFix++; }
        }
        if (nFix) say('   1열 2행 날짜 수식 ' + nFix + ' 개를 근무일 기준(WORKDAY)으로 바꿈 → 토·일·고객사 휴일(' + CONFIG.HOLIDAYS.join(', ') + ') 제외');
      }
      SpreadsheetApp.flush();
      const chk = wsStock.getRange(1, 5, 300, 4).getValues(); let sDst = 0;
      rows.forEach(r => { if (s(dv[r - 1][2]) === s((sv[r - 1] || [])[2])) for (let c = 0; c < 4; c++) if (!isFormula(sf[r - 1][c])) sDst += num(chk[r - 1][c]); });
      say('3) 재고: [' + wsDay.getName() + '] 금일재고 → 재고현황  옮긴 행 ' + ok + ' / 코드 달라 건너뛴 행 ' + mis);
      say('   대조: 금일재고 합계 ' + fmt(sSrc) + ' / 재고현황 합계 ' + fmt(sDst) + ' → ' + same(sSrc, sDst));
      if (fx) say('   확인 필요: 재고현황에 수식이 있어 건드리지 않은 칸 ' + fx + ' 개');
      say('   기준일: 1열 F1 = ' + ymd(dayDate));
    }

    // ===== 3-2) 입고 예정 → 1·2·3열 '생산' 칸 =====
    if (planned.length) fillPlanned(gapSS, planned);
    SpreadsheetApp.flush();

    // 날짜 점검
    {
      const hdr = ws1.getRange(2, 1, 1, 46).getValues()[0], wk = [];
      for (let c = 11; c <= 44; c += 3) { const d = hdr[c - 1]; if (d instanceof Date && (d.getDay() === 0 || d.getDay() === 6)) wk.push(colName(c) + '2=' + Utilities.formatDate(d, TZ, 'MM/dd E')); }
      say(wk.length ? '   확인 필요: 1열 D0~D11 날짜 중 주말 → ' + wk.join(', ') : '   1열 D0~D11 날짜에 주말 없음');
    }

    // ===== 4) 음영 + 소요량요약 =====
    shadeAndSummary(gapSS, dayDate);

    // ===== 5) 발주제안 (일평균 소요·안전재고·권장 발주일·필요수량) =====
    orderProposal(gapSS, dailySS, dayDate, today);

    say('■ 완료: ' + gCopy.getUrl());
  } catch (e) {
    say('■ 오류: ' + e.message);
    console.error(e.stack);
  } finally {
    writeLog(gapSS);
  }
}

// --------------------------------------------------------------------------
// 0) 입력 폴더의 '입고', '출하일지' 구글 시트 읽기
//    칸: 일자 | ALC CODE | 구분(1/C·1/B·2/C·2/B·3/C·3/B) | LH | RH | 상태(입고: 입고완료/예정)
// --------------------------------------------------------------------------
function readInputs() {
  const tx = [];
  if (!CONFIG.INPUT_FOLDER_ID) return tx;
  const folder = DriveApp.getFolderById(CONFIG.INPUT_FOLDER_ID);
  [{ f: '입고', kind: '입고' }, { f: '출하일지', kind: '출고' }].forEach(spec => {
    const it = folder.getFilesByName(spec.f); if (!it.hasNext()) return;
    const file = it.next(); if (file.getMimeType() !== MimeType.GOOGLE_SHEETS) { say('   확인 필요: ' + spec.f + ' 는 구글 시트가 아님 → 건너뜀'); return; }
    const v = SpreadsheetApp.openById(file.getId()).getSheets()[0].getDataRange().getValues();
    let nIn = 0;
    for (let r = 1; r < v.length; r++) {
      const alc = s(v[r][1]); if (!alc) continue;
      const dt = toDate(v[r][0]);
      let g = s(v[r][2]).toUpperCase().replace(/\s/g, ''); const m = g.match(/^([123])\/?([CB])$/); g = m ? m[1] + '/' + m[2] : '';
      let kind = spec.kind;
      if (kind === '입고') { const st = s(v[r][5]); kind = st.indexOf('예정') >= 0 ? '예정' : st.indexOf('완료') >= 0 ? '입고' : '?'; }
      const bad = []; if (!dt) bad.push('일자'); if (!g) bad.push('구분(1/C·1/B·2/C·2/B·3/C·3/B)'); if (kind === '?') bad.push('상태(입고완료/예정)');
      if (bad.length) { say('   확인 필요: ' + spec.f + ' ' + (r + 1) + ' 행 (' + alc + ') - ' + bad.join(', ') + ' 불명확 → 반영 안 함'); continue; }
      tx.push({ date: dt, alc: alc, g: g, lh: num(v[r][3]), rh: num(v[r][4]), kind: kind, src: spec.f + ' ' + (r + 1) + ' 행' });
      nIn++;
    }
    say('0) ' + spec.f + ': ' + nIn + ' 줄 읽음');
  });
  return tx;
}

// 일일재고 사본에 날짜 시트 만들고(시작재고 = 전날 금일재고) 입고·출고 입력
function fillDailySheet(ss, d, list, today) {
  const nm = Utilities.formatDate(d, TZ, 'MM-dd');
  let ws = ss.getSheetByName(nm), prev = null, prevD = null;
  ss.getSheets().forEach(w => { const n = w.getName(); if (n !== nm && /^\d\d-\d\d$/.test(n)) { const wd = sheetDate(n, today); if (wd < d && (!prevD || wd > prevD)) { prev = w; prevD = wd; } } });
  if (!ws) {
    if (!prev) throw new Error(nm + ' 시트를 만들 이전 날짜 시트가 없습니다.');
    const pv = readRange(prev, 1, 1, 300, 28), rows = dataRows(pv);
    ws = prev.copyTo(ss).setName(nm); ss.setActiveSheet(ws); ss.moveActiveSheet(1);
    const rng = ws.getRange(1, 9, 300, 16), f = rng.getFormulas(), cur = rng.getValues();   // I..X
    const grid = f.map((row, r) => row.map((fx, c) => isFormula(fx) ? fx : cur[r][c]));
    let s1 = 0;
    rows.forEach(r => {
      for (let c = 0; c < 4; c++) { if (!isFormula(f[r - 1][c])) grid[r - 1][c] = pv[r - 1][24 + c] === null ? '' : pv[r - 1][24 + c]; s1 += num(pv[r - 1][24 + c]); }
      for (let c = 4; c < 16; c++) if (!isFormula(f[r - 1][c])) grid[r - 1][c] = '';
    });
    rng.setValues(grid); SpreadsheetApp.flush();
    const chk = ws.getRange(1, 9, 300, 4).getValues(); let s2 = 0;
    rows.forEach(r => { for (let c = 0; c < 4; c++) s2 += num(chk[r - 1][c]); });
    say('0) 일일재고 새 시트 [' + nm + '] ← [' + prev.getName() + ']: 시작재고 = 전날 금일재고 (' + rows.length + '행, 합계 ' + fmt(s1) + ' / ' + fmt(s2) + ' → ' + same(s1, s2) + ')');
  } else {
    say('0) 일일재고 [' + nm + '] 시트가 이미 있어 그 시트에 입력합니다 (입력한 칸만 덮어씀)');
    ss.getSheets().forEach(w => { if (/^\d\d-\d\d$/.test(w.getName()) && sheetDate(w.getName(), today) > d) say('   확인 필요: 이후 날짜 시트 [' + w.getName() + ']가 있습니다. 그 시트의 시작재고는 자동으로 바뀌지 않습니다.'); });
  }
  // 행 찾기: 블록(1·2·3열)별 품목코드(C) + 공용 ALC(AE~AJ)
  const v = readRange(ws, 1, 1, 300, 36), maps = {}; let blk = 0, inb = false;
  const rowBlk = {};
  for (let r = 0; r < v.length; r++) {
    const a = s(v[r][0]).toUpperCase(), c3 = s(v[r][2]);
    if (c3 === '품목코드') { blk++; maps[blk] = {}; inb = true; r++; continue; }
    if (a.indexOf('TOTAL') >= 0) { inb = false; continue; }
    if (inb && c3 && !(c3 in maps[blk])) { maps[blk][c3] = [r + 1, '']; rowBlk[r + 1] = blk; }
  }
  Object.keys(rowBlk).forEach(rr => {
    const r = +rr, b = rowBlk[r];
    for (let c = 30; c <= 35; c++) { const cc = s(v[r - 1][c]); if (cc && !(cc in maps[b])) maps[b][cc] = [r, s(v[r - 1][2])]; }
  });
  const rng = ws.getRange(1, 1, 300, 24), f = rng.getFormulas();
  const sum = {}; let sIn = 0, sOut = 0;
  list.forEach(t => {
    const b = +t.g.charAt(0);
    if (!maps[b] || !(t.alc in maps[b])) { say('   확인 필요: ' + t.src + ' ' + t.alc + ' (' + t.g + ') - ' + b + ' 열 일일재고에 없는 품목코드 → 반영 안 함'); return; }
    const hit = maps[b][t.alc], row = hit[0];
    if (hit[1]) say('   참고: ' + t.alc + ' 는 공용코드 → 대표 품목 ' + hit[1] + ' (' + row + ' 행)에 반영');
    const base = (t.kind === '출고' ? 17 : 13) + (t.g.slice(-1) === 'B' ? 2 : 0);   // M=13 입고, Q=17 출고
    [[0, t.lh], [1, t.rh]].forEach(sd => { if (!sd[1]) return; const k = row + ',' + (base + sd[0]); sum[k] = (sum[k] || 0) + sd[1]; sIn += sd[1]; });
  });
  Object.keys(sum).forEach(k => {
    const [r, c] = k.split(',').map(Number), old = f[r - 1][c - 1];
    if (isFormula(old)) { say('   확인 필요: [' + nm + '] ' + colName(c) + r + ' 칸은 수식이라 입력하지 않음'); return; }
    const cell = ws.getRange(r, c), ov = cell.getValue();
    if (num(ov) !== 0 && num(ov) !== sum[k]) say('   참고: [' + nm + '] ' + colName(c) + r + ' 기존 ' + ov + ' → ' + sum[k] + ' 로 덮어씀');
    cell.setValue(sum[k]); sOut += sum[k];
  });
  say('0) [' + nm + '] 입고·출고 입력: 파일 수량 ' + fmt(sIn) + ' / 입력한 수량 ' + fmt(sOut) + ' → ' + (sIn === sOut ? '일치' : '차이 있음 - 위 확인 필요 참고'));
}

// 입고 예정 → 1·2·3열 그 날짜의 '생산' 칸
function fillPlanned(ss, planned) {
  let sIn = 0, sOut = 0;
  planned.forEach(t => {
    const sh = sheetOf(ss, t.g.charAt(0) + '열'); sIn += t.lh + t.rh;
    const hv = readRange(sh, 1, 1, 3, 116); let col = 0;
    for (let c = 11; c <= hv[0].length; c++) {
      const h = s(hv[2][c - 1]), d = hv[1][c - 1];
      if ((h === '생산' || h === '셍신') && d instanceof Date && ymd(d) === ymd(t.date)) { col = c; break; }
    }
    if (!col) { say('   확인 필요: ' + t.src + ' ' + t.alc + ' 입고예정일 ' + Utilities.formatDate(t.date, TZ, 'MM/dd') + '이 ' + sh.getName() + ' 날짜 칸에 없음 → 반영 안 함'); return; }
    const lr = sh.getLastRow(), gv = sh.getRange(1, 1, lr, 7).getValues();
    let start = 0; for (let r = 4; r <= lr; r++) if (s(gv[r - 1][3]) === t.alc) { start = r; break; }
    if (!start) { say('   확인 필요: ' + t.src + ' ' + t.alc + ' - ' + sh.getName() + ' 시트에 없는 ALC → 반영 안 함'); return; }
    [['LH', t.lh], ['RH', t.rh]].forEach(sd => {
      if (!sd[1]) return;
      let row = 0;
      for (let r = start; r <= Math.min(lr, start + 12); r++) {
        if (r > start && s(gv[r - 1][3])) break;
        if (s(gv[r - 1][5]) === t.g && s(gv[r - 1][6]) === sd[0]) { row = r; break; }
      }
      if (!row) { say('   확인 필요: ' + t.alc + ' ' + t.g + ' ' + sd[0] + ' 행을 ' + sh.getName() + '에서 찾지 못함'); return; }
      const cell = sh.getRange(row, col);
      if (isFormula(cell.getFormula())) { say('   확인 필요: ' + sh.getName() + ' ' + colName(col) + row + ' 칸은 수식이라 입력하지 않음'); return; }
      const old = cell.getValue();
      if (num(old) !== 0 && num(old) !== sd[1]) say('   참고: ' + sh.getName() + ' ' + colName(col) + row + ' 기존 ' + old + ' → ' + sd[1] + ' 로 덮어씀');
      cell.setValue(sd[1]); sOut += sd[1];
    });
  });
  say("3-2) 입고 예정 → '생산' 칸: 파일 수량 " + fmt(sIn) + ' / 입력한 수량 ' + fmt(sOut) + ' → ' + (sIn === sOut ? '일치' : '차이 있음 - 위 확인 필요 참고'));
}

// 과부족 마이너스 음영 + 소요량요약 시트
function shadeAndSummary(ss, dayDate) {
  const sum = [];
  ['1열', '2열', '3열'].forEach(name => {
    const ws = sheetOf(ss, name), lastR = ws.getLastRow();
    const vals = readRange(ws, 1, 1, lastR, 330);
    const gapCols = []; for (let c = 11; c <= 120 && c <= vals[0].length; c++) if (s(vals[2][c - 1]) === '과부족') gapCols.push(c);
    const done = ws.getDeveloperMetadata().some(m => m.getKey() === '자동화_음영');
    if (!done && gapCols.length) {
      const rule = SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0)
        .setBackground('#FFC7CE').setFontColor('#9C0006').setBold(true)
        .setRanges(gapCols.map(c => ws.getRange(4, c, lastR - 3, 1))).build();
      ws.setConditionalFormatRules([rule].concat(ws.getConditionalFormatRules()));   // 맨 앞(우선)
      ws.addDeveloperMetadata('자동화_음영', 'TRUE');
      say('4) ' + name + ' : 과부족 마이너스 빨간 음영 규칙 추가 (' + gapCols.length + '개 열, ' + colName(gapCols[0]) + '~' + colName(gapCols[gapCols.length - 1]) + ')');
    }
    let monthCol = 0; for (let c = 1; c <= vals[0].length; c++) if (s(vals[1][c - 1]).indexOf('월간소요') >= 0) { monthCol = c; break; }
    let alc = '', spec = '';
    for (let r = 4; r <= lastR; r++) {
      const row = vals[r - 1], part = s(row[7]);
      if (!part || part === 'NO.') continue;
      if (s(row[3])) { alc = s(row[3]); spec = s(row[4]); }
      const stock = num(row[9]), d0 = num(row[11]);
      let wk = 0; for (let i = 0; i <= 4; i++) wk += num(row[11 + i * 3]);
      let tot = 0; for (let i = 0; i <= 11; i++) tot += num(row[11 + i * 3]);
      const mo = monthCol ? num(row[monthCol - 1]) : '';
      let fDate = '', fVal = '';
      for (const c of gapCols) { const x = row[c - 1]; if (typeof x === 'number' && x < 0) { fVal = x; const hd = vals[1][c - 3]; if (hd instanceof Date) fDate = hd; break; } }
      const days = wk > 0 ? Math.round(stock / (wk / 5) * 10) / 10 : '';
      sum.push([name, safe(alc), safe(spec), safe(s(row[5])), s(row[6]), safe(part), stock, d0, wk, tot, mo, days, fDate, fVal]);
    }
  });
  let out = ss.getSheetByName('소요량요약'); if (!out) out = ss.insertSheet('소요량요약', ss.getNumSheets());
  out.clear(); out.getRange('A1').setValue('소요량 요약 (기준일 ' + ymd(dayDate) + ', 작성 ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm') + ')  ※ 발주 판단은 담당자가 합니다').setFontWeight('bold');
  const head = ['열', 'ALC CODE', '사양', '구분', 'LH/RH', 'PART', '현재 재고', '일간 소요(D0)', '주간 소요(D0~D4)', 'D0~D11 계획 합', '월간 소요(기존 파일)', '재고÷일평균(일)', '첫 부족 예상일', '그날 과부족'];
  out.getRange(2, 1, 1, 14).setValues([head]).setFontWeight('bold').setBackground('#D9E1F2');
  if (sum.length) {
    out.getRange(3, 1, sum.length, 14).setValues(sum);
    out.getRange(3, 13, sum.length, 1).setNumberFormat('mm/dd(ddd)');
    const bg = sum.map(r => new Array(14).fill(r[13] !== '' ? '#FFC7CE' : null));
    out.getRange(3, 1, sum.length, 14).setBackgrounds(bg);
    if (out.getFilter()) out.getFilter().remove();
    out.getRange(2, 1, sum.length + 1, 14).createFilter();
  }
  out.autoResizeColumns(1, 14); out.setColumnWidth(3, 280);
  say('4) 소요량요약: ' + sum.length + '개 품번 / 부족 예상 ' + sum.filter(r => r[13] !== '').length + ' 개 (빨간 행)');
  say("   일간 = D0 계획, 주간 = D0~D4 계획 합(5근무일), 월간 = 기존 '월간소요' 열");
}

// --------------------------------------------------------------------------
// 5) 발주제안
//   일평균 소요 = 최근 N개 일일재고 시트(기준일 이하)의 출고 합 ÷ N  (열·품목코드·C/B·LH/RH 별)
//   안전재고    = 일평균 × 안전재고일수
//   최저 잔량   = 과부족 D0~D11 중 가장 작은 값,  첫 부족일 = 처음 마이너스가 되는 날짜
//   권장 발주일 = 첫 부족일 − 리드타임(작업일, 토·일·고객사 휴일 제외)
//   발주 필요수량 = 안전재고 − 최저 잔량 (최소발주량 단위 올림)
//   상태: 긴급(부족 + 권장 발주일이 기준일 이전·당일) / 발주필요(부족) / 검토(부족은 없지만 안전재고 미만) / 정상
// --------------------------------------------------------------------------
function addWorkdays(d, n, holSet) {
  const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); const step = n < 0 ? -1 : 1; let left = Math.abs(n);
  while (left > 0) { x.setDate(x.getDate() + step); if (x.getDay() !== 0 && x.getDay() !== 6 && !holSet.has(ymd(x))) left--; }
  return x;
}

function readOrderRules() {
  const rules = {};
  if (!CONFIG.INPUT_FOLDER_ID) return rules;
  const it = DriveApp.getFolderById(CONFIG.INPUT_FOLDER_ID).getFilesByName('발주기준');
  if (!it.hasNext()) return rules;
  const v = SpreadsheetApp.openById(it.next().getId()).getSheets()[0].getDataRange().getValues();
  for (let r = 1; r < v.length; r++) {
    const p = s(v[r][0]); if (!p) continue;
    rules[p] = { lt: v[r][1] === '' ? null : num(v[r][1]), sd: v[r][2] === '' ? null : num(v[r][2]), moq: v[r][3] === '' ? null : num(v[r][3]) };
  }
  say('5) 발주기준: 품번별 기준 ' + Object.keys(rules).length + ' 개 적용');
  return rules;
}

function orderProposal(gapSS, dailySS, dayDate, today) {
  const holSet = new Set(CONFIG.HOLIDAYS.map(toDate).filter(d => d).map(ymd));
  const rules = readOrderRules();

  // 최근 N개 일일재고 시트의 출고 합
  const sheets = dailySS.getSheets().filter(w => /^\d\d-\d\d$/.test(w.getName()))
    .map(w => ({ w: w, d: sheetDate(w.getName(), today) })).filter(o => o.d <= dayDate)
    .sort((a, b) => b.d - a.d).slice(0, CONFIG.AVG_DAYS);
  const N = sheets.length;
  const outSum = {};   // key: 열|품목코드|C/B|LH/RH  (일일재고 자기 행의 Q~T 출고)
  const alias = {};    // 공용 ALC(AE~AJ) → 대표 품목코드 (자기 행이 없는 코드만)
  sheets.forEach(o => {
    const v = readRange(o.w, 1, 1, 300, 36); let blk = 0, inb = false; const rowsBy = [];
    for (let r = 0; r < v.length; r++) {
      const a = s(v[r][0]).toUpperCase(), c3 = s(v[r][2]);
      if (c3 === '품목코드') { blk++; inb = true; r++; continue; }
      if (a.indexOf('TOTAL') >= 0) { inb = false; continue; }
      if (inb && c3) rowsBy.push([r, blk]);
    }
    rowsBy.forEach(([r, b]) => {
      const main = s(v[r][2]);
      [['C', 'LH', 16], ['C', 'RH', 17], ['B', 'LH', 18], ['B', 'RH', 19]].forEach(([cb, side, ci]) => {   // Q,R,S,T
        const k = b + '|' + main + '|' + cb + '|' + side; outSum[k] = (outSum[k] || 0) + num(v[r][ci]);
      });
      for (let c = 30; c <= 35; c++) { const cc = s(v[r][c]); if (cc && cc !== main) alias[b + '|' + cc] = main; }
    });
  });
  const getOut = (b, code, cb, side) => {
    let k = b + '|' + code + '|' + cb + '|' + side;
    if (k in outSum) return outSum[k];
    const m = alias[b + '|' + code]; if (m) { k = b + '|' + m + '|' + cb + '|' + side; if (k in outSum) return outSum[k]; }
    return null;
  };
  say('5) 일평균 소요: 최근 ' + N + '개 일일재고 시트(' + (N ? sheets[N - 1].w.getName() + '~' + sheets[0].w.getName() : '-') + ') 출고 합 ÷ ' + N);
  if (N < CONFIG.AVG_DAYS) say('   확인 필요: 일일재고 시트가 ' + N + '개뿐이라 ' + CONFIG.AVG_DAYS + '일 평균 대신 ' + N + '일 평균');

  const rows = [], prio = { '긴급': 0, '발주필요': 1, '검토': 2, '정상': 3 };
  let noAvg = 0, tot = 0;
  const helper = gapSS.getSheetByName('자동_기준값') || gapSS.insertSheet('자동_기준값', gapSS.getNumSheets());
  helper.clear(); helper.getRange('A1:C1').setValues([['1열 안전재고(행 번호 = 1열 행)', '2열 안전재고', '3열 안전재고']]);
  ['1열', '2열', '3열'].forEach((name, si) => {
    const ws = sheetOf(gapSS, name), lastR = ws.getLastRow();
    const vals = readRange(ws, 1, 1, lastR, 46);
    const gapCols = []; for (let c = 13; c <= 46 && c <= vals[0].length; c += 3) if (s(vals[2][c - 1]) === '과부족') gapCols.push(c);
    const b = si + 1, safeCol = new Array(lastR).fill(['']).map(() => ['']);
    let alc = '';
    for (let r = 4; r <= lastR; r++) {
      const row = vals[r - 1], part = s(row[7]);
      if (!part || part === 'NO.') continue;
      if (s(row[3])) alc = s(row[3]);
      const g = s(row[5]).toUpperCase().replace(/\s/g, ''), side = s(row[6]).toUpperCase();
      const cb = g.slice(-1); if (!(cb === 'C' || cb === 'B') || !(side === 'LH' || side === 'RH')) continue;
      tot++;
      const rule = rules[part] || {};
      const lt = rule.lt != null ? rule.lt : CONFIG.LEAD_TIME, sd = rule.sd != null ? rule.sd : CONFIG.SAFETY_DAYS, moq = Math.max(1, rule.moq != null ? rule.moq : CONFIG.MOQ);
      const o = N ? getOut(b, alc, cb, side) : null;
      if (o === null) noAvg++;
      const avg = o === null ? 0 : o / N, safety = Math.ceil(avg * sd);
      let minRem = null, firstShort = null;
      gapCols.forEach(c => {
        const x = row[c - 1]; if (typeof x !== 'number') return;
        if (minRem === null || x < minRem) minRem = x;
        if (!firstShort && x < 0 && vals[1][c - 3] instanceof Date) firstShort = vals[1][c - 3];
      });
      if (minRem === null) continue;
      safeCol[r - 1] = [safety];
      let orderDate = '', need = 0, st = '정상';
      if (minRem < safety) need = Math.ceil((safety - minRem) / moq) * moq;
      if (firstShort) {
        orderDate = addWorkdays(firstShort, -lt, holSet);
        st = orderDate <= dayDate ? '긴급' : '발주필요';
      } else if (minRem < safety) st = '검토';
      rows.push([st, name, safe(alc), safe(g), side, safe(part), num(row[9]), Math.round(avg * 10) / 10, safety, minRem, firstShort || '', orderDate, need || '', lt, sd, moq, o === null ? '출고 기록 없음(일평균 0)' : '']);
    }
    helper.getRange(1, si + 1).setValue(name + ' 안전재고');
    if (lastR > 1) helper.getRange(2, si + 1, lastR - 1, 1).setValues(safeCol.slice(1));
    // 노란 음영: 0 이상이지만 안전재고 미만 (과부족 D0~D11 칸)
    const L = colName(si + 1);
    const yRules = gapCols.map(c => {
      const a = colName(c) + '4';
      return SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=AND(ISNUMBER(' + a + '),' + a + '>=0,' + a + '<N(INDIRECT("\'자동_기준값\'!' + L + '"&ROW())))')
        .setBackground('#FFEB9C').setFontColor('#9C5700').setRanges([ws.getRange(4, c, lastR - 3, 1)]).build();
    });
    if (!ws.getDeveloperMetadata().some(m => m.getKey() === '자동화_노랑')) {
      const cur = ws.getConditionalFormatRules();
      // 빨간(마이너스) 규칙 뒤, 기존 규칙 앞에 넣음
      ws.setConditionalFormatRules(cur.slice(0, 1).concat(yRules, cur.slice(1)));
      ws.addDeveloperMetadata('자동화_노랑', 'TRUE');
    }
  });
  helper.hideSheet();

  rows.sort((a, b) => prio[a[0]] - prio[b[0]] || (a[11] || 9e15) - (b[11] || 9e15));
  let out = gapSS.getSheetByName('자동_발주제안'); if (!out) out = gapSS.insertSheet('자동_발주제안', 0);
  out.clear();
  out.getRange('A1').setValue('발주 제안 (기준일 ' + ymd(dayDate) + ')  ※ 참고용 - 최종 발주는 담당자가 판단합니다. 일평균 = 최근 ' + N + '일 출고 ÷ ' + N
    + ', 안전재고 ' + CONFIG.SAFETY_DAYS + '일 치, 리드타임 ' + CONFIG.LEAD_TIME + '작업일, 최소발주량 ' + CONFIG.MOQ + ' (품번별 발주기준 우선)').setFontWeight('bold');
  const head = ['상태', '열', 'ALC CODE', '구분', 'LH/RH', 'PART', '현재 재고', '일평균 소요', '안전재고', '최저 잔량(D0~D11)', '첫 부족일', '권장 발주일', '발주 필요수량', '리드타임', '안전재고일수', '최소발주량', '확인'];
  out.getRange(2, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#D9E1F2');
  if (rows.length) {
    out.getRange(3, 1, rows.length, head.length).setValues(rows);
    out.getRange(3, 11, rows.length, 2).setNumberFormat('mm/dd(ddd)');
    const color = { '긴급': '#FF9999', '발주필요': '#FFC7CE', '검토': '#FFEB9C', '정상': null };
    out.getRange(3, 1, rows.length, head.length).setBackgrounds(rows.map(r => new Array(head.length).fill(color[r[0]])));
    if (out.getFilter()) out.getFilter().remove();
    out.getRange(2, 1, rows.length + 1, head.length).createFilter();
  }
  out.setFrozenRows(2); out.autoResizeColumns(1, head.length);
  const cnt = k => rows.filter(r => r[0] === k).length;
  const needSum = rows.reduce((a, r) => a + num(r[12]), 0);
  say('5) 발주제안: 긴급 ' + cnt('긴급') + ' / 발주필요 ' + cnt('발주필요') + ' / 검토 ' + cnt('검토') + ' / 정상 ' + cnt('정상') + '  (합계 ' + rows.length + ' = 대상 행 ' + tot + ' → ' + (rows.length === tot ? '일치' : '차이 ' + (tot - rows.length) + '행: 과부족 숫자 없음') + ')');
  say('   발주 필요수량 합계 ' + fmt(needSum) + ' EA,  노란 음영 = 0 이상이지만 안전재고 미만');
  if (noAvg) say('   확인 필요: 일일재고에서 출고 기록을 못 찾은 행 ' + noAvg + ' 개 → 일평균 0 (안전재고 0)으로 계산');
}

// 작업기록: 결과 파일 + (이 스크립트가 붙은 시트가 있으면) 그 시트에도
function writeLog(gapSS) {
  const name = '작업기록_' + Utilities.formatDate(new Date(), TZ, 'HHmmss');
  const write = ss => {
    const sh = ss.insertSheet(name, ss.getNumSheets());
    sh.getRange(1, 1, LOG.length, 1).setValues(LOG.map(m => [m]));
    sh.setColumnWidth(1, 900);
    LOG.forEach((m, i) => { if (/확인 필요|불일치|오류/.test(m)) sh.getRange(i + 1, 1).setFontColor('#C00000'); });
  };
  try { if (gapSS) write(gapSS); } catch (e) { console.error(e); }
  try { const act = SpreadsheetApp.getActiveSpreadsheet(); if (act) write(act); } catch (e) { /* 단독 실행이면 무시 */ }
}
