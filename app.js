// Throwaway spike for owlfolio. Answers coolbress/owlfolio#4. Not product code.
'use strict';
const SCOPE = 'https://www.googleapis.com/auth/drive.file';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const GSHEET = 'application/vnd.google-apps.spreadsheet';
const $ = (id) => document.getElementById(id);
const store = {
  get: (k, d = null) => { try { return JSON.parse(localStorage.getItem('spike.' + k)) ?? d; } catch { return d; } },
  set: (k, v) => localStorage.setItem('spike.' + k, JSON.stringify(v)),
};

// ---------------------------------------------------------------- log
function log(msg, ok) {
  const t = new Date().toLocaleString('sv-SE');
  const mark = ok === true ? '✓ ' : ok === false ? '✗ ' : '  ';
  const lines = store.get('log', []);
  lines.push(`${t} ${mark}${msg}`);
  store.set('log', lines.slice(-1200));
  render();
}
function render() {
  $('log').innerHTML = store.get('log', []).map((l) => {
    const cls = l.includes('✓ ') ? 'ok' : l.includes('✗ ') ? 'bad' : '';
    return `<div class="${cls}">${l.replace(/</g, '&lt;')}</div>`;
  }).join('');
}
const ago = (ms) => ms < 0 ? '-' : ms < 120000 ? `${Math.round(ms / 1000)}초` : ms < 7200000 ? `${Math.round(ms / 60000)}분` : `${(ms / 3600000).toFixed(1)}시간`;

// ---------------------------------------------------------------- token
let client = null;
let pending = null;
function token() {
  const t = store.get('token');
  return t && t.exp > Date.now() + 30000 ? t.value : null;
}
function initClient() {
  const cid = store.get('cid');
  if (!cid) { log('클라이언트 ID 를 먼저 저장하세요', false); return false; }
  if (!window.google?.accounts?.oauth2) { log('구글 로그인 스크립트가 아직 안 불렸습니다. 잠시 뒤 다시', false); return false; }
  if (client) return true;
  client = google.accounts.oauth2.initTokenClient({
    client_id: cid,
    scope: SCOPE,
    callback: (r) => {
      if (r.error) { log(`토큰 실패: ${r.error} ${r.error_description || ''}`, false); pending?.reject(r); pending = null; return; }
      const granted = google.accounts.oauth2.hasGrantedAllScopes(r, SCOPE);
      store.set('token', { value: r.access_token, exp: Date.now() + r.expires_in * 1000, at: Date.now() });
      log(`토큰 받음 (${pending?.how || '?'}), ${Math.round(r.expires_in / 60)}분 유효, drive.file 허용: ${granted}, 받는 데 ${Date.now() - (pending?.t0 || Date.now())}ms`, granted);
      pending?.resolve(r.access_token); pending = null;
    },
    error_callback: (e) => { log(`토큰 창 오류 (${pending?.how || '?'}): ${e.type} ${e.message || ''}`, false); pending?.reject(e); pending = null; },
  });
  return true;
}
function ask(how, prompt) {
  if (!initClient()) return Promise.reject(new Error('no client'));
  return new Promise((resolve, reject) => {
    pending = { resolve, reject, how, t0: Date.now() };
    client.requestAccessToken(prompt === undefined ? {} : { prompt });
  });
}
async function need() {
  if (token()) return token();
  if (store.get('modeB')) throw new Error('토큰이 끝났습니다. "B: 로그인" 이나 "B: 조용히 다시 받기" 를 누르세요');
  return ask('필요해서 자동으로', '');
}

// ---------------------------------------------------------------- Google APIs
async function api(url, opts = {}) {
  const t = await need();
  for (let attempt = 0; ; attempt++) {
    const r = await fetch(url, { ...opts, headers: { Authorization: `Bearer ${t}`, ...(opts.headers || {}) } });
    const body = await r.text();
    if (r.status === 429 && attempt < 3) {
      log('429: 분당 읽기 한도에 걸림, 30초 쉬고 다시', false);
      await new Promise((res) => setTimeout(res, 30000));
      continue;
    }
    if (!r.ok) { const err = new Error(`${r.status} ${body.slice(0, 160)}`); err.body = body; throw err; }  // test 10 reads the whole message from err.body
    return body ? JSON.parse(body) : {};
  }
}
const SHEETS = 'https://sheets.googleapis.com/v4/spreadsheets/';

async function upload(file, label) {
  const blob = await (await fetch(file, { cache: 'no-store' })).blob();
  const meta = { name: `owlfolio spike ${label} ${new Date().toISOString().slice(0, 16)}`, mimeType: GSHEET, appProperties: { owlfolio: 'spike', kind: label } };
  const b = 'spike' + Math.random().toString(36).slice(2);
  const body = new Blob([
    `--${b}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${JSON.stringify(meta)}\r\n`,
    `--${b}\r\nContent-Type: ${XLSX}\r\n\r\n`, blob, `\r\n--${b}--`]);
  const t0 = Date.now();
  const f = await api('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,mimeType',
    { method: 'POST', headers: { 'Content-Type': `multipart/related; boundary=${b}` }, body });
  log(`xlsx 올려 바꾸기 (${label}): ${f.mimeType === GSHEET ? '시트가 됨' : f.mimeType}, ${Date.now() - t0}ms`, f.mimeType === GSHEET);
  return f.id;
}
async function setZone(id) {
  const timeZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
  const locale = (navigator.language || 'en-US').replace('-', '_');
  try {
    await api(SHEETS + id + ':batchUpdate', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ requests: [{ updateSpreadsheetProperties: { properties: { timeZone, locale }, fields: 'timeZone,locale' } }] }) });
    const p = await api(SHEETS + id + '?fields=properties(timeZone,locale),namedRanges(name)');
    log(`시간대·지역: ${p.properties.timeZone}, ${p.properties.locale} (원한 것 ${timeZone}, ${locale})`, p.properties.timeZone === timeZone);
    const names = (p.namedRanges || []).map((n) => n.name);
    log(`named range ${names.length}개 남음: ${names.join(', ')}`, names.length > 0);
  } catch (e) { log(`시간대·named range 확인 실패: ${e.message}`, false); }
}
async function readNames(id, names) {
  const q = names.map((n) => 'ranges=' + encodeURIComponent(n)).join('&');
  const r = await api(`${SHEETS}${id}/values:batchGet?${q}&valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=FORMATTED_STRING`);
  const out = {};
  r.valueRanges.forEach((v, i) => { out[names[i]] = v.values?.[0]?.[0]; });
  return out;
}

// ---------------------------------------------------------------- actions
const CONTRACT = ['owl_version', 'owl_live_price_aapl', 'owl_close_30d_ago_aapl', 'owl_return_30d_aapl',
  'owl_trade_count', 'owl_total_qty', 'owl_market_value_usd', 'owl_today', 'owl_now'];

async function create() {
  const id = await upload('spike.xlsx', 'main');
  store.set('sheet', { id, at: Date.now() });
  await setZone(id);
  await read('만든 직후');
  setTimeout(() => read('1분 뒤 (자동)').catch((e) => log(e.message, false)), 60000);
}
async function find() {
  const q = encodeURIComponent("appProperties has { key='owlfolio' and value='spike' } and trashed=false");
  const r = await api(`https://www.googleapis.com/drive/v3/files?q=${q}&fields=files(id,name,appProperties,createdTime)&orderBy=createdTime desc`);
  const main = r.files.find((f) => f.appProperties?.kind === 'main');
  log(`드라이브에서 찾음: ${r.files.length}개${main ? `, 시험 시트 ${main.name}` : ''}`, !!main);
  if (main) store.set('sheet', { id: main.id, at: Date.parse(main.createdTime) });
}
async function read(when) {
  const s = store.get('sheet');
  if (!s) { log('시트가 없습니다. 만들거나 찾으세요', false); return; }
  const t0 = Date.now();
  const v = await readNames(s.id, CONTRACT);
  const isNum = (x) => typeof x === 'number' && isFinite(x);
  log(`읽기 (${when || '누름'}, 만든 지 ${ago(Date.now() - s.at)}, ${Date.now() - t0}ms)`);
  log(`  현재가 AAPL = ${JSON.stringify(v.owl_live_price_aapl)}`, isNum(v.owl_live_price_aapl));
  log(`  30일 전 종가 = ${JSON.stringify(v.owl_close_30d_ago_aapl)}`, isNum(v.owl_close_30d_ago_aapl));
  log(`  30일 수익률 = ${JSON.stringify(v.owl_return_30d_aapl)}`, isNum(v.owl_return_30d_aapl));
  log(`  거래 수 ${v.owl_trade_count}, 수량 합 ${v.owl_total_qty}, 평가액 ${v.owl_market_value_usd}, 시트의 오늘 ${v.owl_today}, 지금 ${v.owl_now}`);
  return v;
}
async function firstEmpty(id) {
  const r = await api(`${SHEETS}${id}/values/${encodeURIComponent('Input!A5:A3000')}?majorDimension=COLUMNS`);
  return 5 + (r.values?.[0]?.length || 0);
}
async function writeRow(id, row) {
  const today = new Date().toLocaleDateString('sv-SE');
  await api(`${SHEETS}${id}/values/${encodeURIComponent(`Input!A${row}:E${row}`)}?valueInputOption=USER_ENTERED`, {
    method: 'PUT', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ values: [[today, 'BUY', 'NASDAQ:AAPL', 1, 200]] }) });
}
async function poll(id, name, before, label) {
  const t0 = Date.now();
  for (let i = 0; i < 60; i++) {
    const v = (await readNames(id, [name]))[name];
    if (v !== before && typeof v === 'number') { log(`${label}: ${before} → ${v}, 쓰고 반영까지 ${Date.now() - t0}ms (3초마다 확인)`, true); return v; }
    if (typeof v === 'string' && v.startsWith('#')) { log(`${label}: 수식 오류 ${v.slice(0, 120)}`, false); return; }
    await new Promise((r) => setTimeout(r, 3000));
  }
  log(`${label}: 3분 안에 바뀌지 않음`, false);
}
async function write() {
  const s = store.get('sheet');
  if (!s) { log('시트가 없습니다', false); return; }
  const before = (await readNames(s.id, ['owl_trade_count'])).owl_trade_count;
  const row = await firstEmpty(s.id);
  await writeRow(s.id, row);
  log(`${row}번째 줄에 한 줄 씀`, true);
  await poll(s.id, 'owl_trade_count', before, '계산된 거래 수');
}
// Writes one spare cell, then reads again: does an edit make NOW() and GOOGLEFINANCE recalculate?
async function wake() {
  const s = store.get('sheet');
  if (!s) { log('시트가 없습니다', false); return; }
  await api(`${SHEETS}${s.id}/values/${encodeURIComponent('Contract!D1')}?valueInputOption=RAW`, {
    method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ values: [[new Date().toISOString()]] }) });
  log('빈 칸 하나 씀 (Contract!D1)', true);
  await new Promise((r) => setTimeout(r, 3000));
  await read('깨운 뒤 3초');
}
// The real template, built by the ported builder with its invented sample trades. Its check sheet compares
// 26 values computed in Python with what the sheet's formulas give once Google Sheets has calculated them.
async function checkSample(file = 'owlfolio-sample.xlsx', label = 'template-sample') {
  const t0 = Date.now();
  log(`양식 확인: ${file}`);
  const id = await upload(file, label);
  await setZone(id);
  const rng = (r) => `${SHEETS}${id}/values/${encodeURIComponent(r)}?valueRenderOption=UNFORMATTED_VALUE`;
  const titles = ((await api(`${SHEETS}${id}?fields=sheets.properties.title`)).sheets || []).map((x) => x.properties.title);
  const en = titles.includes('Check');
  const [CHK, DASH, LISTS] = en ? ['Check', 'Dashboard', 'Rates and lists'] : ['검증', '대시보드', '환율과 목록'];
  log(`  시트 이름: ${en ? '영어' : '한국어'} (${titles.slice(0, 4).join(', ')} …)`);
  let verdict;
  for (let i = 0; i < 40; i++) {
    verdict = (await api(rng(`'${CHK}'!A2`))).values?.[0]?.[0];
    if (typeof verdict === 'string' && /일치|다른 항목/.test(verdict)) break;
    await new Promise((r) => setTimeout(r, 3000));
  }
  log(`검증 시트 판정: ${JSON.stringify(verdict)} (올린 뒤 ${Date.now() - t0}ms)`, typeof verdict === 'string' && verdict.startsWith('모두 일치'));
  const rows = (await api(rng(`'${CHK}'!A5:D30`))).values || [];
  const bad = rows.filter((r) => r[3] !== '일치');
  log(`  항목 ${rows.length}개 중 일치 ${rows.length - bad.length}개`, bad.length === 0 && rows.length === 26);
  bad.forEach((r) => log(`  다름: ${r[0]} | 따로 계산 ${r[1]} | 시트 ${r[2]} | ${r[3]}`, false));
  const more = await api(`${SHEETS}${id}/values:batchGet?ranges=${encodeURIComponent(`'${DASH}'!B2`)}&ranges=${encodeURIComponent(`'${LISTS}'!B14:B25`)}&valueRenderOption=UNFORMATTED_VALUE`);
  log(`  대시보드 알림 칸: ${JSON.stringify(more.valueRanges[0].values?.[0]?.[0] ?? '')}`);
  log(`  핵심 값 B14~B25: ${JSON.stringify((more.valueRanges[1].values || []).map((r) => r[0]))}`);
}
// Does sorting the typed trade rows break the array formulas beside them? Uses the same sort the menu's
// "Sort range" uses (SortRangeRequest). Test A sorts only the typed columns A:L; test B also takes the
// formula columns M:P into the sorted range.
async function sortTest(lastCol, label) {
  const id = await upload('owlfolio-sample-shuffled.xlsx', 'sort-' + label);
  const meta = await api(SHEETS + id + '?fields=sheets(properties(sheetId,title))');
  const input = meta.sheets.find((x) => x.properties.title === '입력');
  const get = async (r) => (await api(`${SHEETS}${id}/values/${encodeURIComponent(r)}?valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=FORMATTED_STRING`)).values || [];
  const snap = async (when) => {
    let verdict;
    for (let i = 0; i < 20; i++) {
      verdict = (await get("'검증'!A2"))[0]?.[0];
      if (typeof verdict === 'string' && /일치|다른 항목/.test(verdict)) break;
      await new Promise((r) => setTimeout(r, 3000));
    }
    const rows = await get("'입력'!A5:P21");
    const dates = rows.map((r) => String(r[0] ?? '').slice(0, 12));
    const sorted = dates.every((d, i) => i === 0 || dates[i - 1] <= d);
    const cells = rows.flatMap((r) => r.slice(12, 16));
    const errs = cells.filter((v) => typeof v === 'string' && v.startsWith('#'));
    const filled = rows.filter((r) => r[12] !== undefined && r[12] !== '').length;
    log(`  ${when}: 검증 ${JSON.stringify(verdict)}, 날짜순 ${sorted ? '예' : '아니오'}, 옆 수식 칸 오류 ${errs.length}개${errs.length ? ' (' + errs[0] + ')' : ''}, 종목명 칸이 찬 줄 ${filled}/${rows.length}`, typeof verdict === 'string' && verdict.startsWith('모두 일치') && errs.length === 0);
    log(`    첫 세 줄: ${rows.slice(0, 3).map((r) => [String(r[0]).slice(0, 12), r[2], r[3] || '-', r[12] || '-', r[13] ?? '-'].join(' / ')).join(' | ')}`);
  };
  log(`정렬 시험 ${label}: 입력 A5:${lastCol}1004 를 날짜(A열) 오름차순으로`);
  await snap('정렬 전');
  try {
    await api(SHEETS + id + ':batchUpdate', { method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ requests: [{ sortRange: {
        range: { sheetId: input.properties.sheetId, startRowIndex: 4, endRowIndex: 1004, startColumnIndex: 0, endColumnIndex: lastCol === 'L' ? 12 : 16 },
        sortSpecs: [{ dimensionIndex: 0, sortOrder: 'ASCENDING' }] } }] }) });
    log('  정렬 요청 받아들여짐', true);
  } catch (e) { log(`  정렬 요청 거부: ${String(e.message).slice(0, 200)}`, false); }
  await new Promise((r) => setTimeout(r, 3000));
  await snap('정렬 뒤');
}
async function perf(kind) {
  const t0 = Date.now();
  const id = await upload(`perf-${kind}.xlsx`, `perf-${kind}`);
  let v;
  for (let i = 0; i < 60; i++) {
    v = (await readNames(id, ['owl_perf_total'])).owl_perf_total;
    if (typeof v === 'number' || (typeof v === 'string' && v.startsWith('#'))) break;
    await new Promise((r) => setTimeout(r, 3000));
  }
  log(`속도 ${kind}: 올려서 첫 계산 값까지 ${Date.now() - t0}ms (값 ${v})`, typeof v === 'number');
  const t1 = Date.now();
  await readNames(id, ['owl_perf_total']);
  log(`속도 ${kind}: 값 한 번 읽기 ${Date.now() - t1}ms`);
  const row = await firstEmpty(id);
  await writeRow(id, row);
  await poll(id, 'owl_perf_total', v, `속도 ${kind} 한 줄 추가 뒤 다시 계산`);
}

// Test 7, computed history: the sheet works out total assets for every past day (or week) from the trades and
// GOOGLEFINANCE history. make_history_xlsx.py lists the fixed addresses: Probe!B2:B9 is the summary polled here
// (days, numeric days, error days, first total, last total, then the same with an invalid ticker included), and
// every Probe row from 2 down is label, value, kind (num, date, info), note.
const isNum = (x) => typeof x === 'number' && isFinite(x);
const isErr = (x) => typeof x === 'string' && x.startsWith('#');
const isLoading = (x) => typeof x === 'string' && /loading|로드 중|불러오는 중/i.test(x);
async function ranges(id, list, render) {
  const q = list.map((r) => 'ranges=' + encodeURIComponent(r)).join('&');
  return (await api(`${SHEETS}${id}/values:batchGet?${q}&valueRenderOption=${render}`)).valueRanges.map((v) => v.values || []);
}
async function readHistory(id) {
  const R = ['Probe!A2:D', 'History!W5:X', 'Prices!A2:B4', 'Prices!AE2:AF4'];
  const t1 = Date.now();
  const u = await ranges(id, R, 'UNFORMATTED_VALUE');
  log(`  값 읽기 한 번 (점검 칸 ${u[0].length}줄 + 총자산 ${u[1].length}줄) ${Date.now() - t1}ms`);
  const f = await ranges(id, R, 'FORMATTED_VALUE');
  // The same question asked without the sheet's own counting: what does the API hand over for each day's total?
  const tell = (k, name, hope) => {
    const a = u[1].map((r) => r[k]);
    const nums = a.filter(isNum).length;
    const errs = a.filter(isErr).length;
    const at = a.findIndex(isErr);
    log(`  API 로 직접 읽은 ${name}: ${a.length}줄 중 숫자 ${nums}, 오류 ${errs}, 그 밖 ${a.length - nums - errs}${at >= 0 ? ` (첫 오류 ${5 + at}번째 줄: ${JSON.stringify(f[1][at]?.[k] ?? a[at])})` : ''}${nums ? `, 첫 값 ${a.find(isNum)}, 끝 값 ${a.filter(isNum).pop()}` : ''}`,
      hope ? a.length > 0 && nums === a.length : undefined);
  };
  tell(0, '총자산 (History!W)', true);
  tell(1, '없는 종목 넣은 총자산 (History!X)', false);
  log(`  과거 시세 원본 칸 AAPL (Prices!A2:B4): ${JSON.stringify(u[2])} / 보이는 값 ${JSON.stringify(f[2])}`, isNum(u[2][1]?.[1]));
  log(`  과거 환율 원본 칸 USDKRW (Prices!AE2:AF4): ${JSON.stringify(u[3])} / 보이는 값 ${JSON.stringify(f[3])}`, isNum(u[3][1]?.[1]));
  u[0].forEach((r, i) => {
    const [label, v, kind, note] = r;
    if (!label) return;
    const ok = kind === 'num' ? isNum(v) : kind === 'date' ? typeof v === 'string' && /^(199|20\d)\d-\d\d-\d\d/.test(v) : undefined;
    const shown = ok === false || isErr(v) ? ` (보이는 값 ${JSON.stringify(f[0][i]?.[1] ?? '')})` : '';
    log(`  B${i + 2} ${label} = ${JSON.stringify(v ?? '')}${shown}${note ? ` · ${note}` : ''}`, ok);
  });
  const waiting = f.flat(2).filter(isLoading).length + u.flat(2).filter(isLoading).length;
  if (waiting) log(`  아직 불러오는 중인 칸 ${waiting}개. 잠시 뒤 "어제 만든 추이 시트 다시 읽기" 를 누르세요`, false);
}
// Not named history: that would replace window.history, which the redirect login uses.
async function assetHistory(kind) {
  const t0 = Date.now();
  log(`자산 추이 (${kind === 'daily' ? '하루' : '주'} 단위): history-${kind}.xlsx`);
  const id = await upload(`history-${kind}.xlsx`, `history-${kind}`);
  store.set('history', { id, at: Date.now(), kind });
  await setZone(id);
  // Done when the summary stops changing: at once if every day is a number, after about 20 seconds unchanged otherwise.
  let prev = null, same = 0, since = 0, s = [], done = false;
  for (let i = 0; i < 45 && !done; i++) {
    if (i) await new Promise((r) => setTimeout(r, 4000));
    s = (await ranges(id, ['Probe!B2:B9'], 'UNFORMATTED_VALUE'))[0].map((r) => r[0]);
    const key = JSON.stringify(s);
    same = key === prev ? same + 1 : 0;
    if (key !== prev) {
      since = Date.now() - t0;
      log(`  ${Math.round(since / 1000)}초: 날 ${s[0]}, 숫자 ${s[1]}, 오류 ${s[2]}, 없는 종목 넣으면 숫자 ${s[5]} 오류 ${s[6]}`);
    }
    prev = key;
    const full = isNum(s[0]) && s[0] > 0 && s[1] === s[0] && isNum(s[4]);
    done = !s.some(isLoading) && s.length > 0 && same >= (full ? 1 : 5);
  }
  const all = isNum(s[0]) && s[0] > 0 && s[1] === s[0];
  log(`추이 ${kind}: ${done ? `올려서 값이 멈출 때까지 ${since}ms` : '3분 안에 값이 멈추지 않음'} (${s[0]}일 중 숫자 ${s[1]}일, 오류 ${s[2]}일, 첫날 ${s[3]}, 마지막 날 ${s[4]})`, done && all);
  await readHistory(id);
}
// No upload: does a sheet made earlier still hand its computed values to the API, hours or days later?
async function historyAgain() {
  const s = store.get('history');
  if (!s) { log('추이 시트가 없습니다. 먼저 "하루 단위로 재기" 나 "주 단위로 재기" 를 누르세요', false); return; }
  log(`추이 다시 읽기 (history-${s.kind}, 만든 지 ${ago(Date.now() - s.at)})`);
  await readHistory(s.id);
}

// ---------------------------------------------------------------- test 10: trade IDs and moving values
// Answers the lists T1 to T8 and U1 to U7 of the report "거래 고유 번호와 양식 업그레이드" as far as the API can;
// each log line names its question. make_contract_xlsx.py lists the fixed addresses of contract.xlsx:
// Input rows 5 to 34 are thirty trades, A:J typed, K the ID, L an array formula from L4, M the ID again in a
// hidden column, N the ID again in a grouped column, O the original order; Calc!B1:B9 the version cells and counts.
const JSONH = { 'Content-Type': 'application/json' };
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const why = (e) => { try { return JSON.parse(e.body).error.message; } catch { return String(e.message || e); } };
const enc = encodeURIComponent;
const batch = (id, requests) => api(SHEETS + id + ':batchUpdate', { method: 'POST', headers: JSONH, body: JSON.stringify({ requests }) });
const vget = async (id, range, render = 'UNFORMATTED_VALUE') =>
  (await api(`${SHEETS}${id}/values/${enc(range)}?valueRenderOption=${render}&dateTimeRenderOption=SERIAL_NUMBER`)).values || [];
const vput = (id, range, values, input = 'RAW') =>
  api(`${SHEETS}${id}/values/${enc(range)}?valueInputOption=${input}`, { method: 'PUT', headers: JSONH, body: JSON.stringify({ values }) });
const vclear = (id, range) => api(`${SHEETS}${id}/values/${enc(range)}:clear`, { method: 'POST', headers: JSONH, body: '{}' });
// One write that logs its own result, with the server's whole message, and never stops the rest.
async function step(label, f) {
  try { const r = await f(); log(`  ${label}: 받아들여짐`, true); return r ?? true; }
  catch (e) { log(`  ${label}: 거부 — ${why(e).slice(0, 300)}`, false); return null; }
}
async function part(label, f) {
  try { return await f(); } catch (e) { log(`  ${label}: 실패 — ${why(e).slice(0, 300)}`, false); return null; }
}
const pad = (rows, n, w) => Array.from({ length: n }, (_, i) => Array.from({ length: w }, (_, j) => rows[i]?.[j] ?? ''));
const colName = (i) => { let s = ''; for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };
// A GridRange as text. The API leaves out a start that is 0 and an end that has no bound.
const a1 = (g, titles) => `${titles[g.sheetId ?? 0] ?? '#' + (g.sheetId ?? 0)}!${colName(g.startColumnIndex ?? 0)}${(g.startRowIndex ?? 0) + 1}:` +
  `${g.endColumnIndex === undefined ? '(끝 열 없음)' : colName(g.endColumnIndex - 1)}${g.endRowIndex ?? '(끝 줄 없음)'}`;
const show = (v) => `${JSON.stringify(v)}(${v === '' ? '빈 칸' : typeof v === 'number' ? '숫자' : typeof v === 'string' ? '글자' : typeof v})`;
const randId = () => 't' + Array.from(crypto.getRandomValues(new Uint8Array(8)), (b) => '23456789ABCDEFGHJKMNPQRSTVWXYZ'[b % 30]).join('');
const CT = { first: 5, n: 30, last: 34, styled: 1004 };
const BLOCK = `Input!A${CT.first}:K${CT.last}`;

async function sheetsOf(id) {
  const meta = await api(SHEETS + id + '?fields=' + enc('sheets(properties(sheetId,title,hidden,sheetType,gridProperties))'));
  const by = {}, titles = {};
  (meta.sheets || []).forEach((s) => { by[s.properties.title] = s.properties; titles[s.properties.sheetId ?? 0] = s.properties.title; });
  if (!by.Input) throw new Error('Input 시트가 없습니다: ' + Object.keys(by).join(', '));
  return { id, input: by.Input.sheetId ?? 0, rows: by.Input.gridProperties?.rowCount, cols: by.Input.gridProperties?.columnCount, by, titles, list: meta.sheets.map((s) => s.properties) };
}
async function contractFile(label, key) {
  const id = await upload('contract.xlsx', label);
  store.set(key, { id, at: Date.now() });
  return sheetsOf(id);
}
function diffCells(a, b, top = CT.first) {
  const out = [];
  a.forEach((row, r) => row.forEach((v, c) => { if (v !== b[r]?.[c]) out.push({ at: colName(c) + (top + r), a: v, b: b[r]?.[c] }); }));
  return out;
}
const sample = (d, n = 6) => d.slice(0, n).map((x) => `${x.at} ${show(x.a)} → ${show(x.b)}`).join(' | ');
async function metaSearch(id, lookup) {
  const r = await api(`${SHEETS}${id}/developerMetadata:search`, { method: 'POST', headers: JSONH, body: JSON.stringify({ dataFilters: [{ developerMetadataLookup: lookup }] }) });
  return (r.matchedDeveloperMetadata || []).map((m) => m.developerMetadata);
}
// Which validation each cell of the given Input rows carries, read from the cells themselves.
async function dvRows(id, rows) {
  const q = rows.map((r) => 'ranges=' + enc(`Input!A${r}:K${r}`)).join('&');
  const g = await api(`${SHEETS}${id}?${q}&fields=${enc('sheets(data(startRow,rowData(values(dataValidation(condition(type),strict)))))')}`);
  const out = {};
  (g.sheets?.[0]?.data || []).forEach((d) => {
    const cells = d.rowData?.[0]?.values || [];
    out[(d.startRow ?? 0) + 1] = cells.map((c, j) => (c.dataValidation ? `${colName(j)}=${c.dataValidation.condition?.type}${c.dataValidation.strict ? '(거부)' : '(경고)'}` : null)).filter(Boolean).join(' ') || '없음';
  });
  return rows.map((r) => `${r}번째 줄: ${out[r] ?? '응답에 없음'}`).join(' / ');
}
const STRUCT = 'namedRanges,developerMetadata,sheets(properties(sheetId,title),protectedRanges(range,description,warningOnly,requestingUserCanEdit),' +
  'conditionalFormats(ranges,booleanRule(condition(type,values))),columnGroups,rowGroups,developerMetadata)';
const sortReq = (f, endCol, order = 'DESCENDING') => ({ sortRange: {
  range: { sheetId: f.input, startRowIndex: 4, endRowIndex: Math.min(CT.styled, f.rows || CT.styled), startColumnIndex: 0, endColumnIndex: endCol },
  sortSpecs: [{ dimensionIndex: 0, sortOrder: order }] } });
const driveCopy = (id, label) => api(`https://www.googleapis.com/drive/v3/files/${id}/copy?fields=id,name,mimeType,appProperties`,
  { method: 'POST', headers: JSONH, body: JSON.stringify({ name: `owlfolio spike ${label} ${new Date().toISOString().slice(0, 16)}` }) });

// a. What the xlsx conversion keeps. [T4, U1]
async function ctKeep() {
  log('10-a 변환에서 남는 것 [T4, U1]: contract.xlsx');
  const f = await contractFile('contract', 'contract');
  const id = f.id;
  await part('[U1] 지역·시간대', async () => {
    const p = (await api(SHEETS + id + '?fields=properties(locale,timeZone,autoRecalc)')).properties;
    log(`  [U1] 새 파일의 지역·시간대 (손대기 전): ${p.locale}, ${p.timeZone}, 다시 계산 ${p.autoRecalc} / 이 폰: ${navigator.language}, ${Intl.DateTimeFormat().resolvedOptions().timeZone}`);
  });
  await setZone(id);
  log(`  [U1] 시트 ${f.list.length}개: ${f.list.map((p) => `${p.title}(${p.sheetType || '?'}, ${p.gridProperties?.rowCount}줄×${p.gridProperties?.columnCount}열, 고정 ${p.gridProperties?.frozenRowCount || 0}줄${p.hidden ? ', 숨김' : ''})`).join(' | ')}`);
  log(`  [U1] 숨긴 시트 Hidden: ${f.by.Hidden ? (f.by.Hidden.hidden ? '숨김으로 남음' : '보이는 시트가 됨') : '시트가 없음'}`, !!f.by.Hidden?.hidden);
  await part('구조 읽기', async () => {
    const s = await api(SHEETS + id + '?fields=' + enc(STRUCT));
    const want = ['owl_trades', 'owl_trade_ids', 'owl_trade_dates', 'owl_ids_whole_column', 'template_version', 'schema_version', 'migrated_to', 'owl_banner'];
    const names = s.namedRanges || [];
    const lost = want.filter((n) => !names.some((x) => x.name === n));
    log(`  [U1] 이름 있는 범위 ${names.length}/${want.length}개 남음${lost.length ? `, 사라진 것: ${lost.join(', ')}` : ''}`, lost.length === 0);
    names.forEach((n) => log(`    ${n.name} = ${a1(n.range || {}, f.titles)}`));
    const input = (s.sheets || []).find((x) => x.properties.title === 'Input') || {};
    const prot = (s.sheets || []).flatMap((x) => (x.protectedRanges || []).map((p) => `${a1(p.range || {}, f.titles)} 경고만=${!!p.warningOnly} 내가 고칠 수 있음=${p.requestingUserCanEdit}`));
    log(`  [T4·U1] 보호 ${prot.length}개 (xlsx 에는 Calc 시트 보호 1개): ${prot.join(' | ') || '없음'}`, prot.length > 0);
    const cf = (input.conditionalFormats || []).map((c) => `${(c.ranges || []).map((r) => a1(r, f.titles)).join(',')} ${c.booleanRule?.condition?.type || '?'} ${JSON.stringify(c.booleanRule?.condition?.values?.[0]?.userEnteredValue ?? '').slice(0, 60)}`);
    log(`  [U1] 조건부 서식 ${cf.length}/2개 (Input 은 ${f.rows}줄; xlsx 에는 A:A 열 전체 하나, K5:K1004 하나): ${cf.join(' | ') || '없음'}`, cf.length === 2);
    const groups = (input.columnGroups || []).map((g) => `${colName(g.range?.startIndex ?? 0)}~${colName((g.range?.endIndex ?? 1) - 1)} 깊이 ${g.depth} 접힘=${!!g.collapsed}`);
    log(`  [T4] 열 묶음 ${groups.length}개 (xlsx 에는 N~O 묶음, O 는 접힘): ${groups.join(' | ') || '없음'}`, groups.length > 0);
    const md = (s.developerMetadata || []).length + (s.sheets || []).reduce((n, x) => n + (x.developerMetadata || []).length, 0);
    log(`  개발자 꼬리표(파일·시트 단위): ${md}개 (xlsx 에는 없음)`);
  });
  await part('[T4] 열 숨김 읽기', async () => {
    const last = colName(Math.min(16, f.cols || 16) - 1);
    const g = await api(`${SHEETS}${id}?ranges=${enc(`Input!A1:${last}1`)}&fields=${enc('sheets(data(columnMetadata(hiddenByUser,pixelSize)))')}`);
    const cm = g.sheets?.[0]?.data?.[0]?.columnMetadata || [];
    log(`  [T4] 열 상태 J~O: ${cm.map((c, i) => (i >= 9 ? `${colName(i)}:${c.hiddenByUser ? '숨김' : '보임'} ${c.pixelSize}px` : null)).filter(Boolean).join(', ')}`);
    log(`  [T4] 숨긴 열 M: ${cm[12]?.hiddenByUser ? '숨김으로 남음' : '보이는 열이 됨'} / 묶고 접은 열 O: ${cm[14]?.hiddenByUser ? '숨김' : '보임'}`, !!cm[12]?.hiddenByUser);
  });
  await part('[U1] 입력 규칙 읽기', async () => {
    const rows = [1, 4, 5, CT.styled].filter((r) => r <= (f.rows || CT.styled));
    log(`  [U1] 입력 규칙이 걸린 칸 (xlsx: C 열 전체 목록·경고, E5:E1004 목록·거부, F5:F1004 숫자·경고) — ${await dvRows(id, rows)}`);
  });
  await part('[T4] 값 읽기', async () => {
    const exp = (await (await fetch('contract-expected.json', { cache: 'no-store' })).json()).rows;
    const got = pad(await vget(id, BLOCK), CT.n, 11);
    const d = diffCells(pad(exp, CT.n, 11), got);
    log(`  [T4] 변환 뒤 저장된 값 (A5:K34, ${CT.n * 11}칸): xlsx 에 쓴 것과 같음 ${CT.n * 11 - d.length}, 다름 ${d.length}`, d.length === 0);
    if (d.length) log(`    다른 칸 (xlsx → 시트): ${sample(d, 8)}`);
    const ids = got.map((r) => r[10]);
    log(`  [T4] 번호 칸 K5:K34: 글자로 남은 것 ${ids.filter((v) => typeof v === 'string' && v !== '').length}/${CT.n}, 숫자가 된 것 ${ids.filter((v) => typeof v === 'number').length}`, ids.every((v) => typeof v === 'string' && v !== ''));
    const more = pad(await vget(id, `Input!M${CT.first}:O${CT.last}`), CT.n, 3);
    log(`  [T4] 숨긴 열 M 의 번호가 K 와 같은 줄 ${more.filter((r, i) => r[0] === ids[i]).length}/${CT.n}, 묶은 열 N ${more.filter((r, i) => r[1] === ids[i]).length}/${CT.n}`, more.every((r, i) => r[0] === ids[i] && r[1] === ids[i]));
    const cells = [['D5', '종목 코드 005930'], ['D6', 'KRX:005930'], ['K7', '과학 표기처럼 보이는 번호'], ['K8', '0 으로 시작하는 숫자 번호'], ['K9', '숫자뿐인 번호'], ['J8', '= 로 시작하는 메모'], ['G7', '큰 수'], ['G11', '2^53']];
    const q = cells.map(([a]) => 'ranges=' + enc('Input!' + a)).join('&');
    const g = await api(`${SHEETS}${id}?${q}&fields=${enc('sheets(data(rowData(values(formattedValue,effectiveValue,userEnteredValue,effectiveFormat(numberFormat)))))')}`);
    cells.forEach(([a, what], i) => {
      const c = g.sheets?.[0]?.data?.[i]?.rowData?.[0]?.values?.[0] || {};
      const want = exp[Number(a.slice(1)) - CT.first][a.charCodeAt(0) - 65];
      const kind = Object.keys(c.effectiveValue || {})[0];
      const val = c.effectiveValue?.[kind];
      log(`    ${a} ${what}: xlsx ${show(want)} → 시트 ${kind || '값 없음'} ${JSON.stringify(val)}, 넣은 값 ${JSON.stringify(c.userEnteredValue ?? null)}, 보이는 값 ${JSON.stringify(c.formattedValue ?? '')}, 서식 ${c.effectiveFormat?.numberFormat?.type || '없음'} ${c.effectiveFormat?.numberFormat?.pattern || ''}`, val === want);
    });
    log(`    보이는 값으로 읽은 7번째 줄: ${JSON.stringify((await vget(id, 'Input!A7:K7', 'FORMATTED_VALUE'))[0] || [])}`);
  });
  await part('수식 칸 읽기', async () => {
    const fm = await vget(id, 'Input!L4:L6', 'FORMULA');
    const v = await vget(id, 'Input!L4:L6');
    log(`  [U1] 머리글 줄의 배열 수식 L4: ${String(fm[0]?.[0] ?? '').startsWith('=') ? '수식으로 남음' : '수식이 아님'} (${String(fm[0]?.[0] ?? '').slice(0, 40)}…), 값 L4:L6 ${JSON.stringify(v.map((r) => r[0]))}`, String(fm[0]?.[0] ?? '').startsWith('=') && isNum(v[1]?.[0]));
    const c = pad(await vget(id, 'Calc!A1:B9'), 9, 2);
    log(`  [U1] Calc 값: ${c.map((r) => `${r[0]}=${JSON.stringify(r[1])}`).join(', ')}`, c[0][1] === 1 && c[1][1] === 1 && c[5][1] === CT.n);
  });
}

// b. Can the app, holding only drive.file, finish what the conversion did not carry? One request per call,
// so that each gets its own answer. [T5; the copy at the end is half of T2]
async function ctSetup() {
  log('10-b 앱 권한으로 마무리 설정 [T5]');
  let f = null;
  const s = store.get('contract');
  if (s) f = await part('앞에서 만든 시트 다시 열기', () => sheetsOf(s.id));
  if (f) log(`  a 에서 만든 시트를 씀 (만든 지 ${ago(Date.now() - s.at)})`);
  else f = await contractFile('contract', 'contract');
  const id = f.id, sheetId = f.input, tag = Date.now().toString(36);
  const kCol = { sheetId, dimension: 'COLUMNS', startIndex: 10, endIndex: 11 };
  const meta = (key, value, location) => ({ createDeveloperMetadata: { developerMetadata: { metadataKey: key, metadataValue: value, location, visibility: 'DOCUMENT' } } });
  await step('[T5] 열 숨기기 (K)', () => batch(id, [{ updateDimensionProperties: { range: kCol, properties: { hiddenByUser: true }, fields: 'hiddenByUser' } }]));
  await step('[T5] 열 묶기 (K)', () => batch(id, [{ addDimensionGroup: { range: kCol } }]));
  await step('[T5] 경고만 하는 보호 (K 열)', () => batch(id, [{ addProtectedRange: { protectedRange: {
    range: { sheetId, startColumnIndex: 10, endColumnIndex: 11 }, description: 'owlfolio trade IDs (test)', warningOnly: true } } }]));
  await step('[T5] 이름 있는 범위 둘 (거래 표, 번호 열)', () => batch(id, [
    { addNamedRange: { namedRange: { name: `app_trades_${tag}`, range: { sheetId, startRowIndex: 4, endRowIndex: CT.styled, startColumnIndex: 0, endColumnIndex: 11 } } } },
    { addNamedRange: { namedRange: { name: `app_ids_${tag}`, range: { sheetId, startColumnIndex: 10, endColumnIndex: 11 } } } }]));
  await step('[T5] 꼬리표: 파일에', () => batch(id, [meta('owl_file', 'v1-' + tag, { spreadsheet: true })]));
  await step('[T5] 꼬리표: Input 시트에', () => batch(id, [meta('owl_sheet', 'input-' + tag, { sheetId })]));
  await step('[T5] 꼬리표: 번호 열(K)에', () => batch(id, [meta('owl_col', 'id-' + tag, { dimensionRange: kCol })]));
  const where = (m) => `${m.metadataKey}=${m.metadataValue} @${m.location?.locationType}${m.location?.dimensionRange ? ' ' + colName(m.location.dimensionRange.startIndex ?? 0) : ''}`;
  const found = async (fid) => (await Promise.all(['owl_file', 'owl_sheet', 'owl_col'].map((k) => metaSearch(fid, { metadataKey: k })))).flat();
  await part('다시 읽기', async () => {
    const g = await api(`${SHEETS}${id}?ranges=${enc('Input!K1')}&fields=${enc('sheets(data(columnMetadata(hiddenByUser)))')}`);
    log(`  되읽기: K 열 ${g.sheets?.[0]?.data?.[0]?.columnMetadata?.[0]?.hiddenByUser ? '숨겨짐' : '보임'}`, !!g.sheets?.[0]?.data?.[0]?.columnMetadata?.[0]?.hiddenByUser);
    const st = await api(SHEETS + id + '?fields=' + enc(STRUCT));
    const input = (st.sheets || []).find((x) => x.properties.title === 'Input') || {};
    log(`  되읽기: Input 열 묶음 ${(input.columnGroups || []).length}개, 보호 ${(input.protectedRanges || []).map((p) => `${a1(p.range || {}, f.titles)} 경고만=${!!p.warningOnly}`).join(' | ') || '없음'}, 이름 있는 범위 ${(st.namedRanges || []).length}개 (${(st.namedRanges || []).filter((n) => n.name.endsWith(tag)).length}개가 방금 만든 것)`);
    const m = await found(id);
    log(`  [T5] 꼬리표 검색 (developerMetadata.search, drive.file 로): ${m.length}개 — ${m.map(where).join(' | ')}`, m.filter((x) => x.metadataValue.endsWith(tag)).length === 3);
  });
  await part('[T2] 사본 만들기', async () => {
    const c = await driveCopy(id, 'contract-setup-copy');
    store.set('contractSetupCopy', { id: c.id, at: Date.now() });
    const m = await found(c.id);
    const st = await api(SHEETS + c.id + '?fields=' + enc(STRUCT));
    log(`  [T2] 파일 사본 (files.copy) 에서 꼬리표 ${m.length}개 — ${m.map(where).join(' | ') || '없음'}; 이름 있는 범위 ${(st.namedRanges || []).length}개, 보호 ${(st.sheets || []).reduce((n, x) => n + (x.protectedRanges || []).length, 0)}개`, m.length > 0);
  });
}

// c. Row tags (developer metadata on rows): do they follow the trade when rows are sorted or moved, and how many fit? [T1, T3]
async function ctRows() {
  log('10-c 줄 꼬리표와 정렬 [T1, T3]');
  const f = await contractFile('contract-rows', 'contractRows');
  const id = f.id, sheetId = f.input;
  const ids0 = pad(await vget(id, `Input!K${CT.first}:K${CT.last}`), CT.n, 1).map((r) => String(r[0]));
  const rowMeta = (row, value) => ({ createDeveloperMetadata: { developerMetadata: { metadataKey: 'id', metadataValue: value,
    location: { dimensionRange: { sheetId, dimension: 'ROWS', startIndex: row - 1, endIndex: row } }, visibility: 'DOCUMENT' } } });
  const made = await step(`[T1] 줄 꼬리표 ${CT.n}개 만들기 (key "id", 값 = 그 줄의 번호)`, () => batch(id, ids0.map((v, i) => rowMeta(CT.first + i, v))));
  if (!made) { log('  꼬리표를 만들지 못해 이 시험은 여기서 멈춤', false); return; }
  // Where each tag sits, and where the ID it names sits now.
  const state = async () => {
    const tags = await metaSearch(id, { metadataKey: 'id' });
    const tagRow = {}, idRow = {};
    tags.forEach((t) => { const r = t.location?.dimensionRange; (tagRow[t.metadataValue] ||= []).push(r ? (r.startIndex ?? 0) + 1 : `(${t.location?.locationType})`); });
    (await vget(id, 'Input!K1:K')).forEach((r, i) => { if (r[0] !== undefined && r[0] !== '') (idRow[String(r[0])] ||= []).push(i + 1); });
    return { tagRow, idRow, count: tags.length };
  };
  let prev = await state();
  log(`  처음: 꼬리표 ${prev.count}개, 자기 번호와 같은 줄에 있는 것 ${ids0.filter((v) => prev.idRow[v]?.includes(prev.tagRow[v]?.[0])).length}/${CT.n}`, prev.count === CT.n);
  const compare = async (what) => {
    const cur = await part(`${what} 뒤 읽기`, state);
    if (!cur) return;
    let moved = 0, followed = 0, stayed = 0, other = 0, still = 0, gone = 0, lost = 0, twice = 0, beside = 0;
    const ex = [];
    for (const v of Object.keys(prev.tagRow)) {
      const was = prev.tagRow[v][0], before = prev.idRow[v] || [], now = cur.idRow[v] || [];
      if (!cur.tagRow[v]) { gone++; ex.push(`${v}: 꼬리표 사라짐 (번호는 ${now.join(',') || '없음'}번째 줄)`); continue; }
      if (cur.tagRow[v].length > 1) twice++;
      const tag = cur.tagRow[v][0];
      if (!now.length) { lost++; ex.push(`${v}: 번호가 시트에서 사라졌는데 꼬리표는 ${tag}번째 줄에 남음`); continue; }
      // Judged by this one operation: did the tag move by as many rows as its ID did? (An earlier
      // operation may already have parted them; "beside" below counts where they stand now.)
      const idShift = before.some((x) => now.includes(x)) ? 0 : now[0] - before[0], tagShift = tag - was;
      if (now.includes(tag)) beside++;
      if (!idShift && !tagShift) { still++; continue; }
      moved++;
      if (idShift === tagShift) followed++; else { if (!tagShift) stayed++; else other++; ex.push(`${v}: 번호는 ${before.join(',')}→${now.join(',')}번째 줄, 꼬리표는 ${was}→${tag}번째 줄`); }
    }
    const dup = Object.values(cur.idRow).filter((r) => r.length > 1).length;
    log(`  [T1] ${what}: 꼬리표 ${cur.count}개. 이번에 자리가 바뀐 ${moved}개 중 내용을 따라감 ${followed}, 제자리에 남음 ${stayed}, 엉뚱한 줄 ${other} / 안 움직임 ${still}, 꼬리표 사라짐 ${gone}, 번호 없는 꼬리표 ${lost}, 같은 값 꼬리표 둘 이상 ${twice}, 시트에서 겹친 번호 ${dup}. 지금 자기 번호 옆에 있는 꼬리표 ${beside}/${cur.count}`, moved + lost === 0 ? undefined : followed === moved && lost === 0);
    ex.slice(0, 3).forEach((x) => log(`    ${x}`));
    prev = cur;
  };
  const row = (r) => ({ sheetId, dimension: 'ROWS', startIndex: r - 1, endIndex: r });
  const cells = (r) => ({ sheetId, startRowIndex: r - 1, endRowIndex: r, startColumnIndex: 0, endColumnIndex: 11 });
  const ops = [
    ['A5:K 를 날짜 내림차순 정렬 (SortRange)', [sortReq(f, 11)]],
    ['15번째 줄 앞에 줄 하나 끼우기 (InsertDimension)', [{ insertDimension: { range: row(15), inheritFromBefore: true } }]],
    ['20번째 줄 지우기 (DeleteDimension)', [{ deleteDimension: { range: row(20) } }]],
    ['7번째 줄을 25번째 줄 뒤로 옮기기 (MoveDimension)', [{ moveDimension: { source: row(7), destinationIndex: 25 } }]],
    ['A10:K10 을 잘라 50번째 줄에 붙이기 (CutPaste)', [{ cutPaste: { source: cells(10), destination: { sheetId, rowIndex: 49, columnIndex: 0 }, pasteType: 'PASTE_NORMAL' } }]],
    ['A12:K12 를 복사해 52번째 줄에 붙이기 (CopyPaste)', [{ copyPaste: { source: cells(12), destination: cells(52), pasteType: 'PASTE_NORMAL', pasteOrientation: 'NORMAL' } }]],
  ];
  for (const [what, requests] of ops) {
    if (await step(what, () => batch(id, requests))) await compare(what.replace(/ \(.*/, ''));
  }
  // The limit. Every tag is key "id" (2 characters) and a 9-character value on a row of its own.
  await part('[T3] 한도 재기', async () => {
    const rows = (await sheetsOf(id)).rows;
    if (rows < 6000 && !(await step(`[T3] 시트를 ${rows}줄에서 6,000줄로 늘리기`, () => batch(id, [{ appendDimension: { sheetId, dimension: 'ROWS', length: 6000 - rows } }])))) return;
    let ok = 0, size = 500, last = '';
    const t0 = Date.now();
    while (ok + size <= 4900 && Date.now() - t0 < 75000) {
      try {
        await batch(id, Array.from({ length: size }, (_, i) => rowMeta(1001 + ok + i, randId())));
        ok += size;
      } catch (e) {
        last = why(e);
        log(`    ${ok}개 뒤 ${size}개 묶음 거부: ${last.slice(0, 300)}`);
        if (size === 500) size = 50; else break;
      }
    }
    const total = CT.n + ok;
    log(`  [T3] 받아들여진 줄 꼬리표: 처음 ${CT.n}개 + ${ok}개 = ${total}개 (하나에 key 2자 + 값 9자, 모두 ${total * 11}자쯤), ${Date.now() - t0}ms. ${last ? `막힌 까닭: ${last.slice(0, 300)}` : '오류 없이 멈춤 (4,900개 또는 75초에서 그만둠)'}`, last ? false : undefined);
    const n = await part('[T3] 검색으로 세기', async () => (await metaSearch(id, { metadataKey: 'id' })).length);
    if (n !== null) log(`  [T3] 검색으로 센 꼬리표: ${n}개`, n === total);
  });
}

// d. The ID as a cell value in K (and again in the hidden M and the grouped N): what a sort or a cut does to it. [T6, the part an API can do]
async function ctIdCol() {
  log('10-d 번호 칸과 정렬 [T6 중 API 로 되는 부분; 손으로 하는 정렬·끌기는 따로]');
  const f = await contractFile('contract-idcol', 'contractIdCol');
  const id = f.id, sheetId = f.input, H = 56, AREA = `Input!A${CT.first}:O${CT.first + H - 1}`;
  // The whole block down to the sheet's end, in case a sort sends the trades far down; L4 is the array formula's own cell.
  let l4 = '';
  const read = async () => {
    const v = await ranges(id, [`Input!A${CT.first}:O`, 'Input!L4'], 'UNFORMATTED_VALUE');
    l4 = v[1][0]?.[0] ?? '';
    return pad(v[0], Math.max(H, v[0].length), 15);
  };
  const sig = (r) => JSON.stringify(r.slice(0, 10));
  const EMPTY = sig(Array(10).fill(''));
  const orig = (await read()).slice(0, H);
  const truth = {};
  orig.slice(0, CT.n).forEach((r) => { truth[sig(r)] = String(r[10]); });
  const check = async (what) => {
    const rows = await part(`${what} 읽기`, read);
    if (!rows) return;
    const tally = (c) => {
      let same = 0, wrong = 0, blank = 0, orphan = 0;
      rows.forEach((r) => {
        const t = truth[sig(r)], v = String(r[c]);
        if (t === undefined) { if (sig(r) === EMPTY && v !== '') orphan++; return; }
        if (v === '') blank++; else if (v === t) same++; else wrong++;
      });
      const seen = {};
      rows.forEach((r) => { if (r[c] !== '') seen[r[c]] = (seen[r[c]] || 0) + 1; });
      return { same, wrong, blank, orphan, dup: Object.values(seen).filter((n) => n > 1).length };
    };
    const say = (t) => `제 거래 옆 ${t.same} · 다른 거래 옆 ${t.wrong} · 번호 빈 거래 ${t.blank} · 거래 없는 줄에 남은 번호 ${t.orphan} · 겹친 번호 ${t.dup}`;
    const k = tally(10), m = tally(12), n = tally(13);
    const trades = rows.filter((r) => truth[sig(r)] !== undefined).length;
    const errs = rows.filter((r) => isErr(r[11])).length;
    log(`  [T6] ${what}: 거래 ${trades}줄. 보이는 번호 K — ${say(k)}`, k.wrong + k.blank + k.orphan + k.dup === 0);
    log(`       숨긴 열 M — ${say(m)} / 묶은 열 N — ${say(n)} / 배열 수식 L4 = ${JSON.stringify(l4)}, L 칸 오류 ${errs}줄${rows.length > H ? `, 값이 ${CT.first + rows.length - 1}번째 줄까지 내려가 있음` : ''}`, m.wrong + m.blank + m.orphan + m.dup + n.wrong + n.blank + n.orphan + n.dup === 0);
  };
  // Put the block back as it was read. L is skipped (null): it is the array formula's output.
  const restore = () => step('처음 상태로 되돌려 쓰기', () => vput(id, AREA, orig.map((r) => r.map((v, j) => (j === 11 ? null : v)))));
  const cells = (r, endCol) => ({ sheetId, startRowIndex: r - 1, endRowIndex: r, startColumnIndex: 0, endColumnIndex: endCol });
  const whole = (r) => ({ sheetId, startRowIndex: r - 1, endRowIndex: r });
  await check('처음');
  if (await step('A:K 정렬 (번호 열 포함, 숨긴 M·N 은 범위 밖)', () => batch(id, [sortReq(f, 11)]))) await check('A:K 정렬 뒤');
  await restore();
  await check('되돌린 뒤');
  if (await step('A:J 만 정렬 (번호 열 K 를 빼고)', () => batch(id, [sortReq(f, 10)]))) await check('A:J 만 정렬 뒤');
  await restore();
  if (await step('A7:J7 만 잘라 50번째 줄에 붙이기 (K 는 두고)', () => batch(id, [{ cutPaste: { source: cells(7, 10), destination: { sheetId, rowIndex: 49, columnIndex: 0 }, pasteType: 'PASTE_NORMAL' } }]))) {
    await check('A:J 잘라 붙인 뒤');
    await part('번호의 행방', async () => {
      const v = await ranges(id, ['Input!K7', 'Input!K50', 'Input!M7', 'Input!M50'], 'UNFORMATTED_VALUE');
      log(`    옮긴 거래의 번호 ${orig[2][10]}: K7=${JSON.stringify(v[0][0]?.[0] ?? '')} K50=${JSON.stringify(v[1][0]?.[0] ?? '')} / 숨긴 M7=${JSON.stringify(v[2][0]?.[0] ?? '')} M50=${JSON.stringify(v[3][0]?.[0] ?? '')}`);
    });
  }
  await restore();
  if (await step('9번째 줄 전체를 잘라 51번째 줄에 붙이기 (줄 머리글로 자른 것과 같은 범위)', () => batch(id, [{ cutPaste: { source: whole(9), destination: { sheetId, rowIndex: 50, columnIndex: 0 }, pasteType: 'PASTE_NORMAL' } }]))) await check('줄 전체 잘라 붙인 뒤');
  await restore();
  if (await step('11번째 줄 전체를 복사해 52번째 줄에 붙이기', () => batch(id, [{ copyPaste: { source: whole(11), destination: whole(52), pasteType: 'PASTE_NORMAL', pasteOrientation: 'NORMAL' } }]))) {
    await check('줄 전체 복사해 붙인 뒤');
    await sleep(2000);
    await part('시트 수식의 겹침 세기', async () => {
      const c = pad(await vget(id, 'Calc!B6:B9'), 4, 1).map((r) => r[0]);
      log(`    시트 수식이 센 값: 거래 ${c[0]}줄, 번호 ${c[1]}개, 번호가 겹친 줄 ${JSON.stringify(c[3])} (2 면 수식으로도 겹침이 보임)`, c[3] === 2);
    });
  }
  // Last, because it takes the array formula's output cells into the sorted range and may leave them broken.
  await restore();
  if (await step('A:O 정렬 (수식 칸 L 과 숨긴 열까지 한 범위로)', () => batch(id, [sortReq(f, 15)]))) { await sleep(2000); await check('A:O 정렬 뒤'); }
}

// e. Moving values from an old file to a new one, and the things an upgrade leans on. [U3, U4, U5, U7, U2, T8]
async function ctMove() {
  log('10-e 값 옮기기 왕복 [U3, U4, U5, U7, U2, T8]');
  const old = await contractFile('contract-old', 'contractOld');
  const neu = await contractFile('contract-new', 'contractNew');
  const props = async (f, name, locale, timeZone) => {
    await step(`${name} 파일을 ${locale}, ${timeZone} 로`, () => batch(f.id, [{ updateSpreadsheetProperties: { properties: { locale, timeZone }, fields: 'locale,timeZone' } }]));
    await part(`${name} 파일 되읽기`, async () => {
      const p = (await api(SHEETS + f.id + '?fields=properties(locale,timeZone,autoRecalc)')).properties;
      log(`    ${name}: ${p.locale}, ${p.timeZone}, 다시 계산 ${p.autoRecalc}`, p.locale === locale && p.timeZone === timeZone);
    });
  };
  await props(old, '옛', 'ko_KR', 'Asia/Seoul');
  await props(neu, '새', 'en_US', 'America/New_York');
  // T8: from here the old file is only read. NOW() is set to recalculate every minute, so a recalculation
  // happens with no edit; the Drive version is noted along the way and the series is logged near the end.
  const minutely = await step('[T8] 옛 파일의 다시 계산을 "1분마다" 로 (NOW() 가 편집 없이 바뀌게)', () => batch(old.id, [{ updateSpreadsheetProperties: { properties: { autoRecalc: 'MINUTE' }, fields: 'autoRecalc' } }]));
  await sleep(4000);
  const t0 = Date.now(), seen = [];
  const tick = (what) => part(`[T8] version 읽기 (${what})`, async () => {
    const v = await api(`https://www.googleapis.com/drive/v3/files/${old.id}?fields=version,modifiedTime`);
    const now = (await vget(old.id, 'Calc!B5'))[0]?.[0];
    seen.push({ what, sec: Math.round((Date.now() - t0) / 1000), version: v.version, modified: v.modifiedTime, now });
  });
  await tick('마지막 설정 4초 뒤');

  // ---- U3: the trades block, read as stored values and written RAW
  const src = pad(await vget(old.id, BLOCK), CT.n, 11);
  await step('새 파일의 A5:K34 값 지우기 (같은 xlsx 라 미리 비워야 옮긴 것이 보임)', () => vclear(neu.id, BLOCK));
  await part('비운 것 확인', async () => log(`    새 파일 A5:K34 에 남은 값 ${(await vget(neu.id, BLOCK)).flat().filter((v) => v !== '').length}칸`));
  const special = [['D5', '005930'], ['K7', '421e24'], ['K8', '00012345'], ['K9', '12345678'], ['J8', '=1+1'], ['J7', '1/2'], ['G7', '큰 수'], ['G11', '2^53'], ['F5', '소수'], ['A5', '날짜'], ['H5', '빈 칸']];
  const at = (rows, a, top = CT.first) => rows[Number(a.slice(1)) - top]?.[a.charCodeAt(0) - 65];
  const judge = async (what, range, hope, top = CT.first, left = 0) => {
    const got = await part(`${what} 되읽기`, async () => pad(await vget(neu.id, range), CT.n, 11));
    if (!got) return null;
    const d = diffCells(src, got, top).map((x) => ({ ...x, at: colName(x.at.charCodeAt(0) - 65 + left) + x.at.slice(1) }));
    log(`  [U3] ${what}: 저장된 값 ${CT.n * 11}칸 중 옛 파일과 같음 ${CT.n * 11 - d.length}, 다름 ${d.length}`, hope ? d.length === 0 : undefined);
    if (d.length) log(`    다른 칸 (옛 → 새): ${sample(d, 8)}`);
    return got;
  };
  if (await step('[U3] 옛 파일을 저장된 값(UNFORMATTED_VALUE, SERIAL_NUMBER)으로 읽어 새 파일에 RAW 로 쓰기', () => vput(neu.id, BLOCK, src))) {
    const got = await judge('RAW 로 옮긴 뒤', BLOCK, true);
    if (got) log(`    눈여겨볼 칸 (옛 → 새): ${special.map(([a, w]) => `${a} ${w} ${show(at(src, a))}→${show(at(got, a))}`).join(' | ')}`);
    await part('보이는 값 견주기', async () => {
      const [fo, fn] = [pad(await vget(old.id, BLOCK, 'FORMATTED_VALUE'), CT.n, 11), pad(await vget(neu.id, BLOCK, 'FORMATTED_VALUE'), CT.n, 11)];
      const d = diffCells(fo, fn);
      log(`  [U3] 보이는 값 (FORMATTED_VALUE, 옛 ko_KR · 새 en_US): 같음 ${CT.n * 11 - d.length}, 다름 ${d.length}${d.length ? ` — ${sample(d, 6)}` : ''}`);
      log(`    옛 파일 5번째 줄이 보이는 모습: ${JSON.stringify(fo[0])}`);
    });
  }
  // The same move done the wrong ways, to see what breaks: displayed text written USER_ENTERED.
  await part('잘못 옮기는 방법들', async () => {
    const shown = pad(await vget(old.id, BLOCK, 'FORMATTED_VALUE'), CT.n, 11);
    if (await step('[U3] 보이는 글자(FORMATTED_VALUE)를 USER_ENTERED 로, 서식 있는 칸(A5:K34)에', () => vput(neu.id, BLOCK, shown, 'USER_ENTERED'))) await judge('보이는 글자 + USER_ENTERED, 서식 있는 칸', BLOCK, false);
    if (await step('[U3] 같은 것을 서식 없는 칸(Notes!M10:W39)에', () => vput(neu.id, 'Notes!M10:W39', shown, 'USER_ENTERED'))) await judge('보이는 글자 + USER_ENTERED, 서식 없는 칸', 'Notes!M10:W39', false, 10, 12);
    if (await step('[U3] 저장된 값을 RAW 로, 서식 없는 칸(Notes!A10:K39)에', () => vput(neu.id, 'Notes!A10:K39', src))) await judge('저장된 값 + RAW, 서식 없는 칸', 'Notes!A10:K39', true, 10);
    await step('새 파일 A5:K34 를 다시 RAW 로 바로잡기', () => vput(neu.id, BLOCK, src));
  });
  await tick('값 옮기기 뒤');

  // ---- U4: 5,000 rows below the styled rows
  await part('[U4] 5,000줄 쓰기', async () => {
    const top = CT.styled + 1, count = 5000, end = top + count - 1, area = `Input!A${top}:K${end}`;
    const big = Array.from({ length: count }, (_, i) => [45000 + (i % 700), 'ISA', i % 5 ? 'BUY' : 'SELL', i % 2 ? 'KRX:005930' : '005930', 'KRW', (i % 97) + 0.5, 1000 + i, '', '', 'bulk ' + i, randId()]);
    let t = Date.now();
    let wrote = await step(`[U4] 시트 끝(${neu.rows}줄)을 넘는 ${area} 에 바로 쓰기`, () => vput(neu.id, area, big));
    if (!wrote && neu.rows < end && await step(`[U4] 줄을 ${end - neu.rows}개 늘리기 (AppendDimension)`, () => batch(neu.id, [{ appendDimension: { sheetId: neu.input, dimension: 'ROWS', length: end - neu.rows } }]))) {
      t = Date.now();
      wrote = await step(`[U4] 늘린 뒤 ${area} 에 쓰기`, () => vput(neu.id, area, big));
    }
    if (!wrote) return;
    const took = Date.now() - t, after = await sheetsOf(neu.id);
    log(`  [U4] 5,000줄 쓰기 ${took}ms, 시트 줄 수 ${neu.rows} → ${after.rows}`, after.rows >= end);
    let c = [];
    const t1 = Date.now();
    for (let i = 0; i < 12; i++) {
      c = pad(await vget(neu.id, 'Calc!B6:B9'), 4, 1).map((r) => r[0]);
      if (c[0] === CT.n + count && isNum(c[2])) break;
      await sleep(2500);
    }
    log(`  [U4] 계산 시트가 새 줄을 집어 감: 거래 ${c[0]}줄 (바라는 값 ${CT.n + count}), 번호 ${c[1]}개, 금액 합 ${JSON.stringify(c[2])}, 쓰고 나서 ${Date.now() - t1}ms 안에 확인`, c[0] === CT.n + count && isNum(c[2]));
    const tail = await vget(neu.id, `Input!K${end}:L${end}`);
    log(`  [U4] 마지막 줄 ${end}: 번호 ${show(tail[0]?.[0] ?? '')}, 배열 수식 금액 ${show(tail[0]?.[1] ?? '')}`, isNum(tail[0]?.[1]));
    log(`  [U4] 입력 규칙 — ${await dvRows(neu.id, [CT.styled, top, end])}`);
    const st = await api(SHEETS + neu.id + '?fields=' + enc(STRUCT));
    const input = (st.sheets || []).find((x) => x.properties.title === 'Input') || {};
    log(`  [U4] 조건부 서식 범위 (시트는 이제 ${after.rows}줄): ${(input.conditionalFormats || []).map((x) => (x.ranges || []).map((r) => a1(r, neu.titles)).join(',')).join(' | ') || '없음'}; 이름 있는 범위 owl_trades = ${a1((st.namedRanges || []).find((n) => n.name === 'owl_trades')?.range || {}, neu.titles)}`);
  });
  await tick('5,000줄 뒤');

  // ---- U7, U2: a copy of a file the app made
  await part('[U7] 사본', async () => {
    const c = await driveCopy(neu.id, 'contract-copy');
    store.set('contractCopy', { id: c.id, at: Date.now() });
    log(`  [U7] files.copy 받아들여짐: ${c.mimeType === GSHEET ? '시트' : c.mimeType}, 앱 표시(appProperties) ${c.appProperties ? JSON.stringify(c.appProperties) : '따라오지 않음'}`, true);
    const v = await part('[U7·U2] 사본을 같은 토큰으로 읽기', () => vget(c.id, 'Input!A5:K5'));
    if (v) log(`  [U7·U2] 사본을 같은 토큰으로 읽음: ${JSON.stringify(v[0] || []).slice(0, 120)}`, (v[0] || []).length > 0);
    await step('[U7] 사본에 쓰기 (Notes!A5)', () => vput(c.id, 'Notes!A5', [['written to the copy']]));
    const st = await part('[U7] 사본 구조 읽기', () => api(SHEETS + c.id + '?fields=' + enc(STRUCT)));
    if (st) log(`  [U7] 사본에 남은 것: 이름 있는 범위 ${(st.namedRanges || []).length}개, 보호 ${(st.sheets || []).reduce((n, x) => n + (x.protectedRanges || []).length, 0)}개, 조건부 서식 ${(st.sheets || []).reduce((n, x) => n + (x.conditionalFormats || []).length, 0)}개`);
  });

  // ---- T8: the version with no edit, then after an edit
  const wait = minutely ? 75000 - (Date.now() - t0) : 0;
  if (wait > 0) { log(`  [T8] NOW() 가 저절로 다시 계산될 때까지 ${Math.round(wait / 1000)}초 기다림`); await sleep(wait); }
  await tick('편집 없이 75초 넘김');
  const quiet = seen.slice();
  if (quiet.length >= 2) {
    const a = quiet[0], b = quiet[quiet.length - 1];
    log(`  [T8] 편집 없는 동안 옛 파일: ${quiet.map((x) => `${x.sec}초 version ${x.version}`).join(' → ')}`);
    log(`  [T8] 그 사이 NOW() ${a.now} → ${b.now} (${a.now !== b.now ? '편집 없이 다시 계산됨' : '그대로: 다시 계산이 일어나지 않아 판정 못 함'}), version ${a.version === b.version ? '그대로' : '바뀜'}, 고친 시각 ${a.modified === b.modified ? '그대로' : `${a.modified} → ${b.modified}`}`, a.now === b.now ? undefined : a.version === b.version);
  }
  // ---- U5: mark the old file as moved, read the banner, rename it
  if (await step('[U5] 옛 파일 Calc!B3 (migrated_to) 에 새 파일 주소 쓰기', () => vput(old.id, 'Calc!B3', [['https://docs.google.com/spreadsheets/d/' + neu.id]]))) {
    await sleep(2500);
    await part('[U5] 안내 칸 읽기', async () => {
      const b = (await vget(old.id, 'Calc!B4'))[0]?.[0];
      log(`  [U5] 안내 수식 칸 Calc!B4: ${JSON.stringify(String(b ?? '').slice(0, 60))}…`, typeof b === 'string' && b.startsWith('This file was upgraded'));
    });
  }
  await part('[U5] 이름 바꾸기', async () => {
    const r = await api(`https://www.googleapis.com/drive/v3/files/${old.id}?fields=name`, { method: 'PATCH', headers: JSONH, body: JSON.stringify({ name: `[옮김] owlfolio spike contract-old ${new Date().toISOString().slice(0, 16)}` }) });
    log(`  [U5] 옛 파일 이름 바꾸기 (files.update): ${r.name}`, String(r.name).startsWith('[옮김]'));
  });
  await tick('한 칸 쓰고 이름 바꾼 직후');
  await sleep(8000);
  await tick('그 8초 뒤');
  const edited = seen.slice(quiet.length - 1);
  log(`  [T8] 한 칸 고친 뒤: ${edited.map((x) => `${x.what} version ${x.version}`).join(' → ')}`, edited.length > 1 ? edited[edited.length - 1].version !== edited[0].version : undefined);
}

// f. Two devices at once, played by one phone: both read, then both write. [T7, simulated]
async function ctTwo() {
  log('10-f 두 기기 동시에 번호 채우기 [T7, 한 폰에서 흉내]');
  const f = await contractFile('contract-two', 'contractTwo');
  const id = f.id, HOLE = 'Input!K10:K19';
  const readIds = async () => pad(await vget(id, `Input!K${CT.first}:K${CT.last}`), CT.n, 1).map((r) => String(r[0]));
  const fills = (ids) => ids.map((v, i) => (v === '' ? { range: `Input!K${CT.first + i}`, values: [[randId()]] } : null)).filter(Boolean);
  const write = (data) => (data.length ? api(`${SHEETS}${id}/values:batchUpdate`, { method: 'POST', headers: JSONH, body: JSON.stringify({ valueInputOption: 'RAW', data }) }) : Promise.resolve({}));
  const tell = (fin, fa, fb) => {
    const a = fa.filter((x) => fin[Number(x.range.split('K')[1]) - CT.first] === x.values[0][0]).length;
    const b = fb.filter((x) => fin[Number(x.range.split('K')[1]) - CT.first] === x.values[0][0]).length;
    const filled = fin.filter((v) => v !== '');
    return { a, b, blank: fin.length - filled.length, dup: filled.length - new Set(filled).size };
  };
  const failed = (rs) => rs.filter((r) => r.status === 'rejected').map((r) => why(r.reason).slice(0, 120));
  await part('차례로 쓰기', async () => {
    await vclear(id, HOLE);
    const [a, b] = [await readIds(), await readIds()];
    const [fa, fb] = [fills(a), fills(b)];
    await write(fa);
    const mid = tell(await readIds(), fa, fb);
    await write(fb);
    const fin = tell(await readIds(), fa, fb);
    log(`  [T7] 둘 다 읽은 뒤 차례로 씀 (빈 번호 ${fa.length}칸): A 가 쓴 직후 A 번호 ${mid.a}칸 → B 가 낡은 읽기로 쓴 뒤 A 번호 ${fin.a}칸, B 번호 ${fin.b}칸, 빈 칸 ${fin.blank}, 겹친 번호 ${fin.dup}`, fin.a === fa.length);
    if (fin.a < fa.length) log(`    A 가 붙여 기억하던 번호 ${fa.length - fin.a}개가 덮여 사라짐 (오류는 없었음)`);
  });
  await part('동시에 쓰기', async () => {
    await vclear(id, HOLE);
    const [a, b] = [await readIds(), await readIds()];
    const [fa, fb] = [fills(a), fills(b)];
    const rs = await Promise.allSettled([write(fa), write(fb)]);
    const fin = tell(await readIds(), fa, fb);
    log(`  [T7] 둘이 정말 동시에 씀 (요청 둘을 한꺼번에): A 번호 ${fin.a}칸, B 번호 ${fin.b}칸${fin.a && fin.b ? ' (섞임)' : ''}, 빈 칸 ${fin.blank}, 겹친 번호 ${fin.dup}; 거부된 요청 ${failed(rs).length}개 ${failed(rs).join(' | ')}`, fin.dup === 0 && fin.blank === 0);
  });
  await part('쓰기 직전에 다시 읽기', async () => {
    await vclear(id, HOLE);
    await readIds(); await readIds();                       // both devices hold a stale read
    const fa = fills(await readIds());                      // A reads again just before writing
    await write(fa);
    const fb = fills(await readIds());                      // B reads again just before writing
    await write(fb);
    const fin = tell(await readIds(), fa, fb);
    log(`  [T7] 쓰기 직전에 다시 읽고 빈 칸만 채움: A 가 ${fa.length}칸 채움, B 가 채울 칸 ${fb.length}칸 → A 번호 ${fin.a}칸 그대로, 겹친 번호 ${fin.dup}`, fin.a === fa.length && fb.length === 0);
    log('    (다시 읽기와 쓰기 사이의 짧은 틈은 남음: 위 "정말 동시에" 줄이 그 틈에서 일어나는 일)');
  });
  // Two devices adding a trade: both found the same first empty row.
  await part('같은 빈 줄에 쓰기', async () => {
    const row = await firstEmpty(id);
    const mk = (who) => [46000, 'ISA', 'BUY', 'KRX:005930', 'KRW', 1, 70000, '', '', 'device ' + who, randId()];
    const rs = await Promise.allSettled(['A', 'B'].map((w) => vput(id, `Input!A${row}:K${row}`, [mk(w)])));
    const got = pad(await vget(id, `Input!A${row}:K${row + 2}`), 3, 11).filter((r) => r[0] !== '');
    log(`  [T7] 두 기기가 같은 빈 줄(${row})에 동시에 거래 쓰기 (values.update): 남은 거래 ${got.length}줄 (${got.map((r) => r[9]).join(', ')}), 거부 ${failed(rs).length}개 — 하나는 오류 없이 사라짐`, got.length === 2);
    const ap = await Promise.allSettled(['A', 'B'].map((w) => api(`${SHEETS}${id}/values/${enc('Input!A4:K')}:append?valueInputOption=RAW&insertDataOption=OVERWRITE`, { method: 'POST', headers: JSONH, body: JSON.stringify({ values: [mk('append ' + w)] }) })));
    const tail = pad(await vget(id, `Input!A${row}:K${row + 6}`), 7, 11).filter((r) => r[0] !== '');
    log(`  [T7] 같은 일을 values.append 로 동시에: 쓴 곳 ${ap.map((r) => (r.status === 'fulfilled' ? r.value.updates?.updatedRange : '거부 ' + why(r.reason).slice(0, 80))).join(' / ')}; ${row}번째 줄부터 거래 ${tail.length}줄 (${tail.map((r) => r[9]).join(', ')})`, tail.filter((r) => String(r[9]).startsWith('device append')).length === 2);
  });
  // The three steps before a write: find the row by ID, compare with what was read, write, read again.
  await part('세 걸음 쓰기', async () => {
    const read = async () => { const v = await vget(id, `Input!A${CT.first}:K`); return pad(v, Math.max(40, v.length), 11); };
    const same = (a, b) => JSON.stringify(a.slice(0, 10)) === JSON.stringify(b.slice(0, 10));
    const seenRows = await read();
    const X = String(seenRows[2][10]), V = seenRows[2];
    if (!(await step('읽은 뒤 누가 A:K 를 정렬함 (SortRange, 날짜 내림차순)', () => batch(id, [sortReq(f, 11)])))) return;
    let now = await read();
    log(`  [T7] 읽을 때 7번째 줄은 번호 ${X}. 정렬 뒤 7번째 줄은 번호 ${now[2][10]} — 줄 번호만 믿고 썼다면 ${String(now[2][10]) === X ? '우연히 같은 거래' : '다른 거래를 고쳤을 것'}`, String(now[2][10]) === X ? undefined : false);
    const at = now.findIndex((r) => String(r[10]) === X);
    log(`  [T7] 걸음 1·2: 번호 ${X} 로 찾으니 ${at < 0 ? '없음' : CT.first + at + '번째 줄'}, 읽었던 값과 ${at >= 0 && same(now[at], V) ? '같음' : '다름'}`, at >= 0 && same(now[at], V));
    if (at >= 0 && await step(`걸음 3: J${CT.first + at} (메모) 쓰기`, () => vput(id, `Input!J${CT.first + at}`, [['edited by test']]))) {
      const back = pad(await vget(id, `Input!A${CT.first + at}:K${CT.first + at}`), 1, 11)[0];
      log(`  [T7] 되읽기: ${CT.first + at}번째 줄 번호 ${back[10]}, 메모 ${JSON.stringify(back[9])}`, String(back[10]) === X && back[9] === 'edited by test');
    }
    // The gap that is left: a sort between the comparison and the write.
    now = await read();
    const Y = String(now[0][10]), W = now[0];
    log(`  [T7] 남는 틈: 번호 ${Y} 를 5번째 줄에서 찾아 값이 같은 것까지 확인함. 바로 그 뒤 누가 정렬함`);
    if (!(await step('확인과 쓰기 사이에 A:K 정렬 (날짜 오름차순)', () => batch(id, [sortReq(f, 11, 'ASCENDING')])))) return;
    if (!(await step('걸음 3: J5 (메모) 쓰기', () => vput(id, 'Input!J5', [['edited in the gap']])))) return;
    const back = pad(await vget(id, 'Input!A5:K5'), 1, 11)[0];
    const hit = String(back[10]) !== Y;
    log(`  [T7] 되읽기: 5번째 줄 번호 ${back[10]} (쓰려던 거래 ${Y}) — ${hit ? `되읽기가 알아챔. 다만 이미 ${back[10]} 의 메모가 덮였음: 되읽기는 사고를 막지 못하고 알릴 뿐` : (same(back.map((v, j) => (j === 9 ? W[9] : v)), W) ? '정렬해도 그 줄이 안 움직여 판정 못 함' : '번호는 같은데 다른 값이 바뀜')}`, hit ? true : undefined);
  });
}

// ---------------------------------------------------------------- 11. #157 laptop experiments (5, 6, 14, 7, 8, 10)
// Every button uploads its own fresh copy of owlfolio-sample.xlsx (Korean, KRW base), except 14-C, which reads the
// copy 14-B made. The workbook facts below come from the product repository's builder (coolbress/owlfolio):
// labels.SHEET_NAMES ('입력' input, '검증' check, '앱 계약' contract), layout.TRADE_FIRST_ROW 5 and TRADE_ROWS 1000
// (rows 5 to 1004), layout.In (A day, B order hidden, C account, D ID hidden, E type, F code, G currency, H quantity,
// I amount, J fee, K to account, L memo), layout.Check (Q message = owl_trade_checks, S code = owl_trade_check_levels),
// check.py ('검증'!A2 verdict, items from row 5: A label, B expected, C the sheet's value).
// Each experiment ends with "EXP <n> RESULT:" lines, then "EXP <n> DONE", or "EXP <n> FAILED:" on the first error.
const X = { input: '입력', check: '검증', file: 'owlfolio-sample.xlsx' };
const qs = (t) => `'${String(t).replace(/'/g, "''")}'`;
const IN = (a) => `${qs(X.input)}!${a}`;
const CHK_A2 = `${qs(X.check)}!A2`, CHK_ITEMS = `${qs(X.check)}!A5:C40`;
const INPUT_NAMES = ['owl_trades', 'owl_trade_checks', 'owl_trade_check_levels'];
const sheetUrl = (id) => `https://docs.google.com/spreadsheets/d/${id}/edit`;
const CROCK = '0123456789ABCDEFGHJKMNPQRSTVWXYZ';
const usedIds = new Set();
// #70's form: t and 8 Crockford base32 characters, never repeated within this page's run.
const crockId = () => { for (;;) { const v = 't' + Array.from(crypto.getRandomValues(new Uint8Array(8)), (b) => CROCK[b % 32]).join(''); if (!usedIds.has(v)) { usedIds.add(v); return v; } } };
const serial = (y, m, d) => Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
const todaySerial = () => { const d = new Date(); return serial(d.getFullYear(), d.getMonth() + 1, d.getDate()); };
const fmt = (v) => (v === undefined || v === null || v === '' ? '(빈 칸)' : typeof v === 'number' ? String(Math.round(v * 1e6) / 1e6) : JSON.stringify(v).slice(0, 80));
const blank12 = () => Array(12).fill('');
const row12 = (r) => pad([r || []], 1, 12)[0];
const isBlankRow = (r) => !(r || []).slice(0, 12).some((x) => x !== '' && x !== null && x !== undefined);
const same = (a, b) => a === b || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b)));
const sameRow = (a, b) => a.every((x, j) => same(x, b[j] ?? ''));
const bytesOf = (s) => new TextEncoder().encode(s).length;
const tokenLeft = () => { const t = store.get('token'); return t ? Math.floor((t.exp - Date.now()) / 60000) : 0; };
const say = (n, text) => log(`EXP ${n} RESULT: ${text}`);
const AMT = 1234567;   // a deposit no sample row has, so its effect on the net deposits is unmistakable

const experiment = (n, minutes, f) => async () => {
  log(`EXP ${n} START`);
  try {
    const left = tokenLeft();
    if (left < minutes + 5) throw new Error(`토큰이 ${left}분 남음 (이 실험은 ${minutes}분쯤). 먼저 "조용히 다시 받기" 나 "구글로 로그인" 을 누른 뒤 다시 누르세요`);
    await f();
    log(`EXP ${n} DONE`, true);
  } catch (e) {
    const status = e.status ?? String(e.message || '').match(/^\d{3}/)?.[0] ?? '-';
    log(`EXP ${n} FAILED: ${status} ${why(e).slice(0, 400)}`, false);
  }
};

// The raw answer, for its size in bytes and its time.
async function apiRaw(url, opts = {}) {
  const t = await need();
  for (let attempt = 0; ; attempt++) {
    const t0 = performance.now();
    const r = await fetch(url, { ...opts, headers: { Authorization: `Bearer ${t}`, ...(opts.headers || {}) } });
    const text = await r.text();
    const ms = Math.round(performance.now() - t0);
    if (r.status === 429 && attempt < 3) { log('429: 분당 한도에 걸림, 30초 쉬고 다시', false); await sleep(30000); continue; }
    if (!r.ok) { const err = new Error(`${r.status} ${text.slice(0, 160)}`); err.body = text; err.status = r.status; throw err; }
    return { text, ms, bytes: bytesOf(text), len: r.headers.get('content-length'), enc: r.headers.get('content-encoding'), url: r.url };
  }
}
// What the browser says went over the wire. Cross-origin sizes are 0 unless the answer carries Timing-Allow-Origin.
async function wire(res) {
  await sleep(300);
  const e = performance.getEntriesByName(res.url).pop();
  const head = `머리글 Content-Length ${res.len ?? '안 보임'}, Content-Encoding ${res.enc ?? '안 보임'}`;
  if (!e) return `${head}; 브라우저 성능 기록에 이 요청이 없음`;
  if (!e.decodedBodySize) return `${head}; 브라우저가 전송 크기를 숨김 (transferSize ${e.transferSize}, encodedBodySize ${e.encodedBodySize}, decodedBodySize ${e.decodedBodySize}; 응답에 Timing-Allow-Origin 이 없으면 0)`;
  return `${head}; 전송 ${e.transferSize}B, 받은 본문 ${e.encodedBodySize}B, 푼 본문 ${e.decodedBodySize}B → ${e.encodedBodySize < e.decodedBodySize ? '압축됨' : '압축 안 됨'}`;
}
async function batchVals(id, list, render = 'UNFORMATTED_VALUE') {
  const q = list.map((r) => 'ranges=' + enc(r)).join('&');
  const r = await api(`${SHEETS}${id}/values:batchGet?${q}&valueRenderOption=${render}&dateTimeRenderOption=SERIAL_NUMBER`);
  const out = {};
  (r.valueRanges || []).forEach((v, i) => { out[list[i]] = v.values || []; });
  return out;
}
async function meta(id) {
  const r = await api(SHEETS + id + '?fields=' + enc('properties(locale,timeZone),namedRanges(name,range),sheets(properties(sheetId,title,hidden,gridProperties(rowCount,columnCount)))'));
  const titles = {}, byTitle = {}, names = {};
  (r.sheets || []).forEach((s) => { titles[s.properties.sheetId ?? 0] = s.properties.title; byTitle[s.properties.title] = s.properties; });
  (r.namedRanges || []).forEach((n) => { names[n.name] = n.range || {}; });
  const input = byTitle[X.input];
  if (!input) throw new Error(`'${X.input}' 시트가 없습니다: ${Object.keys(byTitle).join(', ')}`);
  return { titles, byTitle, names, props: r.properties || {}, inputId: input.sheetId ?? 0, inputRows: input.gridProperties?.rowCount,
    order: (r.sheets || []).map((s) => s.properties.title) };
}
const nameA1 = (m, n) => (m.names[n] ? a1(m.names[n], m.titles) : '(없음)');
const colIndex = (s) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
// A cell key "range|r|c" as an address: a named range's own cells, or a range written in A1.
function where(k, m) {
  const [rg, r, c] = k.split('|');
  const g = m?.names?.[rg];
  if (g) return `${rg} ${m.titles[g.sheetId ?? 0]}!${colName((g.startColumnIndex ?? 0) + Number(c))}${(g.startRowIndex ?? 0) + Number(r) + 1}`;
  const bang = rg.lastIndexOf('!');
  const title = (bang < 0 ? rg : rg.slice(0, bang)).replace(/^'|'$/g, '').replace(/''/g, "'");
  const mm = /^([A-Z]+)(\d+)/.exec(bang < 0 ? 'A1' : rg.slice(bang + 1)) || ['', 'A', '1'];
  return `${title}!${colName(colIndex(mm[1]) + Number(c))}${Number(mm[2]) + Number(r)}`;
}
function cellsOf(s) {
  const m = new Map();
  for (const [k, rows] of Object.entries(s)) rows.forEach((row, r) => row.forEach((v, c) => { if (v !== '' && v !== null && v !== undefined) m.set(`${k}|${r}|${c}`, v); }));
  return m;
}
function diffMaps(a, b, skip = new Set()) {
  const out = [];
  for (const k of new Set([...a.keys(), ...b.keys()])) {
    if (skip.has(k)) continue;
    const x = a.has(k) ? a.get(k) : '', y = b.has(k) ? b.get(k) : '';
    if (!same(x, y)) out.push({ k, a: x, b: y });
  }
  return out;
}
const perRange = (d) => { const c = {}; d.forEach((x) => { const k = x.k.split('|')[0]; c[k] = (c[k] || 0) + 1; }); return Object.entries(c).map(([k, n]) => `${k} ${n}`).join(', ') || '없음'; };
async function waitFor(fn, pred, maxMs, every = 3000) {
  const t0 = Date.now();
  for (;;) {
    const v = await fn();
    if (pred(v)) return { v, ms: Date.now() - t0, ok: true };
    if (Date.now() - t0 > maxMs) return { v, ms: Date.now() - t0, ok: false };
    await sleep(every);
  }
}
// Read until two reads in a row agree (cells in skip left out): the sheet has finished recalculating.
async function settle(read, skip, maxMs = 90000) {
  const t0 = Date.now();
  let prev = cellsOf(await read());
  for (;;) {
    await sleep(4000);
    const s = await read(), cells = cellsOf(s);
    if (diffMaps(prev, cells, skip).length === 0) return { s, cells, ms: Date.now() - t0, settled: true };
    if (Date.now() - t0 > maxMs) { log(`  ${Math.round(maxMs / 1000)}초 안에 값이 멈추지 않음: 마지막 읽기를 씀`, false); return { s, cells, ms: Date.now() - t0, settled: false }; }
    prev = cells;
  }
}
async function fresh(n, label) {
  const id = await upload(X.file, `exp${n}-${label}`);
  log(`EXP ${n} 새 시트 (${label}): ${sheetUrl(id)}`);
  const m = await meta(id);
  log(`  지역 ${m.props.locale}, 시간대 ${m.props.timeZone}; 시트 ${m.order.length}개; '${X.input}' ${m.inputRows}줄 × ${m.byTitle[X.input].gridProperties?.columnCount}열; 이름 있는 범위 ${Object.keys(m.names).length}개, owl_trades = ${nameA1(m, 'owl_trades')}`);
  const t0 = Date.now();
  const w = await waitFor(async () => (await vget(id, CHK_A2))[0]?.[0], (v) => typeof v === 'string' && /일치|다른 항목/.test(v), 120000);
  log(`  검증 시트 A2: ${JSON.stringify(w.v)} (올린 뒤 ${Date.now() - t0}ms)`, typeof w.v === 'string' && w.v.startsWith('모두 일치'));
  return { id, ...m };
}
const money = async (id) => { const r = await batchVals(id, ['owl_net_deposits', `${qs(X.check)}!C5`]); return { net: r.owl_net_deposits[0]?.[0], check: r[`${qs(X.check)}!C5`][0]?.[0] }; };
async function rowsById(id, m) {
  const first = (m.names.owl_trades?.startRowIndex ?? 0) + 1;
  const rows = await vget(id, 'owl_trades');
  const at = {};
  rows.forEach((r, i) => { if (r[3] !== undefined && r[3] !== '') (at[String(r[3])] ||= []).push(first + i); });
  return { at, rows, first };
}
const deposit = (memo, amount = AMT) => [todaySerial(), '', '일반계좌', crockId(), '입금', '', 'KRW', '', amount, '', '', memo];
// Writes one deposit on `row` and waits for the net deposits to move by exactly its amount.
async function countedOn(id, row, label, maxMs = 120000) {
  const now = row12((await vget(id, IN(`A${row}:L${row}`)))[0]);
  if (!isBlankRow(now)) throw new Error(`${row}행이 비어 있지 않아 쓰지 않음: ${JSON.stringify(now)}`);
  const before = await money(id);
  const r = deposit(label);
  await vput(id, IN(`A${row}:L${row}`), [r]);
  const w = await waitFor(() => money(id), (v) => isNum(v.net) && isNum(before.net) && same(v.net, before.net + AMT), maxMs);
  const qs1 = (await vget(id, IN(`Q${row}:S${row}`)))[0] || [];
  log(`  ${row}행에 입금 ${AMT.toLocaleString()} 씀 (ID ${r[3]}): 순입금(owl_net_deposits) ${fmt(before.net)} → ${fmt(w.v.net)}, 검증!C5 ${fmt(before.check)} → ${fmt(w.v.check)}; ${w.ok ? `${w.ms}ms 안에 꼭 그만큼 늘어남` : `${Math.round(maxMs / 1000)}초 동안 ${AMT.toLocaleString()} 만큼 늘지 않음`}; 그 줄 Q 메시지 ${fmt(qs1[0])}, S 코드 ${fmt(qs1[2])}`, w.ok);
  return { ok: w.ok, ms: w.ms, before, after: w.v, msg: qs1[0], level: qs1[2] };
}
async function samplePattern(id) {
  const v = (await vget(id, IN('A5:L21'))).filter((r) => !isBlankRow(r)).map(row12);
  if (!v.length) throw new Error('예시 거래 줄 A5:L21 이 비었습니다');
  return v;
}
// Trades in the sample's own column mix, cycled, dated evenly from 2016-01-04 to 2026-11-30 in row order, each with a
// new ID. Writes RAW in chunks, at most one request every 1.5 seconds. Returns the deposits it added.
async function fillRows(id, pattern, segs, tag, chunk = 2500, rng = IN) {
  const total = segs.reduce((n, [a, b]) => n + b - a + 1, 0);
  const d0 = serial(2016, 1, 4), d1 = serial(2026, 11, 30);
  let i = 0, dep = 0, last = 0;
  const depBy = [];
  for (const [a, b] of segs) {
    depBy.push(-dep);
    for (let s = a; s <= b; s += chunk) {
      const e = Math.min(b, s + chunk - 1), rows = [];
      for (let r = s; r <= e; r++, i++) {
        const row = pattern[i % pattern.length].slice();
        row[0] = d0 + Math.floor((i * (d1 - d0)) / total); row[1] = ''; row[3] = crockId(); row[11] = `${tag} ${i + 1}`;
        if (row[4] === '입금' && isNum(row[8])) dep += row[8];
        if (row[4] === '출금' && isNum(row[8])) dep -= row[8];
        rows.push(row);
      }
      const gap = 1500 - (Date.now() - last);
      if (gap > 0) await sleep(gap);
      last = Date.now();
      const body = JSON.stringify({ values: rows });
      await api(`${SHEETS}${id}/values/${enc(rng(`A${s}:L${e}`))}?valueInputOption=RAW`, { method: 'PUT', headers: JSONH, body });
      log(`  A${s}:L${e} ${rows.length}줄 씀 (요청 ${Math.round(bytesOf(body) / 1024)}KB, ${Date.now() - last}ms)`);
    }
    depBy[depBy.length - 1] += dep;
  }
  return { dep, n: i, depBy };
}

// ---- Exp 5: delete a trade row vs empty its twelve cells
const DEL_ID = 'tCHTG9X14', EMPTY_ID = 't60S8SG8H';   // sample rows 10 (ISA, buy KRX:000660 x8) and 15 (buy NASDAQ:QQQ x5): no other row trades either code
const SCALARS = ['owl_total_assets', 'owl_net_deposits', 'owl_xirr', 'owl_first_day', 'owl_twr', 'owl_from_peak', 'owl_max_drawdown', 'owl_div_ytd', 'owl_div_ttm', 'owl_track_cash', 'owl_warning'];
async function formulaHits(id, m) {
  const v = await batchVals(id, m.order.map(qs), 'FORMULA');
  const pats = [['COUNTA(', /COUNTA\s*\(/i], ['COUNT(', /(^|[^A-Z.])COUNT\s*\(/i], ['ROWS(', /ROWS\s*\(/i], ['LOOKUP(2,1/…)', /LOOKUP\s*\(\s*2\s*,\s*1\s*\//i],
    ['INDEX(…,COUNT…)', /INDEX\s*\([^;]*?,\s*COUNTA?\s*\(/i], ['CHOOSEROWS(…,-1)', /CHOOSEROWS\s*\(.*,\s*-1\s*\)/i], ['MAX(ROW…)', /MAX\s*\(\s*(FILTER\s*\()?ROW/i],
    ['MATCH(…,1 또는 -1) (단순한 것만)', /MATCH\s*\([^()]*,\s*-?1\s*\)/i], ['XLOOKUP(…,-1) (끝에서부터)', /XLOOKUP\s*\(.*,\s*-1\s*\)/i]];
  const hits = pats.map(() => []);
  for (const [rg, rows] of Object.entries(v)) rows.forEach((row, r) => row.forEach((f, c) => {
    if (typeof f !== 'string' || !f.startsWith('=')) return;
    pats.forEach(([, re], i) => { const mm = re.exec(f); if (mm) hits[i].push(`${where(`${rg}|${r}|${c}`)} …${f.slice(Math.max(0, mm.index - 30), mm.index + 70)}…`); });
  }));
  pats.forEach(([label], i) => log(`  수식 찾기 ${label}: 수식 칸 ${hits[i].length}개${hits[i].length ? ' — ' + hits[i].slice(0, 3).join(' | ') : ''}`));
  return pats.map(([label], i) => `${label} ${hits[i].length}`).join(', ');
}
async function exp5() {
  const A = await fresh(5, 'A');
  const names = Object.keys(A.names).sort();
  log(`  처음 이름 있는 범위 ${names.length}개: ${names.map((n) => `${n}=${nameA1(A, n)}`).join(', ')}`);
  const snap = (id, list) => () => batchVals(id, [...list, CHK_A2, CHK_ITEMS]);
  const a0 = cellsOf(await snap(A.id, names)()); await sleep(8000);
  const a0s = await snap(A.id, names)(), a0b = cellsOf(a0s);
  const volA = new Set(diffMaps(a0, a0b).map((d) => d.k));
  log(`  사본 A 를 8초 사이로 두 번 읽음: 저절로 바뀐 칸 ${volA.size}개 (${perRange([...volA].map((k) => ({ k })))}) — 아래 비교에서 뺌`);
  const found = await formulaHits(A.id, A);
  const ids0 = await rowsById(A.id, A);
  const r1 = ids0.at[DEL_ID]?.[0], r2 = ids0.at[EMPTY_ID]?.[0];
  if (!r1 || !r2) throw new Error(`예시 거래 ${DEL_ID}, ${EMPTY_ID} 를 owl_trades 에서 찾지 못함`);
  log(`  지울 줄 ${r1}행: ${JSON.stringify(row12(ids0.rows[r1 - ids0.first]))}`);
  log(`  비울 줄 ${r2}행: ${JSON.stringify(row12(ids0.rows[r2 - ids0.first]))}`);
  await batch(A.id, [{ deleteDimension: { range: { sheetId: A.inputId, dimension: 'ROWS', startIndex: r1 - 1, endIndex: r1 } } }]);
  log(`  deleteDimension '${X.input}' ${r1}행 (startIndex ${r1 - 1}, endIndex ${r1}): 받아들여짐`, true);
  const A1 = await meta(A.id);
  const moved = names.filter((n) => nameA1(A, n) !== nameA1(A1, n)), gone = names.filter((n) => !A1.names[n]);
  log(`  지운 뒤 '${X.input}' ${A.inputRows}줄 → ${A1.inputRows}줄; 범위가 바뀐 이름 ${moved.length}개: ${moved.map((n) => `${n} ${nameA1(A, n)} → ${nameA1(A1, n)}`).join(', ') || '없음'}; 그대로 ${names.length - moved.length}개; 사라진 이름 ${gone.join(', ') || '없음'}`);
  const names1 = names.filter((n) => A1.names[n]);
  const s1 = await settle(snap(A.id, names1), volA);
  log(`  지운 뒤 다시 계산이 멈출 때까지 ${s1.ms}ms`);
  const report = (label, d, m) => {
    const out = d.filter((x) => !INPUT_NAMES.includes(x.k.split('|')[0]));
    log(`  ${label} 바뀐 칸: 모두 ${d.length}개, 범위별 ${perRange(d)}`);
    out.slice(0, 20).forEach((x, i) => log(`    ${label} ${i + 1}: ${where(x.k, m)} ${fmt(x.a)} → ${fmt(x.b)}`));
    return out;
  };
  const d1 = report('줄 지운 뒤', diffMaps(a0b, s1.cells, volA), A1);
  const ids1 = await rowsById(A.id, A1);
  const r2b = ids1.at[EMPTY_ID]?.[0];
  if (!r2b) throw new Error(`지운 뒤 ${EMPTY_ID} 를 찾지 못함`);
  await vput(A.id, IN(`A${r2b}:L${r2b}`), [blank12()]);
  const back = row12((await vget(A.id, IN(`A${r2b}:L${r2b}`)))[0]);
  log(`  ${r2b}행 (지우기 전 ${r2}행) A:L 열두 칸을 "" 로 한 번에 씀 (values.update RAW): 되읽기 ${isBlankRow(back) ? '모두 빈 칸' : JSON.stringify(back)}`, isBlankRow(back));
  const A2 = await meta(A.id);
  const moved2 = names1.filter((n) => nameA1(A1, n) !== nameA1(A2, n));
  const s2 = await settle(snap(A.id, names1), volA);
  log(`  비운 뒤 다시 계산이 멈출 때까지 ${s2.ms}ms; 범위가 바뀐 이름 ${moved2.length}개 ${moved2.join(', ')}`);
  const d2 = report('칸 비운 뒤', diffMaps(s1.cells, s2.cells, volA), A2);

  // The reference: a second fresh copy with both trades deleted as rows. Emptying is "exactly that trade" if A equals it.
  const B = await fresh(5, 'B 기준: 두 줄 다 지움');
  const b0 = cellsOf(await snap(B.id, names)()); await sleep(8000);
  const b0b = cellsOf(await snap(B.id, names)());
  const volB = new Set(diffMaps(b0, b0b).map((d) => d.k));
  const noise = new Set(diffMaps(a0b, b0b).map((d) => d.k));
  log(`  사본 B 에서 저절로 바뀐 칸 ${volB.size}개; 손대기 전 A 와 B 가 다른 칸 ${noise.size}개 (${perRange([...noise].map((k) => ({ k })))}) — A·B 비교에서 뺌`);
  const idsB = await rowsById(B.id, B);
  const rb = [idsB.at[DEL_ID]?.[0], idsB.at[EMPTY_ID]?.[0]];
  if (!rb[0] || !rb[1]) throw new Error('사본 B 에서 예시 거래를 찾지 못함');
  await batch(B.id, rb.sort((x, y) => y - x).map((r) => ({ deleteDimension: { range: { sheetId: B.inputId, dimension: 'ROWS', startIndex: r - 1, endIndex: r } } })));
  log(`  사본 B: ${rb.join('행, ')}행을 deleteDimension 한 번의 batchUpdate 로 지움 (아래 줄 먼저)`, true);
  const B1 = await meta(B.id);
  const sB = await settle(snap(B.id, names.filter((n) => B1.names[n])), volB);
  const skip = new Set([...volA, ...volB, ...noise]);
  const strip = (mp) => new Map([...mp].filter(([k]) => !INPUT_NAMES.includes(k.split('|')[0])));
  const dAB = diffMaps(strip(s2.cells), strip(sB.cells), skip);
  log(`  A(한 줄 지우고 한 줄 비움) 와 B(두 줄 지움) 의 차이, 입력 줄 이름 셋 빼고, 뺀 칸 ${skip.size}개: ${dAB.length}칸, 범위별 ${perRange(dAB)}`, dAB.length === 0);
  dAB.slice(0, 20).forEach((x, i) => log(`    A≠B ${i + 1}: ${where(x.k, A2)} A ${fmt(x.a)} / B ${fmt(x.b)}`));
  const list = async (id) => (await vget(id, 'owl_trades')).filter((r) => !isBlankRow(r)).map((r) => JSON.stringify(row12(r)));
  const [la, lb] = [await list(A.id), await list(B.id)];
  const sameList = la.length === lb.length && la.every((x, i) => x === lb[i]);
  log(`  빈 줄을 빼고 본 owl_trades 거래: A ${la.length}줄, B ${lb.length}줄, 순서까지 같음 ${sameList ? '예' : '아니오'}`, sameList);
  log('  합계 나란히 (처음 A | 줄 지운 뒤 A | 칸 비운 뒤 A | 두 줄 지운 B):');
  SCALARS.forEach((n) => { const k = `${n}|0|0`; log(`    ${n}: ${fmt(a0b.get(k))} | ${fmt(s1.cells.get(k))} | ${fmt(s2.cells.get(k))} | ${fmt(sB.cells.get(k))}`); });
  for (let i = 0; i < 36; i++) {
    const lab = a0b.get(`${CHK_ITEMS}|${i}|0`);
    if (lab === undefined) continue;
    const k = `${CHK_ITEMS}|${i}|2`;
    log(`    검증 ${5 + i}행 ${lab}: ${fmt(a0b.get(k))} | ${fmt(s1.cells.get(k))} | ${fmt(s2.cells.get(k))} | ${fmt(sB.cells.get(k))}`);
  }
  const v = (c) => fmt(c.get(`${CHK_A2}|0|0`));
  say(5, `deleteDimension ${r1}행: '${X.input}' ${A.inputRows}→${A1.inputRows}줄; owl_trades ${nameA1(A, 'owl_trades')}→${nameA1(A1, 'owl_trades')}, owl_trade_checks ${nameA1(A, 'owl_trade_checks')}→${nameA1(A1, 'owl_trade_checks')}, owl_trade_check_levels ${nameA1(A, 'owl_trade_check_levels')}→${nameA1(A1, 'owl_trade_check_levels')}; 범위가 바뀐 이름 ${moved.length}/${names.length} (${moved.join(', ') || '없음'}), 사라진 이름 ${gone.length}`);
  say(5, `줄 지운 뒤 바뀐 값 (입력 줄 이름 셋과 저절로 바뀌는 칸 ${volA.size}개 빼고): ${d1.length}칸, 범위별 ${perRange(d1)}`);
  say(5, `${r2b}행 열두 칸 비운 뒤: 범위가 바뀐 이름 ${moved2.length}개; 바뀐 값 (같은 조건) ${d2.length}칸, 범위별 ${perRange(d2)}`);
  say(5, `칸 비운 A 와 두 줄을 지운 B 의 값 차이 (입력 줄 이름 셋, 저절로 바뀌는 칸, 처음부터 A·B 가 다른 칸 모두 ${skip.size}개 빼고): ${dAB.length}칸${dAB.length ? ' — ' + perRange(dAB) : ''}; 빈 줄 뺀 거래 목록 같음 ${sameList ? '예' : '아니오'}`);
  say(5, `검증 시트 A2: 처음 ${v(a0b)} → 줄 지운 뒤 ${v(s1.cells)} → 칸 비운 뒤 ${v(s2.cells)}; B ${v(sB.cells)} (B열은 예시 거래 전체로 미리 계산한 값이라 거래를 빼면 '다름' 이 나옴)`);
  say(5, `시트 수식 찾기 (모든 시트, FORMULA): ${found}`);
}

// ---- Exp 6: a trade on row 1,005, then 20,000 trade rows and one open-ended read
async function exp6() {
  const f = await fresh(6, 'rows');
  const id = f.id;
  let rows = f.inputRows;
  if (rows < 1005) {
    await batch(id, [{ appendDimension: { sheetId: f.inputId, dimension: 'ROWS', length: 1005 - rows } }]);
    log(`  '${X.input}' 가 ${rows}줄이라 appendDimension 으로 ${1005 - rows}줄 늘려 1,005행을 만듦 (서식·입력 규칙 없는 줄)`);
    rows = 1005;
  } else log(`  '${X.input}' 가 이미 ${rows}줄: 1,005행이 있음`);
  const c1005 = await countedOn(id, 1005, 'exp6 1,005행');
  const m1 = await meta(id);
  log(`  1,005행에 쓴 뒤 owl_trades = ${nameA1(m1, 'owl_trades')}`);
  // Fill to 20,000 trade rows: rows 5 to 20,004, the sample's 17 and row 1,005 kept.
  const LAST = 20004;
  if (rows < LAST) {
    await batch(id, [{ appendDimension: { sheetId: f.inputId, dimension: 'ROWS', length: LAST - rows } }]);
    log(`  appendDimension ${LAST - rows}줄: '${X.input}' ${rows} → ${LAST}줄`);
  }
  const pattern = await samplePattern(id);
  const firstFill = 5 + pattern.length;
  const before = await money(id);
  const t0 = Date.now();
  const { dep, n, depBy } = await fillRows(id, pattern, [[firstFill, 1004], [1006, LAST]], 'exp6');
  const wrote = Date.now();
  log(`  ${n}줄 씀 (${firstFill}~1,004행, 1,006~${LAST.toLocaleString()}행), ${wrote - t0}ms; 그 안의 입금 합 ${dep.toLocaleString()} (모두 KRW), 그중 1,004행까지 ${depBy[0].toLocaleString()}`);
  // Row 1,005 said whether rows below the block are counted: wait for the total that matches its answer.
  const wantBlock = before.net + depBy[0];
  const want = c1005.ok ? before.net + dep : wantBlock;
  log(`  바라는 순입금: ${want.toLocaleString()} (${c1005.ok ? '1,005행이 셈에 들어갔으므로 2만 줄 모두' : '1,005행이 셈에 안 들어갔으므로 5~1,004행만'}); 5~1,004행만이면 ${wantBlock.toLocaleString()}, 모두면 ${(before.net + dep).toLocaleString()}`);
  let seen = before.net, changes = 0;
  const w = await waitFor(async () => {
    const v = await money(id);
    if (!same(v.net, seen) && changes++ < 8) log(`    쓰고 ${Math.round((Date.now() - wrote) / 1000)}초: 순입금 ${fmt(v.net)}`);
    seen = v.net;
    return v;
  }, (v) => isNum(v.net) && same(v.net, want), 600000, 5000);
  log(`  다시 계산: 순입금 ${fmt(before.net)} → ${fmt(w.v.net)} (바라는 값 ${want.toLocaleString()}), ${w.ok ? `마지막 쓰기부터 ${w.ms}ms 안에 맞음 (5초마다 확인)` : '10분 안에 맞지 않음'}`, w.ok);
  const cnt = (await vget(id, IN(`D5:D${LAST}`))).filter((r) => r[0] !== undefined && r[0] !== '').length;
  log(`  D열(ID)이 찬 줄 ${cnt.toLocaleString()}개`, cnt === 20000);
  const base = `${SHEETS}${id}/values`;
  const opt = 'valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=SERIAL_NUMBER';
  const measure = async (label, url) => {
    performance.clearResourceTimings();
    const res = await apiRaw(url);
    const body = JSON.parse(res.text);
    const nrows = body.values ? body.values.length : (body.valueRanges || []).reduce((k, x) => k + (x.values || []).length, 0);
    const w = await wire(res);
    log(`  읽기 ${label}: ${nrows.toLocaleString()}줄, 응답 ${res.bytes.toLocaleString()}B (${(res.bytes / 1048576).toFixed(2)}MB), ${res.ms}ms; ${w}`);
    return { nrows, ...res, wire: w };
  };
  const all = await measure(`${X.input}!A5:L (끝 줄 없음)`, `${base}/${enc(IN('A5:L'))}?${opt}`);
  const half = await measure(`${X.input}!A5:L10004 (1만 줄)`, `${base}/${enc(IN('A5:L10004'))}?${opt}`);
  const one = await measure(`owl_trades (이름, 1,000줄)`, `${base}/owl_trades?${opt}`);
  const two = await measure('한 요청에 둘: A5:L10004 + A10005:L', `${base}:batchGet?ranges=${enc(IN('A5:L10004'))}&ranges=${enc(IN('A10005:L'))}&${opt}`);
  // A split read whose second range starts below the sheet's last row (the sheet lost rows since the app last looked).
  let past;
  try { const r = await apiRaw(`${base}:batchGet?ranges=${enc(IN('A5:L10004'))}&ranges=${enc(IN(`A${LAST + 1}:L`))}&${opt}`); past = `받아들여짐 (${r.bytes}B)`; }
  catch (e) { past = `거부 ${e.status} — ${why(e).slice(0, 200)}`; }
  log(`  둘째 범위가 시트 끝(${LAST}행) 아래에서 시작하는 읽기 A${LAST + 1}:L : ${past}`);
  say(6, `시트의 마지막 줄 아래에서 시작하는 범위 (A${LAST + 1}:L, 시트는 ${LAST}줄) 를 함께 읽기: ${past}`);
  say(6, `1,005행 (이름 owl_trades ${nameA1(m1, 'owl_trades')} 바로 아래) 에 쓴 입금 ${AMT.toLocaleString()}: 합계에 ${c1005.ok ? `들어감 (${c1005.ms}ms)` : '들어가지 않음'}; 순입금 ${fmt(c1005.before.net)} → ${fmt(c1005.after.net)}; 그 줄 Q 메시지 ${fmt(c1005.msg)}`);
  say(6, `거래 20,000줄 (5~${LAST.toLocaleString()}행) 채운 뒤 순입금 ${w.ok ? `맞음, 마지막 쓰기부터 ${w.ms}ms` : `10분 안에 맞지 않음 (${fmt(w.v.net)}, 바라는 값 ${want})`}; ID 찬 줄 ${cnt}`);
  say(6, `끝 줄 없는 읽기 A5:L UNFORMATTED: ${all.nrows}줄, ${all.bytes}B, ${all.ms}ms; 1만 줄 ${half.bytes}B ${half.ms}ms; owl_trades 1,000줄 ${one.bytes}B ${one.ms}ms; 둘로 나눈 한 요청 ${two.bytes}B ${two.ms}ms`);
  say(6, `압축 (끝 줄 없는 읽기): ${all.wire}`);
}

// ---- Exp 6, second form. The first form filled the template to 20,000 trade rows at once and the sheet stopped
// answering reads (503 after 42 minutes). This one measures the read on a plain tab no formula reads, then grows the
// template's trades in steps, each read cut off after 30 seconds and each step given four minutes.
async function getT(url, ms = 30000) {
  const t = await need(), c = new AbortController(), timer = setTimeout(() => c.abort(), ms), t0 = performance.now();
  try {
    const r = await fetch(url, { headers: { Authorization: `Bearer ${t}` }, signal: c.signal });
    const text = await r.text();
    return { ok: r.ok, status: r.status, text, ms: Math.round(performance.now() - t0) };
  } catch (e) { return { ok: false, status: e.name === 'AbortError' ? `${ms / 1000}초 안에 답 없음` : String(e.message || e), text: '', ms: Math.round(performance.now() - t0) }; }
  finally { clearTimeout(timer); }
}
async function exp6b() {
  const f = await fresh('6B', 'steps');
  const id = f.id, RAW = 'raw', R = (a) => `${qs(RAW)}!${a}`, LAST = 20004;
  const pattern = await samplePattern(id);
  // Part 1: the size and time of the read, on 20,000 plain rows.
  await batch(id, [{ addSheet: { properties: { title: RAW, gridProperties: { rowCount: LAST, columnCount: 12 } } } }]);
  log(`  새 탭 '${RAW}' (${LAST}줄 × 12열, 어떤 수식도 읽지 않음) 에 거래 꼴 2만 줄을 씀`);
  await fillRows(id, pattern, [[5, LAST]], 'exp6raw', 2500, R);
  const base = `${SHEETS}${id}/values`, opt = 'valueRenderOption=UNFORMATTED_VALUE&dateTimeRenderOption=SERIAL_NUMBER';
  const measure = async (label, url) => {
    performance.clearResourceTimings();
    const res = await apiRaw(url);
    const body = JSON.parse(res.text);
    const nrows = body.values ? body.values.length : (body.valueRanges || []).reduce((k, x) => k + (x.values || []).length, 0);
    const w = await wire(res);
    log(`  읽기 ${label}: ${nrows.toLocaleString()}줄, 응답 ${res.bytes.toLocaleString()}B (${(res.bytes / 1048576).toFixed(2)}MB), ${res.ms}ms; ${w}`);
    return { nrows, ...res, wire: w };
  };
  const all = await measure('raw!A5:L (끝 줄 없음, 2만 줄)', `${base}/${enc(R('A5:L'))}?${opt}`);
  const half = await measure('raw!A5:L10004 (1만 줄)', `${base}/${enc(R('A5:L10004'))}?${opt}`);
  const one = await measure('raw!A5:L1004 (1,000줄)', `${base}/${enc(R('A5:L1004'))}?${opt}`);
  const two = await measure('한 요청에 둘: A5:L10004 + A10005:L', `${base}:batchGet?ranges=${enc(R('A5:L10004'))}&ranges=${enc(R('A10005:L'))}&${opt}`);
  let past;
  try { const r = await apiRaw(`${base}:batchGet?ranges=${enc(R('A5:L10004'))}&ranges=${enc(R(`A${LAST + 1}:L`))}&${opt}`); past = `받아들여짐 (${r.bytes}B)`; }
  catch (e) { past = `거부 ${e.status} — ${why(e).slice(0, 200)}`; }
  say('6B', `수식 없는 탭의 거래 꼴 2만 줄, UNFORMATTED: 끝 줄 없는 읽기 ${all.nrows}줄 ${all.bytes}B ${all.ms}ms; 1만 줄 ${half.bytes}B ${half.ms}ms; 1,000줄 ${one.bytes}B ${one.ms}ms; 둘로 나눈 한 요청 ${two.bytes}B ${two.ms}ms`);
  say('6B', `압축 (끝 줄 없는 읽기): ${all.wire}`);
  say('6B', `시트의 마지막 줄 아래에서 시작하는 범위 (A${LAST + 1}:L, 탭은 ${LAST}줄) 를 함께 읽기: ${past}`);
  // Part 2: the template's own trades, grown in steps.
  const moneyUrl = `${base}:batchGet?ranges=owl_net_deposits&ranges=${enc(CHK_A2)}&${opt}`;
  const net = async () => { const r = await getT(moneyUrl); if (!r.ok) return { err: r.status, ms: r.ms }; const v = JSON.parse(r.text).valueRanges || []; return { net: v[0]?.values?.[0]?.[0], verdict: v[1]?.values?.[0]?.[0], ms: r.ms }; };
  let have = pattern.length, rows = f.inputRows, cur = (await net()).net;
  log(`  처음: 거래 ${have}줄, 순입금 ${fmt(cur)}`);
  const steps = [];
  for (const N of [1000, 2000, 5000, 10000]) {
    const end = 4 + N;
    if (rows < end) { await batch(id, [{ appendDimension: { sheetId: f.inputId, dimension: 'ROWS', length: end - rows } }]); log(`  appendDimension ${end - rows}줄: '${X.input}' ${rows} → ${end}줄`); rows = end; }
    const { dep, n } = await fillRows(id, pattern, [[5 + have, end]], `exp6b-${N}`);
    const want = cur + dep, t0 = Date.now();
    let v, fails = 0;
    for (;;) {
      v = await net();
      if (v.err) { fails++; log(`    ${N}줄, 쓰고 ${Math.round((Date.now() - t0) / 1000)}초: 읽기 실패 (${v.err})`, false); }
      if (isNum(v.net) && same(v.net, want)) break;
      if (Date.now() - t0 > 240000) break;
      await sleep(4000);
    }
    const ok = isNum(v.net) && same(v.net, want), ms = Date.now() - t0;
    log(`  거래 ${N.toLocaleString()}줄 (${n}줄 더 씀): 순입금 ${ok ? `${fmt(v.net)} 로 맞음, 쓰고 ${ms}ms, 마지막 읽기 ${v.ms}ms` : `4분 안에 맞지 않음 (마지막 ${v.err ? '읽기 실패 ' + v.err : fmt(v.net)}, 바라는 값 ${want})`}; 읽기 실패 ${fails}번; 검증 A2 ${fmt(v.verdict)}`, ok);
    steps.push(`${N.toLocaleString()}줄 ${ok ? `${Math.round(ms / 1000)}초 (읽기 ${v.ms}ms)` : '4분 안에 안 됨'}`);
    if (!ok) break;
    have = N; cur = want;
  }
  say('6B', `양식의 거래를 늘려 가며 순입금이 맞을 때까지 (읽기마다 30초, 단계마다 4분 한도): ${steps.join(' → ')}`);
}

// ---- Exp 14: growing the block
async function dvRowsX(id, rows, max) {
  const ok = rows.filter((r) => r <= max);
  if (!ok.length) return { text: '읽을 줄 없음', count: {} };
  const q = ok.map((r) => 'ranges=' + enc(IN(`A${r}:L${r}`))).join('&');
  const g = await api(`${SHEETS}${id}?${q}&fields=${enc('sheets(properties(title),data(startRow,rowData(values(dataValidation(condition(type),strict),userEnteredFormat(numberFormat(type,pattern))))))')}`);
  const count = {}, parts = {};
  ((g.sheets || []).find((s) => s.properties?.title === X.input)?.data || []).forEach((d) => {
    const cells = d.rowData?.[0]?.values || [], r = (d.startRow ?? 0) + 1;
    const dv = cells.map((c, j) => (c.dataValidation ? `${colName(j)}=${c.dataValidation.condition?.type}` : null)).filter(Boolean);
    count[r] = dv.length;
    parts[r] = `${r}행 규칙 ${dv.length}칸 [${dv.join(' ')}] 서식 A=${cells[0]?.userEnteredFormat?.numberFormat?.pattern ?? '없음'} D=${cells[3]?.userEnteredFormat?.numberFormat?.pattern ?? '없음'}`;
  });
  return { text: ok.map((r) => parts[r] ?? `${r}행 응답에 없음`).join(' / '), count };
}
async function facts14(id, label, dvList) {
  const m = await meta(id);
  const st = await api(SHEETS + id + '?fields=' + enc('sheets(properties(sheetId,title),conditionalFormats(ranges),basicFilter(range))'));
  const inp = (st.sheets || []).find((s) => s.properties.title === X.input) || {};
  const rules = inp.conditionalFormats || [];
  const ends = {}, starts = {};
  rules.forEach((c) => (c.ranges || []).forEach((r) => { ends[r.endRowIndex ?? '끝 없음'] = (ends[r.endRowIndex ?? '끝 없음'] || 0) + 1; starts[(r.startRowIndex ?? 0) + 1] = (starts[(r.startRowIndex ?? 0) + 1] || 0) + 1; }));
  const endsText = Object.entries(ends).map(([k, v]) => `${k}행 ${v}개`).join(', ');
  const filter = inp.basicFilter ? a1(inp.basicFilter.range || {}, m.titles) : '없음';
  const dv = await dvRowsX(id, dvList, m.inputRows);
  const ids = await rowsById(id, m);
  const anchor = (await vget(id, IN(`T995:T${m.inputRows}`))).findIndex((r) => r[0] === '.');
  log(`  [${label}] '${X.input}' ${m.inputRows}줄; owl_trades ${nameA1(m, 'owl_trades')}, owl_trade_checks ${nameA1(m, 'owl_trade_checks')}, owl_trade_check_levels ${nameA1(m, 'owl_trade_check_levels')}`);
  log(`  [${label}] 조건부 서식 규칙 ${rules.length}개, 범위의 첫 줄: ${Object.entries(starts).map(([k, v]) => `${k}행 ${v}개`).join(', ')}; 끝 줄: ${endsText}`);
  log(`  [${label}] 필터 범위 ${filter}; 끝 표시 '.' (T열) ${anchor < 0 ? '찾지 못함' : `${995 + anchor}행`}`);
  log(`  [${label}] 입력 규칙·서식 — ${dv.text}`);
  const span = (n) => { const g = m.names[n]; return g ? `${(g.startRowIndex ?? 0) + 1}-${g.endRowIndex}` : '없음'; };
  return { m, rows: m.inputRows, names: Object.fromEntries(INPUT_NAMES.map((n) => [n, nameA1(m, n)])), sameRows: new Set(INPUT_NAMES.map(span)).size === 1, ends: endsText, filter, dv: dv.count, ids, anchor: anchor < 0 ? null : 995 + anchor };
}
async function fillBlock(f, tag) {
  const pattern = await samplePattern(f.id);
  const before = await money(f.id);
  const { dep, n } = await fillRows(f.id, pattern, [[5 + pattern.length, 1004]], tag);
  const w = await waitFor(() => money(f.id), (v) => isNum(v.net) && same(v.net, before.net + dep), 180000, 4000);
  log(`  ${n}줄 채워 5~1,004행이 모두 거래: 순입금 ${fmt(before.net)} → ${fmt(w.v.net)} (바라는 값 ${(before.net + dep).toLocaleString()}), ${w.ok ? `${w.ms}ms 안에 맞음` : '3분 안에 맞지 않음'}`, w.ok);
}
const facts14Say = (n, b, a, what) => {
  say(n, `${what}: '${X.input}' ${b.rows}→${a.rows}줄; owl_trades ${b.names.owl_trades}→${a.names.owl_trades}; owl_trade_checks ${b.names.owl_trade_checks}→${a.names.owl_trade_checks}; owl_trade_check_levels ${b.names.owl_trade_check_levels}→${a.names.owl_trade_check_levels}; 세 이름이 같은 줄 ${a.sameRows ? '예' : '아니오'}`);
  say(n, `조건부 서식 범위의 끝 줄: 전 ${b.ends} → 뒤 ${a.ends}; 필터 범위 ${b.filter} → ${a.filter}; 끝 표시 '.' ${b.anchor ?? '없음'}행 → ${a.anchor ?? '없음'}행`);
  say(n, `입력 규칙이 있는 칸 (A~L 12칸 중): 전 ${Object.entries(b.dv).map(([r, k]) => `${r}행 ${k}`).join(', ')} / 뒤 ${Object.entries(a.dv).map(([r, k]) => `${r}행 ${k}`).join(', ')}`);
};
async function exp14api() {
  const f = await fresh('14A', 'api');
  await fillBlock(f, 'exp14');
  const b = await facts14(f.id, '끼우기 전', [1003, 1004, 1005]);
  const lastId = String(row12(b.ids.rows[1004 - b.ids.first])[3]);
  const net0 = (await money(f.id)).net;
  await batch(f.id, [{ insertDimension: { range: { sheetId: f.inputId, dimension: 'ROWS', startIndex: 1003, endIndex: 2003 }, inheritFromBefore: true } }]);
  log(`  insertDimension '${X.input}' 1,000줄, 1,004행 앞 (startIndex 1003, endIndex 2003), inheritFromBefore true: 받아들여짐`, true);
  const a = await facts14(f.id, '끼운 뒤', [1003, 1004, 1500, 2003, 2004, 2005]);
  const net1 = (await money(f.id)).net;
  const lastNow = a.ids.at[lastId] || [];
  log(`  옛 1,004행 거래 ${lastId}: 지금 ${lastNow.join(',') || '이름 범위 안에 없음'}행; 순입금 끼우기 전 ${fmt(net0)}, 뒤 ${fmt(net1)}`, same(net0, net1));
  const c = await countedOn(f.id, 1004, 'exp14 새 줄 1,004행');
  facts14Say('14A', b, a, 'insertDimension 1,000줄 (1,004행 앞, inheritFromBefore)');
  say('14A', `옛 1,004행 거래는 ${lastNow.join(',') || '(owl_trades 안에 없음)'}행; 끼운 뒤 순입금 ${same(net0, net1) ? '그대로' : `${fmt(net0)} → ${fmt(net1)}`}; 새 줄 1,004행에 쓴 입금 ${AMT.toLocaleString()} 합계에 ${c.ok ? '들어감' : '들어가지 않음'}, Q ${fmt(c.msg)}, S ${fmt(c.level)}`);
}
async function exp14hand() {
  const f = await fresh('14B', 'hand');
  await fillBlock(f, 'exp14hand');
  const b = await facts14(f.id, '손 삽입 전', [1003, 1004, 1005]);
  const lastId = String(row12(b.ids.rows[1004 - b.ids.first])[3]);
  store.set('exp14hand', { id: f.id, at: Date.now(), before: { rows: b.rows, names: b.names, sameRows: b.sameRows, ends: b.ends, filter: b.filter, dv: b.dv, anchor: b.anchor }, lastId, net: (await money(f.id)).net });
  log(`  할 일: 위 주소를 열고 '${X.input}' 탭에서 1004 행 번호를 오른쪽 클릭 → "아래에 행 1개 삽입". 다른 것은 바꾸지 말고, 끝나면 "실험 14-다" 를 누르세요`);
  say('14B', `손으로 늘릴 사본 준비: ${sheetUrl(f.id)} ; '${X.input}' ${b.rows}줄, owl_trades ${b.names.owl_trades}, 1,004행 거래 ${lastId}`);
}
async function exp14read() {
  const s = store.get('exp14hand');
  if (!s) throw new Error('14-나 가 만든 사본이 없습니다. 먼저 "실험 14-나" 를 누르세요');
  log(`EXP 14C 읽는 시트 (14-나 가 만듦, ${ago(Date.now() - s.at)} 전): ${sheetUrl(s.id)}`);
  const a = await facts14(s.id, '손 삽입 뒤', [1003, 1004, 1005, 1006]);
  if (a.rows === s.before.rows) log(`  줄 수가 ${a.rows} 그대로: 손으로 끼운 줄이 없는 것 같음`, false);
  const lastNow = a.ids.at[s.lastId] || [];
  log(`  1,004행이던 거래 ${s.lastId}: 지금 ${lastNow.join(',') || 'owl_trades 안에 없음'}행`);
  const c = await countedOn(s.id, 1005, 'exp14 손으로 끼운 1,005행');
  facts14Say('14C', s.before, a, '손으로 "아래에 행 1개 삽입" (1,004행)');
  say('14C', `1,004행이던 거래는 ${lastNow.join(',') || '(owl_trades 안에 없음)'}행; 새 줄 1,005행에 쓴 입금 ${AMT.toLocaleString()} 합계에 ${c.ok ? '들어감' : '들어가지 않음'}, Q ${fmt(c.msg)}, S ${fmt(c.level)}`);
}

// ---- Exp 7: two writers at once, #168's chosen method against values.append
async function exp7copy(label) {
  const f = await fresh(7, label);
  await vput(f.id, IN('A10:L10'), [blank12()]);
  await vput(f.id, IN('A16:L21'), Array.from({ length: 6 }, blank12));
  const ids = await rowsById(f.id, f);
  const used = ids.rows.map((r, i) => (isBlankRow(r) ? null : ids.first + i)).filter(Boolean);
  log(`  10행과 16~21행을 비움: 거래가 있는 줄 ${used.join(',')} (${used.length}개)`, used.length === 10);
  return { ...f, ten: Object.fromEntries(used.map((r) => [String(row12(ids.rows[r - ids.first])[3]), r])) };
}
const mk7 = (method, round, who) => { const r = deposit(`exp7 ${method} r${round} ${who}`, 10000 + round * 10 + (who === 'A' ? 1 : 2)); return r; };
async function chosen(f, round, who) {
  const row = mk7('chosen', round, who), tries = [];
  for (let k = 0; k < 3; k++) {
    const v = await vget(f.id, 'owl_trades');
    let i = 0;
    while (i < v.length && !isBlankRow(v[i])) i++;
    if (i >= 1000) return { id: row[3], who, tries, result: 'full' };
    const r = f.first + i;
    await vput(f.id, IN(`A${r}:L${r}`), [row]);
    const back = row12((await vget(f.id, IN(`A${r}:L${r}`)))[0]);
    const ok = sameRow(row, back);
    tries.push({ r, ok, other: back[3] });
    if (ok) return { id: row[3], who, tries, result: 'saved', row: r };
  }
  return { id: row[3], who, tries, result: 'gave up' };
}
async function appended(f, round, who) {
  const row = mk7('append', round, who);
  const r = await api(`${SHEETS}${f.id}/values/owl_trades:append?valueInputOption=RAW&insertDataOption=OVERWRITE`, { method: 'POST', headers: JSONH, body: JSON.stringify({ values: [row] }) });
  const ur = r.updates?.updatedRange || '';
  const mm = /^(.*)!([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(ur);
  const title = mm ? mm[1].replace(/^'|'$/g, '').replace(/''/g, "'") : null;
  const back = ur ? row12((await vget(f.id, ur))[0]) : [];
  return { id: row[3], who, ur, title, row: mm ? Number(mm[3]) : null, cols: mm ? `${mm[2]}:${mm[4] || mm[2]}` : null, ok: ur ? sameRow(row, back) : false, other: back[3] };
}
async function exp7half(f, method) {
  const g = f.names.owl_trades;
  f.first = (g.startRowIndex ?? 0) + 1;
  const res = [];
  const t0 = Date.now();
  for (let round = 1; round <= 20; round++) {
    const pair = await Promise.all(['A', 'B'].map((w) => (method === 'chosen' ? chosen(f, round, w) : appended(f, round, w))));
    res.push(...pair.map((p) => ({ ...p, round })));
    const d = (p) => (method === 'chosen'
      ? p.tries.map((t) => `${t.r}행 ${t.ok ? '되읽기 맞음' : `되읽기 다름 (D=${fmt(t.other)})`}`).join(' → ') + (p.result === 'gave up' ? ' → 세 번 다 다름, 멈춤' : p.result === 'full' ? ' → 빈 줄 없음' : '')
      : `${p.ur || '(updatedRange 없음)'} ${p.ok ? '되읽기 맞음' : `되읽기 다름 (D=${fmt(p.other)})`}`);
    log(`  r${String(round).padStart(2, '0')} ${method}: A ${d(pair[0])} / B ${d(pair[1])}`);
    await sleep(4000);
  }
  log(`  20번 ${Math.round((Date.now() - t0) / 1000)}초; 3초 뒤 시트 전체를 다시 읽어 확인`);
  await sleep(3000);
  const m = await meta(f.id);
  const all = await vget(f.id, IN('A5:L'));
  const at = {};
  all.forEach((r, i) => { if (r[3]) (at[String(r[3])] ||= []).push(5 + i); });
  const g2 = m.names.owl_trades || {};
  const [lo, hi] = [(g2.startRowIndex ?? 0) + 1, g2.endRowIndex];
  const lost = res.filter((p) => !at[p.id]), twice = res.filter((p) => (at[p.id] || []).length > 1);
  const tenOk = Object.entries(f.ten).filter(([id, r]) => (at[id] || []).includes(r)).length;
  const rowsLanded = res.map((p) => (at[p.id] || [])[0]).filter(Boolean);
  const hole = res.filter((p) => (at[p.id] || []).includes(10)).map((p) => `r${p.round} ${p.who}`);
  lost.forEach((p) => log(`    잃음: r${p.round} ${p.who} ${p.id} (${method === 'chosen' ? `${p.result}, 마지막 되읽기 ${p.tries.at(-1)?.ok ? '맞음' : '다름'}` : `${p.ur}, 되읽기 ${p.ok ? '맞음' : '다름'}`})`, false));
  log(`  owl_trades 처음 ${nameA1(f, 'owl_trades')} → 끝 ${nameA1(m, 'owl_trades')}; 처음 거래 열 개 중 제자리 ${tenOk}/10; 거래가 든 줄 범위 ${Math.min(...rowsLanded)}~${Math.max(...rowsLanded)}`);
  if (method === 'chosen') {
    const retries = res.reduce((n, p) => n + p.tries.length - 1, 0), noticed = res.reduce((n, p) => n + p.tries.filter((t) => !t.ok).length, 0);
    const missed = lost.filter((p) => p.result === 'saved');
    say(7, `정한 방법 (#168: owl_trades 새로 읽기 → 맨 위 빈 줄 → values.update 한 번 → 되읽기, 세 번까지): 거래 40건 중 남음 ${40 - lost.length}, 잃음 ${lost.length}, 두 줄에 있음 ${twice.length}; 되읽기가 덮임을 알아챈 횟수 ${noticed} (다시 시도 ${retries}번), 세 번 다 실패 ${res.filter((p) => p.result === 'gave up').length}건`);
    say(7, `정한 방법: 되읽기는 저장됐다 했는데 끝에 없는 거래 ${missed.length}건${missed.length ? ' (' + missed.map((p) => `r${p.round} ${p.who} ${p.row}행`).join(', ') + ')' : ''}; 10행(처음의 빈 줄)에 든 거래 ${hole.join(', ') || '없음'}; 처음 거래 열 개 제자리 ${tenOk}/10; owl_trades ${nameA1(m, 'owl_trades')}`);
  } else {
    const outBlock = res.filter((p) => p.title !== X.input || p.row < 5 || p.row > 1004);
    const outName = res.filter((p) => p.title !== m.titles[g2.sheetId ?? 0] || p.row < lo || p.row > hi || p.cols !== 'A:L');
    const unseen = res.filter((p) => !p.ok);
    say(7, `values.append (owl_trades, OVERWRITE, RAW): 거래 40건 중 남음 ${40 - lost.length}, 잃음 ${lost.length}, 두 줄에 있음 ${twice.length}; 되읽기가 제 ID 를 못 본 것 ${unseen.length}건; 쓴 곳(updatedRange) 의 줄 ${res.map((p) => p.row).join(',')}`);
    say(7, `values.append: 5~1,004행 밖 ${outBlock.length}건${outBlock.length ? ' (' + outBlock.map((p) => `r${p.round} ${p.who} ${p.ur}`).join(', ') + ')' : ''}; owl_trades (${nameA1(m, 'owl_trades')}) 밖이거나 A:L 이 아닌 것 ${outName.length}건; 10행(처음의 빈 줄)에 든 거래 ${hole.join(', ') || '없음'}; 처음 거래 열 개 제자리 ${tenOk}/10`);
  }
}
async function exp7() {
  const a = await exp7copy('정한 방법');
  const b = await exp7copy('append');
  log('  가. 정한 방법 (#168), 두 기기가 동시에, 20번');
  await exp7half(a, 'chosen');
  log('  나. values.append (OVERWRITE, 범위 owl_trades), 두 기기가 동시에, 20번');
  await exp7half(b, 'append');
}

// ---- Exp 8: the spreadsheet's locale changed to de_DE, then fr_FR
async function exp8() {
  const f = await fresh(8, 'locale');
  const id = f.id, loc0 = f.props.locale;
  const read = () => batchVals(id, f.order.map(qs));
  const o1 = cellsOf(await read()); await sleep(10000);
  const o2s = await read(), o2 = cellsOf(o2s);
  const vol = new Set(diffMaps(o1, o2).map((d) => d.k));
  log(`  원래 지역 ${loc0}: 모든 시트 ${f.order.length}개를 10초 사이로 두 번 읽음 (값 있는 칸 ${o2.size}개); 저절로 바뀐 칸 ${vol.size}개 (${perRange([...vol].map((k) => ({ k })))}) — 비교에서 뺌`);
  const setLocale = async (loc) => {
    await batch(id, [{ updateSpreadsheetProperties: { properties: { locale: loc }, fields: 'locale' } }]);
    const p = (await api(SHEETS + id + '?fields=properties(locale)')).properties;
    log(`  지역을 ${loc} 로: 되읽은 지역 ${p.locale}`, p.locale === loc);
    await sleep(5000);
    const s = await settle(read, vol);
    log(`  다시 계산이 멈출 때까지 ${s.ms + 5000}ms`);
    return { got: p.locale, cells: s.cells };
  };
  const out = {};
  for (const loc of ['de_DE', 'fr_FR']) {
    const s = await setLocale(loc);
    const d = diffMaps(o2, s.cells, vol);
    out[loc] = { d, got: s.got };
    log(`  ${loc}: 다른 칸 ${d.length}개, 시트별 ${perRange(d)}`);
    d.slice(0, 20).forEach((x, i) => log(`    ${loc} 차이 ${i + 1}: ${where(x.k)} ${fmt(x.a)} → ${fmt(x.b)}`));
  }
  const back = await setLocale(loc0);
  const dr = diffMaps(o2, back.cells, vol), drk = new Set(dr.map((x) => x.k));
  log(`  원래 지역 ${loc0} 로 되돌린 뒤에도 처음과 다른 칸 ${dr.length}개 (${perRange(dr)})`);
  for (const loc of ['de_DE', 'fr_FR']) {
    const { d, got } = out[loc];
    say(8, `${loc} (되읽은 지역 ${got}): 처음(${loc0})과 다른 칸 ${d.length}개, 시트별 ${perRange(d)}; 그중 ${loc0} 로 되돌린 뒤에도 다른 칸 ${d.filter((x) => drk.has(x.k)).length}개; 저절로 바뀌는 칸 ${vol.size}개는 뺌`);
  }
  say(8, `${loc0} 로 되돌린 뒤 처음과 다른 칸 ${dr.length}개${dr.length ? ' — ' + dr.slice(0, 5).map((x) => `${where(x.k)} ${fmt(x.a)}→${fmt(x.b)}`).join(' | ') : ''}`);
}

// ---- Exp 10: the size of one problem row, with its format and as #153's two values
async function exp10() {
  const f = await fresh(10, 'row');
  const id = f.id, first = (f.names.owl_trade_check_levels?.startRowIndex ?? 4) + 1;
  let lv = await vget(id, 'owl_trade_check_levels');
  let i = lv.findIndex((r) => r[0] === 1);
  if (i < 0) {
    const ids = await rowsById(id, f);
    const k = ids.rows.findIndex((r) => r[4] === '입금');
    if (k < 0) throw new Error('문제 줄도 입금 줄도 없음');
    const r = ids.first + k;
    await vput(id, IN(`H${r}`), [[1]]);
    log(`  문제로 표시된 줄이 없어 ${r}행(입금)의 수량 H${r} 에 1 을 씀 (#153 의 시험과 같은 문제)`);
    const w = await waitFor(async () => (await vget(id, 'owl_trade_check_levels'))[r - first]?.[0], (v) => v === 1, 60000);
    if (!w.ok) throw new Error(`${r}행의 코드가 60초 안에 1 이 되지 않음 (${fmt(w.v)})`);
    lv = await vget(id, 'owl_trade_check_levels');
    i = r - first;
  }
  const r = first + i;
  const msg = (await vget(id, IN(`Q${r}`)))[0]?.[0];
  log(`  문제 줄 ${r}행: 메시지 ${fmt(msg)}, 코드 ${fmt(lv[i]?.[0])}`);
  const grid = await apiRaw(`${SHEETS}${id}?ranges=${enc(IN(`A${r}:S${r}`))}&fields=${enc('sheets(data(rowData(values)))')}`);
  const color = await apiRaw(`${SHEETS}${id}?ranges=${enc(IN(`Q${r}`))}&fields=${enc('sheets(data(rowData(values(formattedValue,effectiveFormat(textFormat(foregroundColor,foregroundColorStyle))))))')}`);
  const two = await apiRaw(`${SHEETS}${id}/values:batchGet?ranges=${enc(IN(`Q${r}`))}&ranges=${enc(IN(`S${r}`))}&valueRenderOption=UNFORMATTED_VALUE`);
  const colorAll = await apiRaw(`${SHEETS}${id}?ranges=${enc(IN('Q5:Q1004'))}&fields=${enc('sheets(data(rowData(values(formattedValue,effectiveFormat(textFormat(foregroundColor,foregroundColorStyle))))))')}`);
  const twoAll = await apiRaw(`${SHEETS}${id}/values:batchGet?ranges=owl_trade_checks&ranges=owl_trade_check_levels&valueRenderOption=UNFORMATTED_VALUE`);
  const fg = (JSON.parse(color.text).sheets || []).find((s) => s.data?.[0]?.rowData)?.data?.[0]?.rowData?.[0]?.values?.[0]?.effectiveFormat?.textFormat;
  log(`  ${r}행 A:S 그리드 데이터 (모든 칸 정보, 서식 포함): ${grid.bytes}B, ${grid.ms}ms`);
  log(`  ${r}행 메시지 칸 Q 하나, 보이는 값과 글자색만: ${color.bytes}B, ${color.ms}ms; 글자색 ${JSON.stringify(fg?.foregroundColor ?? fg?.foregroundColorStyle ?? null)}`);
  log(`  ${r}행 #153 의 두 값 (Q${r} 메시지, S${r} 코드, UNFORMATTED): ${two.bytes}B, ${two.ms}ms — ${two.text.replace(/\s+/g, ' ').slice(0, 200)}`);
  log(`  1,000줄 전체: Q5:Q1004 보이는 값+글자색 ${colorAll.bytes}B ${colorAll.ms}ms / 두 이름 값 ${twoAll.bytes}B ${twoAll.ms}ms`);
  say(10, `문제 줄 ${r}행 (메시지 ${fmt(msg)}, 코드 ${fmt(lv[i]?.[0])}): 서식 포함 A:S 그리드 데이터 ${grid.bytes}B; 메시지 칸의 보이는 값+글자색 ${color.bytes}B; #153 의 두 값 ${two.bytes}B`);
  say(10, `1,000줄: 메시지 열의 보이는 값+글자색 ${colorAll.bytes}B, 두 이름(owl_trade_checks, owl_trade_check_levels) 값 ${twoAll.bytes}B`);
}

// ---------------------------------------------------------------- test 13 (experiment 9): copy, rename, move, bin
// A Sheets file the app made and marked with its own key (owlfolioSpike9, never the real app's owlfolioData).
// Nothing here deletes or bins anything; the person does that in Drive, and each check reports what the API says.
const E9_KEY = 'owlfolioSpike9';
const DRIVE = 'https://www.googleapis.com/drive/v3/files';
async function e9Raw(url) {
  const t = await need();
  const r = await fetch(url, { headers: { Authorization: `Bearer ${t}` } });
  const text = await r.text();
  let j = null; try { j = JSON.parse(text); } catch { /* not JSON */ }
  return { status: r.status, ok: r.ok, j, text };
}
async function e9Create() {
  const have = store.get('exp9.id');
  if (have) { log(`시험 파일이 이미 기억돼 있습니다 (${have}). 새로 만들지 않음. 새로 만들려면 "기억한 파일 잊기" 를 먼저`, false); return; }
  const name = `owlfolio spike exp9 ${new Date().toLocaleString('sv-SE').slice(0, 16).replace(' ', 'T')}`;
  const f = await api(`${DRIVE}?fields=id,name,parents,appProperties`, { method: 'POST', headers: JSONH,
    body: JSON.stringify({ name, mimeType: GSHEET, appProperties: { [E9_KEY]: '1' } }) });
  store.set('exp9.id', f.id);
  log(`시험 파일 만듦: ${f.name}`, true);
  log(`  id ${f.id}, 꼬리표 ${JSON.stringify(f.appProperties)}, 폴더 ${JSON.stringify(f.parents)}`);
  log(`  https://docs.google.com/spreadsheets/d/${f.id}/edit`);
}
function e9Forget() {
  const had = store.get('exp9.id');
  localStorage.removeItem('spike.exp9.id');
  log(had ? `기억한 파일 잊음 (${had}). 드라이브의 파일은 그대로` : '기억한 파일이 없었습니다');
}
async function e9Check() {
  const label = $('e9label').value.trim() || '(이름 없음)';
  const id = store.get('exp9.id');
  log(`── 지금 상태 확인: ${label} ──`);
  if (!id) log('기억한 파일이 없습니다 (a, b 는 건너뜀)', false);
  else {
    const a = await e9Raw(`${DRIVE}/${id}?fields=${enc('id,name,trashed,explicitlyTrashed,parents,appProperties,modifiedTime,ownedByMe,capabilities(canEdit,canTrash)')}`);
    if (a.ok) {
      const f = a.j || {};
      log(`  a. 기억한 ID 로 열기: HTTP ${a.status}, 이름 "${f.name}", 휴지통 ${f.trashed}, 직접 넣음 ${f.explicitlyTrashed}, 폴더 ${JSON.stringify(f.parents)}, 꼬리표 ${JSON.stringify(f.appProperties)}`, true);
      log(`     고친 때 ${f.modifiedTime}, 내 파일 ${f.ownedByMe}, 고칠 수 있음 ${f.capabilities?.canEdit}, 휴지통에 넣을 수 있음 ${f.capabilities?.canTrash}`);
    } else {
      const e = a.j?.error || {};
      log(`  a. 기억한 ID 로 열기: HTTP ${a.status}, ${e.message || a.text.slice(0, 200)}, 이유 ${e.errors?.[0]?.reason || '-'}`, false);
    }
    const b = await e9Raw(`${SHEETS}${id}/values/A1`);
    if (b.ok) log(`  b. 시트 A1 읽기: HTTP ${b.status}, ${JSON.stringify(b.j?.values ?? '빈 칸')}`, true);
    else log(`  b. 시트 A1 읽기: HTTP ${b.status}, ${b.j?.error?.message || b.text.slice(0, 200)}`, false);
  }
  const list = async (tag, q) => {
    const r = await e9Raw(`${DRIVE}?q=${enc(q)}&fields=${enc('files(id,name,trashed,parents,createdTime,appProperties)')}&pageSize=50`);
    if (!r.ok) { log(`  ${tag}: HTTP ${r.status}, ${r.j?.error?.message || r.text.slice(0, 200)}`, false); return; }
    const files = r.j?.files || [];
    log(`  ${tag}: ${files.length}개`, true);
    files.forEach((f) => log(`     ${f.name} | ${f.id} | 휴지통 ${f.trashed} | 폴더 ${JSON.stringify(f.parents)}${f.id === id ? ' ← 기억한 파일' : ''}${tag.startsWith('e.') ? ` | 꼬리표 ${f.appProperties?.[E9_KEY] === '1' ? '있음' : '없음'}` : ''}`));
  };
  const mk = `appProperties has { key='${E9_KEY}' and value='1' }`;
  await list('c. 꼬리표 검색 (휴지통 아님)', `${mk} and trashed = false`);
  await list('d. 꼬리표 검색 (휴지통만)', `${mk} and trashed = true`);
  await list('e. 이름 검색 (비교용)', "name contains 'owlfolio spike exp9'");
}

// ---------------------------------------------------------------- wiring
let busy = false;
const run = (f) => async () => {
  if (busy) { log('앞의 일이 아직 진행 중입니다. 기록에 끝 줄이 나온 뒤 누르세요'); return; }
  busy = true;
  document.querySelectorAll('button').forEach((b) => { if (!['copy', 'clear'].includes(b.id)) b.disabled = true; });
  try { await f(); } catch (e) { log(String(e.message || e), false); }
  busy = false;
  document.querySelectorAll('button').forEach((b) => { b.disabled = false; });
  log('— 끝 —');
};
$('cid').value = store.get('cid') || '';
$('saveCid').onclick = () => { store.set('cid', $('cid').value.trim()); client = null; log('클라이언트 ID 저장'); };
$('login').onclick = run(() => ask('로그인 누름', 'consent'));
$('silent').onclick = run(() => ask('조용히 다시 받기 누름', ''));
$('modeB').onclick = () => { store.set('modeB', !store.get('modeB')); log(`B 방식 ${store.get('modeB') ? '켬' : '끔'}`); $('modeB').textContent = store.get('modeB') ? 'B 방식 끄기 (지금 켜짐)' : 'B 방식 켜기 (지금 꺼짐)'; };
$('loginB').onclick = () => redirectLogin('B 로그인 누름', '');
$('silentB').onclick = () => redirectLogin('B 조용히 누름', 'none');
$('create').onclick = run(create);
$('find').onclick = run(find);
$('read').onclick = run(() => read());
$('write').onclick = run(write);
$('wake').onclick = run(wake);
$('checkSample').onclick = run(() => checkSample());
$('sortL').onclick = run(() => sortTest('L', 'typed-only'));
$('sortP').onclick = run(() => sortTest('P', 'with-formulas'));
$('checkShuffled').onclick = run(() => checkSample('owlfolio-sample-shuffled.xlsx', 'template-shuffled'));
$('perfRow').onclick = run(() => perf('row'));
$('perfDate').onclick = run(() => perf('date'));
$('histDaily').onclick = run(() => assetHistory('daily'));
$('histWeekly').onclick = run(() => assetHistory('weekly'));
$('histAgain').onclick = run(historyAgain);
$('ctKeep').onclick = run(ctKeep);
$('ctSetup').onclick = run(ctSetup);
$('ctRows').onclick = run(ctRows);
$('ctIdCol').onclick = run(ctIdCol);
$('ctMove').onclick = run(ctMove);
$('ctTwo').onclick = run(ctTwo);
$('e5').onclick = run(experiment(5, 15, exp5));
$('e6').onclick = run(experiment(6, 25, exp6));
$('e6b').onclick = run(experiment('6B', 25, exp6b));
$('e14a').onclick = run(experiment('14A', 10, exp14api));
$('e14b').onclick = run(experiment('14B', 5, exp14hand));
$('e14c').onclick = run(experiment('14C', 5, exp14read));
$('e7').onclick = run(experiment(7, 15, exp7));
$('e8').onclick = run(experiment(8, 10, exp8));
$('e10').onclick = run(experiment(10, 5, exp10));
$('e9make').onclick = run(e9Create);
$('e9forget').onclick = run(async () => e9Forget());
$('e9check').onclick = run(e9Check);
$('copy').onclick = () => navigator.clipboard.writeText(store.get('log', []).join('\n')).then(() => log('기록 복사함'));
$('clear').onclick = () => { store.set('log', []); render(); };
render();

// ---------------------------------------------------------------- method B: whole-page redirect, no popup
// The popup (method A) left a window behind in the installed app. Method B leaves the page for Google and
// comes back with the token in the address's fragment. prompt=none asks Google to answer without any screen.
const REDIRECT = location.origin + location.pathname;
function redirectLogin(how, prompt) {
  const cid = store.get('cid');
  if (!cid) { log('클라이언트 ID 를 먼저 저장하세요', false); return; }
  const state = Math.random().toString(36).slice(2);
  store.set('redir', { state, how, prompt: prompt || '(없음)', t0: Date.now() });
  log(`B: 구글로 페이지 이동 (${how}, prompt=${prompt || '없음'})`);
  const q = new URLSearchParams({ client_id: cid, redirect_uri: REDIRECT, response_type: 'token', scope: SCOPE, state });
  if (prompt) q.set('prompt', prompt);
  // With several Google accounts on the phone, Google cannot answer prompt=none unless it is told which one.
  const hint = store.get('hint');
  if (hint) q.set('login_hint', hint);
  log(`B: 계정 힌트 ${hint ? '있음' : '없음'}`);
  location.assign('https://accounts.google.com/o/oauth2/v2/auth?' + q);
}
// Which account this is, kept on this phone only and never written to the log. drive.file is enough to ask.
async function saveHint() {
  try {
    const r = await api('https://www.googleapis.com/drive/v3/about?fields=user(emailAddress)');
    if (r.user?.emailAddress) { store.set('hint', r.user.emailAddress); log('계정 힌트 저장함 (이 폰에만, 기록에는 적지 않음)', true); }
    else log('계정 힌트를 받지 못함', false);
  } catch (e) { log(`계정 힌트 실패: ${String(e.message || e).slice(0, 80)}`, false); }
}
// Returns true when this page load is the way back from Google.
function takeRedirectAnswer() {
  if (!/access_token=|error=/.test(location.hash)) return false;
  const h = new URLSearchParams(location.hash.slice(1));
  history.replaceState(null, '', REDIRECT);          // the token must not stay in the address
  const r = store.get('redir') || {};
  const took = r.t0 ? `${Date.now() - r.t0}ms` : '?';
  if (h.get('state') !== r.state) { log('B: 돌아왔지만 state 가 달라 버림', false); return true; }
  if (h.get('error')) { log(`B: 실패 (${r.how}, prompt=${r.prompt}): ${h.get('error')}, ${took}`, false); store.set('redirFailed', Date.now()); return true; }
  const exp = Number(h.get('expires_in') || 0);
  store.set('token', { value: h.get('access_token'), exp: Date.now() + exp * 1000, at: Date.now() });
  log(`B: 토큰 받음 (${r.how}, prompt=${r.prompt}), ${Math.round(exp / 60)}분 유효, 떠났다 돌아오는 데 ${took}`, true);
  return true;
}

// ---------------------------------------------------------------- #157 experiment 1: PKCE, no client secret
// Asks Google for a code instead of a token, then tries to swap the code for tokens with the PKCE verifier
// and no client secret. The log records the status, the error words and whether each token came back,
// never a token or the code; nothing from the answer is kept.
const b64url = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
async function exp1Start() {
  const cid = store.get('cid');
  if (!cid) { log('클라이언트 ID 를 먼저 저장하세요', false); return; }
  const verifier = b64url(crypto.getRandomValues(new Uint8Array(32)));
  const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  const state = 'e1' + Math.random().toString(36).slice(2);
  store.set('pkce', { state, verifier, t0: Date.now() });
  log('EXP 1 START: 구글로 페이지 이동 (response_type=code, PKCE S256, access_type=offline, prompt=consent)');
  const q = new URLSearchParams({ client_id: cid, redirect_uri: REDIRECT, response_type: 'code', scope: SCOPE, state,
    code_challenge: challenge, code_challenge_method: 'S256', access_type: 'offline', prompt: 'consent' });
  const hint = store.get('hint');
  if (hint) q.set('login_hint', hint);
  location.assign('https://accounts.google.com/o/oauth2/v2/auth?' + q);
}
// Returns true when this page load is the way back from experiment 1; the exchange itself goes on after.
function takeCodeAnswer() {
  const s = new URLSearchParams(location.search);
  if (!s.get('state') || !(s.get('code') || s.get('error'))) return false;
  history.replaceState(null, '', REDIRECT);          // the code must not stay in the address
  const p = store.get('pkce') || {};
  store.set('pkce', null);
  if (s.get('state') !== p.state) { log('EXP 1 FAILED: 돌아왔지만 state 가 달라 버림', false); return true; }
  if (s.get('error')) { log(`EXP 1 FAILED: 구글이 코드를 주지 않음: ${s.get('error')}`, false); return true; }
  log('EXP 1: 코드 받음. 비밀 값(client secret) 없이 토큰으로 바꾸기를 시도함', true);
  const body = new URLSearchParams({ client_id: store.get('cid'), code: s.get('code'), code_verifier: p.verifier,
    grant_type: 'authorization_code', redirect_uri: REDIRECT });
  fetch('https://oauth2.googleapis.com/token', { method: 'POST', body })
    .then(async (r) => {
      const j = await r.json().catch(() => ({}));
      log(`EXP 1: 응답 HTTP ${r.status}; error=${j.error || '(없음)'}; error_description=${j.error_description || '(없음)'}`);
      log(`EXP 1: access_token ${j.access_token ? '있음' : '없음'}; refresh_token ${j.refresh_token ? '있음' : '없음'}; expires_in=${j.expires_in ?? '(없음)'}`, !!j.access_token);
      log('EXP 1 DONE');
    })
    .catch((e) => log(`EXP 1 FAILED: 요청이 가지 못함: ${String(e.message || e).slice(0, 120)}`, false));
  return true;
}
$('e1').onclick = () => exp1Start();

window.addEventListener('load', () => {
  const standalone = matchMedia('(display-mode: standalone)').matches;
  const back = takeRedirectAnswer() || takeCodeAnswer();
  const t = store.get('token');
  const modeB = !!store.get('modeB');
  log(`앱 열림: ${standalone ? '설치된 앱' : '브라우저 탭'}, ${navigator.userAgent.match(/Android [\d.]+|iPhone OS [\d_]+|Mac OS X [\d_]+|Windows NT [\d.]+/)?.[0] || ''}, 방식 ${modeB ? 'B(페이지 이동)' : 'A(창)'}${back ? ', 구글에서 돌아옴' : ''}`);
  $('modeB').textContent = modeB ? 'B 방식 끄기 (지금 켜짐)' : 'B 방식 켜기 (지금 꺼짐)';
  if (!t) return;
  log(`지난 토큰: 받은 지 ${ago(Date.now() - t.at)}, ${t.exp > Date.now() ? '아직 유효' : '끝남'}`);
  if (t.exp > Date.now() && !store.get('hint')) saveHint();
  if (t.exp > Date.now() || back) return;
  if (modeB) {
    // Test 5 with method B: leave for Google and come back without any screen. One try only, never a loop.
    if (Date.now() - (store.get('redirFailed') || 0) > 60000) setTimeout(() => redirectLogin('열자마자 자동 (누름 없음)', 'none'), 800);
    else log('B: 방금 자동 시도가 실패해서 다시 하지 않음. 아래 "B: 로그인" 을 누르세요');
  } else {
    // Test 5 with method A: try to renew without a tap. A blocked popup is itself the answer.
    setTimeout(() => ask('열자마자 자동 (누름 없음)', '').catch(() => {}), 1500);
  }
});
// 14. What the real app's client can see in Drive. Read-only; the token stays in this function.
const E14_CID = '640629077499-4ii24i90uqivh5tme94ugq4vh0nsdni7.apps.googleusercontent.com';
async function e14Look() {
  log('실제 앱의 눈으로 보기: 로그인 창을 엽니다');
  const token = await new Promise((resolve, reject) => {
    const c = google.accounts.oauth2.initTokenClient({ client_id: E14_CID, scope: 'https://www.googleapis.com/auth/drive.file',
      callback: (r) => (r.access_token ? resolve(r.access_token) : reject(new Error(r.error || 'no token'))),
      error_callback: (e) => reject(new Error(e.type || 'popup')) });
    c.requestAccessToken({ prompt: '' });
  });
  const get = async (url) => {
    const r = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
    return { status: r.status, body: await r.json().catch(() => ({})) };
  };
  const me = await get('https://www.googleapis.com/drive/v3/about?fields=user(emailAddress)');
  const mail = me.body.user?.emailAddress || '?';
  log(`  계정: ${mail.slice(0, 3)}…@${mail.split('@')[1] || '?'} (HTTP ${me.status})`);
  const fields = enc('files(id,name,mimeType,trashed,createdTime,modifiedTime,parents,appProperties)');
  const list = async (tag, q) => {
    const r = await get(`${DRIVE}?${q ? `q=${enc(q)}&` : ''}fields=${fields}&pageSize=100`);
    const files = r.body.files || [];
    log(`  ${tag}: HTTP ${r.status}, ${files.length}개${r.body.error ? ` (${r.body.error.message})` : ''}`, r.status === 200);
    files.forEach((f) => log(`     ${f.name} | ${f.mimeType.split('.').pop()} | ${f.id} | 휴지통 ${f.trashed} | 만든 때 ${f.createdTime} | 꼬리표 ${JSON.stringify(f.appProperties || null)}`));
  };
  const mark = "appProperties has { key='owlfolioData' and value='1' }";
  await list('a. 앱이 볼 수 있는 모든 파일 (조건 없음)', '');
  await list('b. 앱의 검색 그대로', `mimeType='${GSHEET}' and ${mark} and trashed=false`);
  await list('c. 꼬리표만', mark);
  await list('d. 시트이기만 (꼬리표 조건 없음)', `mimeType='${GSHEET}' and trashed=false`);
  log('  — 끝 —');
}
document.getElementById('e14look').onclick = () => e14Look().catch((e) => log(`실제 앱의 눈으로 보기 실패: ${e.message}`, false));
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');
