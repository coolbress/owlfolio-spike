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
  store.set('log', lines.slice(-400));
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
    if (!r.ok) throw new Error(`${r.status} ${body.slice(0, 160)}`);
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

window.addEventListener('load', () => {
  const standalone = matchMedia('(display-mode: standalone)').matches;
  const back = takeRedirectAnswer();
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
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');
