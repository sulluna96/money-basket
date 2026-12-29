/**
 * 우리집 머니바구니 · 구글 시트 연동용 Google Apps Script (Code.gs)
 *
 * [설정 방법]
 * 1. 새 구글 시트를 만들고 상단 메뉴 [확장 프로그램] -> [Apps Script] 클릭
 * 2. 기본으로 들어있는 코드를 모두 지우고 이 파일의 내용을 그대로 붙여넣기
 * 3. 아래 APP_PIN 값을 부부만 아는 비밀번호로 변경 (예: '20270101' 또는 원하는 문자열)
 * 4. 저장(Ctrl+S / Cmd+S) 후 [배포] -> [새 배포] 클릭
 *    - 유형: 웹 앱
 *    - 실행 주체: 나 (Me)
 *    - 액세스 권한: 모든 사용자 (Anyone)
 *      ※ URL만 알아도 아래 APP_PIN 없이는 읽기/쓰기가 차단됩니다.
 * 5. 발급된 "웹 앱 URL (https://script.google.com/macros/s/.../exec)"을 복사해서
 *    우리집 머니바구니 앱의 [설정·백업] -> [구글 시트 연결]에 입력!
 *
 * [보안 팁]
 * 스크립트 편집기 좌측 [프로젝트 설정(톱니바퀴)] -> [스크립트 속성]에
 * 속성 이름: APP_PIN / 값: 비밀번호 를 등록해 두면 코드에 비밀번호를 남기지 않고도 동작합니다.
 */

const CONFIG = {
  // ▼ 여기에 부부만 아는 비밀번호를 입력하세요 (CHANGE_ME 그대로 두면 보안상 거부됩니다)
  APP_PIN: 'CHANGE_ME',
  SHEET_RAW: '_raw_data',
  SHEET_SUMMARY: '월별요약',
  SHEET_BASKETS: '바구니현황',
  SHEET_DETAILS: '수입지출상세',
  CHUNK_SIZE: 40000 // 구글 시트 셀 1개당 최대 50,000자 제한 대비 안전 분할
};

function getConfiguredPin_() {
  try {
    const prop = PropertiesService.getScriptProperties().getProperty('APP_PIN');
    if (prop && prop.trim()) return prop.trim();
  } catch (e) {
    // ignore
  }
  return String(CONFIG.APP_PIN || '').trim();
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function safeEqual_(a, b) {
  const sa = String(a ?? '');
  const sb = String(b ?? '');
  if (sa.length !== sb.length) return false;
  let diff = 0;
  for (let i = 0; i < sa.length; i++) {
    diff |= sa.charCodeAt(i) ^ sb.charCodeAt(i);
  }
  return diff === 0;
}

function getOrCreateSheet_(ss, name, hide) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (hide && !sh.isSheetHidden()) {
    try { sh.hideSheet(); } catch (e) {}
  }
  return sh;
}

function readRawSnapshot_(ss) {
  const sh = ss.getSheetByName(CONFIG.SHEET_RAW);
  if (!sh || sh.getLastRow() < 2) {
    return { exists: false, updatedAt: '', state: null };
  }
  const metaRow = sh.getRange(1, 1, 1, 3).getValues()[0];
  const updatedAt = String(metaRow[1] || '');
  const chunkCount = Number(metaRow[2] || 0);
  if (chunkCount <= 0) {
    return { exists: false, updatedAt: '', state: null };
  }
  const values = sh.getRange(2, 1, chunkCount, 1).getValues();
  const joined = values.map(r => String(r[0] || '')).join('');
  if (!joined) {
    return { exists: false, updatedAt: '', state: null };
  }
  const state = JSON.parse(joined);
  return { exists: true, updatedAt, state };
}

function writeRawSnapshot_(ss, stateJson, updatedAt, updatedBy) {
  const sh = getOrCreateSheet_(ss, CONFIG.SHEET_RAW, true);
  sh.clearContents();
  const chunks = [];
  for (let i = 0; i < stateJson.length; i += CONFIG.CHUNK_SIZE) {
    chunks.push([stateJson.slice(i, i + CONFIG.CHUNK_SIZE)]);
  }
  if (chunks.length === 0) chunks.push(['{}']);

  sh.getRange(1, 1, 1, 4).setValues([['updatedAt', updatedAt, chunks.length, String(updatedBy || 'web')]]);
  sh.getRange(2, 1, chunks.length, 1).setValues(chunks);
}

function formatHeaderRow_(sh, colCount) {
  const headerRange = sh.getRange(1, 1, 1, colCount);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#f1f5f9');
  headerRange.setHorizontalAlignment('center');
  sh.setFrozenRows(1);
}

function ownerLabel_(state, ownerKey) {
  if (ownerKey === '남편') return (state.meta && state.meta.spouseA) || '남편';
  if (ownerKey === '아내') return (state.meta && state.meta.spouseB) || '아내';
  return '공동';
}

function isMonthEntered_(md) {
  if (!md) return false;
  const hasInc = (md.incomes || []).some(x => (Number(x.amount) || 0) !== 0);
  const hasExp = (md.expenses || []).some(x => (Number(x.amount) || 0) !== 0);
  const hasFlow = md.basketFlow && Object.keys(md.basketFlow).some(k => {
    const f = md.basketFlow[k];
    return f && ((Number(f.deposit) || 0) !== 0 || (Number(f.withdraw) || 0) !== 0 || (f.ending !== null && f.ending !== undefined && f.ending !== ''));
  });
  return hasInc || hasExp || hasFlow;
}

/**
 * 보기 쉬운 리포트 시트 3개(월별요약, 바구니현황, 수입지출상세) 자동 갱신
 */
function refreshReadableSheets_(ss, state) {
  const baskets = Array.isArray(state.baskets) ? state.baskets : [];
  const years = (Array.isArray(state.years) && state.years.length ? state.years : [2027]).slice().sort((a, b) => a - b);
  const monthsMap = state.months || {};
  const spouseA = ownerLabel_(state, '남편');
  const spouseB = ownerLabel_(state, '아내');

  const running = {};
  baskets.forEach(b => { running[b.id] = Math.round(Number(b.opening2027) || 0); });

  const summaryRows = [];
  const detailRows = [];
  const basketAgg = {};
  baskets.forEach(b => {
    basketAgg[b.id] = {
      name: b.name,
      category: b.category,
      owner: ownerLabel_(state, b.owner),
      opening: Math.round(Number(b.opening2027) || 0),
      deposit: 0,
      withdraw: 0,
      growth: 0,
      ending: Math.round(Number(b.opening2027) || 0)
    };
  });

  const minYear = Math.min(years[0], 2027);
  const maxYear = years[years.length - 1];

  for (let y = minYear; y <= maxYear; y++) {
    for (let m = 1; m <= 12; m++) {
      const mk = y + '-' + String(m).padStart(2, '0');
      const md = monthsMap[mk] || { incomes: [], expenses: [], basketFlow: {}, memo: '' };
      const entered = isMonthEntered_(md);

      let incA = 0, incB = 0, incJ = 0;
      (md.incomes || []).forEach(x => {
        const amt = Math.round(Number(x.amount) || 0);
        if (x.owner === '남편') incA += amt;
        else if (x.owner === '아내') incB += amt;
        else incJ += amt;
        if (amt !== 0 || x.label) {
          detailRows.push([mk, '수입', '수입', ownerLabel_(state, x.owner), x.label || '', amt]);
        }
      });
      const incTotal = incA + incB + incJ;

      let expFix = 0, expVar = 0;
      (md.expenses || []).forEach(x => {
        const amt = Math.round(Number(x.amount) || 0);
        if (x.type === '고정') expFix += amt;
        else expVar += amt;
        if (amt !== 0 || x.label) {
          detailRows.push([mk, '지출', x.type || '변동', ownerLabel_(state, x.owner), x.label || '', amt]);
        }
      });
      const expTotal = expFix + expVar;
      const surplus = incTotal - expTotal;

      let bDep = 0, bWd = 0, bGrowth = 0, bEndTotal = 0;
      baskets.forEach(b => {
        const open = running[b.id] || 0;
        const f = (md.basketFlow && md.basketFlow[b.id]) || {};
        const dep = Math.round(Number(f.deposit) || 0);
        const wd = Math.round(Number(f.withdraw) || 0);
        const net = dep - wd;
        const hasEnd = f.ending !== null && f.ending !== undefined && f.ending !== '';
        const end = hasEnd ? Math.round(Number(f.ending) || 0) : (open + net);
        const gr = hasEnd ? (end - open - net) : 0;

        running[b.id] = end;
        bDep += dep;
        bWd += wd;
        bGrowth += gr;
        bEndTotal += end;

        if (entered) {
          basketAgg[b.id].deposit += dep;
          basketAgg[b.id].withdraw += wd;
          basketAgg[b.id].growth += gr;
        }
        basketAgg[b.id].ending = end;
      });

      if (entered) {
        const netFlow = bDep - bWd;
        const savRate = incTotal > 0 ? Number(((netFlow / incTotal) * 100).toFixed(1)) : 0;
        const totalAssetChange = netFlow + bGrowth;
        summaryRows.push([
          mk, incTotal, incA, incB, incJ,
          expTotal, expFix, expVar,
          surplus, netFlow, savRate,
          bGrowth, totalAssetChange, bEndTotal,
          md.memo || ''
        ]);
      }
    }
  }

  // 1) 월별요약 시트
  const shSum = getOrCreateSheet_(ss, CONFIG.SHEET_SUMMARY, false);
  shSum.clearContents();
  const sumHeaders = [
    '연월', '총수입', spouseA + '수입', spouseB + '수입', '공동수입',
    '총지출', '고정지출', '변동지출',
    '잉여금', '바구니순입금', '저축률(%)',
    '바구니증감(수익)', '순자산변동', '월말바구니총액', '메모'
  ];
  shSum.getRange(1, 1, 1, sumHeaders.length).setValues([sumHeaders]);
  formatHeaderRow_(shSum, sumHeaders.length);
  if (summaryRows.length > 0) {
    shSum.getRange(2, 1, summaryRows.length, sumHeaders.length).setValues(summaryRows);
    shSum.getRange(2, 2, summaryRows.length, 9).setNumberFormat('#,##0');
    shSum.getRange(2, 11, summaryRows.length, 1).setNumberFormat('0.0');
    shSum.getRange(2, 12, summaryRows.length, 3).setNumberFormat('#,##0');
  }

  // 2) 바구니현황 시트
  const shBas = getOrCreateSheet_(ss, CONFIG.SHEET_BASKETS, false);
  shBas.clearContents();
  const basHeaders = ['바구니명', '유형', '소유자', '2027기초잔고', '누적입금', '누적인출', '누적순입금', '누적자산증감(수익)', '현재평가액', '수익률(%)'];
  shBas.getRange(1, 1, 1, basHeaders.length).setValues([basHeaders]);
  formatHeaderRow_(shBas, basHeaders.length);
  const basRows = baskets.map(b => {
    const a = basketAgg[b.id];
    const net = a.deposit - a.withdraw;
    const base = a.opening + net;
    const rate = base > 0 ? Number(((a.growth / base) * 100).toFixed(2)) : 0;
    return [a.name, a.category, a.owner, a.opening, a.deposit, a.withdraw, net, a.growth, a.ending, rate];
  });
  if (basRows.length > 0) {
    shBas.getRange(2, 1, basRows.length, basHeaders.length).setValues(basRows);
    shBas.getRange(2, 4, basRows.length, 6).setNumberFormat('#,##0');
    shBas.getRange(2, 10, basRows.length, 1).setNumberFormat('0.00');
  }

  // 3) 수입지출상세 시트
  const shDet = getOrCreateSheet_(ss, CONFIG.SHEET_DETAILS, false);
  shDet.clearContents();
  const detHeaders = ['연월', '구분', '유형', '소유자', '항목명', '금액'];
  shDet.getRange(1, 1, 1, detHeaders.length).setValues([detHeaders]);
  formatHeaderRow_(shDet, detHeaders.length);
  if (detailRows.length > 0) {
    shDet.getRange(2, 1, detailRows.length, detHeaders.length).setValues(detailRows);
    shDet.getRange(2, 6, detailRows.length, 1).setNumberFormat('#,##0');
  }
}

/**
 * 브라우저에서 웹 앱 URL로 직접 접근 시 간단한 상태 확인 메시지 반환
 */
function doGet() {
  return jsonOut_({
    ok: true,
    service: 'couple-money-basket-sheets',
    message: '우리집 머니바구니 구글 시트 API가 정상 실행 중입니다.'
  });
}

/**
 * 모든 읽기/쓰기/연결 확인은 POST(Content-Type: text/plain)로 처리합니다.
 * - CORS preflight(OPTIONS) 방지
 * - 비밀번호가 URL 기록에 남지 않도록 body로 전달
 */
function doPost(e) {
  const configuredPin = getConfiguredPin_();
  if (!configuredPin || configuredPin === 'CHANGE_ME') {
    return jsonOut_({
      ok: false,
      error: 'Apps Script의 APP_PIN이 아직 기본값(CHANGE_ME)입니다. 부부 비밀번호로 바꾼 뒤 다시 배포해 주세요.'
    });
  }

  let body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return jsonOut_({ ok: false, error: '요청 데이터 형식이 올바르지 않습니다.' });
  }

  if (!safeEqual_(body.pin, configuredPin)) {
    return jsonOut_({ ok: false, error: '비밀번호(PIN)가 일치하지 않습니다.' });
  }

  const action = String(body.action || '');
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    if (action === 'ping') {
      const snap = readRawSnapshot_(ss);
      return jsonOut_({
        ok: true,
        sheetName: ss.getName(),
        hasData: snap.exists,
        updatedAt: snap.updatedAt || null
      });
    }

    if (action === 'load') {
      const snap = readRawSnapshot_(ss);
      return jsonOut_({
        ok: true,
        sheetName: ss.getName(),
        hasData: snap.exists,
        updatedAt: snap.updatedAt || null,
        state: snap.state
      });
    }

    if (action === 'save') {
      const incoming = body.state;
      if (!incoming || typeof incoming !== 'object' || !Array.isArray(incoming.baskets) || !incoming.meta) {
        return jsonOut_({ ok: false, error: '저장할 가계부 데이터 형식이 올바르지 않습니다.' });
      }

      const lock = LockService.getScriptLock();
      lock.waitLock(12000);
      try {
        const current = readRawSnapshot_(ss);
        const force = Boolean(body.force);
        const baseUpdatedAt = String(body.baseUpdatedAt || '');

        // 다른 기기(배우자)가 먼저 저장했을 경우 덮어쓰기 방지
        if (!force && current.exists && current.updatedAt && baseUpdatedAt && current.updatedAt !== baseUpdatedAt) {
          return jsonOut_({
            ok: false,
            conflict: true,
            updatedAt: current.updatedAt,
            state: current.state,
            error: '다른 기기에서 먼저 수정한 내역이 있습니다.'
          });
        }

        const nowIso = new Date().toISOString();
        const rawJson = JSON.stringify(incoming);
        writeRawSnapshot_(ss, rawJson, nowIso, body.device || 'web');
        refreshReadableSheets_(ss, incoming);

        return jsonOut_({
          ok: true,
          sheetName: ss.getName(),
          updatedAt: nowIso
        });
      } finally {
        lock.releaseLock();
      }
    }

    return jsonOut_({ ok: false, error: '알 수 없는 action입니다: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: '시트 처리 중 오류: ' + String(err && err.message ? err.message : err) });
  }
}
