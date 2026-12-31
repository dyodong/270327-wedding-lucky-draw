/** @OnlyCurrentDoc */
/**
 * 보영 ♥ 소정 결혼식 럭키드로우 백엔드 (Google Apps Script)
 * - 휴대폰 번호 기준 1인 1회 엄격 중복 방지 (서버 기준)
 * - 1등/2등/3등 별도 재고 차감 추첨 (총 32명 · 30만 원)
 * - 한국 시간(Asia/Seoul) 고정 기록
 */

const SHEET_WINNERS = '당첨자';
const SHEET_LOGS = '참여로그';

// 경품별 수량 & 확률 (330명 하객 기준: 1등 0.61% / 2등 3.03% / 3등 6.06% = 총 9.70%)
const PRIZES = [
  { name: '1등 · 배달의민족 상품권 50,000원권', max: 2, rate: 0.0061 },
  { name: '2등 · 배달의민족 상품권 10,000원권', max: 10, rate: 0.0303 },
  { name: '3등 · 투썸플레이스 금액권 5,000원권', max: 20, rate: 0.0606 }
];

function getOrCreateSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
  }
  return sh;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** POST { action: 'enter', name, phone } : 중복 체크 + 1·2·3등 재고 차감 추첨 + 저장 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const name = String(body.name || '').trim();
    const phone = String(body.phone || '').trim();
    const digits = phone.replace(/\D/g, '');

    if (!name || digits.length !== 11 || digits.indexOf('010') !== 0) {
      return jsonResponse({ ok: false, message: '성함과 올바른 연락처를 입력해 주세요.' });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const winners = getOrCreateSheet(ss, SHEET_WINNERS, ['시각', '성함', '전화번호', '상품']);
    const logs = getOrCreateSheet(ss, SHEET_LOGS, ['시각', '성함', '전화번호', '결과', '상품']);

    // 연락처 기준 중복 참여 체크 (당첨/낙첨 모두 포함)
    if (logs.getLastRow() > 1) {
      const logVals = logs.getRange(2, 1, logs.getLastRow() - 1, 5).getValues();
      for (let i = 0; i < logVals.length; i++) {
        const savedDigits = String(logVals[i][2]).replace(/\D/g, '');
        if (savedDigits === digits) {
          return jsonResponse({
            ok: false,
            duplicate: true,
            name: String(logVals[i][1] || name),
            status: String(logVals[i][3] || 'lose'),
            prize: String(logVals[i][4] || '')
          });
        }
      }
    }

    // 경품별 현재 당첨 인원 집계
    const counts = {};
    PRIZES.forEach(p => { counts[p.name] = 0; });
    if (winners.getLastRow() > 1) {
      const winVals = winners.getRange(2, 4, winners.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < winVals.length; i++) {
        const pName = String(winVals[i][0] || '').trim();
        if (Object.prototype.hasOwnProperty.call(counts, pName)) {
          counts[pName]++;
        }
      }
    }

    const available = PRIZES.filter(p => counts[p.name] < p.max);
    const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');

    if (available.length === 0) {
      logs.appendRow([now, name, phone, 'sold_out', '']);
      return jsonResponse({ ok: true, status: 'sold_out', prize: '' });
    }

    // 남은 경품 확률 구간으로 추첨
    const r = Math.random();
    let acc = 0;
    let wonPrize = '';
    for (let i = 0; i < available.length; i++) {
      acc += available[i].rate;
      if (r < acc) {
        wonPrize = available[i].name;
        break;
      }
    }

    const status = wonPrize ? 'win' : 'lose';
    logs.appendRow([now, name, phone, status, wonPrize]);
    if (wonPrize) {
      winners.appendRow([now, name, phone, wonPrize]);
    }

    return jsonResponse({ ok: true, status, prize: wonPrize });
  } catch (err) {
    return jsonResponse({ ok: false, message: '저장 중 오류가 발생했어요.' });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return jsonResponse({ ok: true, message: '보영 ♥ 소정 럭키드로우 API 정상 작동 중' });
}
