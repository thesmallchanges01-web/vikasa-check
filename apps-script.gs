// Vikasa 무료 체크 페이지 → 구글 시트 받기 코드
// 체크 답과 이메일은 서로 다른 탭에 따로 저장하고, 둘을 잇는 값(아이디·정확한 시각)은 남기지 않아요.
// IP 주소는 저장하지 않아요.
const TZ = 'Asia/Seoul';

function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const now = new Date();
    if (d.kind === 'email') {
      const em = String(d.email || '').trim().slice(0, 200);
      if (d.agree !== true || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) return ok();
      tab('이메일', ['날짜', '이메일', '동의']).appendRow([
        Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), safe(em), '동의'
      ]);
    } else if (d.kind === 'brand') {
      tab('브랜드 한 장', ['날짜', '시', '도달 단계(1~5)', '완료', '들어온 곳']).appendRow([
        Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), Utilities.formatDate(now, TZ, 'HH'),
        Math.max(0, Math.min(5, Number(d.step) || 0)), d.done ? 1 : 0, safe(String(d.src || '').slice(0, 40))
      ]);
    } else {
      const a = (Array.isArray(d.answers) ? d.answers : []).slice(0, 6).map(x => (x ? 1 : 0));
      while (a.length < 6) a.push('');
      tab('체크 답', ['날짜', '시', 'Q1', 'Q2', 'Q3', 'Q4', 'Q5', 'Q6', '막힌 곳', '들어온 곳']).appendRow(
        [Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), Utilities.formatDate(now, TZ, 'HH')]
          .concat(a, [safe(String(d.type || '').slice(0, 40)), safe(String(d.src || '').slice(0, 40))])
      );
    }
  } catch (err) {}
  return ok();
}

function tab(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); }
  return sh;
}
function safe(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }
function ok() { return ContentService.createTextOutput('ok'); }
