// 삭제보관 전용 웹앱 (재고수불대장 시트의 '삭제된품목' 탭에 삭제한 품목의 줄을 보관합니다)
// 새 Apps Script 프로젝트에 붙여넣고 [배포 > 새 배포 > 웹 앱 (실행: 나, 액세스: 모든 사용자)]로 배포하세요.
const LEDGER_ID = '1BZddS0qCnTdJFUx6juMWvv_fptuiavA0rrjy6Qujd5w';   // 재고수불대장 시트 ID
const TAB = '삭제된품목';
const HEAD = ['삭제일시', '원래 탭', '품명', '업체', '입고일', '입고수량', '소비기한', '납품일', '본품', '샘플', '부대', '상태', '재고', '건 ID'];

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() { return json_({ ok: true, msg: '삭제보관 웹앱 정상' }); }

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action !== 'archiveRows') throw new Error('알 수 없는 요청');
    const rows = d.rows || [];
    if (!rows.length) return json_({ ok: true, count: 0 });
    const ss = SpreadsheetApp.openById(LEDGER_ID);
    let sh = ss.getSheetByName(TAB);
    if (!sh) {
      sh = ss.insertSheet(TAB);
      sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#f1f5f9');
      sh.setFrozenRows(1);
    }
    const stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
    const out = rows.map(r => [stamp, r.sheet || '', r.name || '', r.company || '', r.inDate || '', r.inQty || '', r.expiry || '', r.outDate || '', r.outMain || '', r.outSample || '', r.unit || '', r.status || '', r.stock === undefined ? '' : r.stock, r.id || '']);
    const start = sh.getLastRow() + 1;
    const rg = sh.getRange(start, 1, out.length, HEAD.length);
    rg.setNumberFormat('@');   // 날짜가 자동으로 바뀌지 않게 글자로 저장
    rg.setValues(out);
    return json_({ ok: true, count: out.length });
  } catch (err) {
    return json_({ error: String(err.message || err) });
  }
}
