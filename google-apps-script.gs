// ĐỔI mật khẩu này trước khi triển khai (dài, khó đoán)
const MAT_KHAU = 'doi-mat-khau-nay';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const q = JSON.parse(e.postData.contents);
    if (MAT_KHAU === 'doi-mat-khau-nay') return reply({ error: 'Chưa đổi mật khẩu trong Apps Script' });
    if (q.key !== MAT_KHAU) return reply({ error: 'Sai mật khẩu' });
    if (['vanthu', 'cong'].indexOf(q.app) < 0) return reply({ error: 'Ứng dụng không hợp lệ' });
    const sh = sheet('dulieu_' + q.app);
    if (q.action === 'save') {
      const text = JSON.stringify(q.data), rows = [];
      // Mỗi ô chứa tối đa 50.000 ký tự nên phải cắt nhỏ
      for (let i = 0; i < text.length; i += 45000) rows.push(['~' + text.substr(i, 45000)]);
      sh.clearContents();
      sh.getRange(1, 1, rows.length, 1).setValues(rows);
      sh.getRange('B1').setValue(new Date());
      if (q.app === 'vanthu') bangVanBan(q.data);
      return reply({ ok: true });
    }
    if (!sh.getLastRow()) return reply({ error: 'Chưa có dữ liệu trên Google' });
    const text = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0].slice(1)).join('');
    return reply({ ok: true, data: JSON.parse(text), time: sh.getRange('B1').getDisplayValue() });
  } catch (err) {
    return reply({ error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Bảng dễ đọc để xem, lọc, in ngay trên Sheet
function bangVanBan(db) {
  const safe = v => String(v || '').replace(/^[=+\-@]/, "'$&");
  const rows = [['Loại', 'Số / ký hiệu', 'Trích yếu', 'Sổ', 'Đơn vị', 'Ngày', 'Trạng thái']].concat(
    db.docs.filter(d => !d.del).map(d =>
      [d.dir === 'in' ? 'Đến' : 'Đi', d.so, d.trich, d.book, d.party, d.issued, d.status].map(safe)));
  const sh = sheet('VanBan');
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 7).setValues(rows);
}

function sheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
