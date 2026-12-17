/**
 * DÁN HÀM doPost(e) NÀY VÀO CUỐI FILE APPS SCRIPT TRÊN GOOGLE SHEET "DATA AI - Tổng hợp kho"
 * Sau khi dán: bấm Deploy (Triển khai) -> Manage deployments -> biểu tượng bút chì (Edit)
 * -> Version: New version -> bấm Deploy.
 * Từ đó KhoAI sẽ tự động ghi/cập nhật mọi kiến thức học được vào tab "AI_TriThuc"!
 */
function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action !== 'upsert_memory') {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: false, error: 'Unsupported action' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var tabName = body.sheet || 'AI_TriThuc';
    var sh = ss.getSheetByName(tabName);
    if (!sh) {
      sh = ss.insertSheet(tabName);
      sh.appendRow(['ID', 'Thoi_Gian', 'Phan_Loai', 'Tu_Khoa', 'Noi_Dung_Ghi_Nho', 'Nguon_Hoi_Thoai', 'Trang_Thai']);
    }

    var rec = body.record || {};
    var rowVals = [
      rec.ID || '',
      rec.Thoi_Gian || '',
      rec.Phan_Loai || '',
      rec.Tu_Khoa || '',
      rec.Noi_Dung_Ghi_Nho || '',
      rec.Nguon_Hoi_Thoai || '',
      rec.Trang_Thai || 'Đang áp dụng'
    ];

    var lastRow = sh.getLastRow();
    var targetRow = -1;
    if (lastRow >= 2 && rec.ID) {
      var ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (String(ids[i][0]).trim() === String(rec.ID).trim()) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (targetRow > 0) {
      sh.getRange(targetRow, 1, 1, rowVals.length).setValues([rowVals]);
    } else {
      sh.appendRow(rowVals);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, id: rec.ID, sheet: tabName, updated: targetRow > 0 }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
