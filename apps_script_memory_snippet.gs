/**
 * KHOAI 2-WAY SYNC (AI_TriThuc + AI_NguonData)
 * Dán toàn bộ hàm doPost(e) này vào cuối file Code.gs trong Apps Script của Google Sheet chung
 * (https://docs.google.com/spreadsheets/d/1fh4bX6T4WcnQgslo38q4rEo4s0VYGKj2R1T3gZkkeOc/edit)
 * rồi bấm: Triển khai (Deploy) -> Quản lý các bản triển khai -> Biểu tượng Bút chì -> Phiên bản mới -> Triển khai.
 */
function doPost(e) {
  try {
    var payload = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    var action = payload.action || '';
    var ss = SpreadsheetApp.openById('1fh4bX6T4WcnQgslo38q4rEo4s0VYGKj2R1T3gZkkeOc');

    // 1. Tự ghi kiến thức AI học được vào tab AI_TriThuc
    if (action === 'upsert_memory') {
      var sh = ss.getSheetByName('AI_TriThuc') || ss.insertSheet('AI_TriThuc');
      if (sh.getLastRow() === 0) {
        sh.appendRow(['ID', 'Thoi_Gian', 'Phan_Loai', 'Tu_Khoa', 'Noi_Dung_Ghi_Nho', 'Nguon_Hoi_Thoai', 'Trang_Thai']);
      }
      var id = String(payload.id || ('MEM-' + Date.now())).trim();
      var row = [
        id,
        payload.thoi_gian || Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss'),
        payload.phan_loai || 'Ghi chú kho',
        payload.tu_khoa || '',
        payload.noi_dung || '',
        payload.nguon || 'Hội thoại KhoAI',
        payload.trang_thai || 'Đang áp dụng'
      ];
      var data = sh.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === id) {
          sh.getRange(i + 1, 1, 1, 7).setValues([row]);
          return ContentService.createTextOutput(JSON.stringify({ ok: true, mode: 'updated', id: id })).setMimeType(ContentService.MimeType.JSON);
        }
      }
      sh.appendRow(row);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, mode: 'inserted', id: id })).setMimeType(ContentService.MimeType.JSON);
    }

    // 2. Tự ghi link Google Sheet mới vào tab AI_NguonData để mọi máy cùng nhận
    if (action === 'upsert_source') {
      var sh2 = ss.getSheetByName('AI_NguonData') || ss.insertSheet('AI_NguonData');
      if (sh2.getLastRow() === 0) {
        sh2.appendRow(['Ten_Nguon', 'Link_Google_Sheet', 'Tab_Cho_Phep', 'Trang_Thai']);
      }
      var link = String(payload.url || '').trim();
      var sid = String(payload.sheet_id || '').trim();
      var row2 = [
        String(payload.label || 'Google Sheet mới').trim(),
        link,
        String(payload.allowed_tabs || '').trim(),
        String(payload.trang_thai || 'Đang áp dụng').trim()
      ];
      var data2 = sh2.getDataRange().getValues();
      for (var j = 1; j < data2.length; j++) {
        var oldLink = String(data2[j][1] || '');
        if ((sid && oldLink.indexOf(sid) !== -1) || (link && oldLink.trim() === link)) {
          sh2.getRange(j + 1, 1, 1, 4).setValues([row2]);
          return ContentService.createTextOutput(JSON.stringify({ ok: true, mode: 'updated', sheet_id: sid })).setMimeType(ContentService.MimeType.JSON);
        }
      }
      sh2.appendRow(row2);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, mode: 'inserted', sheet_id: sid })).setMimeType(ContentService.MimeType.JSON);
    }

    // 3. Tự lưu bản sao lưu nén dữ liệu LAN (HR + SOP/ISO) vào tab AI_CloudCache cho bản Cloud/Mobile
    if (action === 'save_cloud_snapshot') {
      var sh3 = ss.getSheetByName('AI_CloudCache') || ss.insertSheet('AI_CloudCache');
      var chunks = payload.chunks || [];
      var sha256 = String(payload.sha256 || '').trim();
      var syncedAt = String(payload.synced_at || Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss')).trim();
      var rows = [['idx', 'synced_at', 'sha256', 'chunk_b64']];
      for (var k = 0; k < chunks.length; k++) {
        rows.push([k, syncedAt, sha256, String(chunks[k] || '')]);
      }
      sh3.clearContents();
      sh3.getRange(1, 1, rows.length, 4).setValues(rows);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, mode: 'saved', chunks: chunks.length, sha256: sha256 })).setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Unknown action: ' + action })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  }
}
