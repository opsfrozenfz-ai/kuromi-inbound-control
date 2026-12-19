const SHEET_NAME = 'ชีต1';
const DEFAULT_PHOTO_FOLDER = 'Kuromi_Inbound_Photos';

function getOrCreatePhotoFolder_(folderId) {
  if (folderId) {
    try {
      return DriveApp.getFolderById(folderId);
    } catch (err) {}
  }
  const folders = DriveApp.getFoldersByName(DEFAULT_PHOTO_FOLDER);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(DEFAULT_PHOTO_FOLDER);
}

function getTargetSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
}

function doGet() {
  try {
    const sheet = getTargetSheet_();
    const values = sheet.getDataRange().getDisplayValues();
    const updatedAt = PropertiesService.getScriptProperties().getProperty('LAST_UPDATED') || '';
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', updatedAt: updatedAt, rows: values }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  const payload = JSON.parse(e.postData.contents);

  // 1) อัปโหลดรูปถ่ายเข้า Google Drive และส่งคืน Google Drive Link
  if (payload.action === 'uploadPhoto') {
    try {
      const folder = getOrCreatePhotoFolder_(payload.folderId || '');
      const base64Data = String(payload.base64 || '').replace(/^data:[^;]+;base64,/, '');
      const bytes = Utilities.base64Decode(base64Data);
      const blob = Utilities.newBlob(bytes, payload.mimeType || 'image/jpeg', payload.fileName || ('photo_' + Date.now() + '.jpg'));
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

      return ContentService
        .createTextOutput(JSON.stringify({
          status: 'ok',
          url: file.getUrl(),
          fileId: file.getId(),
          fileName: file.getName()
        }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'error', message: String(err) }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  // 2) บันทึกตารางข้อมูลทั้งหมดกลับเข้า Google Sheet แบบล็อกคิวกันชน
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getTargetSheet_();
    if (payload.rows && payload.rows.length > 0) {
      sheet.clearContents();
      sheet.getRange(1, 1, payload.rows.length, payload.rows[0].length).setValues(payload.rows);
      const nowIso = new Date().toISOString();
      PropertiesService.getScriptProperties().setProperty('LAST_UPDATED', nowIso);
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'saved', count: payload.rows.length - 1, updatedAt: nowIso }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'empty' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}