// === የወልቃይት ጠግዴ ሰቲት ሁመራ ዞን መንገድ ትራንስፖርትና ሎጅስቲክስ መምሪያ ===
// የ Google Sheet Backend API ለ PWA አፕሊኬሽኑ

const OFFICE_TOKEN = 'WELKAIT_TR_2026_SECRET'; // ይህንን ከፈለግክ ቀይረው
const SHEET_NAME = 'Records';

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow([
      'id', 'workspace', 'driverName', 'driverPhone', 'inspectionDate',
      'plateNumber', 'seizedItem', 'sig1', 'sig2', 'sig3', 'sig4',
      'returnedDate', 'remarks', 'createdBy', 'returnedBy', 'updatedAt'
    ]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const token = String(p.token || '');
    const workspace = String(p.workspace || 'welkait_transport_zone');

    if (OFFICE_TOKEN && token !== OFFICE_TOKEN) {
      return jsonResponse_({ ok: false, error: 'Invalid office token' });
    }

    const sh = getOrCreateSheet_();
    const values = sh.getDataRange().getValues();
    if (values.length <= 1) {
      return jsonResponse_({ ok: true, records: [] });
    }

    const headers = values[0];
    const records = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const obj = {};
      headers.forEach((h, idx) => { obj[h] = row[idx]; });
      if (String(obj.workspace || 'welkait_transport_zone') === workspace && obj.id) {
        obj.id = String(obj.id);
        obj.updatedAt = Number(obj.updatedAt || 0);
        obj.synced = true;
        records.push(obj);
      }
    }

    return jsonResponse_({ ok: true, records });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const token = String(body.token || '');
    const workspace = String(body.workspace || 'welkait_transport_zone');

    if (OFFICE_TOKEN && token !== OFFICE_TOKEN) {
      return jsonResponse_({ ok: false, error: 'Invalid office token' });
    }

    const sh = getOrCreateSheet_();
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const values = sh.getDataRange().getValues();

    if (body.action === 'delete' && body.id) {
      const targetId = String(body.id);
      for (let i = values.length - 1; i >= 1; i--) {
        if (String(values[i][0]) === targetId && String(values[i][1]) === workspace) {
          sh.deleteRow(i + 1);
          return jsonResponse_({ ok: true, deleted: targetId });
        }
      }
      return jsonResponse_({ ok: true, deleted: null });
    }

    if (body.action === 'upsert' && body.record && body.record.id) {
      const rec = body.record;
      const targetId = String(rec.id);
      const rowData = headers.map((h) => {
        if (h === 'workspace') return workspace;
        if (h === 'id') return targetId;
        if (h === 'updatedAt') return Number(rec.updatedAt || Date.now());
        return rec[h] !== undefined && rec[h] !== null ? String(rec[h]) : '';
      });

      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === targetId && String(values[i][1]) === workspace) {
          sh.getRange(i + 1, 1, 1, headers.length).setValues([rowData]);
          return jsonResponse_({ ok: true, updated: targetId });
        }
      }

      sh.appendRow(rowData);
      return jsonResponse_({ ok: true, created: targetId });
    }

    return jsonResponse_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}