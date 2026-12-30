const OFFICE_TOKEN = 'WELKAIT_TR_2026_SECRET';
const RECORDS_SHEET = 'Records';
const REQUESTS_SHEET = 'EditRequests';

function getSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
  }
  // add columns introduced by newer app versions
  const have = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  headers.filter(h => have.indexOf(h) < 0).forEach(h => sh.getRange(1, sh.getLastColumn() + 1).setValue(h));
  return sh;
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (OFFICE_TOKEN && String(p.token || '') !== OFFICE_TOKEN) {
    return jsonResponse_({ ok: false, error: 'Invalid office token' });
  }
  const workspace = String(p.workspace || 'welkait_transport_zone');

  const rSh = getSheet_(RECORDS_SHEET, ['id', 'workspace', 'driverName', 'driverPhone', 'inspectionDate', 'plateNumber', 'seizedItem', 'sig1', 'sig2', 'sig3', 'sig4', 'returnedDate', 'remarks', 'createdBy', 'updatedAt', 'licenseNumber']);
  const rVals = rSh.getDataRange().getValues();
  const rHeaders = rVals[0] || [];
  const records = [];
  for (let i = 1; i < rVals.length; i++) {
    const obj = {};
    rHeaders.forEach((h, idx) => { obj[h] = rVals[i][idx]; });
    if (String(obj.workspace || workspace) === workspace && obj.id) {
      obj.id = String(obj.id);
      obj.updatedAt = Number(obj.updatedAt || 0);
      obj.synced = true;
      records.push(obj);
    }
  }

  const qSh = getSheet_(REQUESTS_SHEET, ['id', 'workspace', 'recordId', 'driverName', 'plateNumber', 'requesterId', 'requesterName', 'reason', 'status', 'decidedBy', 'updatedAt']);
  const qVals = qSh.getDataRange().getValues();
  const qHeaders = qVals[0] || [];
  const requests = [];
  for (let i = 1; i < qVals.length; i++) {
    const obj = {};
    qHeaders.forEach((h, idx) => { obj[h] = qVals[i][idx]; });
    if (String(obj.workspace || workspace) === workspace && obj.id) requests.push(obj);
  }

  return jsonResponse_({ ok: true, records, requests });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (OFFICE_TOKEN && String(body.token || '') !== OFFICE_TOKEN) {
      return jsonResponse_({ ok: false, error: 'Invalid office token' });
    }
    const workspace = String(body.workspace || 'welkait_transport_zone');

    if (body.action === 'request_edit' && body.request && body.request.id) {
      const qSh = getSheet_(REQUESTS_SHEET, ['id', 'workspace', 'recordId', 'driverName', 'plateNumber', 'requesterId', 'requesterName', 'reason', 'status', 'decidedBy', 'updatedAt']);
      const headers = qSh.getRange(1, 1, 1, qSh.getLastColumn()).getValues()[0];
      const vals = qSh.getDataRange().getValues();
      const req = body.request;
      const row = headers.map(h => h === 'workspace' ? workspace : (req[h] !== undefined ? String(req[h]) : ''));
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][0]) === String(req.id)) {
          qSh.getRange(i + 1, 1, 1, headers.length).setValues([row]);
          return jsonResponse_({ ok: true, updated: req.id });
        }
      }
      qSh.appendRow(row);
      return jsonResponse_({ ok: true, created: req.id });
    }

    const rSh = getSheet_(RECORDS_SHEET, ['id', 'workspace', 'driverName', 'driverPhone', 'inspectionDate', 'plateNumber', 'seizedItem', 'sig1', 'sig2', 'sig3', 'sig4', 'returnedDate', 'remarks', 'createdBy', 'updatedAt', 'licenseNumber']);
    const headers = rSh.getRange(1, 1, 1, rSh.getLastColumn()).getValues()[0];
    const vals = rSh.getDataRange().getValues();

    if (body.action === 'delete' && body.id) {
      for (let i = vals.length - 1; i >= 1; i--) {
        if (String(vals[i][0]) === String(body.id) && String(vals[i][1]) === workspace) {
          rSh.deleteRow(i + 1);
          return jsonResponse_({ ok: true, deleted: body.id });
        }
      }
      return jsonResponse_({ ok: true });
    }

    if (body.action === 'upsert' && body.record && body.record.id) {
      const rec = body.record;
      const row = headers.map(h => h === 'workspace' ? workspace : (h === 'updatedAt' ? Number(rec.updatedAt || Date.now()) : (rec[h] !== undefined ? String(rec[h]) : '')));
      for (let i = 1; i < vals.length; i++) {
        if (String(vals[i][0]) === String(rec.id) && String(vals[i][1]) === workspace) {
          rSh.getRange(i + 1, 1, 1, headers.length).setNumberFormat('@').setValues([row]);
          return jsonResponse_({ ok: true, updated: rec.id });
        }
      }
      rSh.getRange(rSh.getLastRow() + 1, 1, 1, headers.length).setNumberFormat('@').setValues([row]);
      return jsonResponse_({ ok: true, created: rec.id });
    }

    return jsonResponse_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}