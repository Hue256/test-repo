/**
 * MISSION AIRA A27 · Google Sheets + Google Drive Registration Backend
 *
 * SETUP:
 * 1. Open your Google Sheet -> Extensions -> Apps Script.
 * 2. Paste this entire file into Code.gs and save.
 * 3. Optional: Set DRIVE_FOLDER_ID below to an existing Google Drive folder ID,
 *    or leave it empty ('') to auto-create an "AIRA A27 Registrations" folder.
 * 4. Click Deploy -> New deployment -> Web app:
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 5. Copy the Web App URL and paste it into GOOGLE_SCRIPT_URL in experience.js.
 */

const SHEET_NAME = 'Registrations';
const DRIVE_FOLDER_ID = ''; // Optional: paste Drive Folder ID or leave empty to auto-create

const HEADERS = [
  'Registration ID', 'Submitted At', 'Arena', 'Team Name', 'College', 'City', 'State',
  'Contact Email', 'Squad Count', 'Reg Fee Total', 'Accom Count', 'Accom Fee Total',
  'Total Payable', 'Account Holder Name', 'Bank Name', 'Transaction Date',
  'Transaction Amount', 'UTR / Reference', 'Payment Proof URL', 'Team Drive Folder URL',
  'Lead Name', 'Lead Phone', 'Lead Aadhaar', 'Lead Food', 'Lead Accom', 'Lead Gender', 'Lead T-Shirt',
  'Lead Photo URL', 'Lead Cutout URL',
  'M2 Name', 'M2 Phone', 'M2 Aadhaar', 'M2 Food', 'M2 Accom', 'M2 Gender', 'M2 T-Shirt', 'M2 Photo URL', 'M2 Cutout URL',
  'M3 Name', 'M3 Phone', 'M3 Aadhaar', 'M3 Food', 'M3 Accom', 'M3 Gender', 'M3 T-Shirt', 'M3 Photo URL', 'M3 Cutout URL',
  'M4 Name', 'M4 Phone', 'M4 Aadhaar', 'M4 Food', 'M4 Accom', 'M4 Gender', 'M4 T-Shirt', 'M4 Photo URL', 'M4 Cutout URL',
];

const AADHAAR_COL_INDICES = [22, 31, 40, 49]; // 0-based indices for Lead, M2, M3, M4 Aadhaar

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function getRootDriveFolder_() {
  if (DRIVE_FOLDER_ID) {
    return DriveApp.getFolderById(DRIVE_FOLDER_ID);
  }
  const existing = DriveApp.getFoldersByName('AIRA A27 Registrations');
  return existing.hasNext() ? existing.next() : DriveApp.createFolder('AIRA A27 Registrations');
}

function cleanAadhaarDigits_(val) {
  return String(val || '').replace(/\D/g, '').slice(0, 12);
}

function collectUsedAadhaars_(sheet) {
  const used = {};
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return used;
  const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  rows.forEach(row => {
    AADHAAR_COL_INDICES.forEach(colIdx => {
      const d = cleanAadhaarDigits_(row[colIdx]);
      if (d.length === 12) used[d] = true;
    });
  });
  return used;
}

function saveDataUrlToFolder_(folder, dataUrl, baseName) {
  if (!dataUrl || typeof dataUrl !== 'string' || dataUrl.indexOf('data:') !== 0) return '';
  const match = dataUrl.match(/^data:([^;]+);base64,(.+)$/);
  if (!match) return '';
  const mimeType = match[1];
  const ext = mimeType.indexOf('png') >= 0 ? 'png' : 'jpg';
  const bytes = Utilities.base64Decode(match[2]);
  const blob = Utilities.newBlob(bytes, mimeType, baseName + '.' + ext);
  const file = folder.createFile(blob);
  return file.getUrl();
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  const sheet = getOrCreateSheet_();

  if (params.action === 'checkAadhaar') {
    const rawList = String(params.list || '').split(',').map(cleanAadhaarDigits_).filter(Boolean);
    const used = collectUsedAadhaars_(sheet);
    const duplicates = rawList.filter(a => !!used[a]);
    return jsonOut_({ ok: true, duplicates: duplicates });
  }

  if (params.verify) {
    const targetId = String(params.verify).trim().toUpperCase();
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        if (String(r[0] || '').trim().toUpperCase() === targetId) {
          const names = [r[20], r[29], r[38], r[47]].filter(Boolean);
          const foods = [r[23], r[32], r[41], r[50]].filter(Boolean);
          const veg = foods.filter(x => x === 'veg').length;
          const nonVeg = foods.filter(x => x === 'non-veg').length;
          return jsonOut_({
            ok: true,
            found: true,
            record: {
              registration_id: r[0],
              category_name: r[2],
              team_name: r[3],
              college: r[4],
              city: r[5],
              fee: r[12],
              pay_utr: r[17],
              squad_names: names,
              food_summary: veg + ' Veg · ' + nonVeg + ' Non-Veg',
            },
          });
        }
      }
    }
    return jsonOut_({ ok: true, found: false });
  }

  return jsonOut_({ ok: true, service: 'AIRA A27 Registrations API' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const sheet = getOrCreateSheet_();
    const used = collectUsedAadhaars_(sheet);

    const incomingMembers = Array.isArray(payload.members) ? payload.members.slice(0, 3) : [];
    const incomingAadhaars = [cleanAadhaarDigits_(payload.lead_aadhaar)]
      .concat(incomingMembers.map(m => cleanAadhaarDigits_(m.aadhaar)))
      .filter(a => a.length === 12);

    const seenInReq = {};
    const duplicateAadhaars = [];
    incomingAadhaars.forEach(a => {
      if (used[a] || seenInReq[a]) {
        if (duplicateAadhaars.indexOf(a) === -1) duplicateAadhaars.push(a);
      }
      seenInReq[a] = true;
    });

    if (duplicateAadhaars.length > 0) {
      return jsonOut_({
        ok: false,
        error: 'Aadhaar number already registered with another team',
        duplicateAadhaars: duplicateAadhaars,
      });
    }

    const regId = String(payload.registration_id || ('A27-' + Math.floor(1000 + Math.random() * 8999)));
    const safeTeam = String(payload.team_name || 'Squad').replace(/[^a-zA-Z0-9 _-]/g, '').trim() || 'Squad';
    const rootFolder = getRootDriveFolder_();
    const teamFolder = rootFolder.createFolder(regId + ' - ' + safeTeam);

    const proofUrl = saveDataUrlToFolder_(teamFolder, payload.pay_proof, 'Payment-Proof');
    const leadPhotoUrl = saveDataUrlToFolder_(teamFolder, payload.lead_photo, 'M1-Lead-Photo');
    const leadCutoutUrl = saveDataUrlToFolder_(teamFolder, payload.lead_photo_cutout, 'M1-Lead-Cutout');

    const row = [
      regId,
      payload.created_at || new Date().toISOString(),
      payload.category_name || payload.category || '',
      payload.team_name || '',
      payload.college || '',
      payload.city || '',
      payload.state || '',
      payload.contact_email || '',
      1 + incomingMembers.length,
      Number(payload.reg_fee_total || 0),
      Number(payload.accom_count || 0),
      Number(payload.accom_fee_total || 0),
      Number(payload.fee || 0),
      payload.pay_account_holder || '',
      payload.pay_bank_name || '',
      payload.pay_tx_date || '',
      Number(payload.pay_tx_amount || 0),
      payload.pay_utr || '',
      proofUrl,
      teamFolder.getUrl(),
      payload.lead_name || '',
      String(payload.lead_phone || '').replace(/\D/g, '').slice(0, 10),
      cleanAadhaarDigits_(payload.lead_aadhaar),
      payload.lead_food || '',
      payload.lead_accommodation || '',
      payload.lead_gender || '',
      payload.lead_tshirt || '',
      leadPhotoUrl,
      leadCutoutUrl,
    ];

    for (let i = 0; i < 3; i++) {
      const m = incomingMembers[i];
      if (m) {
        const tag = 'M' + (i + 2);
        const mPhotoUrl = saveDataUrlToFolder_(teamFolder, m.photo, tag + '-Photo');
        const mCutoutUrl = saveDataUrlToFolder_(teamFolder, m.photo_cutout, tag + '-Cutout');
        row.push(
          m.name || '',
          String(m.contact || '').replace(/\D/g, '').slice(0, 10),
          cleanAadhaarDigits_(m.aadhaar),
          m.food || '',
          m.accommodation || '',
          m.gender || '',
          m.tshirt || '',
          mPhotoUrl,
          mCutoutUrl
        );
      } else {
        row.push('', '', '', '', '', '', '', '', '');
      }
    }

    sheet.appendRow(row);
    return jsonOut_({
      ok: true,
      registration_id: regId,
      team_folder_url: teamFolder.getUrl(),
      payment_proof_url: proofUrl,
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    lock.releaseLock();
  }
}
