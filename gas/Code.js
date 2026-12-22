const SPREADSHEET_ID = '1EeG8f2t00OtSfSbbAK59EQg_0EQCiyaq1QF23_R9kfs';
const ROOT_DRIVE_FOLDER_NAME = 'AutoFPD_Deliverables';

const SHEET_NAMES = {
  REQUESTS: 'FPD_Requests',
  APPROVALS: 'FPD_Approvals',
  USERS: 'Users_Roles',
  AUDIT: 'Audit_Trail',
  UNIT: 'Unit',
};

const APPROVER_TITLES = [
  'Enterprise Data Management & Data Governance Div. Head',
  'Information Security Div. Head',
  'Analytics & AI Innovation Div. Head',
  'Data & Analytics Group Head',
];

function doGet(e) {
  const params = (e && e.parameter) || {};
  const tpl = HtmlService.createTemplateFromFile('Index');
  tpl.INITIAL_PARAMS = JSON.stringify({
    page: params.page || '',
    id: params.id || '',
    token: params.token || '',
  });
  return tpl
    .evaluate()
    .setTitle('AutoFPD - Form Permintaan Data')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function getSs_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getSheet_(name) {
  return getSs_().getSheetByName(name);
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function nowIso_() {
  return Utilities.formatDate(new Date(), 'Asia/Jakarta', "yyyy-MM-dd'T'HH:mm:ssXXX");
}

function sheetToObjects_(sheetName) {
  const sheet = getSheet_(sheetName);
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map((h) => String(h).trim());
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.every((c) => c === '' || c === null)) continue;
    const obj = { _rowIndex: i + 1 };
    headers.forEach((h, idx) => {
      obj[h] = row[idx] !== undefined && row[idx] !== null ? String(row[idx]) : '';
    });
    rows.push(obj);
  }
  return rows;
}

function logAudit_(actorEmail, actorRole, action, noForm, detail) {
  const sheet = getSheet_(SHEET_NAMES.AUDIT);
  if (!sheet) return;
  sheet.appendRow([nowIso_(), normalizeEmail_(actorEmail), actorRole || 'user', action, noForm || '-', detail || '']);
}

function resolveUserContext_(email) {
  const cleanEmail = normalizeEmail_(email);
  if (!cleanEmail) return null;
  const users = sheetToObjects_(SHEET_NAMES.USERS);
  const found = users.find(
    (u) => normalizeEmail_(u.email) === cleanEmail && String(u.active).toUpperCase() === 'TRUE'
  );
  if (found) {
    return {
      email: cleanEmail,
      nama: found.nama || cleanEmail.split('@')[0],
      role: found.role || 'user',
      jabatan: found.jabatan || '',
      isRegistered: true,
    };
  }
  return {
    email: cleanEmail,
    nama: cleanEmail.split('@')[0],
    role: 'user',
    jabatan: 'Requestor / Atasan',
    isRegistered: false,
  };
}

function getUnitsList_() {
  const rows = sheetToObjects_(SHEET_NAMES.UNIT);
  return rows
    .filter((r) => r.Division && String(r.Division).trim() !== '')
    .map((r) => ({
      division: String(r.Division).trim(),
      group: r.Group ? String(r.Group).trim() : '',
    }));
}

function getBootstrapContext(manualEmail) {
  let detectedEmail = '';
  try {
    detectedEmail = normalizeEmail_(Session.getActiveUser().getEmail());
  } catch (err) {
    detectedEmail = '';
  }
  const activeEmail = detectedEmail || normalizeEmail_(manualEmail);
  let appUrl = '';
  try {
    appUrl = ScriptApp.getService().getUrl() || '';
  } catch (e) {
    appUrl = '';
  }
  const units = getUnitsList_();

  if (!activeEmail) {
    return {
      ok: true,
      authenticated: false,
      needsManualEmail: true,
      appUrl: appUrl,
      approverTitles: APPROVER_TITLES,
      units: units,
    };
  }

  const user = resolveUserContext_(activeEmail);
  return {
    ok: true,
    authenticated: true,
    needsManualEmail: false,
    user: user,
    appUrl: appUrl,
    approverTitles: APPROVER_TITLES,
    units: units,
  };
}

function generateNoForm_() {
  const prefix = 'F' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyMMdd');
  const rows = sheetToObjects_(SHEET_NAMES.REQUESTS);
  let maxSeq = 0;
  rows.forEach((r) => {
    if (String(r.no_form).startsWith(prefix + '.')) {
      const part = parseInt(String(r.no_form).split('.')[1], 10);
      if (!isNaN(part) && part > maxSeq) maxSeq = part;
    }
  });
  return prefix + '.' + String(maxSeq + 1).padStart(2, '0');
}

function sendEmailSafe_(to, subject, htmlBody) {
  const cleanTo = normalizeEmail_(to);
  if (!cleanTo) return;
  try {
    MailApp.sendEmail({
      to: cleanTo,
      subject: subject,
      htmlBody: htmlBody,
    });
  } catch (err) {
    Logger.log('Email error to ' + cleanTo + ': ' + err.message);
  }
}

function getOrCreateFpdFolder_(itemOrNoForm, reqNama) {
  const noForm = typeof itemOrNoForm === 'string' ? itemOrNoForm : itemOrNoForm.no_form;
  const existingId = typeof itemOrNoForm === 'object' ? itemOrNoForm.drive_folder_id : '';
  if (existingId) {
    try {
      return DriveApp.getFolderById(existingId);
    } catch (e) {}
  }
  const root = getOrCreateRootFolder_();
  const folderName = noForm + ' - ' + (reqNama || 'FPD');
  const iter = root.getFoldersByName(folderName);
  if (iter.hasNext()) return iter.next();
  return root.createFolder(folderName);
}

function saveSignaturePng_(fpdFolder, fileName, dataUrlOrBase64) {
  if (!dataUrlOrBase64) return '';
  const b64 = String(dataUrlOrBase64).indexOf('base64,') >= 0
    ? String(dataUrlOrBase64).split('base64,')[1]
    : String(dataUrlOrBase64);
  if (!b64) return '';
  const bytes = Utilities.base64Decode(b64);
  const blob = Utilities.newBlob(bytes, 'image/png', fileName);
  const file = fpdFolder.createFile(blob);
  return file.getUrl();
}

function submitFpdRequest(payload) {
  const reqNama = String(payload.req_nama || '').trim();
  const reqNik = String(payload.req_nik || '').trim();
  const reqEmail = normalizeEmail_(payload.req_email);
  const atasanNama = String(payload.atasan_nama || '').trim();
  const atasanNik = String(payload.atasan_nik || '').trim();
  const atasanEmail = normalizeEmail_(payload.atasan_email);

  const nameRegex = /^[A-Za-z\s]+$/;
  const nikRegex = /^\d{6}$/;
  const gmailRegex = /^[a-zA-Z0-9._%+-]+@gmail\.com$/;

  if (!nameRegex.test(reqNama)) throw new Error('Nama Lengkap Requestor hanya boleh berisi huruf dan spasi.');
  if (!nikRegex.test(reqNik)) throw new Error('NIK Requestor harus tepat 6 angka.');
  if (!gmailRegex.test(reqEmail)) throw new Error('Email Requestor harus berakhiran @gmail.com.');
  if (!nameRegex.test(atasanNama)) throw new Error('Nama Atasan hanya boleh berisi huruf dan spasi.');
  if (!nikRegex.test(atasanNik)) throw new Error('NIK Atasan harus tepat 6 angka.');
  if (!gmailRegex.test(atasanEmail)) throw new Error('Email Gmail Atasan harus berakhiran @gmail.com.');
  if (reqEmail === atasanEmail) {
    throw new Error('Email Atasan tidak boleh sama dengan Email Requestor.');
  }

  let reqHp = String(payload.req_hp || '').replace(/\D/g, '');
  if (reqHp.startsWith('62')) reqHp = reqHp.slice(2);
  if (reqHp.startsWith('0')) reqHp = reqHp.slice(1);
  if (reqHp.length < 8 || reqHp.length > 13) {
    throw new Error('No. HP tidak valid (masukkan 8-13 digit setelah +62).');
  }
  const formattedHp = '+62' + reqHp;

  const noForm = generateNoForm_();
  const token = Utilities.getUuid();
  const now = nowIso_();
  const sheet = getSheet_(SHEET_NAMES.REQUESTS);

  // Ensure columns 38-40 headers exist
  if (sheet.getMaxColumns() < 38 || String(sheet.getRange(1, 38).getValue()).trim() === '') {
    sheet.getRange(1, 38).setValue('lampiran_urls');
  }
  if (sheet.getMaxColumns() < 39 || String(sheet.getRange(1, 39).getValue()).trim() === '') {
    sheet.getRange(1, 39).setValue('req_ttd_url');
  }
  if (sheet.getMaxColumns() < 40 || String(sheet.getRange(1, 40).getValue()).trim() === '') {
    sheet.getRange(1, 40).setValue('atasan_ttd_url');
  }

  let lampiranLinks = [];
  let reqTtdUrl = '';
  let fpdFolder = null;

  if ((Array.isArray(payload.lampiran) && payload.lampiran.length > 0) || payload.req_ttd_base64) {
    fpdFolder = getOrCreateFpdFolder_(noForm, reqNama);
    payload._driveFolderId = fpdFolder.getId();
    payload._driveFolderUrl = fpdFolder.getUrl();
  }

  if (payload.req_ttd_base64 && fpdFolder) {
    reqTtdUrl = saveSignaturePng_(fpdFolder, 'ttd_requestor_' + noForm + '.png', payload.req_ttd_base64);
  }

  if (Array.isArray(payload.lampiran) && payload.lampiran.length > 0 && fpdFolder) {
    const attFolder = fpdFolder.createFolder('Lampiran');
    payload.lampiran.forEach((f) => {
      if (f && f.base64Data && f.fileName) {
        const bytes = Utilities.base64Decode(f.base64Data);
        const blob = Utilities.newBlob(bytes, f.mimeType || 'application/octet-stream', f.fileName);
        const saved = attFolder.createFile(blob);
        lampiranLinks.push(saved.getName() + '|' + saved.getUrl());
      }
    });
  }

  sheet.appendRow([
    noForm,
    now,
    'Menunggu Approval Atasan',
    reqNama,
    reqNik,
    payload.req_divisi || '',
    reqEmail,
    formattedHp,
    atasanNama,
    atasanNik,
    payload.atasan_divisi || '',
    atasanEmail,
    token,
    'Pending',
    '',
    '',
    payload.tujuan || '',
    payload.is_berulang || 'Tidak Berulang',
    payload.frekuensi_detail || '',
    payload.tgl_mulai || '',
    payload.tgl_berakhir || '',
    payload.hari_pengiriman || '',
    payload.waktu_pengiriman || '',
    payload.pengguna_data || '',
    payload.periode_penggunaan || '',
    payload.media_pengiriman || '',
    payload.list_penerima || '',
    payload.jenis_data || '',
    payload.kriteria_populasi || '',
    payload.detail_kolom || '',
    '',
    '',
    '',
    payload._driveFolderId || '',
    payload._driveFolderUrl || '',
    '',
    '',
    lampiranLinks.join('\n'),
    reqTtdUrl,
    '',
  ]);

  logAudit_(reqEmail, 'user', 'SUBMIT_FPD', noForm, 'Pengajuan FPD dibuat, menunggu approval atasan: ' + atasanEmail);

  let appUrl = '';
  try {
    appUrl = ScriptApp.getService().getUrl() || '';
  } catch (e) {}
  const approvalLink = appUrl
    ? appUrl + '?page=approval&id=' + encodeURIComponent(noForm) + '&token=' + encodeURIComponent(token)
    : '';

  const html =
    '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden">' +
    '<div style="background:#002657;color:#ffffff;padding:16px 20px">' +
    '<h2 style="margin:0;font-size:16px">Persetujuan Form Permintaan Data (FPD)</h2>' +
    '<p style="margin:4px 0 0;font-size:12px;color:#cbd5e1">No. Form: ' + noForm + '</p>' +
    '</div>' +
    '<div style="padding:20px;font-size:13px;color:#1e293b;line-height:1.6">' +
    '<p>Yth. Bapak/Ibu <b>' + (payload.atasan_nama || atasanEmail) + '</b>,</p>' +
    '<p>Terdapat pengajuan Form Permintaan Data yang memerlukan persetujuan Anda:</p>' +
    '<table style="width:100%;border-collapse:collapse;margin:12px 0;font-size:12px">' +
    '<tr><td style="padding:6px;border:1px solid #e2e8f0;background:#f8fafc;width:35%"><b>Requestor</b></td><td style="padding:6px;border:1px solid #e2e8f0">' + payload.req_nama + ' (' + payload.req_nik + ')</td></tr>' +
    '<tr><td style="padding:6px;border:1px solid #e2e8f0;background:#f8fafc"><b>Divisi</b></td><td style="padding:6px;border:1px solid #e2e8f0">' + payload.req_divisi + '</td></tr>' +
    '<tr><td style="padding:6px;border:1px solid #e2e8f0;background:#f8fafc"><b>Jenis Data</b></td><td style="padding:6px;border:1px solid #e2e8f0">' + payload.jenis_data + '</td></tr>' +
    '<tr><td style="padding:6px;border:1px solid #e2e8f0;background:#f8fafc"><b>Tujuan</b></td><td style="padding:6px;border:1px solid #e2e8f0">' + payload.tujuan + '</td></tr>' +
    '</table>' +
    (approvalLink
      ? '<p style="margin-top:18px"><a href="' + approvalLink + '" style="display:inline-block;background:#002657;color:#30f101;text-decoration:none;padding:10px 18px;border-radius:8px;font-weight:bold">Review &amp; Approve di Web</a></p>'
      : '') +
    '<p style="font-size:11px;color:#64748b;margin-top:16px">Anda juga dapat login ke AutoFPD menggunakan email Gmail Anda untuk melihat daftar pengajuan yang memerlukan persetujuan.</p>' +
    '</div></div>';

  sendEmailSafe_(atasanEmail, '[AutoFPD] Mohon Approval FPD ' + noForm + ' - ' + payload.req_nama, html);

  return { ok: true, noForm: noForm };
}

function getFpdByToken(noForm, token) {
  const rows = sheetToObjects_(SHEET_NAMES.REQUESTS);
  const found = rows.find((r) => r.no_form === noForm && r.atasan_token === token && token !== '');
  if (!found) {
    throw new Error('Link approval tidak valid atau sudah digunakan.');
  }
  return { ok: true, item: found };
}

function submitAtasanApproval(payload) {
  const sheet = getSheet_(SHEET_NAMES.REQUESTS);
  const rows = sheetToObjects_(SHEET_NAMES.REQUESTS);
  const item = rows.find((r) => r.no_form === payload.no_form);
  if (!item) throw new Error('FPD tidak ditemukan.');

  const actorEmail = normalizeEmail_(payload.actor_email);
  const tokenValid = payload.token && item.atasan_token && payload.token === item.atasan_token;
  const emailValid = actorEmail && actorEmail === normalizeEmail_(item.atasan_email);
  const userCtx = resolveUserContext_(actorEmail);
  const isAdmin = userCtx && userCtx.role === 'admin';

  if (!tokenValid && !emailValid && !isAdmin) {
    throw new Error('Anda tidak memiliki hak untuk menyetujui pengajuan ini.');
  }
  if (item.atasan_status !== 'Pending') {
    throw new Error('Pengajuan ini sudah diproses oleh Atasan sebelumnya (' + item.atasan_status + ').');
  }

  const decision = payload.decision === 'Approved' ? 'Approved' : 'Rejected';
  const newStatus = decision === 'Approved' ? 'Menunggu Data Custodian' : 'Ditolak Atasan';
  const rIdx = item._rowIndex;

  sheet.getRange(rIdx, 3).setValue(newStatus);
  sheet.getRange(rIdx, 13).setValue(''); // invalidate one-time token
  sheet.getRange(rIdx, 14).setValue(decision);
  sheet.getRange(rIdx, 15).setValue(payload.note || '');
  sheet.getRange(rIdx, 16).setValue(nowIso_());

  if (payload.ttd_base64) {
    const fpdFolder = getOrCreateFpdFolder_(item, item.req_nama);
    if (!item.drive_folder_id) {
      sheet.getRange(rIdx, 34).setValue(fpdFolder.getId());
      sheet.getRange(rIdx, 35).setValue(fpdFolder.getUrl());
    }
    const ttdUrl = saveSignaturePng_(fpdFolder, 'ttd_atasan_' + item.no_form + '.png', payload.ttd_base64);
    sheet.getRange(rIdx, 40).setValue(ttdUrl);
  }

  logAudit_(actorEmail || item.atasan_email, 'atasan', 'ATASAN_' + decision.toUpperCase(), item.no_form, payload.note || '');

  if (decision === 'Approved') {
    const custodians = sheetToObjects_(SHEET_NAMES.USERS).filter(
      (u) => u.role === 'data-custodian' && String(u.active).toUpperCase() === 'TRUE'
    );
    custodians.forEach((c) => {
      sendEmailSafe_(
        c.email,
        '[AutoFPD] FPD Baru Siap Review Custodian: ' + item.no_form,
        '<p>FPD <b>' + item.no_form + '</b> dari <b>' + item.req_nama + '</b> telah disetujui atasan dan siap ditinjau Data Custodian.</p>'
      );
    });
  } else {
    sendEmailSafe_(
      item.req_email,
      '[AutoFPD] Pengajuan FPD ' + item.no_form + ' Ditolak Atasan',
      '<p>Pengajuan FPD <b>' + item.no_form + '</b> ditolak oleh Atasan (' + item.atasan_nama + '). Catatan: ' + (payload.note || '-') + '</p>'
    );
  }

  return { ok: true, status: newStatus };
}

function listFpdRequests(actorEmail) {
  const user = resolveUserContext_(actorEmail);
  if (!user) throw new Error('User belum terautentikasi.');

  const allReqs = sheetToObjects_(SHEET_NAMES.REQUESTS);
  const allApprovals = sheetToObjects_(SHEET_NAMES.APPROVALS);

  const approvalsByForm = {};
  allApprovals.forEach((a) => {
    if (!approvalsByForm[a.no_form]) approvalsByForm[a.no_form] = [];
    approvalsByForm[a.no_form].push(a);
  });

  let filtered = [];
  if (user.role === 'admin') {
    filtered = allReqs;
  } else if (user.role === 'data-custodian') {
    filtered = allReqs.filter(
      (r) => r.status !== 'Menunggu Approval Atasan' && r.status !== 'Ditolak Atasan'
    );
  } else if (user.role === 'approver') {
    filtered = allReqs.filter((r) => {
      const list = approvalsByForm[r.no_form] || [];
      return list.some(
        (a) => a.jabatan === user.jabatan || normalizeEmail_(a.approver_email) === user.email
      );
    });
  } else {
    filtered = allReqs.filter(
      (r) => normalizeEmail_(r.req_email) === user.email || normalizeEmail_(r.atasan_email) === user.email
    );
  }

  filtered.reverse();
  const items = filtered.map((r) => {
    const clean = Object.assign({}, r);
    delete clean.atasan_token; // never leak token in list
    clean.approvals = approvalsByForm[r.no_form] || [];
    return clean;
  });

  return { ok: true, items: items };
}

function custodianForwardToApprovers(payload) {
  const user = resolveUserContext_(payload.actor_email);
  if (!user || (user.role !== 'data-custodian' && user.role !== 'admin')) {
    throw new Error('Hanya Data Custodian atau Admin yang dapat melakukan aksi ini.');
  }

  const sheet = getSheet_(SHEET_NAMES.REQUESTS);
  const rows = sheetToObjects_(SHEET_NAMES.REQUESTS);
  const item = rows.find((r) => r.no_form === payload.no_form);
  if (!item) throw new Error('FPD tidak ditemukan.');

  const rIdx = item._rowIndex;
  const ketersediaan = payload.ketersediaan === 'Tersedia' ? 'Tersedia' : 'Tidak Tersedia';
  sheet.getRange(rIdx, 31).setValue(ketersediaan);
  sheet.getRange(rIdx, 32).setValue(user.email);
  sheet.getRange(rIdx, 33).setValue(payload.note || '');

  if (ketersediaan === 'Tidak Tersedia') {
    sheet.getRange(rIdx, 3).setValue('Ditolak Custodian');
    logAudit_(user.email, user.role, 'CUSTODIAN_UNAVAILABLE', item.no_form, payload.note || '');
    sendEmailSafe_(
      item.req_email,
      '[AutoFPD] Data Tidak Tersedia untuk ' + item.no_form,
      '<p>Data untuk FPD <b>' + item.no_form + '</b> dinyatakan Tidak Tersedia oleh Data Custodian. Catatan: ' + (payload.note || '-') + '</p>'
    );
    return { ok: true, status: 'Ditolak Custodian' };
  }

  const selectedTitles = Array.isArray(payload.approver_titles) && payload.approver_titles.length > 0
    ? payload.approver_titles
    : APPROVER_TITLES;

  const users = sheetToObjects_(SHEET_NAMES.USERS).filter(
    (u) => u.role === 'approver' && String(u.active).toUpperCase() === 'TRUE'
  );
  const appSheet = getSheet_(SHEET_NAMES.APPROVALS);

  selectedTitles.forEach((title) => {
    const matchedUser = users.find((u) => u.jabatan === title);
    const appEmail = matchedUser ? normalizeEmail_(matchedUser.email) : '';
    const appNama = matchedUser ? matchedUser.nama : '';
    appSheet.appendRow([
      Utilities.getUuid(),
      item.no_form,
      title,
      appEmail,
      appNama,
      'Pending',
      '',
      '',
      '',
    ]);
    if (appEmail) {
      sendEmailSafe_(
        appEmail,
        '[AutoFPD] Mohon Persetujuan Pejabat: ' + item.no_form,
        '<p>Yth. ' + title + ',</p><p>FPD <b>' + item.no_form + '</b> dari <b>' + item.req_nama + '</b> (' + item.req_divisi + ') menunggu tanda tangan &amp; persetujuan Anda di AutoFPD.</p>'
      );
    }
  });

  sheet.getRange(rIdx, 3).setValue('Menunggu Approval Pejabat');
  logAudit_(user.email, user.role, 'CUSTODIAN_FORWARD', item.no_form, 'Diteruskan ke: ' + selectedTitles.join(', '));
  return { ok: true, status: 'Menunggu Approval Pejabat' };
}

function submitPejabatApproval(payload) {
  const user = resolveUserContext_(payload.actor_email);
  if (!user || (user.role !== 'approver' && user.role !== 'admin')) {
    throw new Error('Hanya Approver terdaftar atau Admin yang dapat menyetujui.');
  }

  const appSheet = getSheet_(SHEET_NAMES.APPROVALS);
  const appRows = sheetToObjects_(SHEET_NAMES.APPROVALS);
  const target = appRows.find((a) => a.approval_id === payload.approval_id);
  if (!target) throw new Error('Data approval tidak ditemukan.');

  if (
    user.role !== 'admin' &&
    target.jabatan !== user.jabatan &&
    normalizeEmail_(target.approver_email) !== user.email
  ) {
    throw new Error('Anda bukan pejabat yang ditunjuk untuk baris approval ini.');
  }

  const decision = payload.decision === 'Approved' ? 'Approved' : 'Rejected';
  const ts = nowIso_();
  let stamp = 'Signed by ' + user.nama + ' (' + user.email + ') on ' + ts;

  const reqSheet = getSheet_(SHEET_NAMES.REQUESTS);
  const reqRows = sheetToObjects_(SHEET_NAMES.REQUESTS);
  const reqItem = reqRows.find((r) => r.no_form === target.no_form);

  if (payload.ttd_base64 && reqItem) {
    const fpdFolder = getOrCreateFpdFolder_(reqItem, reqItem.req_nama);
    if (!reqItem.drive_folder_id) {
      reqSheet.getRange(reqItem._rowIndex, 34).setValue(fpdFolder.getId());
      reqSheet.getRange(reqItem._rowIndex, 35).setValue(fpdFolder.getUrl());
    }
    const safeRole = String(target.jabatan || 'pejabat').replace(/[^A-Za-z0-9]+/g, '_');
    const ttdUrl = saveSignaturePng_(fpdFolder, 'ttd_' + safeRole + '_' + target.no_form + '.png', payload.ttd_base64);
    if (ttdUrl) stamp = stamp + ' | ' + ttdUrl;
  }

  appSheet.getRange(target._rowIndex, 4).setValue(user.email);
  appSheet.getRange(target._rowIndex, 5).setValue(user.nama);
  appSheet.getRange(target._rowIndex, 6).setValue(decision);
  appSheet.getRange(target._rowIndex, 7).setValue(payload.komentar || '');
  appSheet.getRange(target._rowIndex, 8).setValue(stamp);
  appSheet.getRange(target._rowIndex, 9).setValue(ts);

  // Re-evaluate overall status
  const updatedRows = sheetToObjects_(SHEET_NAMES.APPROVALS).filter((a) => a.no_form === target.no_form);
  const hasRejected = updatedRows.some((a) => a.status === 'Rejected');
  const allApproved = updatedRows.length > 0 && updatedRows.every((a) => a.status === 'Approved');

  let overallStatus = 'Menunggu Approval Pejabat';
  if (hasRejected) overallStatus = 'Ditolak Pejabat';
  else if (allApproved) overallStatus = 'Siap Ditarik Data';

  if (reqItem && (hasRejected || allApproved)) {
    reqSheet.getRange(reqItem._rowIndex, 3).setValue(overallStatus);
    if (allApproved) {
      const custodians = sheetToObjects_(SHEET_NAMES.USERS).filter(
        (u) => u.role === 'data-custodian' && String(u.active).toUpperCase() === 'TRUE'
      );
      custodians.forEach((c) => {
        sendEmailSafe_(
          c.email,
          '[AutoFPD] Semua Pejabat Approve - Siap Tarik Data: ' + reqItem.no_form,
          '<p>FPD <b>' + reqItem.no_form + '</b> telah disetujui seluruh pejabat. Silakan lakukan penarikan data (.xlsx) dan berikan Sharing Access ke user.</p>'
        );
      });
    }
  }

  logAudit_(user.email, user.role, 'APPROVER_' + decision.toUpperCase(), target.no_form, target.jabatan + ': ' + (payload.komentar || ''));
  return { ok: true, status: overallStatus };
}

function getOrCreateRootFolder_() {
  const iter = DriveApp.getFoldersByName(ROOT_DRIVE_FOLDER_NAME);
  if (iter.hasNext()) return iter.next();
  return DriveApp.createFolder(ROOT_DRIVE_FOLDER_NAME);
}

function custodianUploadAndShare(payload) {
  const user = resolveUserContext_(payload.actor_email);
  if (!user || (user.role !== 'data-custodian' && user.role !== 'admin')) {
    throw new Error('Hanya Data Custodian atau Admin yang dapat mengirim hasil data.');
  }

  const reqSheet = getSheet_(SHEET_NAMES.REQUESTS);
  const reqRows = sheetToObjects_(SHEET_NAMES.REQUESTS);
  const item = reqRows.find((r) => r.no_form === payload.no_form);
  if (!item) throw new Error('FPD tidak ditemukan.');

  const root = getOrCreateRootFolder_();
  let targetFolder = null;
  if (item.drive_folder_id) {
    try {
      targetFolder = DriveApp.getFolderById(item.drive_folder_id);
    } catch (e) {
      targetFolder = null;
    }
  }
  if (!targetFolder) {
    targetFolder = root.createFolder(item.no_form + ' - ' + item.req_nama);
  }

  if (payload.base64Data && payload.fileName) {
    const bytes = Utilities.base64Decode(payload.base64Data);
    const blob = Utilities.newBlob(
      bytes,
      payload.mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      payload.fileName
    );
    targetFolder.createFile(blob);
  }

  // Grant Sharing Access (Viewer) replacing password mechanism
  const rawEmails = String(payload.share_emails || item.req_email)
    .split(/[,;\n]+/)
    .map((e) => normalizeEmail_(e))
    .filter((e) => e && e.indexOf('@') > 0);
  const uniqueEmails = Array.from(new Set(rawEmails));

  uniqueEmails.forEach((em) => {
    try {
      targetFolder.addViewer(em);
    } catch (err) {
      Logger.log('Share error for ' + em + ': ' + err.message);
    }
  });

  const folderUrl = targetFolder.getUrl();
  const rIdx = item._rowIndex;
  reqSheet.getRange(rIdx, 3).setValue('Selesai');
  reqSheet.getRange(rIdx, 34).setValue(targetFolder.getId());
  reqSheet.getRange(rIdx, 35).setValue(folderUrl);
  reqSheet.getRange(rIdx, 36).setValue(uniqueEmails.join(', '));
  reqSheet.getRange(rIdx, 37).setValue(nowIso_());

  uniqueEmails.forEach((em) => {
    sendEmailSafe_(
      em,
      '[AutoFPD] Hasil Penarikan Data Tersedia: ' + item.no_form,
      '<p>Permintaan data <b>' + item.no_form + '</b> telah selesai diproses oleh Data Custodian.</p>' +
        '<p>Akses folder hasil penarikan data (.xlsx) telah diberikan ke email Anda (menggantikan password file):</p>' +
        '<p><a href="' + folderUrl + '" style="display:inline-block;background:#002657;color:#30f101;padding:10px 16px;border-radius:8px;text-decoration:none;font-weight:bold">Buka Folder Hasil Data</a></p>'
    );
  });

  logAudit_(user.email, user.role, 'CUSTODIAN_DELIVER', item.no_form, 'Shared to: ' + uniqueEmails.join(', '));
  return { ok: true, folderUrl: folderUrl, sharedTo: uniqueEmails };
}

function listUsersRoles(actorEmail) {
  const user = resolveUserContext_(actorEmail);
  if (!user || user.role !== 'admin') throw new Error('Akses khusus Admin.');
  return { ok: true, users: sheetToObjects_(SHEET_NAMES.USERS) };
}

function saveUserRole(payload) {
  const actor = resolveUserContext_(payload.actor_email);
  if (!actor || actor.role !== 'admin') throw new Error('Akses khusus Admin.');

  const email = normalizeEmail_(payload.email);
  if (!email) throw new Error('Email wajib diisi.');

  const sheet = getSheet_(SHEET_NAMES.USERS);
  const users = sheetToObjects_(SHEET_NAMES.USERS);
  const existing = users.find((u) => normalizeEmail_(u.email) === email);
  const now = nowIso_();

  if (existing) {
    sheet.getRange(existing._rowIndex, 2).setValue(payload.nama || '');
    sheet.getRange(existing._rowIndex, 3).setValue(payload.role || 'data-custodian');
    sheet.getRange(existing._rowIndex, 4).setValue(payload.jabatan || '');
    sheet.getRange(existing._rowIndex, 5).setValue(payload.active !== false ? 'TRUE' : 'FALSE');
    sheet.getRange(existing._rowIndex, 6).setValue(now);
  } else {
    sheet.appendRow([
      email,
      payload.nama || '',
      payload.role || 'data-custodian',
      payload.jabatan || '',
      payload.active !== false ? 'TRUE' : 'FALSE',
      now,
    ]);
  }

  logAudit_(actor.email, 'admin', 'SAVE_USER_ROLE', '-', email + ' -> ' + payload.role + ' (' + (payload.jabatan || '-') + ')');
  return { ok: true };
}

function listAuditTrail(actorEmail) {
  const user = resolveUserContext_(actorEmail);
  if (!user || user.role !== 'admin') throw new Error('Akses khusus Admin.');
  const logs = sheetToObjects_(SHEET_NAMES.AUDIT);
  logs.reverse();
  return { ok: true, logs: logs.slice(0, 200) };
}
