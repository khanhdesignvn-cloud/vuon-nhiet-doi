/**
 * Vườn Nhiệt Đới Farmstay – nhận dữ liệu từ app đặt phòng và ghi vào Google Sheet.
 * Triển khai: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone.
 * Lần chạy đầu sẽ tự tạo bảng tính "Vườn Nhiệt Đới – Dữ liệu đặt phòng" trong Drive của bạn.
 */
const TOKEN = 'DOI_MA_BAO_MAT_O_DAY';  // đặt một chuỗi bí mật riêng, không đưa lên GitHub

// Tài khoản đăng nhập (chỉ nằm trong script, không đưa lên GitHub)
const USERS = {
  admin:    { p: 'MAT_KHAU_ADMIN',    role: 'admin', name: 'Quản trị' },
  banhang1: { p: 'MAT_KHAU_BANHANG1', role: 'staff', name: 'Bán hàng 1' },
  banhang2: { p: 'MAT_KHAU_BANHANG2', role: 'staff', name: 'Bán hàng 2' }
};
function login_(d) {
  const u = USERS[String(d.u || '').toLowerCase()];
  if (!u || u.p !== String(d.p || '')) { Utilities.sleep(800); return out_({ ok: false }); }
  return out_({ ok: true, role: u.role, name: u.name, token: TOKEN });
}

function ss_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SSID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const s = SpreadsheetApp.create('Vườn Nhiệt Đới – Dữ liệu đặt phòng');
  p.setProperty('SSID', s.getId());
  const first = s.getSheets()[0];
  first.setName('Đơn đặt phòng');
  return s;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function sheet_(ss, name, headers, textCols) {
  let sh = ss.getSheetByName(name);
  const n = headers.length;
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, n + 3).setValues([headers.concat(['id', 'u', 'raw'])])
      .setFontWeight('bold').setBackground('#16a34a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.hideColumns(n + 1, 3);
    (textCols || []).forEach(function (c) {
      sh.getRange(2, c + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    });
  }
  return sh;
}

function doPost(e) {
  try { const q = JSON.parse(e.postData.contents); if (q.action === 'login') return login_(q); } catch (err) {}
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.token !== TOKEN) return out_({ ok: false, err: 'token' });
    const ss = ss_();
    Object.keys(d.tables || {}).forEach(function (name) {
      const t = d.tables[name];
      const sh = sheet_(ss, name, t.headers, t.textCols);
      const n = t.headers.length;
      let last = sh.getLastRow();
      if (last > 1 && (t.replaceIds || []).length) {
        const rep = {};
        t.replaceIds.forEach(function (i) { rep[i] = 1; });
        const ids = sh.getRange(2, n + 1, last - 1, 1).getValues();
        for (let i = ids.length - 1; i >= 0; i--) {
          if (rep[String(ids[i][0])]) sh.deleteRow(i + 2);
        }
      }
      const rows = t.rows || [];
      if (rows.length) {
        const vals = rows.map(function (r) {
          return r.cells.concat([r.id, r.u, r.raw ? JSON.stringify(r.raw) : '']);
        });
        sh.getRange(sh.getLastRow() + 1, 1, vals.length, n + 3).setValues(vals);
      }
      last = sh.getLastRow();
      if (t.sortCol !== undefined && last > 2) {
        sh.getRange(2, 1, last - 1, n + 3).sort({ column: t.sortCol + 1, ascending: !t.desc });
      }
    });
    if ((d.deleted || []).length) {
      const tomb = ss.getSheetByName('_xoá') || ss.insertSheet('_xoá');
      tomb.hideSheet();
      const vals = d.deleted.map(function (x) { return [x.id, x.u]; });
      tomb.getRange(tomb.getLastRow() + 1, 1, vals.length, 2).setValues(vals);
    }
    return out_({ ok: true, sheetUrl: ss.getUrl() });
  } catch (err) {
    return out_({ ok: false, err: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.token !== TOKEN) return out_({ ok: false, err: 'token' });
  const ss = ss_();
  const res = { ok: true, sheetUrl: ss.getUrl(), bookings: [], customers: [], rooms: [], deleted: [] };
  [['Đơn đặt phòng', 'bookings'], ['Khách hàng', 'customers'], ['Tình trạng phòng', 'rooms']].forEach(function (x) {
    const sh = ss.getSheetByName(x[0]);
    if (!sh || sh.getLastRow() < 2) return;
    const lc = sh.getLastColumn();
    sh.getRange(2, lc, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      try { if (r[0]) res[x[1]].push(JSON.parse(r[0])); } catch (err) {}
    });
  });
  const t = ss.getSheetByName('_xoá');
  if (t && t.getLastRow() > 0) {
    t.getRange(1, 1, t.getLastRow(), 2).getValues().forEach(function (r) {
      res.deleted.push({ id: String(r[0]), u: Number(r[1]) });
    });
  }
  return out_(res);
}
