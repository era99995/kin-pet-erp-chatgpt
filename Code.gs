/** KIN PET v3 - Backend (ERP SaaS Edition). Dữ liệu lưu trong Google Sheet gắn với script. Chạy setup() một lần. */
const TZ = 'Asia/Ho_Chi_Minh';
const PS = 'PhienTruyCap', NK = 'NhatKyThaoTac';
const S = { QL: 'QuanLy', NV: 'NVThang', GD: 'GiaoDich', XC: 'XepCa', CK: 'CongKhai', CH: 'CauHinh', ST: 'CuaHang', HS: 'HoSoNhanVien', XCT: 'LichMau', NP: 'NghiPhep', CC: 'ChamCong' };

const PAL = [
  ['#FFDEE7', '#FEBCCF', '#FFDFDF', '#FFBEBE', '#FFE0D7', '#FFC0AE', '#FEDDF0', '#F7BDE0'],
  ['#FFE1CF', '#FBC3A0', '#FBE4C8', '#F2C997', '#F3E7C6', '#E5CF94', '#EAEBC9', '#D6D698'],
  ['#E0EECE', '#C4DBA2', '#D7F0D5', '#B2DFB0', '#CEF2DF', '#A1E2C1', '#C8F2E9', '#95E3D3'],
  ['#C6F2F3', '#90E2E4', '#C7F0FB', '#92DFF3', '#CFEDFF', '#9CDAFE', '#D8EAFF', '#B0D5FF'],
  ['#DFE7FF', '#BFD0FF', '#E6E5FF', '#CECAFF', '#EFE1FF', '#DEC4FB', '#F8DEF9', '#ECC0EF']
];
const COLORS = [];
for (let c = 0; c < 8; c++) for (let f = 0; f < 5; f++) COLORS.push(PAL[f][c]);

function nextColor_(used) {
  const u = used.map(x => String(x).toLowerCase());
  return COLORS.find(c => u.indexOf(c.toLowerCase()) < 0) || COLORS[used.length % COLORS.length];
}
const db = n => SpreadsheetApp.getActiveSpreadsheet().getSheetByName(n);
const vals = n => db(n).getDataRange().getValues().slice(1);
const ym = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM') : String(v);

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mk = (n, h, txtCol) => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (s.getLastRow() === 0) s.appendRow(h);
    s.setFrozenRows(1);
    if (txtCol) s.getRange(txtCol + ':' + txtCol).setNumberFormat('@');
  };
  mk(S.QL, ['Ma', 'Ten', 'PinHash', 'VaiTro', 'HoatDong']);
  mk(S.NV, ['Thang', 'Ten', 'ThoTia', 'Mau', 'HeSo', 'Ung'], 'A');
  mk(S.GD, ['ID', 'ThoiGian', 'NguoiNhap', 'Thang', 'Ngay', 'Khach', 'DichVu', 'ThoTia', 'ThamGia', 'Tien', 'TyLe', 'Chia'], 'D');
  mk(S.XC, ['Thang', 'Json'], 'A');
  mk(S.CK, ['Key', 'CongKhai', 'Token'], 'A');
  mk(S.CH, ['Khoa', 'GiaTri']);
  if (db(S.CH).getLastRow() < 2) db(S.CH).appendRow(['TyLeTia', 0.7]);
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SALT')) p.setProperty('SALT', Utilities.getUuid());
  CacheService.getScriptCache().remove('xcsuite_ready_v1');
  if (db(S.QL).getLastRow() < 2) db(S.QL).appendRow(['admin', 'Chủ cửa hàng', hash_('admin', '1234'), 'chu', true]);
  ensureXCSuite_();
  Logger.log('Xong. Đăng nhập admin / 1234 rồi đổi PIN ngay.');
}

function doGet(e) {
  const p = (e && e.parameter) || {}, meta = ['viewport', 'width=device-width, initial-scale=1'];
  if (p.loai === 'xc') {
    const tp = HtmlService.createTemplateFromFile('Public');
    tp.k = /^[a-f0-9]{32}$/.test(p.k || '') ? p.k : '';
    return tp.evaluate().setTitle('Lịch làm việc Kin Pet').addMetaTag(...meta);
  }
  if (p.k) return HtmlService.createHtmlOutput(publicPage_(p)).setTitle('Kin Pet').addMetaTag(...meta);
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Kin Pet ERP').addMetaTag(...meta);
}

/* ---------- Đăng nhập & Phân quyền ---------- */
function hash_(ma, pin) {
  const salt = PropertiesService.getScriptProperties().getProperty('SALT');
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, ma + ':' + pin + ':' + salt)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function login(ma, pin) {
  ma = String(ma).trim().toLowerCase(); pin = String(pin).trim();
  const c = CacheService.getScriptCache(), k = 'f_' + ma;
  if ((+c.get(k) || 0) >= 5) throw new Error('Nhập sai quá nhiều lần, thử lại sau 10 phút.');
  const r = vals(S.QL).find(x => String(x[0]).toLowerCase() === ma && x[2] === hash_(ma, pin) && x[4] === true);
  if (!r) { c.put(k, String((+c.get(k) || 0) + 1), 600); throw new Error('Sai tài khoản hoặc mã PIN.'); }
  c.remove(k);
  const user = { ma: r[0], ten: r[1], role: r[3], perm: permOf_(r[3], r[5]), storeIds: parseJsonArray_(r[6]) }, token = Utilities.getUuid(), sid = Utilities.getUuid(), now = new Date();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { const ps = psSh_(); ps.appendRow([sid, r[0], r[1], r[3], now, now]); user.row = ps.getLastRow(); } finally { lock.releaseLock(); }
  user.sid = sid;
  c.put('ss_' + token, JSON.stringify(user), 21600); c.put('perm_' + r[0], JSON.stringify(user.perm), 21600);
  logAct_(user, 'Phiên', 'Đăng nhập');
  return { token, user };
}
function auth_(t, owner) {
  const v = CacheService.getScriptCache().get('ss_' + t);
  if (!v) throw new Error('HET_PHIEN');
  const u = JSON.parse(v); touch_(u);
  const accountRows = vals(S.QL), account = accountRows.find(x => String(x[0]).toLowerCase() === String(u.ma).toLowerCase());
  if (!account || account[4] !== true) throw new Error('Tài khoản đã bị khóa hoặc không còn tồn tại. Vui lòng đăng nhập lại.');
  u.ten = String(account[1] || u.ten);
  u.role = String(account[3] || u.role);
  u.perm = permOf_(u.role, account[5]);
  u.storeIds = parseJsonArray_(account[6]);
  if (owner && u.role !== 'chu') throw new Error('Chỉ chủ cửa hàng được thực hiện thao tác này.');
  return u;
}
function getRate_() { const r = vals(S.CH).find(x => x[0] === 'TyLeTia'); return r ? +r[1] : 0.7; }
function boot(t) { return { user: auth_(t) }; }

/* ---------- Dữ liệu Dashboard, CRM & Finance tổng hợp từ dữ liệu thực ---------- */
function getDashboard(t, thang) {
  auth_(t);
  // 1. Doanh số dịch vụ (từ sheet GiaoDich)
  const gdRows = rows_(thang);
  let dvRev = 0, dvCompleted = 0;
  const dvByType = { 'Tắm': 0, 'Cạo': 0, 'Tỉa': 0 };
  gdRows.forEach(r => {
    const val = +r.tien || 0;
    dvRev += val;
    if (Object.keys(r.chia).length) dvCompleted++;
    if (r.dv && (r.dv in dvByType)) dvByType[r.dv] += val;
  });

  // 2. Doanh số bán hàng & Công nợ (từ sheet BanHang)
  const banInfo = ban_(thang); // { soDon, tong, tra, con, pt, no, sp }
  const banRows = banSh_().getDataRange().getValues().slice(1).filter(r => ym(r[3]) === thang);

  // 3. Tồn kho hiện tại (từ sheet HangHoa)
  const hhRows = hhSh_().getDataRange().getValues().slice(1).filter(r => r[1]);
  let invValue = 0, invRetailValue = 0, invTotalQty = 0;
  const lowStock = [], outStock = [];
  hhRows.forEach(r => {
    const ten = String(r[1]), loai = String(r[2] || 'Chưa phân loại'), nhap = +r[3] || 0, ban = +r[4] || 0, ton = +r[5] || 0, sku = String(r[6] || '');
    invValue += nhap * Math.max(0, ton);
    invRetailValue += ban * Math.max(0, ton);
    invTotalQty += Math.max(0, ton);
    if (ton <= 0) outStock.push({ ten, loai, ton, sku });
    else if (ton <= 5) lowStock.push({ ten, loai, ton, sku });
  });
  lowStock.sort((a, b) => a.ton - b.ton);
  outStock.sort((a, b) => a.ton - b.ton);

  // 4. Tổng hợp CRM khách hàng phát sinh giao dịch trong tháng (từ cả Dịch vụ & Bán hàng)
  const custMap = {};
  const addCust = (rawName, rawSdt, type, amount, paid, day) => {
    const name = String(rawName || '').trim();
    const sdt = String(rawSdt || '').replace(/\D/g, '');
    if (!name && !sdt) return; // Bỏ qua khách vãng lai không ghi tên/SĐT
    const key = sdt ? 's:' + sdt : 'n:' + name.toLowerCase();
    if (!custMap[key]) {
      custMap[key] = { ten: name || ('Khách ' + sdt), sdt: sdt, dvCount: 0, banCount: 0, totalSpent: 0, debt: 0, lastDay: 0 };
    }
    const c = custMap[key];
    if (name && c.ten.startsWith('Khách ')) c.ten = name;
    if (sdt && !c.sdt) c.sdt = sdt;
    if (type === 'dv') c.dvCount++;
    else c.banCount++;
    c.totalSpent += amount;
    c.debt += Math.max(0, amount - paid);
    if (day > c.lastDay) c.lastDay = day;
  };

  gdRows.forEach(r => {
    const val = +r.tien || 0;
    addCust(r.khach, '', 'dv', val, val, r.ngay);
  });
  banRows.forEach(r => {
    let tt = 0;
    itemsOf_(r).forEach(x => { tt += (+x.sl || 0) * (+x.dg || 0); });
    const kt = +r[10] || 0;
    addCust(r[5], r[12], 'ban', tt, kt, +r[4] || 0);
  });
  const customers = Object.values(custMap).sort((a, b) => b.totalSpent - a.totalSpent);

  // 5. Giao dịch gần đây trong tháng (hợp nhất Dịch vụ + Bán hàng)
  const recent = [];
  gdRows.forEach(r => {
    if (!r.dv && !r.tien) return;
    recent.push({
      loai: 'Dịch vụ',
      ngay: r.ngay,
      tg: r.tg || 0,
      khach: r.khach || 'Khách lẻ',
      mota: r.dv || 'Dịch vụ',
      tien: +r.tien || 0,
      daThu: +r.tien || 0,
      trangThai: Object.keys(r.chia).length ? 'Hoàn thành' : 'Thiếu thông tin'
    });
  });
  banRows.forEach(r => {
    const items = itemsOf_(r);
    let tt = 0;
    items.forEach(x => { tt += (+x.sl || 0) * (+x.dg || 0); });
    const kt = +r[10] || 0;
    const mota = items.length > 1 ? (items[0].sp + ' (+' + (items.length - 1) + ' SP)') : (items[0] ? items[0].sp : 'Đơn hàng');
    recent.push({
      loai: 'Bán hàng',
      ngay: +r[4] || 1,
      tg: r[1] instanceof Date ? r[1].getTime() : 0,
      khach: r[5] || 'Khách lẻ',
      mota: mota,
      tien: tt,
      daThu: kt,
      trangThai: tt <= 0 ? 'Trống' : (kt >= tt ? 'Hoàn thành' : (kt > 0 ? 'Thanh toán 1 phần' : 'Còn nợ'))
    });
  });
  recent.sort((a, b) => b.ngay - a.ngay || b.tg - a.tg);

  return {
    kpi: {
      totalRevenue: dvRev + banInfo.tong,
      serviceRevenue: dvRev,
      salesRevenue: banInfo.tong,
      totalCollected: dvRev + banInfo.tra, // Dịch vụ thu đủ + tiền khách đã trả đơn bán hàng
      salesCollected: banInfo.tra,
      salesDebt: banInfo.con,
      inventoryValue: invValue,
      inventoryRetailValue: invRetailValue,
      totalProducts: hhRows.length,
      totalStockQty: invTotalQty,
      serviceOrders: gdRows.filter(r => r.dv || r.tien).length,
      salesOrders: banInfo.soDon
    },
    breakdown: {
      dvByType,
      salesByMethod: banInfo.pt,
      topProducts: banInfo.sp.slice(0, 5)
    },
    inventory: {
      totalSku: hhRows.length,
      totalQty: invTotalQty,
      outCount: outStock.length,
      lowCount: lowStock.length,
      alerts: outStock.concat(lowStock).slice(0, 8)
    },
    crm: {
      totalCustomers: customers.length,
      repeatCustomers: customers.filter(c => (c.dvCount + c.banCount) > 1).length,
      debtCustomers: customers.filter(c => c.debt > 0).length,
      list: customers
    },
    finance: {
      ban: banInfo
    },
    recent: recent.slice(0, 10)
  };
}

/* ---------- Dữ liệu một tháng ---------- */
function visibleStaffRowsForUser_(rows, u) {
  if (u.role === 'chu') return rows;
  const allowed = storeIdsForUser_(u), profiles = staffProfilesInternal_();
  const names = profiles.filter(p => p.active && (
    u.role === 'nhanvien'
      ? (p.accountId === u.ma || p.ten.toLowerCase() === String(u.ten || '').toLowerCase())
      : p.storeIds.some(id => allowed.indexOf(id) >= 0)
  )).map(p => p.ten.toLowerCase());
  return rows.filter(r => names.indexOf(String(r[1] || '').toLowerCase()) >= 0);
}
function getMonth(t, thang) {
  auth_(t);
  let all = vals(S.NV), st = all.filter(r => ym(r[0]) === thang);
  if (!st.length) {
    const prev = all.map(r => ym(r[0])).filter(x => x < thang).sort().pop();
    if (prev) {
      st = all.filter(r => ym(r[0]) === prev).map(r => [thang, r[1], r[2], r[3], r[4], 0]);
      const s = db(S.NV); s.getRange(s.getLastRow() + 1, 1, st.length, 6).setValues(st);
    }
  }
  const u = auth_(t), rawXc = xc_(thang) || defaultXc_();
  st = visibleStaffRowsForUser_(st, u);
  return { staff: st.map(r => ({ ten: r[1], tia: r[2] === true, mau: r[3], heso: +r[4] || 0, ung: +r[5] || 0 })), rows: rows_(thang), xc: filterXCScheduleForUser_(rawXc, u), rate: getRate_() };
}
/**
 * Tổng hợp tiền thực thu theo NGÀY GIAO DỊCH.
 * Không dùng thời điểm nhập dữ liệu (timestamp/người nhập).
 * GiaoDich.Tien và BanHang.KhachTra là số tiền đã thu thực tế.
 * Hỗ trợ khoảng ngày tùy chỉnh, bao gồm cả khoảng vắt qua tháng/năm.
 */
function getRevenueTrend(t, period, startDate, endDate) {
  auth_(t);
  period = ['today', 'week', 'month', 'custom'].indexOf(period) >= 0 ? period : 'week';

  const dayMs = 86400000;
  const parts = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd').split('-').map(Number);
  const todayUtc = Date.UTC(parts[0], parts[1] - 1, parts[2]);
  let startUtc = todayUtc, endUtc = todayUtc;

  if (period === 'custom') {
    const parseIsoDate = value => {
      const s = String(value || '').trim();
      const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
      if (!m) return null;
      const y = Number(m[1]), month = Number(m[2]), day = Number(m[3]);
      if (y < 1900 || month < 1 || month > 12 || day < 1 || day > 31) return null;
      const ts = Date.UTC(y, month - 1, day);
      const d = new Date(ts);
      if (d.getUTCFullYear() !== y || d.getUTCMonth() !== month - 1 || d.getUTCDate() !== day) return null;
      return ts;
    };

    startUtc = parseIsoDate(startDate);
    endUtc = parseIsoDate(endDate);
    if (startUtc === null || endUtc === null) throw new Error('Vui lòng chọn ngày bắt đầu và ngày kết thúc hợp lệ.');
    if (endUtc < startUtc) throw new Error('Ngày kết thúc không được trước ngày bắt đầu.');
    const rangeDays = Math.floor((endUtc - startUtc) / dayMs) + 1;
    if (rangeDays > 365) throw new Error('Mỗi lần xem chỉ hỗ trợ tối đa 365 ngày. Vui lòng chọn khoảng ngắn hơn.');
  } else {
    if (period === 'week') {
      const weekday = new Date(todayUtc).getUTCDay();
      startUtc -= ((weekday + 6) % 7) * dayMs;
    } else if (period === 'month') {
      startUtc = Date.UTC(parts[0], parts[1] - 1, 1);
    }
  }

  const daily = {}, labels = [], values = [];
  const startYear = new Date(startUtc).getUTCFullYear();
  const endYear = new Date(endUtc).getUTCFullYear();
  const showYear = period === 'custom' && startYear !== endYear;

  for (let ts = startUtc; ts <= endUtc; ts += dayMs) {
    const d = new Date(ts);
    const year = d.getUTCFullYear();
    const month = String(d.getUTCMonth() + 1).padStart(2, '0');
    const day = String(d.getUTCDate()).padStart(2, '0');
    const key = year + '-' + month + '-' + day;
    daily[key] = 0;
    labels.push(day + '/' + month + (showYear ? '/' + year : ''));
  }

  const makeKey = (monthValue, dayValue) => {
    const month = ym(monthValue), day = Math.round(Number(dayValue));
    if (!/^\d{4}-\d{2}$/.test(month) || day < 1 || day > 31) return '';
    return month + '-' + String(day).padStart(2, '0');
  };

  // GiaoDich: D=Thang, E=Ngay, J=Tien.
  vals(S.GD).forEach(r => {
    const key = makeKey(r[3], r[4]);
    if (key && Object.prototype.hasOwnProperty.call(daily, key)) daily[key] += Number(r[9]) || 0;
  });
  // BanHang: D=Thang, E=Ngay, K=KhachTra.
  banSh_().getDataRange().getValues().slice(1).forEach(r => {
    const key = makeKey(r[3], r[4]);
    if (key && Object.prototype.hasOwnProperty.call(daily, key)) daily[key] += Number(r[10]) || 0;
  });

  Object.keys(daily).sort().forEach(key => values.push(daily[key]));
  return { period, labels, values, total: values.reduce((sum, amount) => sum + amount, 0) };
}

function rows_(thang) {
  return vals(S.GD).filter(r => ym(r[3]) === thang).map(r => ({
    id: r[0], tg: r[1] instanceof Date ? r[1].getTime() : 0, nguoiNhap: r[2], ngay: +r[4], khach: r[5], dv: r[6], tia: r[7],
    ts: String(r[8]), tien: r[9], chia: JSON.parse(r[11] || '{}') }));
}

/* ---------- Nhân viên theo tháng ---------- */
function saveStaff(t, thang, s) {
  const u = authP_(t, 'nv');
  const ten = String(s.ten).trim();
  if (!ten || /[,\"<>]/.test(ten)) throw new Error('Tên không hợp lệ (không dùng dấu phẩy, nháy, < >).');
  const sh = db(S.NV), d = sh.getDataRange().getValues();
  const i = d.findIndex((r, n) => n > 0 && ym(r[0]) === thang && r[1] === ten);
  const profile = findStaffProfile_(ten), allowedStores = storeIdsForUser_(u);
  if (u.role === 'quanly' && profile && !profile.storeIds.some(id => allowedStores.indexOf(id) >= 0)) throw new Error('Bạn chỉ được quản lý nhân viên được phân công tại cửa hàng mình phụ trách.');
  if (u.role === 'quanly' && i >= 0 && Math.abs((+d[i][4] || 0) - (+s.heso || 0)) > 0.000001) throw new Error('Chỉ chủ shop được thay đổi mức lương/giờ dùng chung toàn hệ thống.');
  const row = [thang, ten, !!s.tia, s.mau || (i >= 0 ? d[i][3] : nextColor_(d.filter((r, n) => n > 0 && ym(r[0]) === thang).map(r => r[3]))), +s.heso || 0, +s.ung || 0];
  if (i < 0) sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setValues([row]); else sh.getRange(i + 1, 1, 1, 6).setValues([row]);
  ensureStaffProfileForActor_(ten, u);
  logAct_(u, i < 0 ? 'Thêm nhân viên' : 'Sửa nhân viên', '[T' + thang + '] ' + ten + (row[2] ? ' · thợ tỉa' : '') + ' · lương/giờ ' + fm_(row[4]));
  return true;
}
function renameStaff(t, thang, oldN, newN) {
  const u = authP_(t, 'nv');
  if (u.role !== 'chu') throw new Error('Chỉ chủ shop được đổi tên nhân viên vì thao tác này cập nhật lịch sử toàn hệ thống.');
  newN = String(newN).trim();
  if (!newN || /[,"<>]/.test(newN)) throw new Error('Tên không hợp lệ (không dùng dấu phẩy, nháy, < >).');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const nv = db(S.NV), d = nv.getDataRange().getValues();
    const i = d.findIndex((r, n) => n > 0 && ym(r[0]) === thang && r[1] === oldN);
    if (i < 0) throw new Error('Không tìm thấy nhân viên.');
    if (d.some((r, n) => n > 0 && ym(r[0]) === thang && r[1] !== oldN && String(r[1]).toLowerCase() === newN.toLowerCase())) throw new Error('Tháng này đã có nhân viên tên "' + newN + '".');
    nv.getRange(i + 1, 2).setValue(newN);
    const gd = db(S.GD), g = gd.getDataRange().getValues();
    if (g.length > 1) {
      const hi = [], l = [];
      for (let k = 1; k < g.length; k++) {
        let a = g[k][7], b = g[k][8], c = g[k][11];
        if (ym(g[k][3]) === thang) {
          if (a === oldN) a = newN;
          b = String(b).split(',').map(x => x === oldN ? newN : x).join(',');
          try { const o = JSON.parse(c || '{}'); if (oldN in o) { o[newN] = o[oldN]; delete o[oldN]; c = JSON.stringify(o); } } catch (e) {}
        }
        hi.push([a, b]); l.push([c]);
      }
      gd.getRange(2, 8, g.length - 1, 2).setValues(hi); gd.getRange(2, 12, g.length - 1, 1).setValues(l);
    }
    const xs = xcSh_(), xd = xs.getDataRange().getValues(), xi = xd.findIndex((r, n) => n > 0 && ym(r[0]) === thang);
    if (xi >= 0) {
      const x = JSON.parse(xd[xi][1] || '{}');
      Object.keys(x.gan || {}).forEach(dd => Object.keys(x.gan[dd]).forEach(id => x.gan[dd][id] = x.gan[dd][id].map(nm => nm === oldN ? newN : nm)));
      xs.getRange(xi + 1, 2).setValue(JSON.stringify(x));
    }
    ensureXCSuite_();
    const hs = db(S.HS), hd = hs.getDataRange().getValues();
    const hi = hd.findIndex((r, n) => n > 0 && String(r[1]).toLowerCase() === String(oldN).toLowerCase());
    if (hi > 0) hs.getRange(hi + 1, 2).setValue(newN);
    else ensureStaffProfileForActor_(newN, u);
    logAct_(u, 'Sửa nhân viên', '[T' + thang + '] Đổi tên ' + oldN + ' → ' + newN);
    return true;
  } finally { lock.releaseLock(); }
}
function delStaff(t, thang, ten) { const r = delStaff0_(t, thang, ten); bump_(auth_(t)); return r; }
function delStaff0_(t, thang, ten) {
  const u = authP_(t, 'nv');
  if (u.role !== 'chu') throw new Error('Chỉ chủ shop được xóa nhân viên khỏi dữ liệu tháng.');
  [S.NV].forEach(n => {
    const sh = db(n), d = sh.getDataRange().getValues();
    for (let i = d.length - 1; i > 0; i--) if (ym(d[i][0]) === thang && d[i][1] === ten) sh.deleteRow(i + 1);
  });
  logAct_(u, 'Xóa nhân viên', '[T' + thang + '] ' + ten);
  return true;
}

/* ---------- Đơn hàng dịch vụ ---------- */
function split_(dv, tien, tia, ts, rate) {
  const r = {}; ts = ts.filter(m => m !== tia);
  if (dv === 'Tỉa') {
    if (!ts.length) r[tia] = tien;
    else { r[tia] = tien * rate; ts.forEach(m => r[m] = (r[m] || 0) + tien * (1 - rate) / ts.length); }
  } else ts.forEach(m => r[m] = tien / ts.length);
  return r;
}
function prep_(e, rate) {
  const tien = Number(e.tien), ts = (e.ts || []).filter((m, i, a) => a.indexOf(m) === i);
  let ngay = Math.round(+e.ngay); if (!(ngay >= 1 && ngay <= 31)) ngay = 1;
  const dv = ['Tắm', 'Cạo', 'Tỉa'].indexOf(e.dv) >= 0 ? e.dv : '', tia = dv === 'Tỉa' ? String(e.tia || '') : '', t = tien > 0 ? tien : '';
  const ok = dv && t && (dv === 'Tỉa' ? !!tia : ts.length > 0);
  const chia = ok ? split_(dv, t, tia, ts, rate) : {};
  return { chia, body: [ngay, String(e.khach || ''), dv, tia, ts.join(','), t, rate, JSON.stringify(chia)] };
}
function saveRows(t, thang, list) {
  const u = authP_(t, 'nhap'), rate = getRate_(), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const gd = db(S.GD), d = gd.getDataRange().getValues(), idx = {}, out = [], news = [], addL = [], updL = [];
    d.forEach((r, n) => { if (n > 0) idx[r[0]] = n + 1; });
    list.forEach(e => {
      try {
        const p = prep_(e, rate);
        if (e.id && idx[e.id]) { gd.getRange(idx[e.id], 4, 1, 9).setValues([[thang].concat(p.body)]); out.push({ id: e.id, chia: p.chia }); updL.push(dsc_(e)); }
        else { const id = Utilities.getUuid(); news.push([id, new Date(), u.ma, thang].concat(p.body)); out.push({ id, chia: p.chia }); addL.push(dsc_(e)); }
      } catch (x) { out.push({ error: x.message }); }
    });
    if (news.length) gd.getRange(gd.getLastRow() + 1, 1, news.length, 12).setValues(news);
    logBatch_(u, 'Thêm đơn', addL, thang); logBatch_(u, 'Sửa đơn', updL, thang);
    return out;
  } finally { lock.releaseLock(); }
}
function importRows(t, thang, data, replace) { const r = importRows0_(t, thang, data, replace); bump_(auth_(t)); return r; }
function importRows0_(t, thang, data, replace) {
  const u = authP_(t, 'io');
  const sh = db(S.NV), d0 = sh.getDataRange().getValues(), have = {}, flag = {};
  d0.forEach((r, n) => { if (n > 0 && ym(r[0]) === thang) { have[r[1]] = n + 1; flag[r[1]] = r[2] === true; } });
  const usedC = d0.filter((r, n) => n > 0 && ym(r[0]) === thang).map(r => r[3]);
  const names = data.cols.slice(); data.rows.forEach(r => r.marked.forEach(m => names.push(m)));
  names.forEach(m => { if (!(m in have)) { const col = nextColor_(usedC); usedC.push(col); sh.appendRow([thang, m, false, col, 25000, 0]); have[m] = sh.getLastRow(); flag[m] = false; } });
  if (replace) {
    const gd = db(S.GD), d = gd.getDataRange().getValues();
    for (let i = d.length - 1; i > 0; i--) if (ym(d[i][3]) === thang) gd.deleteRow(i + 1);
  }
  const entries = data.rows.map(r => {
    let tia = r.tia || '';
    if (r.dv === 'Tỉa' && !tia) {
      tia = r.marked.filter(m => flag[m])[0] || r.marked[0] || '';
      if (tia && !flag[tia]) { flag[tia] = true; sh.getRange(have[tia], 3).setValue(true); }
    }
    return { ngay: r.ngay, khach: r.khach, dv: r.dv, tia, ts: r.marked.filter(m => m !== tia), tien: r.tien };
  });
  const res = saveRows(t, thang, entries), errors = [];
  res.forEach((o, i) => { if (o.error) errors.push('Dòng ' + data.rows[i].n + ': ' + o.error); });
  logAct_(u, 'Nhập file', 'Nhập ' + data.rows.length + ' đơn vào tháng ' + thang + (replace ? ' (xóa đơn cũ của tháng)' : ''));
  return { ok: res.length - errors.length, errors: errors.slice(0, 20), thieu: res.filter(o => o.chia && !Object.keys(o.chia).length).length };
}
function reorder(t, thang, names) { const r = reorder0_(t, thang, names); bump_(auth_(t)); return r; }
function reorder0_(t, thang, names) {
  const u = authP_(t, 'nv');
  const sh = db(S.NV), d = sh.getDataRange().getValues(), slots = [], cur = {};
  d.forEach((r, n) => { if (n > 0 && ym(r[0]) === thang) { slots.push(n + 1); cur[r[1]] = r; } });
  const order = names.filter(n => cur[n]).concat(Object.keys(cur).filter(n => names.indexOf(n) < 0));
  order.forEach((n, i) => sh.getRange(slots[i], 1, 1, 6).setValues([cur[n]]));
  logAct_(u, 'Đổi vị trí nhân viên', '[T' + thang + '] ' + names.join(' → '));
  return true;
}

/* ---------- Xuất dữ liệu ---------- */
function exportTable_(thang) {
  const names = vals(S.NV).filter(r => ym(r[0]) === thang).map(r => String(r[1])), n = names.length;
  const rows = rows_(thang).sort((a, b) => a.ngay - b.ngay || a.tg - b.tg);
  const W = 7 + 2 * n, blankRow = () => new Array(W).fill('');
  const cT = 4 + n, cD = 5 + n, cX = 5 + 2 * n, cS = 6 + 2 * n;
  const head = ['Ngày', 'Khách', 'Dịch vụ'].concat(names, ['x', 'Tiền khách trả'], names, ['x', 'Tổng (đối chiếu)']);
  const tot = blankRow(), sums = new Array(n).fill(0); let tong = 0;
  rows.forEach(r => names.forEach((m, i) => { const v = r.chia[m] || 0; sums[i] += v; tong += v; }));
  tot[cT] = rows.reduce((a, r) => a + (+r.tien || 0), 0); sums.forEach((v, i) => tot[cD + i] = Math.round(v)); tot[cS] = Math.round(tong);
  const [y, m] = thang.split('-'), t1 = blankRow(), t2 = blankRow(); t1[0] = ' Bảng doanh số Kin Pet'; t2[0] = 'Tháng ' + (+m) + '/' + y;
  const aoa = [t1, t2, tot, head]; let prev = null;
  rows.forEach(r => {
    if (prev !== null && r.ngay !== prev) aoa.push(blankRow());
    const row = blankRow(), marked = String(r.ts).split(',').filter(Boolean).concat(r.tia ? [r.tia] : []);
    row[0] = r.ngay !== prev ? r.ngay : ''; row[1] = r.khach; row[2] = r.dv;
    names.forEach((nm, i) => { if (marked.indexOf(nm) >= 0) row[3 + i] = 'x'; row[cD + i] = Math.round(r.chia[nm] || 0); });
    row[cT] = r.tien; row[cS] = Math.round(Object.keys(r.chia).reduce((a, k) => a + r.chia[k], 0));
    aoa.push(row); prev = r.ngay;
  });
  return { aoa, n, cT, cD, cS };
}
function exportData(t, thang) { logAct_(authP_(t, 'io'), 'Xuất file', 'Xuất .xlsx tháng ' + thang); return exportTable_(thang).aoa; }
function exportSheet(t, thang) {
  logAct_(authP_(t, 'io'), 'Xuất file', 'Xuất ra Google Sheet mới, tháng ' + thang);
  const x = exportTable_(thang), ss = SpreadsheetApp.create('Kin Pet - Doanh số ' + thang), sh = ss.getSheets()[0];
  sh.setName('Tháng ' + (+thang.split('-')[1]));
  sh.getRange(1, 1, x.aoa.length, x.aoa[0].length).setValues(x.aoa);
  sh.getRange(1, 1).setFontWeight('bold').setFontSize(14);
  sh.getRange(4, 1, 1, x.aoa[0].length).setFontWeight('bold').setBackground('#4f46e5').setFontColor('#ffffff').setHorizontalAlignment('center');
  sh.getRange(3, 1, 1, x.aoa[0].length).setFontWeight('bold').setBackground('#eef2ff');
  const money = '#,##0 "đ"';
  sh.getRange(3, x.cT + 1, x.aoa.length - 2, 1).setNumberFormat(money);
  sh.getRange(3, x.cD + 1, x.aoa.length - 2, x.n).setNumberFormat(money);
  sh.getRange(3, x.cS + 1, x.aoa.length - 2, 1).setNumberFormat(money);
  sh.getRange(5, 4, x.aoa.length - 4, x.n).setHorizontalAlignment('center');
  sh.setFrozenRows(4); sh.setFrozenColumns(3);
  return ss.getUrl();
}
function deleteEntry(t, id) { const r = deleteEntry0_(t, id); bump_(auth_(t)); return r; }
function deleteEntry0_(t, id) {
  const u = authP_(t, 'nhap');
  const gd = db(S.GD), d = gd.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) if (d[i][0] === id) {
    const desc = '[T' + ym(d[i][3]) + '] Ngày ' + d[i][4] + ' · ' + d[i][6] + ' · ' + fm_(d[i][9]) + (d[i][5] ? ' · khách: ' + d[i][5] : '');
    gd.deleteRow(i + 1);
    logAct_(u, 'Xóa đơn', desc);
    return true;
  }
  throw new Error('Không tìm thấy đơn.');
}

/* ---------- Xếp ca làm ---------- */
function xcSh_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(S.XC);
  if (!sh) { sh = ss.insertSheet(S.XC); sh.appendRow(['Thang', 'Json']); sh.getRange('A:A').setNumberFormat('@'); }
  return sh;
}
function xc_(thang) {
  const r = xcSh_().getDataRange().getValues().slice(1).find(x => ym(x[0]) === thang);
  return r ? JSON.parse(r[1] || 'null') : null;
}
function saveXC(t, thang, xc) {
  const u = auth_(t), r = saveXC0_(t, thang, xc);
  logAct_(u, 'Xếp ca', 'Cập nhật bảng xếp ca tháng ' + thang);
  bump_(u);
  return r;
}
function saveXC0_(t, thang, xc) {
  const u = authP_(t, 'xc');
  if (u.role === 'nhanvien') throw new Error('Nhân viên chỉ được xem lịch và chấm công cá nhân.');
  ensureXCSuite_();
  const current = xc_(thang) || defaultXc_();
  const merged = mergeScheduleForUser_(current, xc, u);
  validateXCSchedule_(merged, thang, u);
  const sh = xcSh_(), d = sh.getDataRange().getValues(), i = d.findIndex((r, n) => n > 0 && ym(r[0]) === thang), row = [thang, JSON.stringify(merged)];
  if (i < 0) sh.getRange(sh.getLastRow() + 1, 1, 1, 2).setValues([row]); else sh.getRange(i + 1, 1, 1, 2).setValues([row]);
  return true;
}
function cfgGet_(k) { const r = vals(S.CH).find(x => x[0] === k); return r ? r[1] : ''; }
function cfgSet_(k, v) {
  const sh = db(S.CH), i = sh.getDataRange().getValues().findIndex(x => x[0] === k);
  if (i < 0) sh.appendRow([k, v]); else sh.getRange(i + 1, 2).setValue(v);
}
function getXCPublic(t) {
  auth_(t);
  const tok = String(cfgGet_('XCToken') || '');
  return { on: cfgGet_('XCPublic') === true, url: tok ? ScriptApp.getService().getUrl() + '?loai=xc&k=' + tok : '' };
}
function setXCPublic(t, on) {
  logAct_(auth_(t, true), 'Công khai', (on ? 'Bật' : 'Tắt') + ' công khai bảng xếp ca');
  if (!cfgGet_('XCToken')) cfgSet_('XCToken', Utilities.getUuid().replace(/-/g, ''));
  cfgSet_('XCPublic', !!on);
  return getXCPublic(t);
}
function getPublicXC(k) {
  const tok = String(cfgGet_('XCToken') || '');
  if (cfgGet_('XCPublic') !== true || !tok || String(k) !== tok) throw new Error('Liên kết không hợp lệ hoặc bảng xếp ca đã tắt công khai.');
  const thang = Utilities.formatDate(new Date(), TZ, 'yyyy-MM');
  const staff = vals(S.NV).filter(r => ym(r[0]) === thang).map(r => ({ ten: r[1], mau: r[3] }));
  return { thang, staff, xc: xc_(thang) || { ca: [{ id: 'a1', co: 'Cửa hàng 1', s: '08:00', e: '12:00' }, { id: 'a2', co: 'Cửa hàng 1', s: '13:00', e: '18:00' }, { id: 'a3', co: 'Cửa hàng 1', s: '18:00', e: '22:00' }], gan: {} } };
}

/* ===== MỞ RỘNG XẾP CA: NHIỀU CỬA HÀNG, NGHỈ PHÉP, CHẤM CÔNG ===== */
function parseJsonArray_(value) {
  try { const a = JSON.parse(String(value || '[]')); return Array.isArray(a) ? a : []; } catch (e) { return []; }
}
function ensureXCSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(headers); }
  else {
    if (sh.getLastRow() === 0) sh.appendRow(headers);
    if (sh.getLastColumn() < headers.length) sh.getRange(1, sh.getLastColumn() + 1, 1, headers.length - sh.getLastColumn()).setValues([headers.slice(sh.getLastColumn())]);
  }
  sh.setFrozenRows(1);
  return sh;
}
function ensureXCSuite_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('xcsuite_ready_v1') === '1') return;
  ensureXCSheet_(S.ST, ['StoreId', 'Ten', 'DiaChi', 'HoatDong', 'TaoLuc', 'CapNhatLuc']);
  ensureXCSheet_(S.HS, ['StaffId', 'Ten', 'CuaHangChinh', 'CuaHangDuocPhep', 'HoatDong', 'MaTaiKhoan', 'CapNhatLuc']);
  ensureXCSheet_(S.XCT, ['TemplateId', 'StoreId', 'Thu', 'Ten', 'BatDau', 'KetThuc', 'NhanVienJson', 'HoatDong', 'NguoiCapNhat', 'CapNhatLuc']);
  ensureXCSheet_(S.NP, ['LeaveId', 'StaffName', 'StartDate', 'EndDate', 'StartTime', 'EndTime', 'Loai', 'LyDo', 'TrangThai', 'NguoiDuyet', 'DuyetLuc', 'NguoiTao', 'TaoLuc', 'StoreIdsJson']);
  ensureXCSheet_(S.CC, ['AttendanceId', 'WorkDate', 'StoreId', 'ShiftId', 'StaffName', 'PlannedStart', 'PlannedEnd', 'ClockIn', 'ClockOut', 'TrangThai', 'GhiChu', 'NguoiTao', 'NguoiCapNhat', 'TaoLuc', 'CapNhatLuc']);
  const ql = db(S.QL);
  if (ql.getLastColumn() < 6) ql.getRange(1, 6).setValue('Quyen');
  if (ql.getLastColumn() < 7) ql.getRange(1, 7).setValue('CuaHangIds');
  const st = db(S.ST);
  if (st.getLastRow() < 2) {
    const id = newStoreId_();
    st.appendRow([id, 'Cửa hàng 1', '', true, new Date(), new Date()]);
  }
  const stores = listStoresInternal_();
  const byName = {};
  stores.forEach(x => { byName[String(x.ten).toLowerCase()] = x.id; });
  const xs = xcSh_(), xd = xs.getDataRange().getValues();
  for (let r = 1; r < xd.length; r++) {
    let obj;
    try { obj = JSON.parse(xd[r][1] || '{}'); } catch (e) { continue; }
    if (!Array.isArray(obj.ca)) continue;
    let changed = false;
    obj.ca.forEach(c => {
      const name = String(c.co || 'Cửa hàng 1').trim() || 'Cửa hàng 1';
      let sid = c.storeId || byName[name.toLowerCase()];
      if (!sid) {
        sid = newStoreId_();
        st.appendRow([sid, name, '', true, new Date(), new Date()]);
        byName[name.toLowerCase()] = sid;
        stores.push({ id: sid, ten: name, diaChi: '', active: true });
      }
      if (c.storeId !== sid || c.co !== name) { c.storeId = sid; c.co = name; changed = true; }
    });
    if (changed) xs.getRange(r + 1, 2).setValue(JSON.stringify(obj));
  }
  seedStaffProfiles_();
  cache.put('xcsuite_ready_v1', '1', 21600);
}
function newStoreId_() { return 'st_' + Utilities.getUuid().replace(/-/g, '').slice(0, 14); }
function newStaffId_() { return 'nv_' + Utilities.getUuid().replace(/-/g, '').slice(0, 14); }
function listStoresInternal_() {
  const sh = ensureXCSheet_(S.ST, ['StoreId', 'Ten', 'DiaChi', 'HoatDong', 'TaoLuc', 'CapNhatLuc']);
  return sh.getDataRange().getValues().slice(1).filter(r => r[0] && r[1]).map(r => ({
    id: String(r[0]), ten: String(r[1]), diaChi: String(r[2] || ''), active: r[3] !== false
  }));
}
function staffProfilesInternal_() {
  const sh = ensureXCSheet_(S.HS, ['StaffId', 'Ten', 'CuaHangChinh', 'CuaHangDuocPhep', 'HoatDong', 'MaTaiKhoan', 'CapNhatLuc']);
  return sh.getDataRange().getValues().slice(1).filter(r => r[0] && r[1]).map(r => ({
    id: String(r[0]), ten: String(r[1]), mainStoreId: String(r[2] || ''),
    storeIds: parseJsonArray_(r[3]), active: r[4] !== false, accountId: String(r[5] || '')
  }));
}
function seedStaffProfiles_() {
  const stores = listStoresInternal_(), defaultId = (stores.find(x => x.active) || stores[0] || {}).id || '';
  const sh = ensureXCSheet_(S.HS, ['StaffId', 'Ten', 'CuaHangChinh', 'CuaHangDuocPhep', 'HoatDong', 'MaTaiKhoan', 'CapNhatLuc']);
  const rows = sh.getDataRange().getValues(), index = {};
  rows.slice(1).forEach((r, i) => { index[String(r[1] || '').toLowerCase()] = i + 2; });
  const observed = {};
  const nv = db(S.NV).getDataRange().getValues();
  nv.slice(1).forEach(r => { const name = String(r[1] || '').trim(); if (name && !observed[name]) observed[name] = new Set(); });
  const xs = xcSh_().getDataRange().getValues();
  xs.slice(1).forEach(r => {
    try {
      const obj = JSON.parse(r[1] || '{}'), idToStore = {};
      (obj.ca || []).forEach(c => { idToStore[c.id] = c.storeId || defaultId; });
      Object.keys(obj.gan || {}).forEach(day => Object.keys(obj.gan[day] || {}).forEach(id => {
        (obj.gan[day][id] || []).forEach(name => {
          name = String(name || '').trim();
          if (name) { if (!observed[name]) observed[name] = new Set(); if (idToStore[id]) observed[name].add(idToStore[id]); }
        });
      }));
    } catch (e) {}
  });
  Object.keys(observed).forEach(name => {
    const key = name.toLowerCase(), existingRow = index[key];
    if (existingRow) {
      const old = sh.getRange(existingRow, 1, 1, 7).getValues()[0];
      const currentStores = parseJsonArray_(old[3]);
      const originalMain = String(old[2] || '');
      const mainStore = originalMain || Array.from(observed[name])[0] || defaultId;
      if (!currentStores.length) {
        const initial = Array.from(observed[name]);
        if (!initial.length && defaultId) initial.push(defaultId);
        sh.getRange(existingRow, 3, 1, 2).setValues([[mainStore, JSON.stringify(initial)]]);
      } else if (!originalMain && mainStore) {
        sh.getRange(existingRow, 3).setValue(mainStore);
      }
    } else {
      const allowed = Array.from(observed[name]);
      if (!allowed.length && defaultId) allowed.push(defaultId);
      sh.appendRow([newStaffId_(), name, allowed[0] || defaultId, JSON.stringify(allowed), true, '', new Date()]);
    }
  });
}
function defaultXc_() {
  const stores = listStoresInternal_(), s = stores.find(x => x.active) || stores[0] || { id: '', ten: 'Cửa hàng 1' };
  return { ca: [
    { id: 'a1', co: s.ten, storeId: s.id, s: '08:00', e: '12:00' },
    { id: 'a2', co: s.ten, storeId: s.id, s: '13:00', e: '18:00' },
    { id: 'a3', co: s.ten, storeId: s.id, s: '18:00', e: '22:00' }
  ], gan: {} };
}
function storeIdsForUser_(u) {
  if (u.role === 'chu') return listStoresInternal_().filter(x => x.active).map(x => x.id);
  if (u.role === 'quanly') return (u.storeIds || []).filter(id => listStoresInternal_().some(x => x.id === id && x.active));
  const p = staffProfilesInternal_().find(x => x.active && (x.accountId === u.ma || x.ten.toLowerCase() === String(u.ten || '').toLowerCase()));
  return p ? p.storeIds.filter(id => listStoresInternal_().some(x => x.id === id && x.active)) : [];
}
function requireStoreScope_(u, storeId) {
  const allowed = storeIdsForUser_(u);
  if (!storeId || allowed.indexOf(storeId) < 0) throw new Error('Bạn không được phân quyền tại cửa hàng này.');
  return true;
}
function ensureStaffProfileForActor_(name, actor) {
  const existing = findStaffProfile_(name);
  if (existing) return existing;
  const stores = listStoresInternal_().filter(st => st.active);
  const allowedByActor = actor && actor.role === 'quanly' ? storeIdsForUser_(actor) : [];
  const main = allowedByActor.length ? allowedByActor[0] : (stores[0] || {}).id || '';
  if (!main) throw new Error('Chưa có cửa hàng hoạt động để gán nhân viên.');
  const row = ['nv_' + Utilities.getUuid().replace(/-/g, '').slice(0, 14), name, main, JSON.stringify([main]), true, '', new Date()];
  db(S.HS).appendRow(row);
  return { id: row[0], ten: name, mainStoreId: main, storeIds: [main], active: true, accountId: '' };
}
function findStaffProfile_(name) {
  const key = String(name || '').trim().toLowerCase();
  return staffProfilesInternal_().find(x => x.ten.toLowerCase() === key) || null;
}
function staffMayWorkAt_(name, storeId) {
  const p = findStaffProfile_(name);
  return !!(p && p.active && (p.mainStoreId === storeId || p.storeIds.indexOf(storeId) >= 0));
}
function parseTimeMinutes_(value) {
  const m = /^(\d{1,2}):(\d{2})$/.exec(String(value || ''));
  if (!m) return null;
  const h = Number(m[1]), n = Number(m[2]);
  return h >= 0 && h < 24 && n >= 0 && n < 60 ? h * 60 + n : null;
}
function shiftMinutes_(shift) {
  const s = parseTimeMinutes_(shift.s), e = parseTimeMinutes_(shift.e);
  if (s === null || e === null || s === e) return 0;
  return e > s ? e - s : 1440 - s + e;
}
function intervalsOverlap_(aStart, aEnd, bStart, bEnd) {
  const as = aStart, ae = aEnd <= aStart ? aEnd + 1440 : aEnd;
  const bs = bStart, be = bEnd <= bStart ? bEnd + 1440 : bEnd;
  for (let shift = -1440; shift <= 1440; shift += 1440) {
    if (as < be + shift && bs + shift < ae) return true;
  }
  return false;
}
function filterXCScheduleForUser_(schedule, u) {
  const allowed = storeIdsForUser_(u);
  if (u.role === 'chu') return schedule;
  let ca = (schedule.ca || []).filter(c => allowed.indexOf(c.storeId) >= 0);
  const allowedShiftIds = {};
  ca.forEach(c => { allowedShiftIds[c.id] = true; });
  const ownProfile = u.role === 'nhanvien' ? staffProfilesInternal_().find(p => p.active && (p.accountId === u.ma || p.ten.toLowerCase() === String(u.ten || '').toLowerCase())) : null;
  const ownName = String(ownProfile ? ownProfile.ten : u.ten || '').toLowerCase();
  const gan = {};
  Object.keys(schedule.gan || {}).forEach(day => {
    gan[day] = {};
    Object.keys(schedule.gan[day] || {}).forEach(id => {
      if (!allowedShiftIds[id]) return;
      if (u.role === 'nhanvien') {
        const own = (schedule.gan[day][id] || []).filter(name => String(name).toLowerCase() === ownName);
        if (own.length) gan[day][id] = own;
      } else {
        gan[day][id] = schedule.gan[day][id];
      }
    });
  });
  if (u.role === 'nhanvien') {
    const visible = {};
    Object.keys(gan).forEach(day => Object.keys(gan[day]).forEach(id => { visible[id] = true; }));
    ca = ca.filter(c => visible[c.id]);
  }
  return { ca: ca, gan: gan };
}
function mergeScheduleForUser_(current, incoming, u) {
  incoming = incoming || { ca: [], gan: {} };
  const allowed = storeIdsForUser_(u);
  if (u.role === 'chu') {
    (incoming.ca || []).forEach(c => {
      if (!c.storeId) {
        const found = listStoresInternal_().find(s => s.ten.toLowerCase() === String(c.co || '').toLowerCase());
        c.storeId = found ? found.id : '';
      }
      if (!c.storeId) throw new Error('Một ca chưa gắn với cửa hàng hợp lệ. Hãy chọn cửa hàng trước khi lưu.');
      const s = listStoresInternal_().find(x => x.id === c.storeId);
      if (!s || !s.active) throw new Error('Cửa hàng của ca không tồn tại hoặc đã ngừng hoạt động.');
      c.co = s.ten;
    });
    return incoming;
  }
  if (!allowed.length) throw new Error('Tài khoản quản lý chưa được phân công cửa hàng. Chủ shop cần gán phạm vi cửa hàng trong Quản lý tài khoản.');
  (incoming.ca || []).forEach(c => requireStoreScope_(u, c.storeId));
  const kept = (current.ca || []).filter(c => allowed.indexOf(c.storeId) < 0);
  const visible = (incoming.ca || []).slice();
  const ca = kept.concat(visible), ids = {};
  ca.forEach(c => { ids[c.id] = c.storeId; });
  const gan = {};
  const days = {};
  Object.keys(current.gan || {}).concat(Object.keys(incoming.gan || {})).forEach(d => { days[d] = true; });
  Object.keys(days).forEach(d => {
    gan[d] = {};
    Object.keys((current.gan || {})[d] || {}).forEach(id => { if (allowed.indexOf(ids[id]) < 0) gan[d][id] = current.gan[d][id]; });
    Object.keys((incoming.gan || {})[d] || {}).forEach(id => { if (allowed.indexOf(ids[id]) >= 0) gan[d][id] = incoming.gan[d][id]; });
  });
  return { ca: ca, gan: gan };
}
function validateXCSchedule_(schedule, thang, u) {
  const y = Number(thang.slice(0,4)), m = Number(thang.slice(5,7)), max = new Date(y, m, 0).getDate();
  const stores = listStoresInternal_(), caMap = {}, byStaff = {};
  (schedule.ca || []).forEach(c => {
    if (!c.id || !c.storeId || !stores.some(st => st.id === c.storeId && st.active) || shiftMinutes_(c) <= 0) {
      throw new Error('Có ca chưa hợp lệ: kiểm tra cửa hàng và giờ bắt đầu/kết thúc.');
    }
    caMap[c.id] = c;
  });
  for (let day = 1; day <= max; day++) {
    Object.keys((schedule.gan || {})[day] || {}).forEach(id => {
      const c = caMap[id]; if (!c) return;
      const start = parseTimeMinutes_(c.s), end0 = parseTimeMinutes_(c.e);
      const absStart = (day - 1) * 1440 + start;
      const absEnd = (day - 1) * 1440 + (end0 <= start ? end0 + 1440 : end0);
      (schedule.gan[day][id] || []).forEach(name => {
        if (!staffMayWorkAt_(name, c.storeId)) throw new Error(name + ' chưa được cấp quyền làm việc tại ' + c.co + '.');
        const key = String(name).toLowerCase(), existing = byStaff[key] || [];
        const clash = existing.find(x => absStart < x.end && x.start < absEnd);
        if (clash) {
          throw new Error(name + ' bị trùng giờ giữa ' + clash.store + ' và ' + c.co + ' ngày ' + day + '/' + m + '.');
        }
        existing.push({ start: absStart, end: absEnd, store: c.co });
        byStaff[key] = existing;
      });
    });
  }
}
function listStores(t) {
  auth_(t, true); ensureXCSuite_(); return listStoresInternal_();
}
function saveStore(t, data) {
  const u = auth_(t, true); ensureXCSuite_();
  const name = String(data.ten || '').trim();
  if (!name || name.length > 80) throw new Error('Tên cửa hàng phải từ 1 đến 80 ký tự.');
  const sh = db(S.ST), d = sh.getDataRange().getValues();
  const id = String(data.id || newStoreId_());
  const clash = d.slice(1).some(r => String(r[0]) !== id && String(r[1]).toLowerCase() === name.toLowerCase());
  if (clash) throw new Error('Tên cửa hàng đã tồn tại.');
  const i = d.findIndex((r, n) => n > 0 && String(r[0]) === id);
  const old = i > 0 ? d[i] : null;
  const row = [id, name, String(data.diaChi || ''), data.active !== false, old ? old[4] : new Date(), new Date()];
  if (i < 0) sh.appendRow(row); else sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
  if (old && String(old[1]) !== name) {
    const xs = xcSh_(), xd = xs.getDataRange().getValues();
    for (let k = 1; k < xd.length; k++) {
      try {
        const obj = JSON.parse(xd[k][1] || '{}'); let changed = false;
        (obj.ca || []).forEach(c => { if (c.storeId === id) { c.co = name; changed = true; } });
        if (changed) xs.getRange(k + 1, 2).setValue(JSON.stringify(obj));
      } catch (e) {}
    }
  }
  logAct_(u, 'Cửa hàng', (old ? 'Cập nhật ' : 'Tạo ') + name);
  return { id: id, ten: name, diaChi: row[2], active: row[3] };
}
function saveStaffProfile(t, data, thang) {
  const u = auth_(t, true); ensureXCSuite_();
  const name = String(data.ten || '').trim();
  if (!name) throw new Error('Nhập tên nhân viên.');
  const stores = listStoresInternal_(), main = String(data.mainStoreId || '');
  if (!stores.some(s => s.id === main && s.active)) throw new Error('Chọn cửa hàng chính đang hoạt động.');
  const allowed = Array.isArray(data.storeIds) ? data.storeIds.filter(id => stores.some(s => s.id === id && s.active)) : [];
  if (allowed.indexOf(main) < 0) allowed.push(main);
  const sh = db(S.HS), d = sh.getDataRange().getValues();
  const id = String(data.id || ''), byId = d.findIndex((r, n) => n > 0 && String(r[0]) === id);
  const byName = d.findIndex((r, n) => n > 0 && String(r[1]).toLowerCase() === name.toLowerCase() && (byId < 0 || n !== byId));
  if (byName >= 0) throw new Error('Tên nhân viên đã được sử dụng trong hồ sơ nhân sự.');
  const accountId = String(data.accountId || '').trim();
  if (accountId && !vals(S.QL).some(r => String(r[0]) === accountId && r[3] === 'nhanvien')) throw new Error('Tài khoản liên kết phải có vai trò Nhân viên.');
  if (accountId && staffProfilesInternal_().some(p => p.id !== (id || '') && p.accountId === accountId)) throw new Error('Tài khoản này đã được liên kết với hồ sơ nhân viên khác.');
  const row = [id || newStaffId_(), name, main, JSON.stringify(allowed), data.active !== false, accountId, new Date()];
  if (byId < 0) sh.appendRow(row); else sh.getRange(byId + 1, 1, 1, row.length).setValues([row]);
  const month = String(thang || Utilities.formatDate(new Date(), TZ, 'yyyy-MM'));
  const nv = db(S.NV), nd = nv.getDataRange().getValues();
  const ni = nd.findIndex((r, n) => n > 0 && ym(r[0]) === month && String(r[1]).toLowerCase() === name.toLowerCase());
  if (ni < 0) nv.appendRow([month, name, false, nextColor_(nd.slice(1).filter(r => ym(r[0]) === month).map(r => r[3])), 25000, 0]);
  logAct_(u, 'Hồ sơ nhân viên', 'Cập nhật phân công cửa hàng cho ' + name);
  return true;
}
function getXCSuite(t, month) {
  const u = authP_(t, 'xc'); ensureXCSuite_();
  if (!/^\d{4}-\d{2}$/.test(String(month || ''))) throw new Error('Tháng không hợp lệ.');
  const allowed = storeIdsForUser_(u);
  if (!allowed.length) throw new Error(u.role === 'quanly' ? 'Tài khoản chưa được phân công cửa hàng. Chủ shop hãy vào Quản lý tài khoản để gán cửa hàng.' : 'Chưa liên kết tài khoản này với hồ sơ nhân viên.');
  const allStores = listStoresInternal_(), stores = allStores.filter(st => allowed.indexOf(st.id) >= 0);
  const ownProfile = u.role === 'nhanvien' ? staffProfilesInternal_().find(p => p.active && (p.accountId === u.ma || p.ten.toLowerCase() === String(u.ten || '').toLowerCase())) : null;
  const ownName = String(ownProfile ? ownProfile.ten : u.ten || '').toLowerCase();
  const profiles = staffProfilesInternal_().filter(p => p.active && (
    u.role === 'chu' ||
    (u.role === 'nhanvien' ? p.id === (ownProfile && ownProfile.id) : p.storeIds.some(id => allowed.indexOf(id) >= 0))
  ));
  const tids = stores.map(st => st.id);
  const templates = u.role === 'nhanvien' ? [] : db(S.XCT).getDataRange().getValues().slice(1).filter(r => r[0] && tids.indexOf(String(r[1])) >= 0 && r[7] !== false).map(r => ({
    id: String(r[0]), storeId: String(r[1]), weekday: Number(r[2]), ten: String(r[3] || ''),
    start: String(r[4] || ''), end: String(r[5] || ''), staff: parseJsonArray_(r[6])
  }));
  const monthStart = month + '-01';
  const monthEnd = month + '-' + String(new Date(Number(month.slice(0,4)), Number(month.slice(5,7)), 0).getDate()).padStart(2,'0');
  const leaves = db(S.NP).getDataRange().getValues().slice(1).filter(r => {
    if (!r[0] || String(r[3]) < monthStart || String(r[2]) > monthEnd) return false;
    if (u.role === 'nhanvien') return String(r[1]).toLowerCase() === ownName;
    return parseJsonArray_(r[13]).some(id => tids.indexOf(id) >= 0) || String(r[11]) === u.ma;
  }).map(r => ({
    id: String(r[0]), staffName: String(r[1]), startDate: String(r[2]), endDate: String(r[3]),
    startTime: String(r[4] || ''), endTime: String(r[5] || ''), type: String(r[6] || 'Cả ngày'),
    reason: String(r[7] || ''), status: String(r[8] || 'Chờ duyệt'), approver: String(r[9] || ''),
    storeIds: parseJsonArray_(r[13]), createdBy: String(r[11] || '')
  }));
  const attendance = db(S.CC).getDataRange().getValues().slice(1).filter(r =>
    r[0] && String(r[1]).slice(0,7) === month && tids.indexOf(String(r[2])) >= 0 &&
    (u.role !== 'nhanvien' || String(r[4]).toLowerCase() === ownName)
  ).map(r => ({
    id: String(r[0]), date: String(r[1]), storeId: String(r[2]), shiftId: String(r[3]), staffName: String(r[4]),
    plannedStart: String(r[5] || ''), plannedEnd: String(r[6] || ''),
    clockIn: r[7] instanceof Date ? r[7].getTime() : Number(r[7]) || 0,
    clockOut: r[8] instanceof Date ? r[8].getTime() : Number(r[8]) || 0,
    status: String(r[9] || ''), note: String(r[10] || '')
  }));
  return {
    stores: stores, staff: profiles, templates: templates, leaves: leaves, attendance: attendance,
    user: { role: u.role, storeIds: allowed, isOwner: u.role === 'chu', isEmployee: u.role === 'nhanvien' }
  };
}
function getScheduleDate_(month, day) {
  return month + '-' + String(day).padStart(2, '0');
}
function dateIsValid_(value) {
  const s = String(value || ''), m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (!m) return false;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return d.getFullYear() === Number(m[1]) && d.getMonth() + 1 === Number(m[2]) && d.getDate() === Number(m[3]);
}
function leaveOverlapsShift_(staff, date, start, end) {
  const window = shiftDateWindow_(date, start, end);
  if (!window) return false;
  return unpaidLeaveIntervals_(staff, window.start, window.end, db(S.NP).getDataRange().getValues().slice(1)).length > 0;
}
function leaveBlocksWholeShift_(staff, date, start, end) {
  const window = shiftDateWindow_(date, start, end);
  if (!window) return false;
  const leaveRows = db(S.NP).getDataRange().getValues().slice(1);
  const fullDayForShiftDate = leaveRows.some(row =>
    String(row[1]).toLowerCase() === String(staff).toLowerCase() &&
    row[8] === 'Đã duyệt' && (!row[4] || !row[5]) &&
    String(row[2]) <= date && String(row[3]) >= date
  );
  if (fullDayForShiftDate) return true;
  const intervals = unpaidLeaveIntervals_(staff, window.start, window.end, leaveRows);
  return intervals.length === 1 &&
    intervals[0][0] <= window.start.getTime() &&
    intervals[0][1] >= window.end.getTime();
}
function scheduleStoresForLeave_(staffName, startDate, endDate) {
  const out = {};
  const xs = xcSh_().getDataRange().getValues();
  xs.slice(1).forEach(r => {
    const month = ym(r[0]), first = month + '-01';
    const last = month + '-' + String(new Date(Number(month.slice(0,4)), Number(month.slice(5,7)), 0).getDate()).padStart(2,'0');
    if (last < startDate || first > endDate) return;
    try {
      const obj = JSON.parse(r[1] || '{}'), idMap = {};
      (obj.ca || []).forEach(c => { idMap[c.id] = c.storeId; });
      Object.keys(obj.gan || {}).forEach(day => {
        const date = getScheduleDate_(month, Number(day));
        if (date < startDate || date > endDate) return;
        Object.keys(obj.gan[day] || {}).forEach(id => {
          if ((obj.gan[day][id] || []).some(n => String(n).toLowerCase() === staffName.toLowerCase()) && idMap[id]) out[idMap[id]] = true;
        });
      });
    } catch (e) {}
  });
  if (!Object.keys(out).length) {
    const p = findStaffProfile_(staffName);
    if (p) p.storeIds.forEach(id => { out[id] = true; });
  }
  return Object.keys(out);
}
function createLeaveRequest(t, data) {
  const u = authP_(t, 'xc'); ensureXCSuite_();
  const name = String(data.staffName || '').trim(), start = String(data.startDate || ''), end = String(data.endDate || '');
  if (!name || !dateIsValid_(start) || !dateIsValid_(end) || end < start) throw new Error('Kiểm tra nhân viên và khoảng ngày nghỉ hợp lệ.');
  const profile = findStaffProfile_(name);
  if (!profile || !profile.active) throw new Error('Không tìm thấy hồ sơ nhân viên đang hoạt động.');
  if (u.role === 'nhanvien' && !(profile.accountId === u.ma || profile.ten.toLowerCase() === String(u.ten || '').toLowerCase())) throw new Error('Nhân viên chỉ được gửi đơn nghỉ cho chính mình.');
  if (u.role !== 'chu' && u.role !== 'quanly' && u.role !== 'nhanvien') throw new Error('Vai trò không được phép gửi đơn nghỉ.');
  const type = data.type === 'Theo giờ' ? 'Theo giờ' : 'Cả ngày';
  const st = type === 'Theo giờ' ? String(data.startTime || '') : '', en = type === 'Theo giờ' ? String(data.endTime || '') : '';
  if (type === 'Theo giờ' && (parseTimeMinutes_(st) === null || parseTimeMinutes_(en) === null || st === en)) throw new Error('Nhập giờ bắt đầu và kết thúc hợp lệ.');
  const ids = scheduleStoresForLeave_(name, start, end);
  if (u.role === 'quanly' && !profile.storeIds.some(id => storeIdsForUser_(u).indexOf(id) >= 0)) {
    throw new Error('Bạn chỉ được tạo đơn nghỉ cho nhân viên thuộc cửa hàng mình phụ trách.');
  }
  const id = 'lv_' + Utilities.getUuid().replace(/-/g, '').slice(0, 14), sh = db(S.NP);
  sh.appendRow([id, name, start, end, st, en, type, String(data.reason || '').slice(0, 500), 'Chờ duyệt', '', '', u.ma, new Date(), JSON.stringify(ids)]);
  logAct_(u, 'Nghỉ phép', 'Tạo đơn nghỉ ' + name + ' · ' + start + ' đến ' + end);
  return { id: id, status: 'Chờ duyệt' };
}
function reviewLeaveRequest(t, id, decision, note) {
  const u = authP_(t, 'xc'); ensureXCSuite_();
  if (u.role === 'nhanvien') throw new Error('Nhân viên không có quyền duyệt đơn nghỉ.');
  if (['Đã duyệt', 'Từ chối'].indexOf(decision) < 0) throw new Error('Trạng thái duyệt không hợp lệ.');
  const sh = db(S.NP), d = sh.getDataRange().getValues(), i = d.findIndex((r, n) => n > 0 && String(r[0]) === String(id));
  if (i < 0) throw new Error('Không tìm thấy đơn nghỉ.');
  const row = d[i], ids = parseJsonArray_(row[13]), allowed = storeIdsForUser_(u);
  if (u.role !== 'chu' && (!ids.length || !ids.every(x => allowed.indexOf(x) >= 0))) throw new Error('Đơn ảnh hưởng đến nhiều cửa hàng hoặc ngoài phạm vi được giao; chỉ chủ shop được duyệt.');
  if (row[8] !== 'Chờ duyệt') throw new Error('Đơn này đã được xử lý.');
  sh.getRange(i + 1, 9, 1, 4).setValues([[decision, u.ma, new Date(), row[11]]]);
  if (note) sh.getRange(i + 1, 8).setValue(String(row[7] || '') + ' | Ghi chú duyệt: ' + String(note).slice(0, 300));
  logAct_(u, 'Duyệt nghỉ phép', decision + ' đơn ' + row[1] + ' · ' + row[2] + ' đến ' + row[3]);
  return true;
}
function attendanceFindIndex_(rows, date, storeId, shiftId, staffName) {
  return rows.findIndex((r, n) => n > 0 && String(r[1]) === date && String(r[2]) === storeId && String(r[3]) === shiftId && String(r[4]).toLowerCase() === staffName.toLowerCase());
}
function clockXCAttendance(t, date, storeId, shiftId, staffName, action) {
  const u = authP_(t, 'xc'); ensureXCSuite_();
  date = String(date || ''); storeId = String(storeId || ''); shiftId = String(shiftId || ''); staffName = String(staffName || '').trim();
  if (!dateIsValid_(date) || !staffName || ['in', 'out'].indexOf(action) < 0) throw new Error('Thông tin chấm công không hợp lệ.');
  requireStoreScope_(u, storeId);
  if (!staffMayWorkAt_(staffName, storeId)) throw new Error('Nhân viên chưa được phân quyền tại cửa hàng này.');
  if (u.role === 'nhanvien') {
    const p = findStaffProfile_(staffName);
    if (!p || !(p.accountId === u.ma || p.ten.toLowerCase() === String(u.ten || '').toLowerCase())) throw new Error('Bạn chỉ được chấm công cho chính mình.');
  }
  const month = date.slice(0, 7), day = Number(date.slice(8, 10)), x = xc_(month) || defaultXc_();
  const shift = (x.ca || []).find(c => c.id === shiftId && c.storeId === storeId);
  if (!shift || !((((x.gan || {})[day] || {})[shiftId] || []).some(n => n.toLowerCase() === staffName.toLowerCase()))) throw new Error('Nhân viên chưa được phân công vào ca này.');
  if (leaveBlocksWholeShift_(staffName, date, shift.s, shift.e)) throw new Error('Nhân viên có đơn nghỉ phép đã được duyệt cho toàn bộ ca này.');
  const sh = db(S.CC), rows = sh.getDataRange().getValues(), i = attendanceFindIndex_(rows, date, storeId, shiftId, staffName), now = new Date();
  if (action === 'in') {
    if (i >= 0 && rows[i][7]) throw new Error('Nhân viên đã chấm công vào ca này.');
    if (i >= 0) sh.getRange(i + 1, 8, 1, 8).setValues([[now, '', 'Đang làm', rows[i][10] || '', rows[i][11] || u.ma, u.ma, rows[i][13] || now, now]]);
    else sh.appendRow(['at_' + Utilities.getUuid().replace(/-/g, '').slice(0, 14), date, storeId, shiftId, staffName, shift.s, shift.e, now, '', 'Đang làm', '', u.ma, u.ma, now, now]);
  } else {
    if (i < 0 || !rows[i][7]) throw new Error('Chưa có giờ vào ca.');
    if (rows[i][8]) throw new Error('Ca này đã được chấm công ra.');
    sh.getRange(i + 1, 9, 1, 7).setValues([[now, 'Hoàn tất', rows[i][10] || '', rows[i][11] || u.ma, u.ma, rows[i][13] || now, now]]);
  }
  logAct_(u, 'Chấm công', (action === 'in' ? 'Vào ca ' : 'Ra ca ') + staffName + ' · ' + date);
  return true;
}
function updateXCAttendance(t, id, clockInIso, clockOutIso, note) {
  const u = authP_(t, 'xc'); ensureXCSuite_();
  if (u.role === 'nhanvien') throw new Error('Nhân viên không được chỉnh sửa dữ liệu chấm công.');
  const sh = db(S.CC), d = sh.getDataRange().getValues(), i = d.findIndex((r, n) => n > 0 && String(r[0]) === String(id));
  if (i < 0) throw new Error('Không tìm thấy bản ghi chấm công.');
  const row = d[i]; requireStoreScope_(u, String(row[2]));
  const parse = x => x ? new Date(x) : '';
  const a = parse(clockInIso), b = parse(clockOutIso);
  if (a && isNaN(a.getTime())) throw new Error('Giờ vào không hợp lệ.');
  if (b && isNaN(b.getTime())) throw new Error('Giờ ra không hợp lệ.');
  if (a && b && b.getTime() <= a.getTime()) throw new Error('Giờ ra phải sau giờ vào.');
  sh.getRange(i + 1, 8, 1, 8).setValues([[a, b, b ? 'Hoàn tất' : a ? 'Đang làm' : 'Thiếu chấm công', String(note || '').slice(0, 500), row[11] || u.ma, u.ma, row[13] || new Date(), new Date()]]);
  logAct_(u, 'Điều chỉnh chấm công', 'Điều chỉnh ' + row[4] + ' · ' + row[1] + ' (' + String(note || 'không ghi chú').slice(0, 100) + ')');
  return true;
}
function localDateTime_(isoDate, time) {
  if (!dateIsValid_(isoDate) || parseTimeMinutes_(time) === null) return null;
  const d = isoDate.split('-').map(Number), t = time.split(':').map(Number);
  return new Date(d[0], d[1] - 1, d[2], t[0], t[1], 0, 0);
}
function addIsoDays_(isoDate, days) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(isoDate || ''));
  if (!m) return '';
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + days));
  return String(d.getUTCFullYear()).padStart(4,'0') + '-' + String(d.getUTCMonth()+1).padStart(2,'0') + '-' + String(d.getUTCDate()).padStart(2,'0');
}
function unpaidLeaveIntervals_(staffName, windowStart, windowEnd, leaveRows) {
  const start = windowStart.getTime(), end = windowEnd.getTime();
  if (end <= start) return [];
  const firstDay = addIsoDays_(Utilities.formatDate(windowStart, TZ, 'yyyy-MM-dd'), -1);
  const lastDay = Utilities.formatDate(windowEnd, TZ, 'yyyy-MM-dd');
  const intervals = [];
  (leaveRows || []).forEach(row => {
    if (String(row[1]).toLowerCase() !== String(staffName).toLowerCase() || row[8] !== 'Đã duyệt') return;
    const leaveStart = String(row[2] || ''), leaveEnd = String(row[3] || '');
    if (!dateIsValid_(leaveStart) || !dateIsValid_(leaveEnd) || leaveEnd < firstDay || leaveStart > lastDay) return;
    for (let day = firstDay; day <= lastDay; day = addIsoDays_(day, 1)) {
      if (day < leaveStart || day > leaveEnd) continue;
      const fullDay = !row[4] || !row[5];
      const a = localDateTime_(day, fullDay ? '00:00' : String(row[4]));
      const b0 = fullDay ? new Date(a.getTime() + 86400000) : localDateTime_(day, String(row[5]));
      if (!a || !b0) continue;
      let b = b0.getTime();
      if (b <= a.getTime()) b += 86400000;
      const clippedStart = Math.max(start, a.getTime()), clippedEnd = Math.min(end, b);
      if (clippedEnd > clippedStart) intervals.push([clippedStart, clippedEnd]);
    }
  });
  intervals.sort((a,b) => a[0] - b[0]);
  const merged = [];
  intervals.forEach(it => {
    const last = merged[merged.length - 1];
    if (last && it[0] <= last[1]) last[1] = Math.max(last[1], it[1]);
    else merged.push(it.slice());
  });
  return merged;
}
function shiftDateWindow_(date, startTime, endTime) {
  const start = localDateTime_(date, startTime), end0 = localDateTime_(date, endTime);
  if (!start || !end0) return null;
  let end = end0;
  if (end.getTime() <= start.getTime()) end = new Date(end.getTime() + 86400000);
  return { start: start, end: end };
}
function payableAttendanceHours_(staffName, workDate, clockIn, clockOut, leaveRows) {
  if (!(clockIn instanceof Date) || !(clockOut instanceof Date) || clockOut.getTime() <= clockIn.getTime()) return 0;
  const start = clockIn.getTime(), end = clockOut.getTime(), total = end - start;
  const unpaid = unpaidLeaveIntervals_(staffName, clockIn, clockOut, leaveRows)
    .reduce((sum, interval) => sum + interval[1] - interval[0], 0);
  return Math.max(0, total - unpaid) / 3600000;
}
function getXCPayroll(t, month, storeId) {
  const u = authP_(t, 'xc');
  if (u.role === 'nhanvien') throw new Error('Nhân viên không có quyền xem bảng lương tổng hợp.');
  ensureXCSuite_();
  if (!/^\d{4}-\d{2}$/.test(String(month || ''))) throw new Error('Tháng không hợp lệ.');
  const allowed = storeIdsForUser_(u);
  if (storeId) requireStoreScope_(u, storeId);
  const schedule = xc_(month) || defaultXc_(), stores = listStoresInternal_();
  const ca = (schedule.ca || []).filter(c => allowed.indexOf(c.storeId) >= 0 && (!storeId || c.storeId === storeId));
  const profiles = staffProfilesInternal_().filter(p => p.active && (u.role === 'chu' || p.storeIds.some(id => allowed.indexOf(id) >= 0)));
  const staffRows = db(S.NV).getDataRange().getValues().slice(1).filter(r => ym(r[0]) === month);
  const attendanceRows = db(S.CC).getDataRange().getValues().slice(1).filter(r =>
    String(r[1]).slice(0,7) === month && allowed.indexOf(String(r[2])) >= 0 && (!storeId || String(r[2]) === storeId)
  );
  const leaveRows = db(S.NP).getDataRange().getValues().slice(1);
  const daysInMonth = new Date(Number(month.slice(0,4)), Number(month.slice(5,7)), 0).getDate();
  const out = profiles.map(p => {
    const monthly = staffRows.find(r => String(r[1]).toLowerCase() === p.ten.toLowerCase());
    const rate = monthly ? Number(monthly[4]) || 0 : 0;
    let scheduled = 0, shifts = 0, clocked = 0, payable = 0, complete = 0, missing = 0;
    ca.forEach(c => {
      for (let d = 1; d <= daysInMonth; d++) {
        const names = (schedule.gan[d] || {})[c.id] || [];
        if (names.some(n => n.toLowerCase() === p.ten.toLowerCase())) { scheduled += shiftMinutes_(c) / 60; shifts++; }
      }
    });
    attendanceRows.filter(r => String(r[4]).toLowerCase() === p.ten.toLowerCase()).forEach(r => {
      if (r[7] instanceof Date && r[8] instanceof Date && r[8].getTime() > r[7].getTime()) {
        const gross = (r[8].getTime() - r[7].getTime()) / 3600000;
        clocked += gross;
        payable += payableAttendanceHours_(p.ten, String(r[1]), r[7], r[8], leaveRows);
        complete++;
      } else if (r[7] || r[8]) missing++;
    });
    const actualHours = Math.round(clocked * 100) / 100;
    const paidHours = Math.round(payable * 100) / 100;
    return {
      staffId: p.id, ten: p.ten, mainStoreId: p.mainStoreId, rate: rate,
      scheduledHours: Math.round(scheduled * 100) / 100, shifts: shifts,
      actualHours: actualHours, paidHours: paidHours,
      delta: Math.round((actualHours - scheduled) * 100) / 100,
      complete: complete, missing: missing, salary: Math.round(paidHours * rate)
    };
  }).filter(p => !storeId || p.mainStoreId === storeId || profiles.some(x => x.id === p.staffId && x.storeIds.indexOf(storeId) >= 0));
  return {
    rows: out,
    totals: {
      staff: out.length,
      scheduledHours: out.reduce((a,x) => a + x.scheduledHours, 0),
      actualHours: out.reduce((a,x) => a + x.actualHours, 0),
      paidHours: out.reduce((a,x) => a + x.paidHours, 0),
      salary: out.reduce((a,x) => a + x.salary, 0),
      missing: out.reduce((a,x) => a + x.missing, 0)
    },
    stores: stores.filter(st => allowed.indexOf(st.id) >= 0)
  };
}
function previewXCTemplates(t, month, storeId, startDate, endDate) {
  const u = authP_(t, 'xc');
  if (u.role === 'nhanvien') throw new Error('Nhân viên không có quyền áp dụng lịch mẫu.');
  requireStoreScope_(u, storeId);
  const p = buildXCTemplatePlan_(month, storeId, startDate, endDate, u);
  return { add: p.add, keep: p.keep, conflicts: p.conflicts, shiftsAdded: p.shiftsAdded, items: p.items.slice(0, 100) };
}
function buildXCTemplatePlan_(month, storeId, startDate, endDate, u) {
  ensureXCSuite_();
  if (!/^\d{4}-\d{2}$/.test(month) || !dateIsValid_(startDate) || !dateIsValid_(endDate) || startDate > endDate || startDate.slice(0,7) !== month || endDate.slice(0,7) !== month) throw new Error('Khoảng áp dụng phải nằm trong tháng đang chọn.');
  const templates = db(S.XCT).getDataRange().getValues().slice(1).filter(r => r[7] !== false && String(r[1]) === storeId);
  const rawSchedule = JSON.parse(JSON.stringify(xc_(month) || defaultXc_()));
  const schedule = JSON.parse(JSON.stringify(u ? filterXCScheduleForUser_(rawSchedule, u) : rawSchedule));
  schedule.ca = schedule.ca || []; schedule.gan = schedule.gan || {};
  let add = 0, keep = 0, conflicts = 0, shiftsAdded = 0; const items = [];
  const startDay = Number(startDate.slice(8,10)), endDay = Number(endDate.slice(8,10));
  for (let day = startDay; day <= endDay; day++) {
    const date = getScheduleDate_(month, day), weekday = new Date(Number(month.slice(0,4)), Number(month.slice(5,7)) - 1, day).getDay();
    templates.filter(r => Number(r[2]) === weekday).forEach(r => {
      let shift = schedule.ca.find(c => c.storeId === storeId && c.s === String(r[4]) && c.e === String(r[5]));
      if (!shift) {
        shift = { id: 'tm_' + Utilities.getUuid().replace(/-/g, '').slice(0, 10), co: listStoresInternal_().find(s => s.id === storeId).ten, storeId: storeId, s: String(r[4]), e: String(r[5]) };
        schedule.ca.push(shift); shiftsAdded++;
      }
      schedule.gan[day] = schedule.gan[day] || {};
      const existing = schedule.gan[day][shift.id] || [];
      if (existing.length) { keep++; items.push({ date: date, shift: shift.s + '-' + shift.e, status: 'Giữ ca hiện có' }); return; }
      const names = parseJsonArray_(r[6]), valid = [];
      names.forEach(name => {
        if (!staffMayWorkAt_(name, storeId)) { conflicts++; items.push({ date: date, shift: shift.s + '-' + shift.e, staff: name, status: 'Chưa được cấp quyền tại cửa hàng' }); return; }
        if (leaveOverlapsShift_(name, date, shift.s, shift.e) || scheduleConflict_(rawSchedule, month, day, name, shift, shift.id) || scheduleConflict_(schedule, month, day, name, shift, shift.id)) { conflicts++; items.push({ date: date, shift: shift.s + '-' + shift.e, staff: name, status: 'Trùng ca hoặc nghỉ phép' }); return; }
        valid.push(name);
      });
      if (valid.length) { schedule.gan[day][shift.id] = valid; add += valid.length; items.push({ date: date, shift: shift.s + '-' + shift.e, staff: valid.join(', '), status: 'Sẽ bổ sung' }); }
      else items.push({ date: date, shift: shift.s + '-' + shift.e, status: 'Không có nhân viên phù hợp' });
    });
  }
  return { schedule: schedule, add: add, keep: keep, conflicts: conflicts, shiftsAdded: shiftsAdded, items: items };
}
function scheduleConflict_(schedule, month, day, name, newShift, excludeId) {
  const y = Number(month.slice(0,4)), m = Number(month.slice(5,7)), max = new Date(y,m,0).getDate();
  const ns = parseTimeMinutes_(newShift.s), ne0 = parseTimeMinutes_(newShift.e);
  const nsAbs = (day - 1) * 1440 + ns, neAbs = (day - 1) * 1440 + (ne0 <= ns ? ne0 + 1440 : ne0);
  for (let offset = -1; offset <= 1; offset++) {
    const otherDay = day + offset;
    if (otherDay < 1 || otherDay > max) continue;
    const assignments = (schedule.gan || {})[otherDay] || {};
    for (const id in assignments) {
      if (id === excludeId) continue;
      const c = (schedule.ca || []).find(x => x.id === id); if (!c) continue;
      if (!(assignments[id] || []).some(n => String(n).toLowerCase() === String(name).toLowerCase())) continue;
      const os = parseTimeMinutes_(c.s), oe0 = parseTimeMinutes_(c.e);
      const osAbs = (otherDay - 1) * 1440 + os, oeAbs = (otherDay - 1) * 1440 + (oe0 <= os ? oe0 + 1440 : oe0);
      if (nsAbs < oeAbs && osAbs < neAbs) return true;
    }
  }
  return false;
}
function applyXCTemplates(t, month, storeId, startDate, endDate) {
  const u = authP_(t, 'xc');
  if (u.role === 'nhanvien') throw new Error('Nhân viên không có quyền áp dụng lịch mẫu.');
  requireStoreScope_(u, storeId);
  const p = buildXCTemplatePlan_(month, storeId, startDate, endDate, u);
  if (!p.add && !p.shiftsAdded) return { added: 0, kept: p.keep, conflicts: p.conflicts };
  saveXC0_(t, month, p.schedule);
  logAct_(u, 'Áp dụng lịch mẫu', 'Thêm ' + p.add + ' phân công · giữ ' + p.keep + ' ca · bỏ qua ' + p.conflicts + ' xung đột');
  return { added: p.add, kept: p.keep, conflicts: p.conflicts };
}
function saveXCTemplate(t, data) {
  const u = authP_(t, 'xc'); ensureXCSuite_();
  if (u.role === 'nhanvien') throw new Error('Nhân viên không có quyền tạo lịch mẫu.'); const storeId = String(data.storeId || ''); requireStoreScope_(u, storeId);
  const day = Number(data.weekday), start = String(data.start || ''), end = String(data.end || '');
  if (!(day >= 0 && day <= 6) || shiftMinutes_({ s: start, e: end }) <= 0) throw new Error('Chọn thứ và giờ ca hợp lệ.');
  const names = Array.isArray(data.staff) ? data.staff.map(String).filter((x, i, a) => a.indexOf(x) === i) : [];
  names.forEach(n => { if (!staffMayWorkAt_(n, storeId)) throw new Error(n + ' chưa được cấp quyền tại cửa hàng này.'); });
  const sh = db(S.XCT), d = sh.getDataRange().getValues(), id = String(data.id || 'tp_' + Utilities.getUuid().replace(/-/g, '').slice(0, 12));
  const i = d.findIndex((r, n) => n > 0 && String(r[0]) === id);
  const store = listStoresInternal_().find(s => s.id === storeId);
  const row = [id, storeId, day, String(data.ten || store.ten + ' · Ca mẫu').slice(0, 80), start, end, JSON.stringify(names), true, u.ma, new Date()];
  if (i < 0) sh.appendRow(row); else sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
  logAct_(u, 'Lịch mẫu', 'Lưu mẫu ' + row[3]);
  return true;
}
function deleteXCTemplate(t, id) {
  const u = authP_(t, 'xc'); ensureXCSuite_();
  if (u.role === 'nhanvien') throw new Error('Nhân viên không có quyền xóa lịch mẫu.');
  const sh = db(S.XCT), d = sh.getDataRange().getValues(), i = d.findIndex((r, n) => n > 0 && String(r[0]) === String(id));
  if (i < 0) throw new Error('Không tìm thấy lịch mẫu.');
  requireStoreScope_(u, String(d[i][1])); sh.getRange(i + 1, 8).setValue(false);
  logAct_(u, 'Lịch mẫu', 'Ngừng sử dụng mẫu ' + d[i][3]); return true;
}
function updateLegacyXCScope_(u) {
  return storeIdsForUser_(u);
}

/* ---------- Báo cáo & công khai ---------- */
function bc_(thang) {
  const agg = {}; let total = 0; const rs = rows_(thang);
  rs.forEach(r => Object.keys(r.chia).forEach(m => {
    agg[m] = agg[m] || { ten: m, soDon: 0, ds: 0 }; agg[m].soDon++; agg[m].ds += r.chia[m]; total += r.chia[m];
  }));
  return { soDon: rs.filter(r => Object.keys(r.chia).length).length, total, rows: Object.keys(agg).map(k => agg[k]).sort((a, b) => b.ds - a.ds) };
}
function pub_(key) {
  const r = vals(S.CK).find(x => String(x[0]) === key);
  return { on: !!(r && r[1] === true), token: r ? r[2] : '' };
}
const link_ = (loai, thang, tok) => ScriptApp.getService().getUrl() + '?loai=' + loai + '&thang=' + thang + '&k=' + tok;
function pubOut_(loai, thang) { const p = pub_(loai + ':' + thang); return { on: p.on, url: p.token ? link_(loai, thang, p.token) : '' }; }
function report(t, thang) {
  authP_(t, 'bc|fn');
  return { bc: bc_(thang), ban: ban_(thang), pub: { bc: pubOut_('bc', thang) } };
}
function setPublish(t, loai, thang, on, renew) {
  logAct_(auth_(t, true), 'Công khai', (on ? (renew ? 'Tạo link mới ' : 'Bật ') : 'Tắt ') + 'công khai báo cáo doanh số tháng ' + thang);
  const key = loai + ':' + thang, s = db(S.CK), d = s.getDataRange().getValues();
  let i = d.findIndex((r, n) => n > 0 && String(r[0]) === key), tok = i >= 0 ? d[i][2] : '';
  if (!tok || renew) tok = Utilities.getUuid().replace(/-/g, '');
  if (i < 0) { i = d.length; s.getRange(i + 1, 1).setNumberFormat('@'); }
  s.getRange(i + 1, 1, 1, 3).setValues([[key, !!on, tok]]);
  return true;
}
function publicPage_(p) {
  const thang = String(p.thang), loai = 'bc', pb = pub_(loai + ':' + thang);
  const esc = x => String(x).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const money = n => String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ' đ';
  let body;
  if (!pb.on || pb.token !== p.k) body = '<p>Bảng này không công khai hoặc liên kết đã hết hạn.</p>';
  else {
    const r = bc_(thang);
    body = '<h2>Doanh số tháng ' + esc(thang) + '</h2><p>Chỉ xem · ' + r.soDon + ' đơn · Tổng: <b>' + money(r.total) + '</b></p><table><tr><th>Nhân viên</th><th>Số đơn</th><th>Doanh số</th></tr>' +
      r.rows.map(x => '<tr><td>' + esc(x.ten) + '</td><td>' + x.soDon + '</td><td>' + money(x.ds) + '</td></tr>').join('') + '</table>';
  }
  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>body{font-family:Inter,Arial,sans-serif;max-width:760px;margin:20px auto;padding:0 12px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #e2e8f0;padding:10px;text-align:right}td:first-child,th:first-child{text-align:left}th{background:#4f46e5;color:#fff}</style></head><body>' + body + '</body></html>';
}

/* ---------- Chủ cửa hàng: quản lý tài khoản ---------- */
function listManagers(t) {
  auth_(t, true);
  ensureXCSuite_();
  return { rate: getRate_(), stores: listStoresInternal_(), list: vals(S.QL).map(x => ({ ma: x[0], ten: x[1], role: x[3], active: x[4] === true, perm: permOf_(x[3], x[5]), storeIds: parseJsonArray_(x[6]) })) };
}
function saveManager(t, s) {
  const u = auth_(t, true);
  const ma = String(s.ma).trim().toLowerCase(), ten = String(s.ten).trim(), pin = String(s.pin || '').trim();
  if (!/^[a-z0-9_.]{2,20}$/.test(ma)) throw new Error('Mã gồm chữ không dấu, số, 2-20 ký tự.');
  if (!ten) throw new Error('Nhập tên.');
  if (pin && !/^\d{4,8}$/.test(pin)) throw new Error('PIN gồm 4-8 chữ số.');
  const sh = db(S.QL), d = sh.getDataRange().getValues(), i = d.findIndex((x, n) => n > 0 && String(x[0]).toLowerCase() === ma);
  const role = ['chu', 'nhanvien'].indexOf(s.role) >= 0 ? s.role : 'quanly';
  if (sh.getLastColumn() < 6) sh.getRange(1, 6).setValue('Quyen');
  if (sh.getLastColumn() < 7) sh.getRange(1, 7).setValue('CuaHangIds');
  const perm = Array.isArray(s.perm) ? s.perm.filter(x => ALL_TABS.indexOf(x) >= 0) : null;
  const storeIds = Array.isArray(s.storeIds) ? s.storeIds.filter(x => listStoresInternal_().some(st => st.id === x)) : null;
  if (i < 0) {
    if (!pin) throw new Error('Tài khoản mới cần có mã PIN.');
    sh.appendRow([ma, ten, hash_(ma, pin), role, s.active !== false, JSON.stringify(perm || permOf_(role, ''))]);
  } else {
    sh.getRange(i + 1, 2).setValue(ten);
    if (pin) sh.getRange(i + 1, 3).setValue(hash_(ma, pin));
    sh.getRange(i + 1, 4, 1, 2).setValues([[role, s.active !== false]]);
    if (perm) sh.getRange(i + 1, 6).setValue(JSON.stringify(perm));
    if (role !== 'quanly') sh.getRange(i + 1, 7).setValue('[]');
    else if (storeIds) sh.getRange(i + 1, 7).setValue(JSON.stringify(storeIds));
  }
  if (i < 0 && role === 'quanly' && storeIds) sh.getRange(sh.getLastRow(), 7).setValue(JSON.stringify(storeIds));
  const raw = perm ? JSON.stringify(perm) : (i >= 0 ? d[i][5] : '');
  CacheService.getScriptCache().put('perm_' + ma, JSON.stringify(permOf_(role, raw)), 21600);
  logAct_(u, 'Tài khoản', 'Lưu tài khoản ' + ma + ' (' + (role === 'chu' ? 'chủ' : role === 'nhanvien' ? 'nhân viên' : 'quản lý') + (Array.isArray(s.perm) ? ', cập nhật phân quyền' : '') + (s.active === false ? ', khóa' : '') + (pin ? ', đổi PIN' : '') + ')');
  return true;
}
function setRate(t, rate) {
  const u = auth_(t, true);
  rate = Number(rate);
  if (!(rate >= 0 && rate <= 1)) throw new Error('Tỷ lệ phải từ 0 đến 1.');
  const i = vals(S.CH).findIndex(x => x[0] === 'TyLeTia');
  db(S.CH).getRange(i + 2, 2).setValue(rate);
  logAct_(u, 'Cấu hình', 'Đổi tỷ lệ thợ tỉa thành ' + rate);
  return true;
}

/* ---------- Nhật ký phiên truy cập ---------- */
function shEnsure_(name, head, txt) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); if (txt) sh.getRange(txt + ':' + txt).setNumberFormat('@'); }
  return sh;
}
const psSh_ = () => shEnsure_(PS, ['SessionID', 'Ma', 'Ten', 'VaiTro', 'BatDau', 'CuoiCung']);
const nkSh_ = () => shEnsure_(NK, ['SessionID', 'ThoiGian', 'Loai', 'MoTa']);
const fm_ = n => String(Math.round(+n || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + 'đ';
const dsc_ = e => 'Ngày ' + e.ngay + ' · ' + e.dv + ' · ' + fm_(e.tien) + (e.dv === 'Tỉa' && e.tia ? ' · tỉa: ' + e.tia : '') + ((e.ts || []).length ? ' · ' + e.ts.join(', ') : '') + (e.khach ? ' · khách: ' + e.khach : '');
function touch_(u) {
  if (!u || !u.row) return;
  const c = CacheService.getScriptCache(), k = 'lt_' + u.sid;
  if (c.get(k)) return;
  c.put(k, '1', 60);
  try { psSh_().getRange(u.row, 6).setValue(new Date()); } catch (e) {}
}
const SYNC_IGNORE_ = ['Truy cập thẻ', 'Phiên', 'Xuất file', 'Công khai'];
function logAct_(u, loai, mo) {
  if (SYNC_IGNORE_.indexOf(loai) < 0) bump_(u);
  if (!u || !u.sid) return;
  try { nkSh_().appendRow([u.sid, new Date(), loai, mo]); touch_(u); } catch (e) {}
}
function logBatch_(u, loai, list, thang) {
  if (!list.length) return;
  if (list.length <= 5) list.forEach(d => logAct_(u, loai, '[T' + thang + '] ' + d));
  else logAct_(u, loai, list.length + ' đơn (tháng ' + thang + '), ví dụ: ' + list[0]);
}
function logTab(t, ten) { logAct_(auth_(t), 'Truy cập thẻ', String(ten).slice(0, 60)); return true; }
function logout(t) {
  const c = CacheService.getScriptCache(), v = c.get('ss_' + t);
  if (!v) return true;
  const u = JSON.parse(v);
  logAct_(u, 'Phiên', 'Đăng xuất');
  try { psSh_().getRange(u.row, 6).setValue(new Date()); } catch (e) {}
  c.remove('ss_' + t);
  return true;
}
const fdt_ = d => d instanceof Date ? Utilities.formatDate(d, TZ, 'dd/MM/yyyy HH:mm:ss') : String(d);
function listSessions(t) {
  auth_(t, true);
  const sh = psSh_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const from = Math.max(2, sh.getLastRow() - 299), d = sh.getRange(from, 1, sh.getLastRow() - from + 1, 6).getValues(), now = Date.now();
  return d.reverse().map(r => ({ sid: r[0], ma: r[1], ten: r[2], role: r[3], bat: fdt_(r[4]), cuoi: fdt_(r[5]),
    online: r[5] instanceof Date && now - r[5].getTime() < 600000 }));
}
function getSessionLog(t, sid) {
  auth_(t, true);
  const sh = nkSh_(), last = sh.getLastRow();
  if (last < 2) return [];
  const from = Math.max(2, last - 9999);
  return sh.getRange(from, 1, last - from + 1, 4).getValues().filter(r => r[0] === sid)
    .map(r => ({ tg: fdt_(r[1]), loai: r[2], mo: r[3] }));
}

/* ---------- Đồng bộ gần thời gian thực ---------- */
function bump_(u) {
  // Flush dữ liệu trước khi logAct_ ghi nhận sự kiện đồng bộ vào NhatKyThaoTac.
  SpreadsheetApp.flush();
}
function ping(t, thang, me, since) {
  const u = auth_(t), c = CacheService.getScriptCache(), sid = u.sid || String(t).slice(0, 8), now = Date.now();
  let reg = {}; try { reg = JSON.parse(c.get('reg') || '{}'); } catch (e) {}
  if (me && me.k) c.put('pr_' + sid, JSON.stringify({ ten: u.ten, thang, k: me.k, c: me.c, tx: String(me.tx || '').slice(0, 80) }), 12);
  else c.remove('pr_' + sid);
  reg[sid] = now; Object.keys(reg).forEach(k => { if (now - reg[k] > 30000) delete reg[k]; });
  c.put('reg', JSON.stringify(reg), 120);
  const ids = Object.keys(reg).filter(k => k !== sid), got = ids.length ? c.getAll(ids.map(k => 'pr_' + k)) : {}, others = [];
  ids.forEach(k => { const v = got['pr_' + k]; if (v) { try { const p = JSON.parse(v); if (p.thang === thang) others.push(p); } catch (e) {} } });
  // Dùng số dòng nhật ký làm phiên bản bền vững, không phụ thuộc CacheService.
  const log = nkSh_(), n = Math.max(0, log.getLastRow() - 1);
  let foreign = false;
  if (since !== null && since !== undefined) {
    const prev = Math.floor(Number(since));
    if (!Number.isFinite(prev) || prev < 0 || prev > n) foreign = true;
    else if (n > prev) {
      const changed = n - prev;
      if (changed > 500) foreign = true;
      else {
        const events = log.getRange(prev + 2, 1, changed, 3).getValues();
        foreign = events.some(row =>
          String(row[0] || '') !== sid &&
          SYNC_IGNORE_.indexOf(String(row[2] || '')) < 0
        );
      }
    }
  }
  return { n, foreign, others };
}

/* ---------- Danh mục hàng hóa & Doanh số bán hàng ---------- */
const hhSh_ = () => { const sh = shEnsure_('HangHoa', ['ID', 'Ten', 'PhanLoai', 'GiaNhap', 'GiaBan', 'TonKho', 'SKU', 'HinhAnh']); if (sh.getLastColumn() < 8) sh.getRange(1, 7, 1, 2).setValues([['SKU', 'HinhAnh']]); return sh; };
const banSh_ = () => { const sh = shEnsure_('BanHang', ['ID', 'ThoiGian', 'NguoiNhap', 'Thang', 'Ngay', 'KhachHang', 'SanPham', 'SoLuong', 'DonGia', 'PTTT', 'KhachTra', 'GhiChu', 'SDT', 'Items'], 'D'); if (sh.getLastColumn() < 14) sh.getRange(1, 13, 1, 2).setValues([['SDT', 'Items']]); return sh; };
const nn_ = v => (v === '' || v === null || v === undefined || isNaN(+v)) ? '' : +v;
function writeRowRuns_(sh, rows, startCol) {
  if (!rows.length) return;
  rows.sort((a, b) => a.row - b.row);
  let start = rows[0].row, last = start, values = [rows[0].values];
  const flush = () => sh.getRange(start, startCol, values.length, values[0].length).setValues(values);
  for (let i = 1; i < rows.length; i++) {
    const item = rows[i];
    if (item.row === last + 1) values.push(item.values);
    else { flush(); start = item.row; values = [item.values]; }
    last = item.row;
  }
  flush();
}
function formatRowRuns_(sh, rowNumbers, column, format) {
  const rows = [...new Set(rowNumbers)].sort((a, b) => a - b);
  if (!rows.length) return;
  let start = rows[0], last = start;
  const flush = () => sh.getRange(start, column, last - start + 1, 1).setNumberFormat(format);
  for (let i = 1; i < rows.length; i++) {
    if (rows[i] === last + 1) last = rows[i];
    else { flush(); start = last = rows[i]; }
  }
  flush();
}
// Caller must hold the script lock. The supplied snapshot avoids a second full-sheet read.
function upsertFromData_(sh, list, part, pre, from, data, textColumn) {
  const idx = {}, ids = [], updates = new Map(), news = [];
  data.forEach((r, n) => { if (n > 0) idx[r[0]] = n + 1; });
  list.forEach(e => {
    const p = part(e);
    if (e.id && idx[e.id]) { updates.set(idx[e.id], p); ids.push(e.id); }
    else { const id = Utilities.getUuid(); news.push(pre(id).concat(p)); ids.push(id); }
  });
  const updateRows = [...updates.entries()].map(([row, values]) => ({ row, values })).sort((a, b) => a.row - b.row);
  const firstNewRow = data.length + 1;
  if (textColumn) {
    const changedRows = updateRows.map(x => x.row);
    for (let i = 0; i < news.length; i++) changedRows.push(firstNewRow + i);
    formatRowRuns_(sh, changedRows, textColumn, '@');
  }
  writeRowRuns_(sh, updateRows, from);
  if (news.length) sh.getRange(firstNewRow, 1, news.length, news[0].length).setValues(news);
  return ids;
}
function upsert_(sh, list, part, pre, from) {
  if (!list || !list.length) return [];
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const data = sh.getDataRange().getValues();
    return upsertFromData_(sh, list, part, pre, from, data);
  } finally { lock.releaseLock(); }
}
function delRow_(sh, id) {
  const d = sh.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) if (d[i][0] === id) { sh.deleteRow(i + 1); return true; }
  return false;
}
function hhList(t) {
  authP_(t, 'hh|ban');
  return hhSh_().getDataRange().getValues().slice(1).map(r => ({ id: r[0], ten: r[1], loai: r[2], nhap: r[3], ban: r[4], ton: r[5], sku: r[6] || '', img: r[7] || '' }));
}
function hhSave(t, list) {
  const u = authP_(t, 'hh');
  const ids = upsert_(hhSh_(), list, e => [String(e.ten || ''), String(e.loai || ''), nn_(e.nhap), nn_(e.ban), nn_(e.ton), String(e.sku || ''), String(e.img || '')], id => [id], 2);
  logAct_(u, 'Hàng hóa', 'Lưu ' + list.length + ' mặt hàng: ' + list.slice(0, 3).map(e => e.ten).join(', ') + (list.length > 3 ? '...' : ''));
  return ids;
}
function hhDel(t, id) {
  const u = authP_(t, 'hh'), sh = hhSh_(), r = sh.getDataRange().getValues().find(x => x[0] === id);
  delRow_(sh, id); logAct_(u, 'Hàng hóa', 'Xóa mặt hàng: ' + (r ? r[1] : id)); return true;
}
function itemsOf_(r) {
  if (r[13]) { try { return JSON.parse(r[13]); } catch (e) {} }
  return (r[6] || r[7]) ? [{ sp: String(r[6] || ''), sl: +r[7] || 0, dg: +r[8] || 0 }] : [];
}
function banList(t, thang) {
  authP_(t, 'ban');
  const nm = {}; vals(S.QL).forEach(r => nm[String(r[0]).toLowerCase()] = r[1]);
  return banSh_().getDataRange().getValues().slice(1).filter(r => ym(r[3]) === thang)
    .map(r => ({ id: r[0], ngay: +r[4], khach: r[5], sdt: String(r[12] || ''), items: itemsOf_(r), tra: r[10], pt: r[9], ghichu: r[11], nguon: nm[String(r[2]).toLowerCase()] || r[2] }))
    .sort((a, b) => a.ngay - b.ngay);
}
function banSave(t, thang, list) {
  const u = authP_(t, 'ban');
  if (!list || !list.length) return [];
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = banSh_(), data = sh.getDataRange().getValues(), old = {}, targetIds = new Set(list.map(e => e.id).filter(Boolean));
    data.forEach((r, n) => { if (n > 0 && targetIds.has(r[0])) old[r[0]] = itemsOf_(r); });
    const norm = e => (e.items || []).filter(x => x && (x.sp || x.sl || x.dg)).map(x => ({ sp: String(x.sp || ''), sl: nn_(x.sl), dg: nn_(x.dg) }));
    const ids = upsertFromData_(sh, list, e => {
      let n = Math.round(+e.ngay); if (!(n >= 1 && n <= 31)) n = 1;
      const it = norm(e), q = it.reduce((a, x) => a + (+x.sl || 0), 0);
      return [thang, n, String(e.khach || ''), it.length === 1 ? it[0].sp : (it.length ? 'Nhiều sản phẩm' : ''), q || '', '',
        ['Tiền mặt', 'Chuyển khoản'].indexOf(e.pt) >= 0 ? e.pt : '', nn_(e.tra), String(e.ghichu || ''), String(e.sdt || '').replace(/\D/g, ''), JSON.stringify(it)];
    }, id => [id, new Date(), u.ma], 4, data, 13);
    const deltas = Object.create(null);
    const add = (name, quantity) => {
      const key = String(name || '').trim().toLowerCase();
      if (key && quantity) deltas[key] = (deltas[key] || 0) + quantity;
    };
    list.forEach(e => {
      ((e.id && old[e.id]) || []).forEach(x => add(x.sp, -(+x.sl || 0)));
      norm(e).forEach(x => add(x.sp, +x.sl || 0));
    });
    adjustStockLocked_(deltas);
    logAct_(u, 'Bán hàng', '[T' + thang + '] Lưu ' + list.length + ' đơn bán hàng: ' + list.slice(0, 3).map(e => (e.khach || 'khách lẻ') + ' (' + norm(e).length + ' món)').join(', ') + (list.length > 3 ? '...' : ''));
    return ids;
  } finally { lock.releaseLock(); }
}
function adjustStockLocked_(deltas) {
  const keys = Object.keys(deltas || {});
  if (!keys.length) return;
  const sh = hhSh_(), lastRow = sh.getLastRow();
  if (lastRow < 2) return;
  // Only read product names and current stock (columns B:F), not the whole product table.
  const data = sh.getRange(2, 2, lastRow - 1, 5).getValues(), updates = [];
  data.forEach((r, i) => {
    const key = String(r[0] || '').trim().toLowerCase();
    if (Object.prototype.hasOwnProperty.call(deltas, key)) {
      updates.push({ row: i + 2, values: [(+r[4] || 0) - deltas[key]] });
    }
  });
  // Write only stock cells that actually changed, combining adjacent rows.
  writeRowRuns_(sh, updates, 6);
}
function adjustStock_(deltas) {
  if (!Object.keys(deltas || {}).length) return;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { adjustStockLocked_(deltas); }
  finally { lock.releaseLock(); }
}
function banDel(t, id) {
  const u = authP_(t, 'ban'), sh = banSh_(), r = sh.getDataRange().getValues().find(x => x[0] === id);
  delRow_(sh, id);
  if (r) { const dl = {}; itemsOf_(r).forEach(x => { const k = String(x.sp || '').trim().toLowerCase(); if (k) dl[k] = (dl[k] || 0) - (+x.sl || 0); }); adjustStock_(dl); }
  logAct_(u, 'Bán hàng', 'Xóa đơn bán hàng của khách: ' + (r ? (r[5] || 'khách lẻ') : id)); return true;
}
function ban_(thang) {
  const rows = banSh_().getDataRange().getValues().slice(1).filter(r => ym(r[3]) === thang);
  let tong = 0, tra = 0; const sp = {}, pt = {}, no = [];
  rows.forEach(r => {
    let tt = 0;
    itemsOf_(r).forEach(x => { const sl = +x.sl || 0, v = sl * (+x.dg || 0), k = x.sp || '(chưa chọn)'; tt += v; sp[k] = sp[k] || { ten: k, sl: 0, tt: 0 }; sp[k].sl += sl; sp[k].tt += v; });
    const kt = +r[10] || 0, m = r[9] || '(chưa chọn)';
    tong += tt; tra += kt; pt[m] = (pt[m] || 0) + kt;
    if (tt - kt > 0) no.push({ ngay: r[4], khach: r[5], sdt: String(r[12] || ''), con: tt - kt, ghichu: r[11] || '' });
  });
  return { soDon: rows.length, tong, tra, con: tong - tra, pt, no, sp: Object.keys(sp).map(k => sp[k]).sort((a, b) => b.tt - a.tt) };
}
function hhImport(t, rows, cong) {
  const u = authP_(t, 'hh|io'), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hhSh_(), d = sh.getDataRange().getValues(), bySku = {}, byName = {}, news = []; let them = 0, sua = 0;
    d.forEach((r, n) => { if (n > 0) { if (r[6]) bySku[String(r[6]).trim().toLowerCase()] = n; byName[String(r[1]).trim().toLowerCase()] = n; } });
    rows.forEach(e => {
      const ten = String(e.ten || '').trim(); if (!ten) return;
      const sk = String(e.sku || '').trim().toLowerCase(), n = (sk && bySku[sk]) || byName[ten.toLowerCase()];
      if (n) {
        const r = d[n]; while (r.length < 8) r.push('');
        r[1] = ten; if (e.loai) r[2] = e.loai;
        if (nn_(e.nhap) !== '') r[3] = nn_(e.nhap); if (nn_(e.ban) !== '') r[4] = nn_(e.ban);
        if (nn_(e.sl) !== '') r[5] = cong ? (+r[5] || 0) + nn_(e.sl) : nn_(e.sl);
        if (e.sku) r[6] = e.sku; sua++;
      } else { news.push([Utilities.getUuid(), ten, e.loai || '', nn_(e.nhap), nn_(e.ban), nn_(e.sl), e.sku || '', '']); them++; }
    });
    if (d.length > 1) sh.getRange(2, 1, d.length - 1, 8).setValues(d.slice(1).map(r => { while (r.length < 8) r.push(''); return r.slice(0, 8); }));
    if (news.length) sh.getRange(sh.getLastRow() + 1, 1, news.length, 8).setValues(news);
    const dm = dmSh_(), have = {}, nw = [];
    dm.getDataRange().getValues().slice(1).forEach(r => have[String(r[0]).toLowerCase()] = 1);
    rows.forEach(e => { const l = String(e.loai || '').trim(); if (l && !have[l.toLowerCase()]) { have[l.toLowerCase()] = 1; nw.push([l]); } });
    if (nw.length) dm.getRange(dm.getLastRow() + 1, 1, nw.length, 1).setValues(nw);
    logAct_(u, 'Hàng hóa', 'Nhập file hàng hóa: thêm ' + them + ', cập nhật ' + sua + (cong ? ' (cộng dồn tồn kho)' : ''));
    return { them, sua };
  } finally { lock.releaseLock(); }
}

/* ---------- Danh mục hàng hóa ---------- */
const dmSh_ = () => shEnsure_('DanhMuc', ['Ten']);
function dmList(t) {
  authP_(t, 'hh|ban');
  const sh = dmSh_(); let L = sh.getDataRange().getValues().slice(1).map(r => String(r[0])).filter(Boolean);
  if (!L.length) {
    const set = {}; hhSh_().getDataRange().getValues().slice(1).forEach(r => { if (r[2]) set[String(r[2])] = 1; });
    L = Object.keys(set); if (L.length) sh.getRange(2, 1, L.length, 1).setValues(L.map(x => [x]));
  }
  return L;
}
function dmAdd(t, name) {
  const u = authP_(t, 'hh'); name = String(name || '').trim();
  if (!name) throw new Error('Nhập tên danh mục.');
  if (dmList(t).some(x => x.toLowerCase() === name.toLowerCase())) throw new Error('Danh mục này đã có.');
  dmSh_().appendRow([name]); logAct_(u, 'Hàng hóa', 'Thêm danh mục: ' + name); return true;
}
/** Đổi tên danh mục và cập nhật luôn "Danh mục" của mọi sản phẩm thuộc danh mục đó */
function dmRename(t, oldN, newN) {
  const u = authP_(t, 'hh'); newN = String(newN || '').trim(); oldN = String(oldN || '');
  if (!newN) throw new Error('Nhập tên danh mục mới.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = dmSh_(), d = sh.getDataRange().getValues(), i = d.findIndex((r, n) => n > 0 && r[0] === oldN);
    if (i < 0) throw new Error('Không tìm thấy danh mục.');
    if (d.some((r, n) => n > 0 && r[0] !== oldN && String(r[0]).toLowerCase() === newN.toLowerCase())) throw new Error('Đã có danh mục tên "' + newN + '".');
    sh.getRange(i + 1, 1).setValue(newN);
    const hh = hhSh_(), h = hh.getDataRange().getValues(); let cnt = 0;
    if (h.length > 1) {
      const col = h.slice(1).map(r => { if (r[2] === oldN) { cnt++; return [newN]; } return [r[2]]; });
      hh.getRange(2, 3, col.length, 1).setValues(col);
    }
    logAct_(u, 'Hàng hóa', 'Đổi tên danh mục: ' + oldN + ' → ' + newN + ' (' + cnt + ' sản phẩm)');
    return cnt;
  } finally { lock.releaseLock(); }
}
function dmDel(t, name) {
  const u = authP_(t, 'hh');
  if (hhSh_().getDataRange().getValues().slice(1).some(r => r[2] === name)) throw new Error('Còn sản phẩm thuộc danh mục này. Hãy chuyển các sản phẩm sang danh mục khác trước khi xóa.');
  const sh = dmSh_(), d = sh.getDataRange().getValues();
  for (let i = 1; i < d.length; i++) if (d[i][0] === name) { sh.deleteRow(i + 1); logAct_(u, 'Hàng hóa', 'Xóa danh mục: ' + name); return true; }
  return false;
}

/* ---------- Ảnh sản phẩm lưu trên Google Drive ---------- */
function imgFolder_() {
  const id = cfgGet_('ImgFolder'); let f = null;
  if (id) { try { f = DriveApp.getFolderById(id); } catch (e) { f = null; } }
  if (!f) { f = DriveApp.createFolder('Kin Pet - Hình ảnh sản phẩm'); cfgSet_('ImgFolder', f.getId()); }
  return f;
}
function getImgFolder(t) { auth_(t, true); const f = imgFolder_(); return { id: f.getId(), name: f.getName(), url: f.getUrl() }; }
function setImgFolder(t, v) {
  const u = auth_(t, true), m = String(v || '').match(/[-\w]{25,}/);
  if (!m) throw new Error('Không nhận ra thư mục. Hãy dán link hoặc ID của thư mục Google Drive.');
  let f; try { f = DriveApp.getFolderById(m[0]); } catch (e) { throw new Error('Không mở được thư mục này, hãy kiểm tra quyền truy cập.'); }
  cfgSet_('ImgFolder', m[0]); logAct_(u, 'Cấu hình', 'Đổi thư mục lưu ảnh sản phẩm: ' + f.getName());
  return { id: m[0], name: f.getName(), url: f.getUrl() };
}
function uploadImg(t, fname, b64) {
  const u = authP_(t, 'hh'), blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', String(fname || 'sanpham').slice(0, 80) + '.jpg');
  const f = imgFolder_().createFile(blob); f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  logAct_(u, 'Hàng hóa', 'Tải ảnh sản phẩm lên Drive: ' + f.getName());
  return 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w400';
}

/* ---------- Phân quyền theo phân hệ ---------- */
const ALL_TABS = ['db', 'crm', 'nhap', 'ban', 'hh', 'xc', 'nv', 'fn', 'io', 'bc'];
function permOf_(role, raw) {
  if (role === 'chu') return ALL_TABS.concat(['ql']);
  if (raw) { try { const a = JSON.parse(raw); if (Array.isArray(a)) return a; } catch (e) {} }
  return role === 'nhanvien' ? ['xc'] : ALL_TABS;
}
function authP_(t, tab) {
  const u = auth_(t);
  if (u.role !== 'chu' && !tab.split('|').some(x => (u.perm || []).indexOf(x) >= 0)) throw new Error('Bạn không có quyền sử dụng chức năng này.');
  return u;
}