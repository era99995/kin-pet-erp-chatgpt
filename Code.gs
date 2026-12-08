/** KIN PET v3 - Backend (ERP SaaS Edition). Dữ liệu lưu trong Google Sheet gắn với script. Chạy setup() một lần. */
const TZ = 'Asia/Ho_Chi_Minh';
const PS = 'PhienTruyCap', NK = 'NhatKyThaoTac';
const S = { QL: 'QuanLy', NV: 'NVThang', GD: 'GiaoDich', XC: 'XepCa', CK: 'CongKhai', CH: 'CauHinh' };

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
  if (db(S.QL).getLastRow() < 2) db(S.QL).appendRow(['admin', 'Chủ cửa hàng', hash_('admin', '1234'), 'chu', true]);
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
  const user = { ma: r[0], ten: r[1], role: r[3], perm: permOf_(r[3], r[5]) }, token = Utilities.getUuid(), sid = Utilities.getUuid(), now = new Date();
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
  const pm = CacheService.getScriptCache().get('perm_' + u.ma); if (pm) { try { u.perm = JSON.parse(pm); } catch (e) {} }
  if (owner && u.role !== 'chu') throw new Error('Chỉ chủ cửa hàng được thực hiện thao tác này.');
  return u;
}
function getRate_() { const r = vals(S.CH).find(x => x[0] === 'TyLeTia'); return r ? +r[1] : 0.7; }
function boot(t) { return { user: auth_(t) }; }


/* ---------- CRM: toàn bộ lịch sử khách hàng ---------- */
function crmNormalizeName_(value) {
  return String(value || '').trim().replace(/\s+/g, ' ').toLowerCase();
}
function crmDateKey_(monthValue, dayValue, timestamp) {
  const month = ym(monthValue), day = Math.round(Number(dayValue));
  if (/^\d{4}-\d{2}$/.test(month) && day >= 1 && day <= 31) {
    return month + '-' + String(day).padStart(2, '0');
  }
  if (timestamp instanceof Date && !isNaN(timestamp.getTime())) {
    return Utilities.formatDate(timestamp, TZ, 'yyyy-MM-dd');
  }
  return '';
}
function crmAddSummary_(map, key, name, phone, type, amount, debt, date) {
  if (!map[key]) {
    map[key] = {
      key: key,
      ten: name || (phone ? 'Khách ' + phone : 'Khách hàng'),
      sdt: phone || '',
      dvCount: 0,
      banCount: 0,
      serviceSpent: 0,
      salesSpent: 0,
      totalSpent: 0,
      debt: 0,
      lastDate: ''
    };
  }
  const customer = map[key];
  if (name && (!customer.ten || customer.ten.indexOf('Khách ') === 0)) customer.ten = name;
  if (phone && !customer.sdt) customer.sdt = phone;
  if (type === 'dv') {
    customer.dvCount++;
    customer.serviceSpent += amount;
  } else {
    customer.banCount++;
    customer.salesSpent += amount;
    customer.debt += debt;
  }
  customer.totalSpent += amount;
  if (date && date > customer.lastDate) customer.lastDate = date;
}
function crmMapToList_(map) {
  return Object.keys(map).map(key => map[key]);
}
function crmBuildSnapshot_(selectedMonth, targetKey, summaryOnly) {
  const serviceRows = vals(S.GD);
  const salesRows = banSh_().getDataRange().getValues().slice(1);
  const phoneByName = {};
  salesRows.forEach(r => {
    const nameKey = crmNormalizeName_(r[5]);
    const phone = String(r[12] || '').replace(/\D/g, '');
    if (!nameKey || !phone) return;
    if (!phoneByName[nameKey]) phoneByName[nameKey] = {};
    phoneByName[nameKey][phone] = true;
  });

  // The customer-list view needs aggregates only, not full transaction detail objects.
  if (summaryOnly) {
    const allMap = {}, monthMap = {}, monthKey = String(selectedMonth || '');
    const add = (key, name, phone, type, amount, debt, date, month) => {
      crmAddSummary_(allMap, key, name, phone, type, amount, debt, date);
      if (month === monthKey) crmAddSummary_(monthMap, key, name, phone, type, amount, debt, date);
    };
    serviceRows.forEach(r => {
      const name = String(r[5] || '').trim(), nameKey = crmNormalizeName_(name);
      if (!nameKey) return;
      const aliases = phoneByName[nameKey] ? Object.keys(phoneByName[nameKey]) : [];
      const key = aliases.length === 1 ? 's:' + aliases[0] : 'n:' + nameKey;
      const month = ym(r[3]), date = crmDateKey_(r[3], r[4], r[1]), amount = Number(r[9]) || 0;
      add(key, name, '', 'dv', amount, 0, date, month);
    });
    salesRows.forEach(r => {
      const name = String(r[5] || '').trim(), nameKey = crmNormalizeName_(name);
      const phone = String(r[12] || '').replace(/\D/g, '');
      if (!nameKey && !phone) return;
      let amount = 0;
      itemsOf_(r).forEach(x => {
        if (x && (x.sp || x.sl || x.dg)) amount += (Number(x.sl) || 0) * (Number(x.dg) || 0);
      });
      const paid = Number(r[10]) || 0, debt = Math.max(0, amount - paid);
      const aliases = nameKey && phoneByName[nameKey] ? Object.keys(phoneByName[nameKey]) : [];
      const key = phone ? 's:' + phone : (aliases.length === 1 ? 's:' + aliases[0] : 'n:' + nameKey);
      const month = ym(r[3]), date = crmDateKey_(r[3], r[4], r[1]);
      add(key, name, phone, 'ban', amount, debt, date, month);
    });
    return { events: [], allList: crmMapToList_(allMap), monthList: crmMapToList_(monthMap) };
  }

  const events = [];
  serviceRows.forEach(r => {
    const name = String(r[5] || '').trim();
    const nameKey = crmNormalizeName_(name);
    if (!nameKey) return;
    if (targetKey) {
      const aliases = phoneByName[nameKey] ? Object.keys(phoneByName[nameKey]) : [];
      const customerKey = aliases.length === 1 ? 's:' + aliases[0] : 'n:' + nameKey;
      if (customerKey !== targetKey) return;
    }
    const amount = Number(r[9]) || 0;
    const month = ym(r[3]);
    const date = crmDateKey_(r[3], r[4], r[1]);
    events.push({
      id: String(r[0] || ''),
      name: name,
      nameKey: nameKey,
      phone: '',
      month: month,
      date: date,
      type: 'dv',
      amount: amount,
      paid: amount,
      debt: 0,
      description: String(r[6] || 'Dịch vụ'),
      service: String(r[6] || ''),
      staff: [String(r[7] || ''), String(r[8] || '')].filter(Boolean).join(', '),
      method: '',
      note: '',
      items: []
    });
  });

  salesRows.forEach(r => {
    const name = String(r[5] || '').trim();
    const nameKey = crmNormalizeName_(name);
    const phone = String(r[12] || '').replace(/\D/g, '');
    if (!nameKey && !phone) return;
    if (targetKey) {
      const aliases = nameKey && phoneByName[nameKey] ? Object.keys(phoneByName[nameKey]) : [];
      const customerKey = phone
        ? 's:' + phone
        : (aliases.length === 1 ? 's:' + aliases[0] : 'n:' + nameKey);
      if (customerKey !== targetKey) return;
    }
    const items = itemsOf_(r).filter(x => x && (x.sp || x.sl || x.dg)).map(x => ({
      sp: String(x.sp || ''),
      sl: Number(x.sl) || 0,
      dg: Number(x.dg) || 0
    }));
    const amount = items.reduce((sum, x) => sum + x.sl * x.dg, 0);
    const paid = Number(r[10]) || 0;
    const names = items.map(x => x.sp).filter(Boolean);
    const description = names.length > 1
      ? names[0] + ' (+' + (names.length - 1) + ' SP)'
      : (names[0] || 'Đơn hàng');
    events.push({
      id: String(r[0] || ''),
      name: name,
      nameKey: nameKey,
      phone: phone,
      month: ym(r[3]),
      date: crmDateKey_(r[3], r[4], r[1]),
      type: 'ban',
      amount: amount,
      paid: paid,
      debt: Math.max(0, amount - paid),
      description: description,
      service: '',
      staff: '',
      method: String(r[9] || ''),
      note: String(r[11] || ''),
      items: items
    });
  });

  // Service transactions do not store a phone number. Link them to a retail
  // customer only when that name maps to exactly one phone number.
  events.forEach(e => {
    const aliases = e.nameKey && phoneByName[e.nameKey] ? Object.keys(phoneByName[e.nameKey]) : [];
    e.key = e.phone
      ? 's:' + e.phone
      : (aliases.length === 1 ? 's:' + aliases[0] : 'n:' + e.nameKey);
  });

  const allMap = {}, monthMap = {}, monthKey = String(selectedMonth || '');
  events.forEach(e => {
    crmAddSummary_(allMap, e.key, e.name, e.phone, e.type, e.amount, e.debt, e.date);
    if (!targetKey && e.month === monthKey) {
      crmAddSummary_(monthMap, e.key, e.name, e.phone, e.type, e.amount, e.debt, e.date);
    }
  });

  return {
    events: events,
    allList: crmMapToList_(allMap),
    monthList: targetKey ? [] : crmMapToList_(monthMap)
  };
}
function getCRMData(t, thang) {
  authP_(t, 'crm|nhap|ban');
  const month = String(thang || '');
  return derivedGetOrBuild_('crm:' + month, DERIVED_DEPENDENCIES_.crm,
    () => getCRMDataBuild_(t, month));
}
function getCRMDataBuild_(t, thang) {
  authP_(t, 'crm|nhap|ban');
  const snapshot = crmBuildSnapshot_(thang, null, true);
  return {
    month: String(thang || ''),
    monthList: snapshot.monthList,
    allList: snapshot.allList
  };
}
function getCRMCustomerHistory(t, customerKey) {
  authP_(t, 'crm|nhap|ban');
  const key = String(customerKey || '');
  if (!key) throw new Error('Không xác định được khách hàng.');
  return derivedGetOrBuild_('crm-history:' + encodeURIComponent(key), DERIVED_DEPENDENCIES_.crm,
    () => getCRMCustomerHistoryBuild_(t, key));
}
function getCRMCustomerHistoryBuild_(t, customerKey) {
  authP_(t, 'crm|nhap|ban');
  const key = String(customerKey || '');
  if (!key) throw new Error('Không xác định được khách hàng.');
  const snapshot = crmBuildSnapshot_('', key);
  // crmBuildSnapshot_ already excludes every event outside targetKey.
  const transactions = snapshot.events
    .sort((a, b) => String(b.date).localeCompare(String(a.date)) || String(b.id).localeCompare(String(a.id)));
  const customer = snapshot.allList[0];
  if (!customer) throw new Error('Không tìm thấy khách hàng hoặc khách hàng đã bị xóa.');
  return { customer: customer, transactions: transactions };
}

/* ---------- Dữ liệu Dashboard, CRM & Finance tổng hợp từ dữ liệu thực ---------- */
function getDashboard(t, thang) {
  auth_(t);
  const month = String(thang || '');
  return derivedGetOrBuild_('dashboard:' + month, DERIVED_DEPENDENCIES_.dashboard,
    () => getDashboardBuild_(t, month));
}
function getDashboardBuild_(t, thang) {
  auth_(t);
  // Dùng chung dữ liệu giao dịch theo tháng với Báo cáo doanh số.
  const monthSource = getMonthSourceSnapshot_(t, thang);
  // 1. Doanh số dịch vụ
  const gdRows = monthSource.service;
  let dvRev = 0, dvCompleted = 0;
  const dvByType = { 'Tắm': 0, 'Cạo': 0, 'Tỉa': 0 };
  gdRows.forEach(r => {
    const val = +r.tien || 0;
    dvRev += val;
    if (Object.keys(r.chia).length) dvCompleted++;
    if (r.dv && (r.dv in dvByType)) dvByType[r.dv] += val;
  });

  // 2. Doanh số bán hàng & Công nợ (đọc sheet BanHang một lần, dùng chung cho Dashboard)
  const banRows = monthSource.sales;
  const banItems = new Map(banRows.map(r => [r, itemsOf_(r)]));
  const banInfo = ban_(thang, banRows, banItems); // { soDon, tong, tra, con, pt, no, sp }

  // 3. Tồn kho hiện tại (chỉ đọc các cột B:G mà Dashboard sử dụng)
  const hh = hhSh_(), hhLastRow = hh.getLastRow();
  const hhRows = hhLastRow > 1 ? hh.getRange(2, 2, hhLastRow - 1, 6).getValues().filter(r => r[0]) : [];
  let invValue = 0, invRetailValue = 0, invTotalQty = 0;
  const lowStock = [], outStock = [];
  hhRows.forEach(r => {
    const ten = String(r[0]), loai = String(r[1] || 'Chưa phân loại'), nhap = +r[2] || 0, ban = +r[3] || 0, ton = +r[4] || 0, sku = String(r[5] || '');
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
    (banItems.get(r) || []).forEach(x => { tt += (+x.sl || 0) * (+x.dg || 0); });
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
    const items = banItems.get(r) || [];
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
  return { staff: st.map(r => ({ ten: r[1], tia: r[2] === true, mau: r[3], heso: +r[4] || 0, ung: +r[5] || 0 })), rows: rows_(thang), xc: xc_(thang), rate: getRate_() };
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
  const dayKey = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const key = period === 'custom'
    ? 'revenue:custom:' + String(startDate || '') + ':' + String(endDate || '')
    : 'revenue:' + period + ':' + dayKey;
  return derivedGetOrBuild_(key, DERIVED_DEPENDENCIES_.revenue,
    () => getRevenueTrendBuild_(t, period, startDate, endDate));
}
function getRevenueTrendBuild_(t, period, startDate, endDate) {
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

  // Chỉ đọc các tháng nằm trong khoảng đang xem, và chỉ những cột cần tính tiền.
  const months = [], monthSet = new Set();
  for (let ts = startUtc; ts <= endUtc; ts += dayMs) {
    const d = new Date(ts), key = d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0');
    if (!monthSet.has(key)) { monthSet.add(key); months.push(key); }
  }
  // GiaoDich: D=Thang, E=Ngay, J=Tien.
  monthRowsForMonths_(db(S.GD), months, 4, 7).forEach(r => {
    const key = makeKey(r[0], r[1]);
    if (key && Object.prototype.hasOwnProperty.call(daily, key)) daily[key] += Number(r[6]) || 0;
  });
  // BanHang: D=Thang, E=Ngay, K=KhachTra.
  monthRowsForMonths_(banSh_(), months, 4, 8).forEach(r => {
    const key = makeKey(r[0], r[1]);
    if (key && Object.prototype.hasOwnProperty.call(daily, key)) daily[key] += Number(r[7]) || 0;
  });

  Object.keys(daily).sort().forEach(key => values.push(daily[key]));
  return { period, labels, values, total: values.reduce((sum, amount) => sum + amount, 0) };
}

// Find contiguous row groups for a month. Dense/scattered months use one
// full-range fallback to avoid making too many small Spreadsheet service calls.
function monthRowGroups_(sh, thang) {
  const targets = new Set(Array.isArray(thang) ? thang : [thang]);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const monthValues = sh.getRange(2, 4, lastRow - 1, 1).getValues();
  const groups = [];
  let start = 0, end = 0, matches = 0;
  monthValues.forEach((cell, i) => {
    if (!targets.has(ym(cell[0]))) {
      if (start) { groups.push({ start, count: end - start + 1 }); start = end = 0; }
      return;
    }
    const row = i + 2; matches++;
    if (!start) start = end = row;
    else if (row === end + 1) end = row;
    else { groups.push({ start, count: end - start + 1 }); start = end = row; }
  });
  if (start) groups.push({ start, count: end - start + 1 });
  if (!matches) return [];
  if (groups.length > 10) {
    return [{ start: 2, count: lastRow - 1, filter: true }];
  }
  return groups;
}
function monthRows_(sh, thang, width) {
  const groups = monthRowGroups_(sh, thang), rows = [];
  groups.forEach(g => {
    const data = sh.getRange(g.start, 1, g.count, width).getValues();
    rows.push(...(g.filter ? data.filter(r => ym(r[3]) === thang) : data));
  });
  return rows;
}
function monthRowsForMonths_(sh, months, startCol, width) {
  const targets = new Set(months || []);
  if (!targets.size) return [];
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const monthIndex = 4 - startCol;
  // Small sheets are faster with one direct read; scan month keys only on larger sheets.
  if (lastRow - 1 <= 3000) {
    return sh.getRange(2, startCol, lastRow - 1, width).getValues()
      .filter(r => targets.has(ym(r[monthIndex])));
  }
  const groups = monthRowGroups_(sh, [...targets]), rows = [];
  groups.forEach(g => {
    const data = sh.getRange(g.start, startCol, g.count, width).getValues();
    rows.push(...(g.filter ? data.filter(r => targets.has(ym(r[monthIndex]))) : data));
  });
  return rows;
}
function deleteMonthRows_(sh, thang) {
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return 0;
  const months = sh.getRange(2, 4, lastRow - 1, 1).getValues();
  const rows = [];
  months.forEach((r, i) => { if (ym(r[0]) === thang) rows.push(i + 2); });
  if (!rows.length) return 0;
  // Delete in descending contiguous groups to keep row indexes stable.
  let top = rows[rows.length - 1], bottom = top;
  for (let i = rows.length - 2; i >= 0; i--) {
    const row = rows[i];
    if (row === top - 1) top = row;
    else { sh.deleteRows(top, bottom - top + 1); top = bottom = row; }
  }
  sh.deleteRows(top, bottom - top + 1);
  return rows.length;
}
function rows_(thang) {
  return monthRows_(db(S.GD), thang, 12).map(r => ({
    id: r[0], tg: r[1] instanceof Date ? r[1].getTime() : 0, nguoiNhap: r[2], ngay: +r[4], khach: r[5], dv: r[6], tia: r[7],
    ts: String(r[8]), tien: r[9], chia: JSON.parse(r[11] || '{}') }));
}

/* ---------- Nhân viên theo tháng ---------- */
function saveStaff(t, thang, s) {
  const u = authP_(t, 'nv');
  const ten = String(s.ten).trim();
  if (!ten || /[,"<>]/.test(ten)) throw new Error('Tên không hợp lệ (không dùng dấu phẩy, nháy, < >).');
  const sh = db(S.NV), lastRow = sh.getLastRow();
  const d = lastRow ? sh.getRange(1, 1, lastRow, 4).getValues() : [];
  const i = d.findIndex((r, n) => n > 0 && ym(r[0]) === thang && r[1] === ten);
  const row = [thang, ten, !!s.tia, s.mau || (i >= 0 ? d[i][3] : nextColor_(d.filter((r, n) => n > 0 && ym(r[0]) === thang).map(r => r[3]))), +s.heso || 0, +s.ung || 0];
  if (i < 0) sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setValues([row]); else sh.getRange(i + 1, 1, 1, 6).setValues([row]);
  logAct_(u, i < 0 ? 'Thêm nhân viên' : 'Sửa nhân viên', '[T' + thang + '] ' + ten + (row[2] ? ' · thợ tỉa' : '') + ' · lương/giờ ' + fm_(row[4]));
  return true;
}
function renameStaff(t, thang, oldN, newN, updates) {
  const u = authP_(t, 'nv'); newN = String(newN).trim();
  if (!newN || /[,"<>]/.test(newN)) throw new Error('Tên không hợp lệ (không dùng dấu phẩy, nháy, < >).');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const nv = db(S.NV), nvLastRow = nv.getLastRow(), hasUpdates = !!(updates && typeof updates === 'object');
    const d = nvLastRow ? nv.getRange(1, 1, nvLastRow, hasUpdates ? 6 : 2).getValues() : [];
    const i = d.findIndex((r, n) => n > 0 && ym(r[0]) === thang && r[1] === oldN);
    if (i < 0) throw new Error('Không tìm thấy nhân viên.');
    if (d.some((r, n) => n > 0 && ym(r[0]) === thang && r[1] !== oldN && String(r[1]).toLowerCase() === newN.toLowerCase())) throw new Error('Tháng này đã có nhân viên tên "' + newN + '".');
    let staffLog = '';
    if (hasUpdates) {
      const row = [newN, !!updates.tia, updates.mau || d[i][3], +updates.heso || 0, +updates.ung || 0];
      nv.getRange(i + 1, 2, 1, 5).setValues([row]);
      staffLog = '[T' + thang + '] ' + newN + (row[1] ? ' · thợ tỉa' : '') + ' · lương/giờ ' + fm_(row[3]);
    } else {
      nv.getRange(i + 1, 2).setValue(newN);
    }
    const gd = db(S.GD), hi = [], chia = [];
    monthRowGroups_(gd, thang).forEach(group => {
      const data = gd.getRange(group.start, 4, group.count, 9).getValues();
      data.forEach((row, i) => {
        if (ym(row[0]) !== thang) return;
        let tia = row[4], staff = String(row[5] || ''), split = row[8];
        if (tia === oldN) tia = newN;
        staff = staff.split(',').map(x => x === oldN ? newN : x).join(',');
        try {
          const obj = JSON.parse(split || '{}');
          if (oldN in obj) { obj[newN] = obj[oldN]; delete obj[oldN]; split = JSON.stringify(obj); }
        } catch (e) {}
        const sheetRow = group.start + i;
        hi.push({ row: sheetRow, values: [tia, staff] });
        chia.push({ row: sheetRow, values: [split] });
      });
    });
    writeRowRuns_(gd, hi, 8);
    writeRowRuns_(gd, chia, 12);
    const xs = xcSh_(), xd = xs.getDataRange().getValues(), xi = xd.findIndex((r, n) => n > 0 && ym(r[0]) === thang);
    if (xi >= 0) {
      const x = JSON.parse(xd[xi][1] || '{}');
      Object.keys(x.gan || {}).forEach(dd => Object.keys(x.gan[dd]).forEach(id => x.gan[dd][id] = x.gan[dd][id].map(nm => nm === oldN ? newN : nm)));
      xs.getRange(xi + 1, 2).setValue(JSON.stringify(x));
    }
    const logs = [{ loai: 'Sửa nhân viên', message: '[T' + thang + '] Đổi tên ' + oldN + ' → ' + newN }];
    if (staffLog) logs.push({ loai: 'Sửa nhân viên', message: staffLog });
    logEntries_(u, logs);
    return true;
  } finally { lock.releaseLock(); }
}
function delStaff(t, thang, ten) { const r = delStaff0_(t, thang, ten); bump_(auth_(t)); return r; }
function delStaff0_(t, thang, ten) {
  const u = authP_(t, 'nv'), sh = db(S.NV), lastRow = sh.getLastRow(), rows = [];
  if (lastRow > 1) {
    const data = sh.getRange(2, 1, lastRow - 1, 2).getValues();
    data.forEach((r, i) => { if (ym(r[0]) === thang && r[1] === ten) rows.push(i + 2); });
  }
  const groups = [];
  rows.forEach(row => {
    const last = groups[groups.length - 1];
    if (last && row === last.start + last.count) last.count++;
    else groups.push({ start: row, count: 1 });
  });
  for (let i = groups.length - 1; i >= 0; i--) sh.deleteRows(groups[i].start, groups[i].count);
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
    const gd = db(S.GD), lastRow = gd.getLastRow(), ids = lastRow > 1 ? gd.getRange(2, 1, lastRow - 1, 1).getValues() : [];
    const idx = {}, out = [], updates = new Map(), news = [], addL = [], updL = [];
    ids.forEach((r, n) => { if (r[0]) idx[r[0]] = n + 2; });
    list.forEach(e => {
      try {
        const p = prep_(e, rate);
        if (e.id && idx[e.id]) {
          updates.set(idx[e.id], [thang].concat(p.body));
          out.push({ id: e.id, chia: p.chia });
          updL.push(dsc_(e));
        } else {
          // Mobile optimistic saves send a client-generated ID. Reusing it makes
          // a retry update the same row instead of creating a duplicate service entry.
          const id = e.id ? String(e.id) : Utilities.getUuid();
          news.push([id, new Date(), u.ma, thang].concat(p.body));
          out.push({ id, chia: p.chia });
          addL.push(dsc_(e));
        }
      } catch (x) { out.push({ error: x.message }); }
    });
    // Ghi các dòng đã sửa theo từng cụm liên tiếp để giảm số lần gọi Spreadsheet.
    const updateRows = [...updates.entries()].map(([row, values]) => ({ row, values }));
    writeRowRuns_(gd, updateRows, 4);
    if (news.length) gd.getRange(gd.getLastRow() + 1, 1, news.length, 12).setValues(news);
    logBatches_(u, [{ loai: 'Thêm đơn', list: addL }, { loai: 'Sửa đơn', list: updL }], thang);
    return out;
  } finally { lock.releaseLock(); }
}
function importRows(t, thang, data, replace) { const r = importRows0_(t, thang, data, replace); bump_(auth_(t)); return r; }
function importRows0_(t, thang, data, replace) {
  const u = authP_(t, 'io');
  const sh = db(S.NV), nvLastRow = sh.getLastRow();
  const d0 = nvLastRow ? sh.getRange(1, 1, nvLastRow, 4).getValues() : [], have = {}, flag = {};
  d0.forEach((r, n) => { if (n > 0 && ym(r[0]) === thang) { have[r[1]] = n + 1; flag[r[1]] = r[2] === true; } });
  const usedC = d0.filter((r, n) => n > 0 && ym(r[0]) === thang).map(r => r[3]);
  const names = data.cols.slice(); data.rows.forEach(r => r.marked.forEach(m => names.push(m)));
  const newStaff = [];
  names.forEach(m => {
    if (!(m in have)) {
      const col = nextColor_(usedC); usedC.push(col);
      newStaff.push([thang, m, false, col, 25000, 0]);
      have[m] = nvLastRow + newStaff.length;
      flag[m] = false;
    }
  });
  if (newStaff.length) {
    const startRow = sh.getLastRow() + 1;
    sh.getRange(startRow, 1, newStaff.length, 6).setValues(newStaff);
    newStaff.forEach((r, i) => { have[r[1]] = startRow + i; });
  }
  if (replace) deleteMonthRows_(db(S.GD), thang);
  const tiaRows = [];
  const entries = data.rows.map(r => {
    let tia = r.tia || '';
    if (r.dv === 'Tỉa' && !tia) {
      tia = r.marked.filter(m => flag[m])[0] || r.marked[0] || '';
      if (tia && !flag[tia]) { flag[tia] = true; tiaRows.push(have[tia]); }
    }
    return { ngay: r.ngay, khach: r.khach, dv: r.dv, tia, ts: r.marked.filter(m => m !== tia), tien: r.tien };
  });
  writeRowRuns_(sh, tiaRows.map(row => ({ row, values: [true] })), 3);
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
  writeRowRuns_(sh, order.map((name, i) => ({ row: slots[i], values: cur[name] })), 1);
  logAct_(u, 'Đổi vị trí nhân viên', '[T' + thang + '] ' + names.join(' → '));
  return true;
}

/* ---------- Xuất dữ liệu ---------- */
function exportTable_(thang) {
  const nv = db(S.NV), nvLastRow = nv.getLastRow();
  const names = (nvLastRow > 1 ? nv.getRange(2, 1, nvLastRow - 1, 2).getValues() : []).filter(r => ym(r[0]) === thang).map(r => String(r[1])), n = names.length;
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
  const row = delRow_(db(S.GD), id);
  if (!row) throw new Error('Không tìm thấy đơn.');
  const desc = '[T' + ym(row[3]) + '] Ngày ' + row[4] + ' · ' + row[6] + ' · ' + fm_(row[9]) + (row[5] ? ' · khách: ' + row[5] : '');
  logAct_(u, 'Xóa đơn', desc);
  return true;
}

/**
 * Xóa nhiều giao dịch dịch vụ trong một lần gọi từ giao diện.
 * Caller giữ ScriptLock để việc xóa và ghi nhật ký không đua với các thao tác khác.
 * Trả về đúng danh sách ID đã xóa để frontend chỉ cập nhật các dòng thực sự bị xóa.
 */
function deleteEntries(t, ids) {
  const u = authP_(t, 'nhap'), lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const rows = delRows_(db(S.GD), ids);
    logEntries_(u, rows.map(row => ({
      loai: 'Xóa đơn',
      message: '[T' + ym(row[3]) + '] Ngày ' + row[4] + ' · ' + row[6] + ' · ' + fm_(row[9]) +
        (row[5] ? ' · khách: ' + row[5] : '')
    })));
    return rows.map(row => String(row[0] || ''));
  } finally {
    lock.releaseLock();
  }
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
  authP_(t, 'xc');
  const sh = xcSh_(), d = sh.getDataRange().getValues(), i = d.findIndex((r, n) => n > 0 && ym(r[0]) === thang), row = [thang, JSON.stringify(xc)];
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
  const nv = db(S.NV), nvLastRow = nv.getLastRow();
  const staff = (nvLastRow > 1 ? nv.getRange(2, 1, nvLastRow - 1, 4).getValues() : []).filter(r => ym(r[0]) === thang).map(r => ({ ten: r[1], mau: r[3] }));
  return { thang, staff, xc: xc_(thang) || { ca: [{ id: 'a1', co: 'Cửa hàng 1', s: '08:00', e: '12:00' }, { id: 'a2', co: 'Cửa hàng 1', s: '13:00', e: '18:00' }, { id: 'a3', co: 'Cửa hàng 1', s: '18:00', e: '22:00' }], gan: {} } };
}

/* ---------- Báo cáo & công khai ---------- */
function bc_(thang, sourceRows) {
  const agg = {}; let total = 0; const rs = sourceRows || rows_(thang);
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
  const month = String(thang || '');
  return derivedGetOrBuild_('report:' + month, DERIVED_DEPENDENCIES_.report,
    () => reportBuild_(t, month));
}
function reportBuild_(t, thang) {
  authP_(t, 'bc|fn');
  const monthSource = getMonthSourceSnapshot_(t, thang);
  return {
    bc: bc_(thang, monthSource.service),
    ban: ban_(thang, monthSource.sales),
    pub: { bc: pubOut_('bc', thang) }
  };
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
  return { rate: getRate_(), list: vals(S.QL).map(x => ({ ma: x[0], ten: x[1], role: x[3], active: x[4] === true, perm: permOf_(x[3], x[5]) })) };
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
  const perm = Array.isArray(s.perm) ? s.perm.filter(x => ALL_TABS.indexOf(x) >= 0) : null;
  if (i < 0) {
    if (!pin) throw new Error('Tài khoản mới cần có mã PIN.');
    sh.appendRow([ma, ten, hash_(ma, pin), role, s.active !== false, JSON.stringify(perm || permOf_(role, ''))]);
  } else {
    sh.getRange(i + 1, 2).setValue(ten);
    if (pin) sh.getRange(i + 1, 3).setValue(hash_(ma, pin));
    sh.getRange(i + 1, 4, 1, 2).setValues([[role, s.active !== false]]);
    if (perm) sh.getRange(i + 1, 6).setValue(JSON.stringify(perm));
  }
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

/* ---------- Snapshot tổng hợp lưu bền vững trong Google Sheets ---------- */
const DERIVED_CACHE_SHEET_ = 'TH_TongHop';
const DERIVED_CACHE_CHUNK_ = 40000;
const DERIVED_CACHE_SAFE_ = ['Truy cập thẻ', 'Phiên', 'Xuất file', 'Xếp ca', 'Tài khoản', 'Cấu hình', 'io', 'Đổi vị trí nhân viên'];

const DERIVED_DEPENDENCIES_ = {
  dashboard: ['Thêm đơn', 'Sửa đơn', 'Xóa đơn', 'Nhập file', 'Bán hàng', 'Hàng hóa'],
  crm: ['Thêm đơn', 'Sửa đơn', 'Xóa đơn', 'Nhập file', 'Bán hàng'],
  report: ['Thêm đơn', 'Sửa đơn', 'Xóa đơn', 'Nhập file', 'Bán hàng', 'Thêm nhân viên', 'Sửa nhân viên', 'Xóa nhân viên', 'Đổi vị trí nhân viên', 'Công khai'],
  revenue: ['Thêm đơn', 'Sửa đơn', 'Xóa đơn', 'Nhập file', 'Bán hàng']
};

function derivedCacheSh_() {
  const sh = shEnsure_(DERIVED_CACHE_SHEET_, ['Key', 'Revision', 'UpdatedAt', 'Payload_1']);
  try { if (!sh.isSheetHidden()) sh.hideSheet(); } catch (e) {}
  return sh;
}

function derivedRevision_() {
  return Math.max(0, nkSh_().getLastRow() - 1);
}

function derivedCacheRead_(key, dependencies) {
  try {
    const sh = derivedCacheSh_(), last = sh.getLastRow();
    if (last < 2) return null;
    const keys = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
    const index = keys.findIndex(row => String(row[0]) === String(key));
    if (index < 0) return null;

    const row = index + 2;
    let revision = Number(sh.getRange(row, 2).getValue()) || 0;
    const current = derivedRevision_();
    if (revision > current) return null;

    if (revision < current) {
      const changed = current - revision;
      if (changed > 500) return null;
      const types = nkSh_().getRange(revision + 2, 3, changed, 1).getDisplayValues().map(x => String(x[0] || ''));
      const deps = dependencies || [];
      const relevant = types.some(type =>
        deps.indexOf(type) >= 0 ||
        (DERIVED_CACHE_SAFE_.indexOf(type) < 0 && type !== 'Công khai')
      );
      if (relevant) return null;
      // Chỉ có sự kiện không liên quan: giữ snapshot, tiến mốc phiên bản.
      sh.getRange(row, 2).setValue(current);
      revision = current;
    }

    const width = Math.max(0, sh.getLastColumn() - 3);
    if (!width) return null;
    const parts = sh.getRange(row, 4, 1, width).getValues()[0]
      .filter(value => value !== '' && value !== null && value !== undefined);
    if (!parts.length) return null;
    return JSON.parse(parts.join(''));
  } catch (e) {
    return null;
  }
}

function derivedCacheWrite_(key, revision, payload) {
  let locked = false;
  const lock = LockService.getScriptLock();
  try {
    locked = lock.tryLock(2000);
    if (!locked) return;
    // Không lưu snapshot nếu dữ liệu gốc đã thay đổi trong lúc đang tính.
    if (derivedRevision_() !== revision) return;

    const json = JSON.stringify(payload);
    if (!json || json.length > 2000000) return;
    const parts = [];
    for (let i = 0; i < json.length; i += DERIVED_CACHE_CHUNK_) {
      parts.push(json.slice(i, i + DERIVED_CACHE_CHUNK_));
    }

    const sh = derivedCacheSh_(), last = sh.getLastRow();
    const keys = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues() : [];
    const found = keys.findIndex(row => String(row[0]) === String(key));
    const row = found >= 0 ? found + 2 : last + 1;
    const values = [String(key), revision, new Date()].concat(parts);
    sh.getRange(row, 1, 1, values.length).setValues([values]);
    const oldLastCol = sh.getLastColumn();
    if (oldLastCol > values.length) {
      sh.getRange(row, values.length + 1, 1, oldLastCol - values.length).clearContent();
    }
  } catch (e) {
    Logger.log('Không lưu được snapshot ' + key + ': ' + e.message);
  } finally {
    if (locked) lock.releaseLock();
  }
}

function derivedGetOrBuild_(key, dependencies, builder) {
  const cached = derivedCacheRead_(key, dependencies);
  if (cached !== null) return cached;
  const before = derivedRevision_();
  const value = builder();
  const after = derivedRevision_();
  if (before === after) derivedCacheWrite_(key, after, value);
  return value;
}

function getMonthSourceSnapshot_(t, month) {
  auth_(t);
  const keyMonth = String(month || '');
  const snapshot = derivedGetOrBuild_('month-source:' + keyMonth,
    ['Thêm đơn', 'Sửa đơn', 'Xóa đơn', 'Nhập file', 'Bán hàng'],
    () => ({
      service: rows_(keyMonth),
      sales: monthRows_(banSh_(), keyMonth, 14)
    }));
  // JSON persistence turns Date objects into ISO strings; restore the sales
  // timestamp column because Dashboard uses it to order recent transactions.
  (snapshot.sales || []).forEach(row => {
    if (row && row[1] && !(row[1] instanceof Date)) {
      const date = new Date(row[1]);
      if (!isNaN(date.getTime())) row[1] = date;
    }
  });
  return snapshot;
}

/* Chuyển loại nhật ký thành đúng nhóm dữ liệu cần đồng bộ trên giao diện. */
function syncScopesForEventTypes_(types) {
  if (!types || !types.length) return [];
  if (types.indexOf('*') >= 0) return ['all'];
  const map = {
    'Thêm đơn': ['service', 'dashboard', 'finance', 'crm', 'report', 'revenue'],
    'Sửa đơn': ['service', 'dashboard', 'finance', 'crm', 'report', 'revenue'],
    'Xóa đơn': ['service', 'dashboard', 'finance', 'crm', 'report', 'revenue'],
    'Nhập file': ['service', 'dashboard', 'finance', 'crm', 'report', 'revenue'],
    'Bán hàng': ['sales', 'inventory', 'dashboard', 'finance', 'crm', 'report', 'revenue'],
    'Hàng hóa': ['inventory', 'dashboard'],
    'Thêm nhân viên': ['staff', 'report'],
    'Sửa nhân viên': ['staff', 'report'],
    'Xóa nhân viên': ['staff', 'report'],
    'Đổi vị trí nhân viên': ['staff', 'report'],
    'Xếp ca': ['schedule'],
    'Công khai': ['report']
  };
  const scopes = {};
  for (const type of types) {
    if (map[type]) map[type].forEach(scope => { scopes[scope] = true; });
    else if (DERIVED_CACHE_SAFE_.indexOf(type) < 0 && type !== 'Công khai') return ['all'];
  }
  return Object.keys(scopes);
}
const fm_ = n => String(Math.round(+n || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + 'đ';
const dsc_ = e => 'Ngày ' + e.ngay + ' · ' + e.dv + ' · ' + fm_(e.tien) + (e.dv === 'Tỉa' && e.tia ? ' · tỉa: ' + e.tia : '') + ((e.ts || []).length ? ' · ' + e.ts.join(', ') : '') + (e.khach ? ' · khách: ' + e.khach : '');
function touch_(u) {
  if (!u || !u.row) return;
  const c = CacheService.getScriptCache(), k = 'lt_' + u.sid;
  if (c.get(k)) return;
  c.put(k, '1', 60);
  try { psSh_().getRange(u.row, 6).setValue(new Date()); } catch (e) {}
}
const SYNC_IGNORE_ = ['Truy cập thẻ', 'Phiên', 'Xuất file'];
function logAct_(u, loai, mo) {
  if (SYNC_IGNORE_.indexOf(loai) < 0) bump_(u);
  if (!u || !u.sid) return;
  try { nkSh_().appendRow([u.sid, new Date(), loai, mo]); touch_(u); } catch (e) {}
}
function logEntries_(u, entries) {
  if (!entries || !entries.length) return;
  if (entries.some(x => SYNC_IGNORE_.indexOf(x.loai) < 0)) bump_(u);
  if (!u || !u.sid) return;
  try {
    const sh = nkSh_(), startRow = sh.getLastRow() + 1, now = new Date();
    sh.getRange(startRow, 1, entries.length, 4)
      .setValues(entries.map(x => [u.sid, now, x.loai, x.message]));
    touch_(u);
  } catch (e) {}
}
function logBatches_(u, groups, thang) {
  const entries = [];
  (groups || []).forEach(group => {
    const list = group.list || [];
    if (!list.length) return;
    const messages = list.length <= 5
      ? list.map(d => '[T' + thang + '] ' + d)
      : [list.length + ' đơn (tháng ' + thang + '), ví dụ: ' + list[0]];
    messages.forEach(message => entries.push({ loai: group.loai, message: message }));
  });
  logEntries_(u, entries);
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
  const eventTypes = [];
  if (since !== null && since !== undefined) {
    const prev = Math.floor(Number(since));
    if (!Number.isFinite(prev) || prev < 0 || prev > n) {
      foreign = true;
      eventTypes.push('*');
    } else if (n > prev) {
      const changed = n - prev;
      if (changed > 500) {
        foreign = true;
        eventTypes.push('*');
      } else {
        const events = log.getRange(prev + 2, 1, changed, 4).getValues();
        events.forEach(row => {
          const type = String(row[2] || '');
          if (type) eventTypes.push(type);
          if (String(row[0] || '') !== sid && SYNC_IGNORE_.indexOf(type) < 0) foreign = true;
        });
      }
    }
  }
  return { n, foreign, others, scopes: syncScopesForEventTypes_(eventTypes) };
}

/* ---------- Danh mục hàng hóa & Doanh số bán hàng ---------- */
const hhSh_ = () => {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const existed = ss.getSheetByName('HangHoa');
  const sh = shEnsure_('HangHoa', ['ID', 'Ten', 'PhanLoai', 'GiaNhap', 'GiaBan', 'TonKho', 'SKU', 'HinhAnh', 'Barcode']);
  if (sh.getLastColumn() < 8) sh.getRange(1, 7, 1, 2).setValues([['SKU', 'HinhAnh']]);
  const barcodeHeader = String(sh.getRange(1, 9).getValue() || '').trim();
  if (!barcodeHeader) {
    sh.getRange(1, 9).setValue('Barcode');
    sh.getRange('I:I').setNumberFormat('@');
  } else if (!existed) {
    sh.getRange('I:I').setNumberFormat('@');
  }
  return sh;
};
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
    else { const id = e.id ? String(e.id) : Utilities.getUuid(); news.push(pre(id).concat(p)); ids.push(id); }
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
    // upsertFromData_ chỉ cần cột ID và số dòng hiện có để xác định vị trí ghi.
    const lastRow = sh.getLastRow();
    const ids = lastRow ? sh.getRange(1, 1, lastRow, 1).getValues() : [];
    return upsertFromData_(sh, list, part, pre, from, ids);
  } finally { lock.releaseLock(); }
}
function delRow_(sh, id) {
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return null;
  // Tìm ID chỉ trong cột A, sau đó chỉ đọc dòng sắp xóa.
  const ids = sh.getRange(2, 1, lastRow - 1, 1).getValues();
  const index = ids.findIndex(r => r[0] === id);
  if (index < 0) return null;
  const rowNumber = index + 2;
  const row = sh.getRange(rowNumber, 1, 1, sh.getLastColumn()).getValues()[0];
  sh.deleteRow(rowNumber);
  return row;
}
/**
 * Xóa tất cả các nhóm dòng bằng một request Sheets API duy nhất.
 * DeleteDimension dùng chỉ số 0-based; xử lý nhóm từ dưới lên để giữ nguyên vị trí
 * của các nhóm phía trên. Sheets batchUpdate áp dụng toàn bộ request theo nguyên tử.
 */
/**
 * Chạy một lần trong Apps Script Editor để xác nhận quyền OAuth và khả năng gọi Sheets API.
 * Chỉ đọc spreadsheetId, không sửa hoặc xóa dữ liệu.
 */
function authorizeBulkDeleteApi() {
  const spreadsheetId = SpreadsheetApp.getActiveSpreadsheet().getId();
  const url = 'https://sheets.googleapis.com/v4/spreadsheets/' +
    encodeURIComponent(spreadsheetId) + '?fields=spreadsheetId';
  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  const status = response.getResponseCode();
  if (status >= 200 && status < 300) {
    return 'Đã kết nối Google Sheets API thành công. Có thể thử xóa hàng loạt.';
  }
  let detail = response.getContentText() || '';
  try {
    const parsed = JSON.parse(detail);
    detail = parsed.error && parsed.error.message ? parsed.error.message : detail;
  } catch (e) {}
  if (/SERVICE_DISABLED|accessNotConfigured/i.test(detail)) {
    detail += ' Hãy bật Google Sheets API trong Google Cloud project của Apps Script.';
  }
  throw new Error('Chưa thể kết nối Google Sheets API (HTTP ' + status + '): ' + String(detail).slice(0, 700));
}

function deleteRowGroupsBatch_(sh, groups) {
  if (!groups || !groups.length) return;
  const spreadsheetId = SpreadsheetApp.getActiveSpreadsheet().getId();
  const sheetId = sh.getSheetId();
  const requests = groups.slice().reverse().map(group => ({
    deleteDimension: {
      range: {
        sheetId: sheetId,
        dimension: 'ROWS',
        startIndex: group.start - 1,
        endIndex: group.start - 1 + group.count
      }
    }
  }));
  const url = 'https://sheets.googleapis.com/v4/spreadsheets/' +
    encodeURIComponent(spreadsheetId) + ':batchUpdate';
  let response;
  try {
    response = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      payload: JSON.stringify({ requests: requests }),
      muteHttpExceptions: true
    });
  } catch (error) {
    throw new Error('Không gọi được Google Sheets API để xóa hàng loạt. Hãy kiểm tra quyền ủy quyền của ứng dụng. Chi tiết: ' + error.message);
  }
  const status = response.getResponseCode();
  if (status < 200 || status >= 300) {
    let detail = response.getContentText() || '';
    try {
      const parsed = JSON.parse(detail);
      detail = parsed.error && parsed.error.message ? parsed.error.message : detail;
    } catch (e) {}
    throw new Error('Google Sheets API không thể xóa dữ liệu (HTTP ' + status + '): ' + String(detail).slice(0, 500));
  }
}

function delRows_(sh, ids) {
  const wanted = new Set((ids || []).filter(Boolean)), lastRow = sh.getLastRow();
  if (!wanted.size || lastRow < 2) return [];
  // Chỉ quét cột ID để xác định các dòng khớp.
  const idValues = sh.getRange(2, 1, lastRow - 1, 1).getValues(), matches = [];
  idValues.forEach((r, i) => { if (wanted.has(r[0])) matches.push(i + 2); });
  if (!matches.length) return [];
  const groups = [];
  matches.forEach(row => {
    const last = groups[groups.length - 1];
    if (last && row === last.start + last.count) last.count++;
    else groups.push({ start: row, count: 1 });
  });
  const removed = [], lastColumn = sh.getLastColumn();
  if (groups.length > 10) {
    const data = sh.getRange(1, 1, lastRow, lastColumn).getValues();
    matches.forEach(row => removed.push(data[row - 1]));
  } else {
    groups.forEach(group => removed.push(
      ...sh.getRange(group.start, 1, group.count, lastColumn).getValues()
    ));
  }
  // Một request batchUpdate thay cho nhiều lệnh deleteRows riêng lẻ.
  deleteRowGroupsBatch_(sh, groups);
  return removed;
}
function hhList(t) {
  authP_(t, 'hh|ban');
  return hhSh_().getDataRange().getValues().slice(1).map(r => ({ id: r[0], ten: r[1], loai: r[2], nhap: r[3], ban: r[4], ton: r[5], sku: r[6] || '', img: r[7] || '', barcode: String(r[8] == null ? '' : r[8]) }));
}
function hhDuplicateKey_(value) {
  return String(value == null ? '' : value).trim().replace(/\s+/g, ' ')
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/đ/g, 'd');
}
function hhSave(t, list) {
  const u = authP_(t, 'hh');
  if (!list || !list.length) return [];
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hhSh_(), lastRow = sh.getLastRow();
    const data = lastRow ? sh.getRange(1, 1, lastRow, 9).getValues() : [];
    const byName = Object.create(null), bySku = Object.create(null), byBarcode = Object.create(null), byId = Object.create(null);
    const incomingIds = new Set(list.map(e => String(e.id || '')).filter(Boolean));
    const remember = (map, key, item) => { if (key) (map[key] || (map[key] = [])).push(item); };
    data.forEach((r, i) => {
      if (!i) return;
      const item = { id: String(r[0] || ''), ten: String(r[1] || ''), sku: String(r[6] || ''), barcode: String(r[8] || '') };
      byId[item.id] = item;
      if (!incomingIds.has(item.id)) {
        remember(byName, hhDuplicateKey_(item.ten), item);
        remember(bySku, hhDuplicateKey_(item.sku), item);
        remember(byBarcode, hhDuplicateKey_(item.barcode), item);
      }
    });
    const incoming = list.map((e, i) => {
      const id = String(e.id || ''), candidateId = id || ('__incoming_' + i);
      const ten = String(e.ten || '').trim(), sku = String(e.sku || '').trim(), barcode = String(e.barcode || '').trim();
      const nameKey = hhDuplicateKey_(ten), skuKey = hhDuplicateKey_(sku), barcodeKey = hhDuplicateKey_(barcode);
      const old = id ? byId[id] : null;
      return {
        id: candidateId, ten, sku, barcode, nameKey, skuKey, barcodeKey,
        changedName: !old || hhDuplicateKey_(old.ten) !== nameKey,
        changedSku: !old || hhDuplicateKey_(old.sku) !== skuKey,
        changedBarcode: !old || hhDuplicateKey_(old.barcode) !== barcodeKey
      };
    });
    // Nạp trước các giá trị không thay đổi để việc đổi tên/SKU ở dòng khác vẫn phát hiện được.
    incoming.forEach(item => {
      if (!item.changedName) remember(byName, item.nameKey, item);
      if (!item.changedSku) remember(bySku, item.skuKey, item);
      if (!item.changedBarcode) remember(byBarcode, item.barcodeKey, item);
    });
    incoming.forEach(item => {
      const duplicateName = item.changedName && item.nameKey && (byName[item.nameKey] || []).find(x => x.id !== item.id);
      if (duplicateName) throw new Error('DUPLICATE_NAME|' + duplicateName.ten);
      const duplicateSku = item.changedSku && item.skuKey && (bySku[item.skuKey] || []).find(x => x.id !== item.id);
      if (duplicateSku) throw new Error('DUPLICATE_SKU|' + duplicateSku.sku);
      const duplicateBarcode = item.changedBarcode && item.barcodeKey && (byBarcode[item.barcodeKey] || []).find(x => x.id !== item.id);
      if (duplicateBarcode) throw new Error('DUPLICATE_BARCODE|' + duplicateBarcode.barcode);
      if (item.changedName) remember(byName, item.nameKey, item);
      if (item.changedSku) remember(bySku, item.skuKey, item);
      if (item.changedBarcode) remember(byBarcode, item.barcodeKey, item);
    });
    const ids = upsertFromData_(sh, list,
      e => [String(e.ten || ''), String(e.loai || ''), nn_(e.nhap), nn_(e.ban), nn_(e.ton), String(e.sku || ''), String(e.img || ''), String(e.barcode || '')],
      id => [id], 2, data);
    logAct_(u, 'Hàng hóa', 'Lưu ' + list.length + ' mặt hàng: ' + list.slice(0, 3).map(e => e.ten).join(', ') + (list.length > 3 ? '...' : ''));
    return ids;
  } finally { lock.releaseLock(); }
}
function hhDel(t, id) {
  const u = authP_(t, 'hh'), sh = hhSh_(), r = delRow_(sh, id);
  logAct_(u, 'Hàng hóa', 'Xóa mặt hàng: ' + (r ? r[1] : id)); return true;
}
function hhDelMany(t, ids) {
  const u = authP_(t, 'hh'), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const rows = delRows_(hhSh_(), ids);
    logEntries_(u, rows.map(r => ({ loai: 'Hàng hóa', message: 'Xóa mặt hàng: ' + (r[1] || r[0]) })));
    return rows.length;
  } finally { lock.releaseLock(); }
}
function itemsOf_(r) {
  if (r[13]) { try { return JSON.parse(r[13]); } catch (e) {} }
  return (r[6] || r[7]) ? [{ sp: String(r[6] || ''), sl: +r[7] || 0, dg: +r[8] || 0 }] : [];
}
function banList(t, thang) {
  authP_(t, 'ban');
  const nm = {}; vals(S.QL).forEach(r => nm[String(r[0]).toLowerCase()] = r[1]);
  return monthRows_(banSh_(), thang, 14)
    .map(r => ({ id: r[0], ngay: +r[4], khach: r[5], sdt: String(r[12] || ''), items: itemsOf_(r), tra: r[10], pt: r[9], ghichu: r[11], nguon: nm[String(r[2]).toLowerCase()] || r[2] }))
    .sort((a, b) => a.ngay - b.ngay);
}
function banSave(t, thang, list) {
  const u = authP_(t, 'ban');
  if (!list || !list.length) return [];
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = banSh_(), lastRow = sh.getLastRow();
    const data = lastRow ? sh.getRange(1, 1, lastRow, 1).getValues() : [];
    const old = {}, targetIds = new Set(list.map(e => e.id).filter(Boolean)), targetRows = [];
    data.forEach((r, n) => { if (n > 0 && targetIds.has(r[0])) targetRows.push(n + 1); });
    const groups = [];
    targetRows.forEach(row => {
      const last = groups[groups.length - 1];
      if (last && row === last.start + last.count) last.count++;
      else groups.push({ start: row, count: 1 });
    });
    const readGroups = groups.length > 10 && lastRow > 1
      ? [{ start: 2, count: lastRow - 1, filter: true }]
      : groups;
    readGroups.forEach(group => {
      const columns = sh.getRange(group.start, 7, group.count, 8).getValues();
      columns.forEach((cols, i) => {
        const id = data[group.start + i - 1][0];
        if (group.filter && !targetIds.has(id)) return;
        const legacyRow = [];
        legacyRow[6] = cols[0]; legacyRow[7] = cols[1]; legacyRow[8] = cols[2]; legacyRow[13] = cols[7];
        old[id] = itemsOf_(legacyRow);
      });
    });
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
  const u = authP_(t, 'ban'), r = delRow_(banSh_(), id);
  if (r) { const dl = {}; itemsOf_(r).forEach(x => { const k = String(x.sp || '').trim().toLowerCase(); if (k) dl[k] = (dl[k] || 0) - (+x.sl || 0); }); adjustStock_(dl); }
  logAct_(u, 'Bán hàng', 'Xóa đơn bán hàng của khách: ' + (r ? (r[5] || 'khách lẻ') : id)); return true;
}
function banDelMany(t, ids) {
  const u = authP_(t, 'ban'), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const rows = delRows_(banSh_(), ids), deltas = Object.create(null);
    rows.forEach(r => itemsOf_(r).forEach(x => {
      const key = String(x.sp || '').trim().toLowerCase();
      if (key) deltas[key] = (deltas[key] || 0) - (+x.sl || 0);
    }));
    adjustStockLocked_(deltas);
    logEntries_(u, rows.map(r => ({ loai: 'Bán hàng', message: 'Xóa đơn bán hàng của khách: ' + (r[5] || 'khách lẻ') })));
    return rows.length;
  } finally { lock.releaseLock(); }
}
function ban_(thang, sourceRows, itemCache) {
  const rows = sourceRows || monthRows_(banSh_(), thang, 14);
  let tong = 0, tra = 0; const sp = {}, pt = {}, no = [];
  rows.forEach(r => {
    let tt = 0;
    (itemCache ? itemCache.get(r) || [] : itemsOf_(r)).forEach(x => { const sl = +x.sl || 0, v = sl * (+x.dg || 0), k = x.sp || '(chưa chọn)'; tt += v; sp[k] = sp[k] || { ten: k, sl: 0, tt: 0 }; sp[k].sl += sl; sp[k].tt += v; });
    const kt = +r[10] || 0, m = r[9] || '(chưa chọn)';
    tong += tt; tra += kt; pt[m] = (pt[m] || 0) + kt;
    if (tt - kt > 0) no.push({ ngay: r[4], khach: r[5], sdt: String(r[12] || ''), con: tt - kt, ghichu: r[11] || '' });
  });
  return { soDon: rows.length, tong, tra, con: tong - tra, pt, no, sp: Object.keys(sp).map(k => sp[k]).sort((a, b) => b.tt - a.tt) };
}
function hhImport(t, rows, cong) {
  const u = authP_(t, 'hh|io'), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = hhSh_(), lastRow = sh.getLastRow();
    // Import reads through Barcode (I) and preserves image (H) and existing Barcode when omitted.
    const d = lastRow ? sh.getRange(1, 1, lastRow, 9).getValues() : [];
    const bySku = {}, byName = {}, byBarcode = {}, news = [], touched = new Set(); let them = 0, sua = 0;
    d.forEach((r, n) => { if (n > 0) {
      if (r[6]) bySku[String(r[6]).trim().toLowerCase()] = n;
      if (r[1]) byName[String(r[1]).trim().toLowerCase()] = n;
      if (r[8]) byBarcode[hhDuplicateKey_(r[8])] = n;
    } });
    rows.forEach(e => {
      const ten = String(e.ten || '').trim(); if (!ten) return;
      const sk = String(e.sku || '').trim().toLowerCase(), barcode = String(e.barcode || '').trim(), barcodeKey = hhDuplicateKey_(barcode);
      const skuIndex = sk && bySku[sk], nameIndex = byName[ten.toLowerCase()], barcodeIndex = barcodeKey && byBarcode[barcodeKey];
      const n = skuIndex || nameIndex || barcodeIndex;
      if (barcodeIndex && n !== barcodeIndex) throw new Error('DUPLICATE_BARCODE|' + barcode);
      if (barcodeIndex !== undefined && barcodeIndex !== '' && barcodeIndex >= d.length) throw new Error('DUPLICATE_BARCODE|' + barcode);
      if (n) {
        const r = d[n];
        r[1] = ten; if (e.loai) r[2] = e.loai;
        if (nn_(e.nhap) !== '') r[3] = nn_(e.nhap); if (nn_(e.ban) !== '') r[4] = nn_(e.ban);
        if (nn_(e.sl) !== '') r[5] = cong ? (+r[5] || 0) + nn_(e.sl) : nn_(e.sl);
        if (e.sku) r[6] = e.sku;
        if (barcode) {
          const oldBarcodeKey = hhDuplicateKey_(r[8]);
          if (oldBarcodeKey && byBarcode[oldBarcodeKey] === n) delete byBarcode[oldBarcodeKey];
          r[8] = barcode; byBarcode[barcodeKey] = n;
        }
        touched.add(n); sua++;
      } else {
        const newIndex = d.length + news.length;
        news.push([Utilities.getUuid(), ten, e.loai || '', nn_(e.nhap), nn_(e.ban), nn_(e.sl), e.sku || '', '', barcode]);
        if (barcodeKey) byBarcode[barcodeKey] = newIndex;
        them++;
      }
    });
    const updates = [...touched].map(n => ({ row: n + 1, values: d[n].slice(1, 9) }));
    writeRowRuns_(sh, updates, 2);
    if (news.length) sh.getRange(sh.getLastRow() + 1, 1, news.length, 9).setValues(news);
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
    const hh = hhSh_(), lastRow = hh.getLastRow(), set = {};
    if (lastRow > 1) hh.getRange(2, 3, lastRow - 1, 1).getValues().forEach(r => { if (r[0]) set[String(r[0])] = 1; });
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
    const hh = hhSh_(), lastRow = hh.getLastRow(), updates = []; let cnt = 0;
    if (lastRow > 1) {
      const col = hh.getRange(2, 3, lastRow - 1, 1).getValues();
      col.forEach((r, i) => { if (r[0] === oldN) { cnt++; updates.push({ row: i + 2, values: [newN] }); } });
      writeRowRuns_(hh, updates, 3);
    }
    logAct_(u, 'Hàng hóa', 'Đổi tên danh mục: ' + oldN + ' → ' + newN + ' (' + cnt + ' sản phẩm)');
    return cnt;
  } finally { lock.releaseLock(); }
}
function dmDel(t, name) {
  const u = authP_(t, 'hh');
  const hh = hhSh_(), hhLastRow = hh.getLastRow();
  if (hhLastRow > 1 && hh.getRange(2, 3, hhLastRow - 1, 1).getValues().some(r => r[0] === name)) throw new Error('Còn sản phẩm thuộc danh mục này. Hãy chuyển các sản phẩm sang danh mục khác trước khi xóa.');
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