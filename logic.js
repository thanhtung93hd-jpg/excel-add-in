/* Logic thuần xử lý lệnh tiếng Việt — không phụ thuộc Office.js.
   Dùng được trong trình duyệt (window.ExcelLogic) và Node (module.exports) để kiểm thử. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.ExcelLogic = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  function boDau(s) {
    return String(s == null ? '' : s)
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd').replace(/Đ/g, 'D')
      .toLowerCase().replace(/\s+/g, ' ').trim();
  }
  function chuanHoaText(v) {
    if (typeof v !== 'string') return v;
    return v.replace(/\s+/g, ' ').trim();
  }
  // Số kiểu Việt 1.500.000,50 / kiểu Anh 1,500,000.50 / "500 nghìn" / "2 triệu" / 10%
  function docSo(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    if (v == null) return null;
    let s = String(v).trim().toLowerCase().replace(/đ|vnd|vnđ/g, '').trim();
    if (!s) return null;
    let heSo = 1;
    if (/nghìn|ngan|k$/.test(s)) { heSo = 1000; s = s.replace(/nghìn|ngan|k$/g, '').trim(); }
    if (/triệu|trieu|tr$/.test(s)) { heSo = 1000000; s = s.replace(/triệu|trieu|tr$/g, '').trim(); }
    if (/tỷ|ty$/.test(s)) { heSo = 1000000000; s = s.replace(/tỷ|ty$/g, '').trim(); }
    let phanTram = false;
    if (s.endsWith('%')) { phanTram = true; s = s.slice(0, -1).trim(); }
    let am = false;
    if (/^\(.*\)$/.test(s)) { am = true; s = s.slice(1, -1); }
    s = s.replace(/\s/g, '');
    if (!/^-?[\d.,]+$/.test(s)) return null;
    const coCham = s.includes('.'), coPhay = s.includes(',');
    if (coCham && coPhay) {
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) s = s.replace(/\./g, '').replace(',', '.');
      else s = s.replace(/,/g, '');
    } else if (coPhay) {
      const phan = s.split(',');
      s = (phan.length === 2 && phan[1].length !== 3) ? s.replace(',', '.') : s.replace(/,/g, '');
    } else if (coCham) {
      const phan = s.split('.');
      if (!(phan.length === 2 && phan[1].length !== 3)) s = s.replace(/\./g, '');
    }
    let n = Number(s);
    if (!isFinite(n)) return null;
    n = n * heSo;
    if (phanTram) n = n / 100;
    return am ? -n : n;
  }
  // Ngày nhiều dạng -> {d,m,y} hoặc null. Hỗ trợ serial Excel, dd/mm/yyyy, yyyy-mm-dd, dd-mm-yyyy, "ngày 5 tháng 1 năm 2026"
  function docNgay(v) {
    if (v instanceof Date && !isNaN(v)) return { d: v.getDate(), m: v.getMonth() + 1, y: v.getFullYear() };
    if (typeof v === 'number' && v > 20000 && v < 80000) {
      const ms = Math.round((v - 25569) * 86400 * 1000);
      const dt = new Date(ms);
      return { d: dt.getUTCDate(), m: dt.getUTCMonth() + 1, y: dt.getUTCFullYear() };
    }
    if (v == null) return null;
    let s = boDau(v);
    let m = s.match(/ngay\s*(\d{1,2})\s*thang\s*(\d{1,2})\s*nam\s*(\d{4})/);
    if (m) return hopLe(+m[1], +m[2], +m[3]);
    m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
    if (m) return hopLe(+m[3], +m[2], +m[1]);
    m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
    if (m) { let y = +m[3]; if (y < 100) y += 2000; return hopLe(+m[1], +m[2], y); }
    return null;
    function hopLe(d, mo, y) {
      if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
      const dt = new Date(Date.UTC(y, mo - 1, d));
      if (dt.getUTCDate() !== d || dt.getUTCMonth() !== mo - 1) return null;
      return { d, m: mo, y };
    }
  }
  function dinhDangNgay(v) {
    const n = docNgay(v);
    if (!n) return null;
    const p = x => String(x).padStart(2, '0');
    return p(n.d) + '/' + p(n.m) + '/' + n.y;
  }
  function khoaNgay(v) { const n = docNgay(v); return n ? n.y * 10000 + n.m * 100 + n.d : null; }

  // Tìm cột theo tên gần đúng. Trả {index} hoặc {ambiguous:[indexes]} hoặc {index:-1}
  function timCot(headers, ten) {
    const t = boDau(ten).replace(/^(cot|theo|bang)\s+/, '').trim();
    if (!t) return { index: -1 };
    const hs = headers.map(h => boDau(h));
    let khop = hs.map((h, i) => h === t ? i : -1).filter(i => i >= 0);
    if (khop.length === 1) return { index: khop[0] };
    if (khop.length > 1) return { ambiguous: khop };
    khop = hs.map((h, i) => (h.includes(t) || t.includes(h)) && h ? i : -1).filter(i => i >= 0);
    if (khop.length === 1) return { index: khop[0] };
    if (khop.length > 1) {
      // Ưu tiên cột mà tên chứa trọn cụm từ dài nhất khớp; nếu vẫn nhiều cột cùng chứa từ khoá ngắn (vd "ma") thì mơ hồ
      const diem = khop.map(i => hs[i].length);
      const min = Math.min(...diem);
      const gan = khop.filter(i => hs[i].length === min);
      if (gan.length === 1 && t.length >= 4) return { index: gan[0] };
      return { ambiguous: khop };
    }
    // Khớp theo từ: mọi từ của t đều có trong tên cột
    const tu = t.split(' ');
    khop = hs.map((h, i) => tu.every(w => h.split(' ').includes(w)) ? i : -1).filter(i => i >= 0);
    if (khop.length === 1) return { index: khop[0] };
    if (khop.length > 1) return { ambiguous: khop };
    return { index: -1 };
  }
  function cotTheoLoai(headers, rows, loai) {
    for (let i = 0; i < headers.length; i++) {
      const vals = rows.map(r => r[i]).filter(v => v !== '' && v != null).slice(0, 20);
      if (!vals.length) continue;
      if (loai === 'ngay' && vals.filter(v => docNgay(v)).length >= Math.ceil(vals.length * 0.7)) return i;
      if (loai === 'so' && vals.filter(v => docSo(v) !== null).length >= Math.ceil(vals.length * 0.7)) return i;
    }
    return -1;
  }

  const GOI_Y = [
    'lọc Khách hàng = KH A', 'lọc Số lượng > 10', 'tổng Doanh thu theo Khách hàng',
    'tổng Doanh thu theo tháng', 'thêm cột Thành tiền bằng Số lượng nhân Đơn giá',
    'xoá dòng trùng', 'chuẩn hoá ngày', 'sắp xếp theo Đơn giá giảm dần',
    '10 Sản phẩm bán chạy nhất', 'tạo dashboard'
  ];
  function loi(msg) { return { ok: false, message: msg, suggestions: GOI_Y }; }
  function moHo(headers, idxs, lenhGoc) {
    return {
      ok: false, ambiguous: true,
      message: 'Lệnh chưa rõ cột nào. Bạn chọn cột đúng:',
      options: idxs.map(i => ({ label: String(headers[i]), columnIndex: i })),
      originalCommand: lenhGoc
    };
  }
  function ketQua(headers, rows, message, type) {
    return { ok: true, headers, rows, message, type: type || 'table' };
  }
  function soSanh(a, b) {
    const na = docSo(a), nb = docSo(b);
    if (na !== null && nb !== null) return na - nb;
    const da = khoaNgay(a), db = khoaNgay(b);
    if (da !== null && db !== null) return da - db;
    return boDau(a).localeCompare(boDau(b), 'vi');
  }

  function tongHopTheoNhom(headers, rows, cotGiaTri, cotNhom, phep) {
    const map = new Map();
    for (const r of rows) {
      const khoa = cotNhom === 'thang'
        ? (() => { const n = docNgay(r[cotGiaTri.cotNgay]); return n ? String(n.m).padStart(2, '0') + '/' + n.y : '(không có ngày)'; })()
        : String(r[cotNhom] == null || r[cotNhom] === '' ? '(trống)' : r[cotNhom]);
      if (!map.has(khoa)) map.set(khoa, { tong: 0, dem: 0, max: -Infinity, min: Infinity });
      const g = map.get(khoa);
      const v = cotGiaTri.index >= 0 ? docSo(r[cotGiaTri.index]) : null;
      g.dem++;
      if (v !== null) { g.tong += v; g.max = Math.max(g.max, v); g.min = Math.min(g.min, v); }
    }
    let entries = [...map.entries()];
    if (cotNhom === 'thang') entries.sort((a, b) => {
      const pa = a[0].split('/'), pb = b[0].split('/');
      return (pa[1] * 100 + +pa[0]) - (pb[1] * 100 + +pb[0]);
    }); else entries.sort((a, b) => b[1].tong - a[1].tong);
    const tenPhep = { tong: 'Tổng', trungbinh: 'Trung bình', dem: 'Số dòng', lonnhat: 'Lớn nhất', nhonhat: 'Nhỏ nhất' }[phep];
    const tenNhom = cotNhom === 'thang' ? 'Tháng' : String(headers[cotNhom]);
    const tenGiaTri = cotGiaTri.index >= 0 ? String(headers[cotGiaTri.index]) : '';
    const outRows = entries.map(([k, g]) => {
      let v;
      if (phep === 'tong') v = g.tong;
      else if (phep === 'trungbinh') v = g.dem ? g.tong / g.dem : 0;
      else if (phep === 'dem') v = g.dem;
      else if (phep === 'lonnhat') v = g.max === -Infinity ? 0 : g.max;
      else v = g.min === Infinity ? 0 : g.min;
      return [k, Math.round(v * 100) / 100, g.dem];
    });
    return { headers: [tenNhom, tenPhep + (tenGiaTri ? ' ' + tenGiaTri : ''), 'Số dòng'], rows: outRows };
  }

  function lamSach(headers, rows) {
    let boTrong = 0, suaNgay = 0, suaSo = 0;
    let out = [];
    for (const r of rows) {
      const nr = r.map(v => typeof v === 'string' ? chuanHoaText(v) : v);
      if (nr.every(v => v === '' || v == null)) { boTrong++; continue; }
      out.push(nr);
    }
    // Chuẩn hoá cột ngày và cột số theo nhận diện
    for (let c = 0; c < headers.length; c++) {
      const vals = out.map(r => r[c]).filter(v => v !== '' && v != null);
      if (!vals.length) continue;
      const laNgay = vals.filter(v => docNgay(v)).length >= Math.ceil(vals.length * 0.7)
        && /ngay|date|thoi gian/.test(boDau(headers[c]));
      const laSo = !laNgay && vals.filter(v => docSo(v) !== null && typeof v === 'string').length >= Math.ceil(vals.length * 0.7);
      if (laNgay) for (const r of out) { const f = dinhDangNgay(r[c]); if (f && f !== r[c]) { r[c] = f; suaNgay++; } }
      if (laSo) for (const r of out) { const n = docSo(r[c]); if (n !== null && typeof r[c] === 'string') { r[c] = n; suaSo++; } }
    }
    const seen = new Set(); let boTrung = 0;
    out = out.filter(r => {
      const k = JSON.stringify(r.map(v => boDau(v)));
      if (seen.has(k)) { boTrung++; return false; }
      seen.add(k); return true;
    });
    return { rows: out, message: `Đã làm sạch: bỏ ${boTrong} dòng trống, ${boTrung} dòng trùng, chuẩn hoá ${suaNgay} ô ngày, ${suaSo} ô số. Còn ${out.length} dòng.` };
  }

  // data: mảng 2 chiều gồm hàng tiêu đề. forcedColumn: chỉ số cột người dùng chọn khi mơ hồ.
  function executeCommand(data, command, forcedColumn) {
    if (!Array.isArray(data) || data.length < 1) return loi('Chưa có dữ liệu. Hãy chọn vùng dữ liệu trong Excel rồi bấm Đọc dữ liệu.');
    const headers = data[0].map(h => String(h == null ? '' : h));
    const rows = data.slice(1).map(r => headers.map((_, i) => (r[i] == null ? '' : r[i])));
    const goc = String(command || '').trim();
    const lenh = boDau(goc);
    if (!lenh) return loi('Bạn chưa nhập lệnh.');

    const layCot = (ten) => {
      if (forcedColumn != null && forcedColumn >= 0) return { index: forcedColumn };
      const k = timCot(headers, ten);
      if (k.ambiguous) return { ambiguous: k.ambiguous };
      return k;
    };

    let m;
    // Tạo dashboard / tổng hợp nhanh
    if (/^(tao\s+)?(dashboard|bao cao tong hop|tong hop nhanh)/.test(lenh)) {
      const cotNgay = cotTheoLoai(headers, rows, 'ngay');
      const cotSo = headers.map((h, i) => i).filter(i => i !== cotNgay && cotTheoLoai([headers[i]], rows.map(r => [r[i]]), 'so') === 0);
      const out = [['Chỉ số', 'Giá trị'], ['Số dòng dữ liệu', rows.length], ['Số cột', headers.length]];
      for (const i of cotSo.slice(0, 4)) {
        const tong = rows.reduce((s, r) => s + (docSo(r[i]) || 0), 0);
        out.push(['Tổng ' + headers[i], Math.round(tong * 100) / 100]);
      }
      let bang = null;
      if (cotNgay >= 0 && cotSo.length) {
        bang = tongHopTheoNhom(headers, rows, { index: cotSo[0], cotNgay }, 'thang', 'tong');
      }
      return { ok: true, type: 'dashboard', headers: out[0], rows: out.slice(1), chart: bang, message: 'Đã dựng dashboard tổng hợp. Áp dụng để ghi sheet Dashboard mới kèm biểu đồ.' };
    }
    // Làm sạch
    if (/lam sach/.test(lenh)) {
      const k = lamSach(headers, rows);
      return ketQua(headers, k.rows, k.message);
    }
    // Xoá dòng trùng / trống
    if (/xoa dong trung/.test(lenh)) {
      m = lenh.match(/xoa dong trung(?:\s+theo\s+(.+))?$/);
      let cot = -1;
      if (m && m[1]) {
        const k = layCot(m[1]);
        if (k.ambiguous) return moHo(headers, k.ambiguous, goc);
        if (k.index < 0) return loi('Không tìm thấy cột "' + m[1] + '". Các cột hiện có: ' + headers.join(', '));
        cot = k.index;
      }
      const seen = new Set();
      const out = rows.filter(r => {
        const khoa = cot >= 0 ? boDau(r[cot]) : JSON.stringify(r.map(v => boDau(v)));
        if (seen.has(khoa)) return false;
        seen.add(khoa); return true;
      });
      return ketQua(headers, out, `Đã xoá ${rows.length - out.length} dòng trùng${cot >= 0 ? ' theo cột ' + headers[cot] : ''}. Còn ${out.length} dòng.`);
    }
    if (/xoa dong trong/.test(lenh)) {
      const out = rows.filter(r => !r.every(v => v === '' || v == null));
      return ketQua(headers, out, `Đã xoá ${rows.length - out.length} dòng trống. Còn ${out.length} dòng.`);
    }
    // Chuẩn hoá ngày / số
    if (/chuan hoa ngay/.test(lenh)) {
      m = lenh.match(/chuan hoa ngay(?:\s+(?:cot\s+)?(.+))?$/);
      let cot;
      if (m && m[1] && !/thang nam/.test(m[1])) {
        const k = layCot(m[1]);
        if (k.ambiguous) return moHo(headers, k.ambiguous, goc);
        cot = k.index;
      } else cot = cotTheoLoai(headers, rows, 'ngay');
      if (cot < 0) return loi('Không nhận diện được cột ngày. Hãy nói rõ tên cột, ví dụ: chuẩn hoá ngày Ngày bán.');
      let sua = 0, loiNgay = 0;
      const out = rows.map(r => {
        const nr = r.slice();
        if (nr[cot] !== '' && nr[cot] != null) {
          const f = dinhDangNgay(nr[cot]);
          if (f) { if (f !== nr[cot]) sua++; nr[cot] = f; } else loiNgay++;
        }
        return nr;
      });
      return ketQua(headers, out, `Đã chuẩn hoá cột ${headers[cot]} về dd/mm/yyyy: sửa ${sua} ô${loiNgay ? ', ' + loiNgay + ' ô không phải ngày hợp lệ được giữ nguyên' : ''}.`);
    }
    if (/chuan hoa so/.test(lenh)) {
      let sua = 0;
      const out = rows.map(r => r.map(v => {
        if (typeof v === 'string') { const n = docSo(v); if (n !== null && /[\d]/.test(v) && boDau(v).replace(/[\d.,\s%()-]/g, '') === '') { sua++; return n; } }
        return v;
      }));
      return ketQua(headers, out, `Đã chuyển ${sua} ô số dạng chữ thành số thật.`);
    }
    // Thêm cột tính toán / VAT
    if (/^them cot/.test(lenh)) {
      m = lenh.match(/^them cot\s+(.+?)\s+bang\s+(.+?)\s+(nhan|cong|tru|chia|x|\*|\+|-|\/)\s+(.+)$/);
      if (m) {
        const ka = layCot(m[2]), kb = timCot(headers, m[4]);
        if (ka.ambiguous) return moHo(headers, ka.ambiguous, goc);
        if (kb.ambiguous) return moHo(headers, kb.ambiguous, goc);
        if (ka.index < 0 || kb.index < 0) return loi('Không tìm thấy cột trong lệnh. Các cột hiện có: ' + headers.join(', '));
        const tenCot = goc.match(/thêm cột\s+(.+?)\s+bằng/i)?.[1] || m[1];
        const phep = { nhan: '*', x: '*', '*': '*', cong: '+', '+': '+', tru: '-', '-': '-', chia: '/', '/': '/' }[m[3]];
        const out = rows.map(r => {
          const a = docSo(r[ka.index]) || 0, b = docSo(r[kb.index]) || 0;
          const v = phep === '*' ? a * b : phep === '+' ? a + b : phep === '-' ? a - b : (b === 0 ? 0 : a / b);
          return [...r, Math.round(v * 100) / 100];
        });
        return ketQua([...headers, tenCot.trim()], out, `Đã thêm cột "${tenCot.trim()}" = ${headers[ka.index]} ${phep} ${headers[kb.index]} cho ${out.length} dòng.`);
      }
      m = lenh.match(/^them cot\s+(.+?)\s+(\d+(?:[.,]\d+)?)\s*%(?:\s+(?:cua|tren)\s+(.+))?$/);
      if (m) {
        let cot;
        if (m[3]) { const k = layCot(m[3]); if (k.ambiguous) return moHo(headers, k.ambiguous, goc); cot = k.index; }
        else {
          const k = timCot(headers, 'thanh tien');
          cot = k.index >= 0 ? k.index : cotTheoLoai(headers, rows, 'so');
        }
        if (cot < 0) return loi('Không tìm thấy cột để tính phần trăm. Ví dụ: thêm cột VAT 10% của Thành tiền.');
        const tyLe = docSo(m[2]) / 100;
        const tenCot = goc.match(/thêm cột\s+(.+?)\s+\d/i)?.[1] || m[1];
        const out = rows.map(r => [...r, Math.round((docSo(r[cot]) || 0) * tyLe * 100) / 100]);
        return ketQua([...headers, tenCot.trim()], out, `Đã thêm cột "${tenCot.trim()}" = ${m[2]}% của ${headers[cot]}.`);
      }
      if (/thanh tien/.test(lenh)) {
        const ksl = timCot(headers, 'so luong'), kdg = timCot(headers, 'don gia');
        if (ksl.index >= 0 && kdg.index >= 0) {
          const out = rows.map(r => [...r, Math.round((docSo(r[ksl.index]) || 0) * (docSo(r[kdg.index]) || 0) * 100) / 100]);
          return ketQua([...headers, 'Thành tiền'], out, 'Đã thêm cột Thành tiền = Số lượng × Đơn giá.');
        }
      }
      return loi('Chưa hiểu lệnh thêm cột. Ví dụ: thêm cột Thành tiền bằng Số lượng nhân Đơn giá; thêm cột VAT 10% của Thành tiền.');
    }
    // Top N
    m = lenh.match(/^(?:top\s+)?(\d+)\s+(.+?)\s+(?:ban chay nhat|lon nhat|cao nhat)(?:\s+theo\s+(.+))?$/) ||
        lenh.match(/^top\s+(\d+)\s+(.+?)(?:\s+theo\s+(.+))?$/);
    if (m) {
      const n = +m[1];
      const kNhom = layCot(m[2]);
      if (kNhom.ambiguous) return moHo(headers, kNhom.ambiguous, goc);
      if (kNhom.index < 0) return loi('Không tìm thấy cột "' + m[2] + '". Các cột hiện có: ' + headers.join(', '));
      let cotGiaTri = -1;
      if (m[3]) { const k = timCot(headers, m[3]); cotGiaTri = k.index; }
      if (cotGiaTri < 0) {
        const uuTien = ['thanh tien', 'doanh thu', 'so luong', 'tong tien'];
        for (const u of uuTien) { const k = timCot(headers, u); if (k.index >= 0 && k.index !== kNhom.index) { cotGiaTri = k.index; break; } }
      }
      if (cotGiaTri < 0) cotGiaTri = cotTheoLoai(headers, rows, 'so');
      const bang = tongHopTheoNhom(headers, rows, { index: cotGiaTri }, kNhom.index, 'tong');
      return ketQua(bang.headers, bang.rows.slice(0, n), `Top ${Math.min(n, bang.rows.length)} ${headers[kNhom.index]} theo tổng ${headers[cotGiaTri]}.`);
    }
    // Tổng / trung bình / đếm theo nhóm hoặc tháng
    m = lenh.match(/^(tong|trung binh|dem|lon nhat|nho nhat)\s+(.+?)\s+theo\s+(.+)$/);
    if (m) {
      const phep = { tong: 'tong', 'trung binh': 'trungbinh', dem: 'dem', 'lon nhat': 'lonnhat', 'nho nhat': 'nhonhat' }[m[1]];
      if (/^thang/.test(m[3])) {
        const kGiaTri = layCot(m[2]);
        if (kGiaTri.ambiguous) return moHo(headers, kGiaTri.ambiguous, goc);
        if (kGiaTri.index < 0) return loi('Không tìm thấy cột giá trị "' + m[2] + '".');
        const cotNgay = cotTheoLoai(headers, rows, 'ngay');
        if (cotNgay < 0) return loi('Không nhận diện được cột ngày để tổng hợp theo tháng.');
        const bang = tongHopTheoNhom(headers, rows, { index: kGiaTri.index, cotNgay }, 'thang', phep);
        return ketQua(bang.headers, bang.rows, `${bang.headers[1]} theo tháng (${headers[cotNgay]}).`);
      }
      const kGiaTri = layCot(m[2]), kNhom = timCot(headers, m[3]);
      if (kGiaTri.ambiguous) return moHo(headers, kGiaTri.ambiguous, goc);
      if (kNhom.ambiguous) return moHo(headers, kNhom.ambiguous, goc);
      if (kNhom.index < 0) return loi('Không tìm thấy cột nhóm "' + m[3] + '". Các cột hiện có: ' + headers.join(', '));
      if (phep !== 'dem' && kGiaTri.index < 0) return loi('Không tìm thấy cột giá trị "' + m[2] + '". Các cột hiện có: ' + headers.join(', '));
      const bang = tongHopTheoNhom(headers, rows, { index: kGiaTri.index }, kNhom.index, phep);
      return ketQua(bang.headers, bang.rows, `${bang.headers[1]} theo ${headers[kNhom.index]}: ${bang.rows.length} nhóm.`);
    }
    // Sắp xếp
    m = lenh.match(/^sap xep(?:\s+theo)?\s+(.+?)(?:\s+(tang dan|giam dan|tang|giam))?$/);
    if (m) {
      const k = layCot(m[1]);
      if (k.ambiguous) return moHo(headers, k.ambiguous, goc);
      if (k.index < 0) return loi('Không tìm thấy cột "' + m[1] + '". Các cột hiện có: ' + headers.join(', '));
      const giam = /giam/.test(m[2] || '');
      const out = rows.slice().sort((a, b) => (giam ? -1 : 1) * soSanh(a[k.index], b[k.index]));
      return ketQua(headers, out, `Đã sắp xếp theo ${headers[k.index]} ${giam ? 'giảm dần' : 'tăng dần'}.`);
    }
    // Lọc
    m = lenh.match(/^loc\s+(.+?)\s*(>=|<=|>|<|=|chua|khac|tu)\s+(.+)$/);
    if (m) {
      const k = layCot(m[1]);
      if (k.ambiguous) return moHo(headers, k.ambiguous, goc);
      if (k.index < 0) return loi('Không tìm thấy cột "' + m[1] + '". Các cột hiện có: ' + headers.join(', '));
      const cot = k.index, toanTu = m[2];
      let dieuKien = m[3].trim();
      // khoảng: lọc Ngày từ 01/01/2026 đến 31/01/2026 ; lọc Số lượng từ 5 đến 20
      const khoang = dieuKien.match(/^(.+?)\s+den\s+(.+)$/);
      let out;
      if (toanTu === 'tu' && khoang) {
        const aNgay = khoaNgay(khoang[1]), bNgay = khoaNgay(khoang[2]);
        const aSo = docSo(khoang[1]), bSo = docSo(khoang[2]);
        out = rows.filter(r => {
          if (aNgay !== null && bNgay !== null) { const v = khoaNgay(r[cot]); return v !== null && v >= aNgay && v <= bNgay; }
          const v = docSo(r[cot]); return v !== null && aSo !== null && bSo !== null && v >= aSo && v <= bSo;
        });
      } else if (toanTu === 'chua') {
        out = rows.filter(r => boDau(r[cot]).includes(boDau(dieuKien)));
      } else if (['>', '<', '>=', '<='].includes(toanTu)) {
        const nguongNgay = khoaNgay(dieuKien), nguongSo = docSo(dieuKien);
        out = rows.filter(r => {
          let v, nguong;
          if (nguongNgay !== null && khoaNgay(r[cot]) !== null) { v = khoaNgay(r[cot]); nguong = nguongNgay; }
          else { v = docSo(r[cot]); nguong = nguongSo; }
          if (v === null || nguong === null) return false;
          return toanTu === '>' ? v > nguong : toanTu === '<' ? v < nguong : toanTu === '>=' ? v >= nguong : v <= nguong;
        });
      } else {
        const bangNhau = r => boDau(r[cot]) === boDau(dieuKien) ||
          (docSo(r[cot]) !== null && docSo(dieuKien) !== null && docSo(r[cot]) === docSo(dieuKien));
        out = rows.filter(r => toanTu === 'khac' ? !bangNhau(r) : bangNhau(r));
      }
      return ketQua(headers, out, `Lọc ${headers[cot]} ${toanTu} ${dieuKien}: còn ${out.length}/${rows.length} dòng.`);
    }
    m = lenh.match(/^loc\s+(.+?)\s+(trong|khong trong)$/);
    if (m) {
      const k = layCot(m[1]);
      if (k.ambiguous) return moHo(headers, k.ambiguous, goc);
      if (k.index < 0) return loi('Không tìm thấy cột "' + m[1] + '".');
      const out = rows.filter(r => {
        const trong = r[k.index] === '' || r[k.index] == null;
        return m[2] === 'trong' ? trong : !trong;
      });
      return ketQua(headers, out, `Lọc ${headers[k.index]} ${m[2]}: còn ${out.length}/${rows.length} dòng.`);
    }
    // Lọc kiểu tự nhiên: lọc khách hàng ở Hải Dương / lọc tỉnh Hải Dương
    m = lenh.match(/^loc\s+(.+?)\s+(?:o|tai|la)\s+(.+)$/);
    if (m) {
      const k = layCot(m[1]);
      if (k.ambiguous) return moHo(headers, k.ambiguous, goc);
      if (k.index >= 0) {
        const out = rows.filter(r => boDau(r[k.index]).includes(boDau(m[2])));
        return ketQua(headers, out, `Lọc ${headers[k.index]} chứa "${m[2]}": còn ${out.length}/${rows.length} dòng.`);
      }
    }
    return loi('Mình chưa hiểu lệnh này. Thử một lệnh mẫu bên dưới, nhớ nêu đúng tên cột như trong file.');
  }

  return { boDau, docSo, docNgay, dinhDangNgay, timCot, executeCommand, GOI_Y };
});
