/* Thanh bên Công cụ Excel — đọc/ghi bằng Excel JS API (Office.js).
   Logic lệnh nằm ở logic.js, xử lý trong panel, không gửi dữ liệu ra ngoài. */
(function () {
  'use strict';
  var duLieuGoc = null;       // mảng 2 chiều gồm hàng tiêu đề
  var ketQuaHienTai = null;   // kết quả xem trước chưa ghi
  var saoLuuHoanTac = null;   // {sheetName, address, values} của lần ghi đè gần nhất
  var trongExcel = false;

  var $ = function (id) { return document.getElementById(id); };

  var DU_LIEU_MAU = [
    ['Mã đơn', 'Ngày bán', 'Khách hàng', 'Tỉnh thành', 'Sản phẩm', 'Số lượng', 'Đơn giá', 'Doanh thu'],
    ['DH01', '5/1/2026', 'KH A', 'Hải Dương', 'Bút bi', 100, 5000, 500000],
    ['DH02', '2026-01-15', 'KH B', 'Hà Nội', 'Vở', 50, 12000, 600000],
    ['DH03', '20/01/2026', 'KH A', 'Hải Dương', 'Bút bi', 200, 5000, 1000000],
    ['DH04', 'ngày 3 tháng 2 năm 2026', 'KH C', 'Hải Phòng', 'Thước', 80, 8000, 640000],
    ['DH05', '10/02/2026', 'KH B', 'Hà Nội', 'Vở', 100, 12000, 1200000],
    ['DH06', '15/03/2026', 'KH A', 'Hải Dương', 'Kéo', 40, 15000, 600000],
    ['DH07', '20/03/2026', 'KH C', 'Hải Phòng', 'Bút bi', 350, 5000, 1750000],
    ['DH01', '5/1/2026', 'KH A', 'Hải Dương', 'Bút bi', 100, 5000, 500000]
  ];

  function dinhDangSo(v) {
    if (typeof v === 'number') return v.toLocaleString('vi-VN');
    return v == null ? '' : String(v);
  }
  function veBang(el, headers, rows, gioiHan) {
    if (!headers || !headers.length) { el.innerHTML = ''; return; }
    var hien = rows.slice(0, gioiHan || 100);
    var html = '<table><thead><tr>' + headers.map(function (h) { return '<th>' + escapeHtml(h) + '</th>'; }).join('') + '</tr></thead><tbody>';
    hien.forEach(function (r) {
      html += '<tr>' + r.map(function (v) {
        return '<td class="' + (typeof v === 'number' ? 'num' : '') + '">' + escapeHtml(dinhDangSo(v)) + '</td>';
      }).join('') + '</tr>';
    });
    html += '</tbody></table>';
    if (rows.length > hien.length) html += '<p class="muted" style="padding:6px 8px">Đang hiện ' + hien.length + '/' + rows.length + ' dòng xem trước. Khi áp dụng sẽ ghi đủ ' + rows.length + ' dòng.</p>';
    el.innerHTML = html;
  }
  function escapeHtml(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function themTin(text, loai, tuyChon) {
    var div = document.createElement('div');
    div.className = 'msg ' + (loai || 'bot');
    div.textContent = text;
    if (tuyChon && tuyChon.length) {
      var wrap = document.createElement('div');
      wrap.className = 'opts';
      tuyChon.forEach(function (tc) {
        var b = document.createElement('button');
        b.textContent = tc.label;
        b.onclick = tc.onClick;
        wrap.appendChild(b);
      });
      div.appendChild(wrap);
    }
    $('hoiThoai').appendChild(div);
    $('hoiThoai').scrollTop = $('hoiThoai').scrollHeight;
  }
  function datDuLieu(data, moTa) {
    duLieuGoc = data;
    ketQuaHienTai = null;
    $('khuKetQua').hidden = true;
    $('trangThai').textContent = (data.length - 1) + ' dòng × ' + data[0].length + ' cột';
    $('thongTinDuLieu').textContent = moTa + ' Cột: ' + data[0].join(', ') + '.';
    veBang($('xemTruocGoc'), data[0], data.slice(1), 20);
  }

  function docTuExcel() {
    if (!trongExcel) {
      themTin('Panel đang mở ngoài Excel nên chưa đọc được file. Hãy cài add-in vào Excel theo README, hoặc bấm Dữ liệu mẫu để thử lệnh.', 'error');
      return;
    }
    Excel.run(function (ctx) {
      var sheet = ctx.workbook.worksheets.getActiveWorksheet();
      var range = $('chiVungChon').checked ? ctx.workbook.getSelectedRange() : sheet.getUsedRange();
      range.load('values');
      sheet.load('name');
      return ctx.sync().then(function () {
        var values = range.values.filter(function (r) {
          return r.some(function (v) { return v !== '' && v != null; });
        });
        if (!values.length) { themTin('Không thấy dữ liệu. Hãy mở sheet có bảng dữ liệu rồi đọc lại.', 'error'); return; }
        datDuLieu(values, 'Đã đọc sheet "' + sheet.name + '".');
        themTin('Đã đọc ' + (values.length - 1) + ' dòng dữ liệu. Bạn ra lệnh được rồi, ví dụ: tổng Doanh thu theo Khách hàng.');
      });
    }).catch(function (e) { themTin('Lỗi đọc Excel: ' + e.message, 'error'); });
  }

  function chayLenh(lenh, cotBatBuoc) {
    if (!duLieuGoc) { themTin('Chưa có dữ liệu. Bấm Đọc dữ liệu từ Excel hoặc Dữ liệu mẫu trước.', 'error'); return; }
    if (!cotBatBuoc && cotBatBuoc !== 0) themTin(lenh, 'user');
    var kq = window.ExcelLogic.executeCommand(duLieuGoc, lenh, cotBatBuoc);
    if (!kq.ok && kq.ambiguous) {
      themTin(kq.message, 'bot', kq.options.map(function (o) {
        return { label: o.label, onClick: function () { chayLenh(kq.originalCommand, o.columnIndex); } };
      }));
      return;
    }
    if (!kq.ok) {
      themTin(kq.message, 'error');
      hienGoiY(kq.suggestions || []);
      return;
    }
    ketQuaHienTai = kq;
    themTin(kq.message + ' Xem trước ở mục 3, bấm Áp dụng mới ghi vào Excel.');
    $('khuKetQua').hidden = false;
    $('moTaKetQua').textContent = kq.message;
    $('tomTatKetQua').textContent = kq.rows.length + ' dòng × ' + kq.headers.length + ' cột';
    veBang($('xemTruocKetQua'), kq.headers, kq.rows, 100);
    $('khuKetQua').scrollIntoView({ behavior: 'smooth' });
  }

  function hienGoiY(ds) {
    var el = $('goiY');
    el.innerHTML = '';
    (ds || window.ExcelLogic.GOI_Y).slice(0, 6).forEach(function (g) {
      var b = document.createElement('button');
      b.textContent = g;
      b.onclick = function () { $('oLenh').value = g; $('oLenh').focus(); };
      el.appendChild(b);
    });
  }

  function tenSheetMoi(ctx, gocTen) {
    var sheets = ctx.workbook.worksheets;
    sheets.load('items/name');
    return ctx.sync().then(function () {
      var ten = gocTen, i = 2;
      var daCo = sheets.items.map(function (s) { return s.name; });
      while (daCo.indexOf(ten) >= 0) ten = gocTen + ' ' + (i++);
      return sheets.add(ten);
    });
  }
  function ghiBang(ctx, sheet, headers, rows, dongBatDau, cotBatDau) {
    var data = [headers].concat(rows);
    var range = sheet.getRangeByIndexes(dongBatDau || 0, cotBatDau || 0, data.length, headers.length);
    range.values = data;
    var headerRange = sheet.getRangeByIndexes(dongBatDau || 0, cotBatDau || 0, 1, headers.length);
    headerRange.format.fill.color = '#14632F';
    headerRange.format.font.color = '#FFFFFF';
    headerRange.format.font.bold = true;
    range.format.autofitColumns();
    return range;
  }

  function apDung() {
    if (!ketQuaHienTai) return;
    if (!trongExcel) {
      themTin('Đang ở chế độ dữ liệu mẫu ngoài Excel nên chưa ghi được. Cài add-in vào Excel theo README để ghi thật; kết quả xem trước ở trên là đúng số sẽ ghi.', 'error');
      return;
    }
    var cachGhi = document.querySelector('input[name="cachGhi"]:checked').value;
    var kq = ketQuaHienTai;
    Excel.run(function (ctx) {
      if (kq.type === 'dashboard' || cachGhi === 'sheetMoi') {
        var tenGoc = kq.type === 'dashboard' ? 'Dashboard' : 'KetQua';
        return tenSheetMoi(ctx, tenGoc).then(function (sheet) {
          ghiBang(ctx, sheet, kq.headers, kq.rows, 0, 0);
          if (kq.type === 'dashboard' && kq.chart && kq.chart.rows.length) {
            var dongBang = kq.rows.length + 2;
            ghiBang(ctx, sheet, kq.chart.headers, kq.chart.rows, dongBang, 0);
            try {
              var chartRange = sheet.getRangeByIndexes(dongBang, 0, kq.chart.rows.length + 1, 2);
              var chart = sheet.charts.add(Excel.ChartType.columnClustered, chartRange, Excel.ChartSeriesBy.columns);
              chart.title.text = kq.chart.headers[1] + ' theo ' + kq.chart.headers[0];
              chart.setPosition('D2', 'L20');
            } catch (e) { /* biểu đồ không bắt buộc */ }
          }
          sheet.activate();
          saoLuuHoanTac = null;
          $('btnHoanTac').disabled = true;
          return ctx.sync();
        }).then(function () {
          themTin('Đã ghi kết quả ra sheet mới. Dữ liệu gốc giữ nguyên.');
        });
      }
      // Ghi đè vùng đang chọn, sao lưu trước để hoàn tác
      var sheet = ctx.workbook.worksheets.getActiveWorksheet();
      var sel = ctx.workbook.getSelectedRange();
      sel.load(['rowIndex', 'columnIndex', 'values', 'address']);
      sheet.load('name');
      return ctx.sync().then(function () {
        saoLuuHoanTac = { sheetName: sheet.name, rowIndex: sel.rowIndex, columnIndex: sel.columnIndex, values: sel.values };
        ghiBang(ctx, sheet, kq.headers, kq.rows, sel.rowIndex, sel.columnIndex);
        return ctx.sync();
      }).then(function () {
        $('btnHoanTac').disabled = false;
        themTin('Đã ghi đè tại ' + sel.address + '. Bấm Hoàn tác nếu muốn khôi phục dữ liệu trước khi ghi.');
        duLieuGoc = [kq.headers].concat(kq.rows);
        datDuLieu(duLieuGoc, 'Dữ liệu sau khi áp dụng.');
      });
    }).catch(function (e) { themTin('Lỗi ghi Excel: ' + e.message, 'error'); });
  }

  function hoanTac() {
    if (!saoLuuHoanTac || !trongExcel) return;
    var bl = saoLuuHoanTac;
    Excel.run(function (ctx) {
      var sheet = ctx.workbook.worksheets.getItem(bl.sheetName);
      var range = sheet.getRangeByIndexes(bl.rowIndex, bl.columnIndex, bl.values.length, bl.values[0].length);
      range.values = bl.values;
      return ctx.sync();
    }).then(function () {
      themTin('Đã hoàn tác, khôi phục dữ liệu trước lần ghi đè.');
      saoLuuHoanTac = null;
      $('btnHoanTac').disabled = true;
    }).catch(function (e) { themTin('Lỗi hoàn tác: ' + e.message, 'error'); });
  }

  function khoiTao() {
    $('btnDoc').onclick = docTuExcel;
    $('btnMau').onclick = function () {
      datDuLieu(JSON.parse(JSON.stringify(DU_LIEU_MAU)), 'Dữ liệu mẫu 8 đơn hàng để thử lệnh.');
      themTin('Đã nạp dữ liệu mẫu. Thử lệnh: tổng Doanh thu theo tháng, hoặc bấm nút nhanh Tạo dashboard.');
    };
    $('btnChay').onclick = function () { chayLenh($('oLenh').value); };
    $('oLenh').addEventListener('keydown', function (e) { if (e.key === 'Enter') chayLenh($('oLenh').value); });
    document.querySelectorAll('.quick button').forEach(function (b) {
      b.onclick = function () { $('oLenh').value = b.dataset.lenh; chayLenh(b.dataset.lenh); };
    });
    $('btnApDung').onclick = apDung;
    $('btnHoanTac').onclick = hoanTac;
    hienGoiY();
    themTin('Chào bạn. Đọc dữ liệu từ Excel rồi ra lệnh tiếng Việt, ví dụ: lọc Khách hàng = KH A. Mỗi lệnh đều xem trước, bấm Áp dụng mới ghi.');
  }

  if (window.Office && Office.onReady) {
    Office.onReady(function (info) {
      trongExcel = info && info.host === Office.HostType.Excel;
      khoiTao();
      if (!trongExcel) themTin('Panel đang mở ngoài Excel: dùng Dữ liệu mẫu để thử lệnh. Cài vào Excel theo README để xử lý file thật.', 'bot');
    });
  } else {
    khoiTao();
  }
})();
