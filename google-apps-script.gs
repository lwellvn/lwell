/**
 * =====================================================================
 * L WELL — GOOGLE APPS SCRIPT QUẢN LÝ LỊCH ĐẶT, TỔNG KẾT NĂM & CHỐT SỔ THÁNG
 * =====================================================================
 * Tính năng đầy đủ (giữ nguyên chuẩn doGet / doPost với website index.html):
 *  1. setupSheetFormat()          : Định dạng bảng LichDat_LWell (21 cột,
 *     menu thả xuống 4 trạng thái, tô màu & gạch ngang cả dòng) + dựng
 *     tab "Thống Kê Nhanh".
 *  2. closeMonthAndReset()        : Chốt sổ cuối tháng — lưu trữ toàn bộ
 *     dữ liệu tháng vào tab riêng "LuuTru_MM_YYYY" và KHÓA bảo vệ, chốt
 *     cố định số liệu vào tab "Tổng Kết Năm", xóa dữ liệu tháng cũ để
 *     reset bảng LichDat_LWell cho tháng mới (vẫn giữ nguyên các lịch hẹn
 *     đặt trước cho tháng mới!) và gửi email báo cáo tổng kết tháng.
 *     (Riêng khi chốt Tháng 12 sẽ tự động lưu tab "TongKetNam_YYYY" và
 *     tạo bảng "Tổng Kết Năm" mới cho năm tiếp theo).
 *  3. installMonthlyAutoTrigger() : Bấm chạy 1 lần để cài hẹn giờ tự động
 *     chốt sổ & reset vào 00:05 ngày mùng 1 hàng tháng (giờ Việt Nam).
 *  4. onOpen()                    : Tạo menu "🌿 L Well Quản Lý" ngay trên
 *     thanh công cụ Google Sheets.
 * =====================================================================
 */

const SPREADSHEET_ID = '103deEMQ2_OHUYlu88lNf4WSjSh-kgn8W7Lfhjxbgll8';
const SHEET_NAME = 'LichDat_LWell';
const STATS_SHEET_NAME = 'Thống Kê Nhanh';
const ANNUAL_SHEET_NAME = 'Tổng Kết Năm';
const OWNER_EMAIL = 'lwell.contactt@gmail.com';
const TIMEZONE = 'Asia/Ho_Chi_Minh';
const STUDIO_ADDRESS = 'Tầng 2, số 61A, ngõ 5 Hoàng Quốc Việt, phường Nghĩa Đô, Hà Nội';

// Giữ false vì website đang gửi thư xác nhận cho khách qua EmailJS.
const SEND_CLIENT_CONFIRMATION_BY_GAS = false;

const STATUS_OPTIONS = ['Đã đặt', 'Đã hoàn thành', 'Đã hủy', 'Khách dời lịch'];

const HEADERS = [
  'Thời gian gửi',          // A (1)
  'Mã đặt hẹn',             // B (2)
  'Trạng thái',             // C (3)
  'Ngày hẹn (YYYY-MM-DD)',  // D (4)
  'Giờ bắt đầu',            // E (5)
  'Giờ kết thúc',           // F (6)
  'Khung giờ',              // G (7)
  'Gói buổi',               // H (8)
  'Thời lượng (phút)',      // I (9)
  'Họ và tên',              // J (10)
  'SĐT / Zalo',             // K (11)
  'Email',                  // L (12)
  'Năm sinh',               // M (13)
  'Giới tính',              // N (14)
  'Chiều cao / Cân nặng',   // O (15)
  'Đặc thù tư thế',         // P (16)
  'Vùng cơ căng mỏi',       // Q (17)
  'Mức độ căng mỏi',        // R (18)
  'Sàng lọc an toàn',       // S (19)
  'Ghi chú riêng',          // T (20)
  'Giá trị buổi (VNĐ)'      // U (21)
];

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}

/**
 * Menu quản trị nhanh trên thanh công cụ Google Sheets
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🌿 L Well Quản Lý')
    .addItem('✨ Định dạng bảng & Cập nhật Thống Kê Nhanh', 'setupSheetFormat')
    .addSeparator()
    .addItem('🔒 Chốt sổ tháng trước, Lưu trữ & Reset tháng mới', 'closeMonthAndReset')
    .addItem('📅 Chốt sổ THÁNG HIỆN TẠI ngay (thủ công)', 'closeCurrentMonthManual')
    .addSeparator()
    .addItem('⏰ Bật tự động chốt sổ cuối mỗi tháng (1 lần duy nhất)', 'installMonthlyAutoTrigger')
    .addToUi();
}

function inferPackagePrice_(packageName, duration) {
  const text = String(packageName || '');
  const dur = Number(duration || 0);
  if (dur === 120 || text.indexOf('120') > -1 || text.indexOf('1.000.000') > -1) return 1000000;
  if (dur === 90 || text.indexOf('90') > -1 || text.indexOf('800.000') > -1) return 800000;
  if (dur === 60 || text.indexOf('60') > -1 || text.indexOf('600.000') > -1) return 600000;
  return 0;
}

function getOrCreateSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
  } else {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  return sheet;
}

/**
 * Tự động nhận diện dấu phân tách công thức (';' trên bảng Việt Nam, ',' trên bảng Anh/Mỹ)
 */
function detectFormulaSeparator_(sheet) {
  const testCell = sheet.getRange('Z1');
  testCell.setValue('=IF(1=1,1,0)');
  SpreadsheetApp.flush();
  const displayVal = String(testCell.getDisplayValue() || '').trim();
  testCell.clearContent();
  return displayVal === '1' ? ',' : ';';
}

/**
 * =====================================================================
 * 1. ĐỊNH DẠNG BẢNG CHÍNH & DỰNG TAB "Thống Kê Nhanh"
 * =====================================================================
 */
function setupSheetFormat() {
  const ss = getSpreadsheet_();
  const sheet = getOrCreateSheet_();
  applyBookingSheetStyling_(sheet);
  buildQuickStatsSheet_(ss);
  SpreadsheetApp.flush();
}

function applyBookingSheetStyling_(sheet) {
  const maxDataRow = Math.max(500, sheet.getLastRow() + 50);
  const totalCols = HEADERS.length;

  if (sheet.getMaxRows() < maxDataRow) {
    sheet.insertRowsAfter(sheet.getMaxRows(), maxDataRow - sheet.getMaxRows());
  }
  if (sheet.getMaxColumns() < totalCols) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), totalCols - sheet.getMaxColumns());
  }

  sheet.setFrozenRows(1);
  if (sheet.getFilter()) sheet.getFilter().remove();
  sheet.getRange(1, 1, 1, totalCols).createFilter();

  sheet.getRange(1, 1, 1, totalCols)
    .setValues([HEADERS])
    .setBackground('#1F1713')
    .setFontColor('#EFE8DD')
    .setFontFamily('Be Vietnam Pro')
    .setFontSize(10)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setRowHeight(1, 40);

  sheet.getRange(2, 1, maxDataRow - 1, totalCols)
    .setFontFamily('Be Vietnam Pro')
    .setFontSize(10)
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#E5DDD2', SpreadsheetApp.BorderStyle.SOLID);

  [1, 2, 3, 4, 5, 6, 7, 9, 11, 13, 14, 15].forEach(function (colIdx) {
    sheet.getRange(2, colIdx, maxDataRow - 1, 1).setHorizontalAlignment('center');
  });

  sheet.getRange(2, 21, maxDataRow - 1, 1)
    .setHorizontalAlignment('right')
    .setNumberFormat('#,##0"đ"')
    .setFontWeight('bold');

  [8, 10, 12, 16, 17, 18, 19, 20].forEach(function (colIdx) {
    sheet.getRange(2, colIdx, maxDataRow - 1, 1).setWrap(true);
  });

  const columnWidths = {
    1: 155, 2: 140, 3: 145, 4: 130, 5: 95, 6: 95, 7: 115,
    8: 250, 9: 95, 10: 170, 11: 125, 12: 205, 13: 85, 14: 85,
    15: 135, 16: 180, 17: 210, 18: 200, 19: 185, 20: 270, 21: 135
  };
  Object.keys(columnWidths).forEach(function (colKey) {
    sheet.setColumnWidth(Number(colKey), columnWidths[colKey]);
  });

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const existingRows = sheet.getRange(2, 8, lastRow - 1, 14).getValues();
    const priceUpdates = existingRows.map(function (r) {
      const currentVal = r[13];
      if (currentVal !== '' && currentVal !== null && Number(currentVal) > 0) {
        return [Number(currentVal)];
      }
      return [inferPackagePrice_(r[0], r[1])];
    });
    sheet.getRange(2, 21, lastRow - 1, 1).setValues(priceUpdates);
  }

  const statusRange = sheet.getRange(2, 3, maxDataRow - 1, 1);
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(STATUS_OPTIONS, true)
    .setAllowInvalid(false)
    .setHelpText('Chỉ trạng thái "Đã đặt" mới khóa giờ trên web.')
    .build();
  statusRange.setDataValidation(statusRule);
  statusRange.setFontWeight('bold');

  const fullRowRange = sheet.getRange(2, 1, maxDataRow - 1, totalCols);
  const ruleCancelled = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$C2="Đã hủy"')
    .setBackground('#FADBD8').setFontColor('#7F8C8D').setStrikethrough(true)
    .setRanges([fullRowRange]).build();
  const ruleCompleted = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$C2="Đã hoàn thành"')
    .setBackground('#D5F5E3').setFontColor('#1F1713').setStrikethrough(false)
    .setRanges([fullRowRange]).build();
  const ruleRescheduled = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$C2="Khách dời lịch"')
    .setBackground('#FCF3CF').setFontColor('#4A3B32').setStrikethrough(false)
    .setRanges([fullRowRange]).build();
  const ruleBooked = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$C2="Đã đặt"')
    .setBackground('#FFFFFF').setFontColor('#1F1713').setStrikethrough(false)
    .setRanges([fullRowRange]).build();

  sheet.setConditionalFormatRules([ruleCancelled, ruleCompleted, ruleRescheduled, ruleBooked]);
}

function buildQuickStatsSheet_(ss) {
  let stats = ss.getSheetByName(STATS_SHEET_NAME);
  if (!stats) stats = ss.insertSheet(STATS_SHEET_NAME);
  stats.clear();
  stats.setHiddenGridlines(true);

  const sep = detectFormulaSeparator_(stats);
  const S = "'" + SHEET_NAME + "'";

  stats.getRange('B2:E2').merge()
    .setValue('L WELL — BẢNG THỐNG KÊ NHANH LỊCH HẸN & DOANH THU')
    .setBackground('#1F1713').setFontColor('#EFE8DD')
    .setFontFamily('Be Vietnam Pro').setFontSize(13).setFontWeight('bold')
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  stats.setRowHeight(2, 46);

  stats.getRange('B3:E3').merge()
    .setValue('Tự động tổng hợp trực tiếp từ trang ' + SHEET_NAME + ' · Chỉ trạng thái "Đã đặt" mới khóa giờ trên website.')
    .setBackground('#EFE8DD').setFontColor('#4A3B32')
    .setFontFamily('Be Vietnam Pro').setFontSize(10).setFontStyle('italic').setVerticalAlignment('middle');
  stats.setRowHeight(3, 28);

  stats.getRange('B5:E5').merge()
    .setValue('1. TỔNG QUAN LỊCH HẸN & DOANH THU (THÁNG HIỆN TẠI)')
    .setBackground('#9E6236').setFontColor('#EFE8DD')
    .setFontFamily('Be Vietnam Pro').setFontSize(10).setFontWeight('bold').setVerticalAlignment('middle');
  stats.setRowHeight(5, 32);

  stats.getRange('B6:E6')
    .setValues([['Chỉ số theo dõi', 'Số lượng / Giá trị', 'Ghi chú quản lý', 'Tác động lên web']])
    .setBackground('#DFD2C0').setFontColor('#1F1713').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  stats.setRowHeight(6, 30);

  const overviewRows = [
    ['Lịch "Đã đặt" (sắp tới)', '=COUNTIF(' + S + '!C2:C' + sep + '"Đã đặt")', 'Khách đang giữ khung giờ hẹn', 'Đang khóa giờ trên web'],
    ['Lịch "Đã đặt" trong HÔM NAY', '=COUNTIFS(' + S + '!C2:C' + sep + '"Đã đặt"' + sep + S + '!D2:D' + sep + 'TEXT(TODAY()' + sep + '"yyyy-mm-dd"))+COUNTIFS(' + S + '!C2:C' + sep + '"Đã đặt"' + sep + S + '!D2:D' + sep + 'TODAY())', 'Số ca cần chuẩn bị phòng hôm nay', 'Đang khóa giờ hôm nay'],
    ['Tổng buổi "Đã hoàn thành"', '=COUNTIF(' + S + '!C2:C' + sep + '"Đã hoàn thành")', 'Các buổi phục hồi đã xong (tô xanh)', 'Không còn khóa giờ'],
    ['Số lịch "Khách dời lịch"', '=COUNTIF(' + S + '!C2:C' + sep + '"Khách dời lịch")', 'Cần xếp lại khung giờ mới (tô vàng)', 'Tự động mở trống giờ cũ'],
    ['Số buổi "Đã hủy"', '=COUNTIF(' + S + '!C2:C' + sep + '"Đã hủy")', 'Lưu lịch sử gạch ngang (tô đỏ nhạt)', 'Tự động mở trống giờ'],
    ['Tổng doanh thu DỰ KIẾN (Đã đặt + Đã hoàn thành)', '=SUMIF(' + S + '!C2:C' + sep + '"Đã đặt"' + sep + S + '!U2:U)+SUMIF(' + S + '!C2:C' + sep + '"Đã hoàn thành"' + sep + S + '!U2:U)', 'Cộng theo giá gói 600k / 800k / 1.000k', 'Tự cập nhật khi đổi trạng thái'],
    ['Doanh thu THỰC THU (Đã hoàn thành)', '=SUMIF(' + S + '!C2:C' + sep + '"Đã hoàn thành"' + sep + S + '!U2:U)', 'Tính trên các buổi đã hoàn tất', '—'],
    ['Doanh thu SẮP TỚI (Đã đặt)', '=SUMIF(' + S + '!C2:C' + sep + '"Đã đặt"' + sep + S + '!U2:U)', 'Tính trên các lịch sắp diễn ra', '—']
  ];

  stats.getRange(7, 2, overviewRows.length, 4)
    .setValues(overviewRows)
    .setFontFamily('Be Vietnam Pro').setFontSize(10).setVerticalAlignment('middle')
    .setBackground('#FFFFFF')
    .setBorder(true, true, true, true, true, true, '#DFD2C0', SpreadsheetApp.BorderStyle.SOLID);

  for (let r = 7; r < 7 + overviewRows.length; r++) stats.setRowHeight(r, 32);
  stats.getRange('B7:B14').setWrap(true);
  stats.getRange('C7:C11').setHorizontalAlignment('center').setFontWeight('bold').setNumberFormat('#,##0" buổi"');
  stats.getRange('C12:C14').setHorizontalAlignment('right').setFontWeight('bold').setNumberFormat('#,##0"đ"');
  stats.getRange('B12:E12').setBackground('#F7F2EA').setFontWeight('bold');
  stats.getRange('B9:E9').setBackground('#EAFAF1');
  stats.getRange('B10:E10').setBackground('#FEF9E7');
  stats.getRange('B11:E11').setBackground('#FDEDEC');

  stats.getRange('B16:E16').merge()
    .setValue('2. PHÂN TÍCH THEO GÓI BUỔI (TÍNH TRÊN LỊCH ĐÃ ĐẶT & ĐÃ HOÀN THÀNH)')
    .setBackground('#9E6236').setFontColor('#EFE8DD')
    .setFontFamily('Be Vietnam Pro').setFontSize(10).setFontWeight('bold').setVerticalAlignment('middle');
  stats.setRowHeight(16, 32);

  stats.getRange('B17:E17')
    .setValues([['Gói trải nghiệm', 'Đơn giá', 'Tổng số buổi', 'Doanh thu gói']])
    .setBackground('#DFD2C0').setFontColor('#1F1713').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  stats.setRowHeight(17, 30);

  const packageRows = [
    ['Phục Hồi Trọng Tâm — 60 phút', 600000, '=COUNTIFS(' + S + '!C2:C' + sep + '"Đã đặt"' + sep + S + '!I2:I' + sep + '60)+COUNTIFS(' + S + '!C2:C' + sep + '"Đã hoàn thành"' + sep + S + '!I2:I' + sep + '60)', '=C18*D18'],
    ['Tái Tạo Sâu Toàn Diện — 90 phút', 800000, '=COUNTIFS(' + S + '!C2:C' + sep + '"Đã đặt"' + sep + S + '!I2:I' + sep + '90)+COUNTIFS(' + S + '!C2:C' + sep + '"Đã hoàn thành"' + sep + S + '!I2:I' + sep + '90)', '=C19*D19'],
    ['Trị Liệu Chuyên Sâu & Mở Khớp — 120 phút', 1000000, '=COUNTIFS(' + S + '!C2:C' + sep + '"Đã đặt"' + sep + S + '!I2:I' + sep + '120)+COUNTIFS(' + S + '!C2:C' + sep + '"Đã hoàn thành"' + sep + S + '!I2:I' + sep + '120)', '=C20*D20'],
    ['TỔNG CỘNG CÁC GÓI', '', '=SUM(D18:D20)', '=SUM(E18:E20)']
  ];

  stats.getRange(18, 2, packageRows.length, 4)
    .setValues(packageRows)
    .setFontFamily('Be Vietnam Pro').setFontSize(10).setVerticalAlignment('middle')
    .setBackground('#FFFFFF')
    .setBorder(true, true, true, true, true, true, '#DFD2C0', SpreadsheetApp.BorderStyle.SOLID);

  for (let r = 18; r <= 21; r++) stats.setRowHeight(r, 32);
  stats.getRange('B18:B21').setWrap(true);
  stats.getRange('C18:C20').setHorizontalAlignment('right').setNumberFormat('#,##0"đ"');
  stats.getRange('D18:D21').setHorizontalAlignment('center').setFontWeight('bold').setNumberFormat('#,##0" buổi"');
  stats.getRange('E18:E21').setHorizontalAlignment('right').setFontWeight('bold').setNumberFormat('#,##0"đ"');
  stats.getRange('B21:E21').setBackground('#EFE8DD').setFontWeight('bold');

  stats.getRange('B23:E23').merge()
    .setValue('Mẹo quản lý: Cuối mỗi tháng hệ thống tự động chốt sổ lưu vào tab LuuTru_MM_YYYY (có khóa bảo vệ), ghi cố định doanh thu sang tab "Tổng Kết Năm" và reset LichDat_LWell cho tháng mới.')
    .setBackground('#F7F2EA').setFontColor('#4A3B32').setFontFamily('Be Vietnam Pro')
    .setFontSize(9.5).setWrap(true).setVerticalAlignment('middle')
    .setBorder(true, true, true, true, false, false, '#9E6236', SpreadsheetApp.BorderStyle.SOLID);
  stats.setRowHeight(23, 46);

  stats.setColumnWidth(1, 28);
  stats.setColumnWidth(2, 395);
  stats.setColumnWidth(3, 185);
  stats.setColumnWidth(4, 250);
  stats.setColumnWidth(5, 225);
}

/**
 * =====================================================================
 * 2. TỰ ĐỘNG CHỐT SỔ CUỐI THÁNG, KHÓA LƯU TRỮ & RESET THÁNG MỚI
 * =====================================================================
 */

/**
 * Chạy 1 lần duy nhất để bật lịch tự động chốt sổ lúc 00:05 ngày mùng 1 hàng tháng
 */
function installMonthlyAutoTrigger() {
  const existing = ScriptApp.getProjectTriggers();
  existing.forEach(function (t) {
    if (t.getHandlerFunction() === 'closeMonthAndReset') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('closeMonthAndReset')
    .timeBased()
    .onMonthDay(1)
    .atHour(0)
    .nearMinute(5)
    .inTimezone(TIMEZONE)
    .create();

  try {
    SpreadsheetApp.getUi().alert(
      'Đã bật tự động chốt sổ cuối tháng!\n\n' +
      'Vào 00:05 ngày mùng 1 mỗi tháng (giờ Việt Nam), hệ thống sẽ tự động:\n' +
      '1. Lưu toàn bộ dữ liệu tháng vừa qua sang tab LuuTru_MM_YYYY và KHÓA bảo vệ.\n' +
      '2. Ghi cố định doanh thu & số buổi vào tab "Tổng Kết Năm" (cập nhật biểu đồ).\n' +
      '3. Reset bảng LichDat_LWell sạch sẽ cho tháng mới (vẫn giữ nguyên lịch khách đặt trước cho tháng mới).'
    );
  } catch (_) {
    Logger.log('Đã bật trigger tự động closeMonthAndReset vào 00:05 ngày 1 hàng tháng.');
  }
}

/**
 * Hàm chạy tự động vào ngày 1 tháng mới -> chốt sổ THÁNG VỪA KẾT THÚC
 */
function closeMonthAndReset() {
  const now = new Date();
  const closingDate = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  closeSpecificMonth_(closingDate.getFullYear(), closingDate.getMonth() + 1);
}

/**
 * Chốt sổ thủ công ngay cho THÁNG HIỆN TẠI (chạy từ menu nếu cần chốt sớm)
 */
function closeCurrentMonthManual() {
  const ui = SpreadsheetApp.getUi();
  const now = new Date();
  const y = now.getFullYear();
  const m = now.getMonth() + 1;
  const resp = ui.alert(
    'Xác nhận chốt sổ Tháng ' + ('0' + m).slice(-2) + '/' + y,
    'Thao tác này sẽ:\n' +
    '• Lưu trữ & KHÓA toàn bộ dữ liệu Tháng ' + ('0' + m).slice(-2) + '/' + y + ' vào tab LuuTru_' + ('0' + m).slice(-2) + '_' + y + '\n' +
    '• Chốt cứng số liệu tháng vào "Tổng Kết Năm"\n' +
    '• Xóa các dòng tháng này khỏi LichDat_LWell (giữ lại lịch tháng sau)\n\n' +
    'Bạn có chắc chắn muốn thực hiện ngay bây giờ?',
    ui.ButtonSet.YES_NO
  );
  if (resp === ui.Button.YES) {
    closeSpecificMonth_(y, m);
    ui.alert('Đã chốt sổ, khóa lưu trữ và reset bảng cho tháng mới thành công!');
  }
}

/**
 * Thực thi quy trình chốt sổ chuẩn cho tháng (targetYear, targetMonth 1..12)
 */
function closeSpecificMonth_(targetYear, targetMonth) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    const ss = getSpreadsheet_();
    const sheet = getOrCreateSheet_();
    const mm = ('0' + targetMonth).slice(-2);
    const targetPrefix = targetYear + '-' + mm; // VD: "2026-12"

    // Tính tháng mới kế tiếp (để giữ lại các lịch khách đã đặt trước cho tháng mới)
    const nextMonthDate = new Date(targetYear, targetMonth, 1);
    const nextYear = nextMonthDate.getFullYear();
    const nextMonth = nextMonthDate.getMonth() + 1;
    const nextMonthStartIso = nextYear + '-' + ('0' + nextMonth).slice(-2) + '-01';

    const lastRow = sheet.getLastRow();
    const closingRows = [];
    const futureRows = [];

    if (lastRow > 1) {
      const allValues = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
      allValues.forEach(function (row) {
        const hasAnyData = row.some(function (c) { return String(c || '').trim() !== ''; });
        if (!hasAnyData) return;

        // Đảm bảo có giá trị buổi ở cột U
        if (!row[20] || Number(row[20]) === 0) {
          row[20] = inferPackagePrice_(row[7], row[8]);
        }

        const dateIso = normalizeDateCell_(row[3]);
        // Nếu ngày hẹn thuộc tháng mới trở đi -> giữ lại trong LichDat_LWell
        if (dateIso && dateIso >= nextMonthStartIso) {
          futureRows.push(row);
        } else {
          closingRows.push(row);
        }
      });
    }

    // 1. Tính tổng hợp chính xác cho tháng chốt sổ
    let totalBookings = closingRows.length;
    let completedCount = 0;
    let bookedCount = 0;
    let cancelRescheduleCount = 0;
    let pkg60Count = 0;
    let pkg90Count = 0;
    let pkg120Count = 0;
    let actualRevenue = 0;
    let expectedRevenue = 0;

    closingRows.forEach(function (r) {
      const st = String(r[2] || '').trim();
      const dur = Number(r[8] || 0);
      const price = Number(r[20] || inferPackagePrice_(r[7], dur));

      if (st === 'Đã hoàn thành') {
        completedCount++;
        actualRevenue += price;
        expectedRevenue += price;
      } else if (st === 'Đã đặt') {
        bookedCount++;
        expectedRevenue += price;
      } else if (st === 'Đã hủy' || st === 'Khách dời lịch') {
        cancelRescheduleCount++;
      }

      if (st === 'Đã hoàn thành' || st === 'Đã đặt') {
        if (dur === 60) pkg60Count++;
        else if (dur === 90) pkg90Count++;
        else if (dur === 120) pkg120Count++;
      }
    });

    // 2. Tạo tab lưu trữ "LuuTru_MM_YYYY", ghi toàn bộ nội dung & KHÓA BẢO VỆ
    let archiveName = 'LuuTru_' + mm + '_' + targetYear;
    if (ss.getSheetByName(archiveName)) {
      archiveName = archiveName + '_' + Utilities.formatDate(new Date(), TIMEZONE, 'ddHHmm');
    }
    const archiveSheet = ss.insertSheet(archiveName);
    archiveSheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);

    if (closingRows.length > 0) {
      // Đảm bảo chuỗi ngày/giờ/SĐT không bị đổi format khi lưu
      const safeRows = closingRows.map(function (r) {
        const copy = r.slice();
        copy[3] = "'" + normalizeDateCell_(copy[3]);
        copy[4] = "'" + normalizeTimeCell_(copy[4]);
        copy[5] = "'" + normalizeTimeCell_(copy[5]);
        copy[10] = "'" + String(copy[10] || '').replace(/^'/, '');
        return copy;
      });
      archiveSheet.getRange(2, 1, safeRows.length, HEADERS.length).setValues(safeRows);
    }

    // Dòng tổng kết ngay cuối tab lưu trữ
    const summaryRowIdx = closingRows.length + 3;
    archiveSheet.getRange(summaryRowIdx, 1, 1, 10).merge()
      .setValue('TỔNG KẾT THÁNG ' + mm + '/' + targetYear + ' — Tổng lịch: ' + totalBookings +
        ' | Hoàn thành: ' + completedCount + ' | Hủy/Dời: ' + cancelRescheduleCount +
        ' | Gói 60/90/120p: ' + pkg60Count + '/' + pkg90Count + '/' + pkg120Count)
      .setBackground('#DFD2C0').setFontColor('#1F1713').setFontWeight('bold');
    archiveSheet.getRange(summaryRowIdx, 20)
      .setValue('Thực thu / Dự kiến:')
      .setBackground('#DFD2C0').setFontWeight('bold').setHorizontalAlignment('right');
    archiveSheet.getRange(summaryRowIdx, 21)
      .setValue(actualRevenue)
      .setBackground('#DFD2C0').setFontWeight('bold').setNumberFormat('#,##0"đ"');

    // Định dạng đẹp giống bảng chính
    applyArchiveStyling_(archiveSheet, Math.max(closingRows.length + 3, 10));

    // KHÓA BẢO VỆ toàn bộ tab lưu trữ (chỉ chủ sở hữu mới sửa được)
    const protection = archiveSheet.protect();
    protection.setDescription('Dữ liệu lưu trữ cố định Tháng ' + mm + '/' + targetYear + ' — Đã khóa tự động');
    const me = Session.getEffectiveUser();
    protection.addEditor(me);
    protection.removeEditors(protection.getEditors().filter(function (u) {
      return u.getEmail() !== me.getEmail();
    }));
    if (protection.canDomainEdit()) protection.setDomainEdit(false);

    // 3. Chốt cứng số liệu tháng vừa đóng vào tab "Tổng Kết Năm" & khóa dòng đó
    const annualSheet = ss.getSheetByName(ANNUAL_SHEET_NAME);
    if (annualSheet) {
      const sep = detectFormulaSeparator_(annualSheet);
      const monthRowIdx = 8 + targetMonth; // Tháng 01 = dòng 9 ... Tháng 12 = dòng 20

      // Ghi giá trị TĨNH (đã chốt cứng) để khi reset LichDat_LWell dữ liệu vẫn còn mãi
      annualSheet.getRange(monthRowIdx, 3, 1, 9).setValues([[
        totalBookings,
        completedCount,
        bookedCount,
        cancelRescheduleCount,
        pkg60Count,
        pkg90Count,
        pkg120Count,
        actualRevenue,
        expectedRevenue
      ]]);
      annualSheet.getRange(monthRowIdx, 12).setValue('=IF(C' + monthRowIdx + '=0' + sep + '0' + sep + 'D' + monthRowIdx + '/C' + monthRowIdx + ')');
      annualSheet.getRange(monthRowIdx, 13).setValue('Đã chốt & khóa');
      annualSheet.getRange(monthRowIdx, 14).setValue(archiveName);

      // Bảo vệ dòng đã chốt trên Tổng Kết Năm
      const rowProt = annualSheet.getRange(monthRowIdx, 2, 1, 13).protect();
      rowProt.setDescription('Số liệu đã chốt Tháng ' + mm + '/' + targetYear);
      rowProt.addEditor(me);
      rowProt.removeEditors(rowProt.getEditors().filter(function (u) {
        return u.getEmail() !== me.getEmail();
      }));

      // Nếu vừa chốt Tháng 12 -> lưu trữ cả năm cũ & mở bảng Tổng Kết Năm mới cho năm mới
      if (targetMonth === 12) {
        archiveAnnualSheetAndStartNewYear_(ss, annualSheet, targetYear, nextYear, sep);
      } else {
        // Kích hoạt công thức chạy trực tiếp cho tháng mới trên tab Tổng Kết Năm
        setLiveFormulasForMonthRow_(annualSheet, nextYear, nextMonth, sep);
      }
    }

    // 4. RESET bảng LichDat_LWell cho tháng mới (giữ nguyên các lịch khách đặt trước cho tháng mới)
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, HEADERS.length).clearContent();
    }
    if (futureRows.length > 0) {
      const safeFuture = futureRows.map(function (r) {
        const copy = r.slice();
        copy[3] = "'" + normalizeDateCell_(copy[3]);
        copy[4] = "'" + normalizeTimeCell_(copy[4]);
        copy[5] = "'" + normalizeTimeCell_(copy[5]);
        copy[10] = "'" + String(copy[10] || '').replace(/^'/, '');
        return copy;
      });
      sheet.getRange(2, 1, safeFuture.length, HEADERS.length).setValues(safeFuture);
    }
    applyBookingSheetStyling_(sheet);

    // 5. Gửi email báo cáo tổng kết cuối tháng cho chủ phòng
    const reportSubject = '[L Well] Đã chốt sổ & lưu trữ Tháng ' + mm + '/' + targetYear + ' — Thực thu ' + actualRevenue.toLocaleString('vi-VN') + 'đ';
    const reportBody = [
      'L WELL — BÁO CÁO CHỐT SỔ CUỐI THÁNG ' + mm + '/' + targetYear,
      '================================================',
      'Hệ thống đã tự động hoàn tất quy trình chốt sổ, khóa lưu trữ và reset bảng cho Tháng ' + ('0' + nextMonth).slice(-2) + '/' + nextYear + ':',
      '',
      '• Tổng số lịch đặt     : ' + totalBookings + ' lịch',
      '• Buổi đã hoàn thành   : ' + completedCount + ' buổi',
      '• Lịch còn đang đặt    : ' + bookedCount + ' lịch',
      '• Hủy / Dời lịch       : ' + cancelRescheduleCount + ' lịch',
      '• Phân bổ gói 60/90/120p: ' + pkg60Count + ' / ' + pkg90Count + ' / ' + pkg120Count + ' buổi',
      '• Doanh thu THỰC THU   : ' + actualRevenue.toLocaleString('vi-VN') + 'đ',
      '• Doanh thu DỰ KIẾN    : ' + expectedRevenue.toLocaleString('vi-VN') + 'đ',
      '',
      '• Tab lưu trữ đã khóa  : ' + archiveName,
      '• Lịch đặt trước tháng mới được giữ nguyên: ' + futureRows.length + ' lịch',
      '================================================',
      'Xem tổng kết & biểu đồ so sánh 12 tháng tại tab "' + ANNUAL_SHEET_NAME + '".'
    ].join('\n');

    MailApp.sendEmail({
      to: OWNER_EMAIL,
      subject: reportSubject,
      body: reportBody,
      name: 'L Well Monthly Report'
    });

    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Gắn công thức tự cập nhật trực tiếp từ LichDat_LWell cho dòng tháng đang mở
 */
function setLiveFormulasForMonthRow_(annualSheet, year, month, sep) {
  const rowIdx = 8 + month;
  const mm = ('0' + month).slice(-2);
  const ym = year + '-' + mm + '*';
  const S = "'" + SHEET_NAME + "'";

  annualSheet.getRange(rowIdx, 3, 1, 12).setValues([[
    '=COUNTIF(' + S + '!$D$2:$D' + sep + '"' + ym + '")',
    '=COUNTIFS(' + S + '!$C$2:$C' + sep + '"Đã hoàn thành"' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")',
    '=COUNTIFS(' + S + '!$C$2:$C' + sep + '"Đã đặt"' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")',
    '=COUNTIFS(' + S + '!$C$2:$C' + sep + '"Đã hủy"' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")+COUNTIFS(' + S + '!$C$2:$C' + sep + '"Khách dời lịch"' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")',
    '=COUNTIFS(' + S + '!$C$2:$C' + sep + '"Đã đặt"' + sep + S + '!$I$2:$I' + sep + '60' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")+COUNTIFS(' + S + '!$C$2:$C' + sep + '"Đã hoàn thành"' + sep + S + '!$I$2:$I' + sep + '60' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")',
    '=COUNTIFS(' + S + '!$C$2:$C' + sep + '"Đã đặt"' + sep + S + '!$I$2:$I' + sep + '90' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")+COUNTIFS(' + S + '!$C$2:$C' + sep + '"Đã hoàn thành"' + sep + S + '!$I$2:$I' + sep + '90' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")',
    '=COUNTIFS(' + S + '!$C$2:$C' + sep + '"Đã đặt"' + sep + S + '!$I$2:$I' + sep + '120' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")+COUNTIFS(' + S + '!$C$2:$C' + sep + '"Đã hoàn thành"' + sep + S + '!$I$2:$I' + sep + '120' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")',
    '=SUMIFS(' + S + '!$U$2:$U' + sep + S + '!$C$2:$C' + sep + '"Đã hoàn thành"' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")',
    '=SUMIFS(' + S + '!$U$2:$U' + sep + S + '!$C$2:$C' + sep + '"Đã đặt"' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")+SUMIFS(' + S + '!$U$2:$U' + sep + S + '!$C$2:$C' + sep + '"Đã hoàn thành"' + sep + S + '!$D$2:$D' + sep + '"' + ym + '")',
    '=IF(C' + rowIdx + '=0' + sep + '0' + sep + 'D' + rowIdx + '/C' + rowIdx + ')',
    'Đang mở',
    SHEET_NAME + ' (đang chạy)'
  ]]);
}

/**
 * Cuối năm (sau khi chốt Tháng 12): lưu bản sao "TongKetNam_YYYY" đã khóa và reset "Tổng Kết Năm" cho năm mới
 */
function archiveAnnualSheetAndStartNewYear_(ss, annualSheet, closingYear, newYear, sep) {
  const yearlyCopy = annualSheet.copyTo(ss);
  let copyName = 'TongKetNam_' + closingYear;
  if (ss.getSheetByName(copyName)) {
    copyName = copyName + '_' + Utilities.formatDate(new Date(), TIMEZONE, 'ddHHmm');
  }
  yearlyCopy.setName(copyName);

  // Khóa bảo vệ báo cáo tổng kết năm cũ
  const p = yearlyCopy.protect();
  p.setDescription('Báo cáo Tổng Kết Năm ' + closingYear + ' — Đã khóa cố định');
  const me = Session.getEffectiveUser();
  p.addEditor(me);
  p.removeEditors(p.getEditors().filter(function (u) { return u.getEmail() !== me.getEmail(); }));

  // Gỡ khóa các dòng cũ trên tab "Tổng Kết Năm" để bắt đầu năm mới
  annualSheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (pr) {
    pr.remove();
  });

  annualSheet.getRange('B2').setValue('L WELL — TỔNG KẾT DOANH THU CUỐI THÁNG & BÁO CÁO NĂM ' + newYear);
  annualSheet.getRange('B21').setValue('TỔNG NĂM ' + newYear);
  annualSheet.getRange('N21').setValue('Báo cáo năm ' + newYear);

  // Reset 12 tháng về 0, gắn công thức trực tiếp cho Tháng 01 năm mới
  for (let m = 1; m <= 12; m++) {
    const r = 8 + m;
    if (m === 1) {
      setLiveFormulasForMonthRow_(annualSheet, newYear, 1, sep);
    } else {
      annualSheet.getRange(r, 3, 1, 12).setValues([[
        0, 0, 0, 0, 0, 0, 0, 0, 0,
        '=IF(C' + r + '=0' + sep + '0' + sep + 'D' + r + '/C' + r + ')',
        'Chưa đến',
        '—'
      ]]);
    }
  }
}

function applyArchiveStyling_(sheet, rowCount) {
  const totalCols = HEADERS.length;
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, totalCols)
    .setBackground('#1F1713').setFontColor('#EFE8DD')
    .setFontFamily('Be Vietnam Pro').setFontSize(10).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sheet.setRowHeight(1, 38);

  if (rowCount > 1) {
    sheet.getRange(2, 1, rowCount - 1, totalCols)
      .setFontFamily('Be Vietnam Pro').setFontSize(10).setVerticalAlignment('middle')
      .setBorder(true, true, true, true, true, true, '#E5DDD2', SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(2, 21, rowCount - 1, 1).setNumberFormat('#,##0"đ"').setHorizontalAlignment('right');
  }
}

/**
 * =====================================================================
 * 3. ĐỒNG BỘ 2 CHIỀU VỚI WEBSITE (doGet & doPost) — GIỮ NGUYÊN CẤU TRÚC
 * =====================================================================
 */
function normalizeDateCell_(value) {
  if (!value) return '';
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, TIMEZONE, 'yyyy-MM-dd');
  }
  return String(value).replace(/^'/, '').trim().slice(0, 10);
}

function normalizeTimeCell_(value) {
  if (!value) return '';
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, TIMEZONE, 'HH:mm');
  }
  const match = String(value).replace(/^'/, '').trim().match(/(\d{1,2}):(\d{2})/);
  return match ? ('0' + match[1]).slice(-2) + ':' + match[2] : '';
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const sheet = getOrCreateSheet_();
    const targetDate = (e && e.parameter && e.parameter.date) ? String(e.parameter.date).trim() : '';
    const lastRow = sheet.getLastRow();
    const bookedSlots = [];

    if (lastRow > 1) {
      const rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
      rows.forEach(function (row) {
        const status = String(row[2] || '').trim();
        const rowDate = normalizeDateCell_(row[3]);
        const start = normalizeTimeCell_(row[4]);
        const end = normalizeTimeCell_(row[5]);

        if (status === 'Đã đặt' && start && end) {
          if (!targetDate || rowDate === targetDate) {
            bookedSlots.push({ date: rowDate, start: start, end: end, label: 'Đã đặt' });
          }
        }
      });
    }

    return jsonResponse_({ status: 'ok', date: targetDate, bookedSlots: bookedSlots });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(rawBody);
    const sheet = getOrCreateSheet_();

    const submittedAt = Utilities.formatDate(new Date(), TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
    const status = data.status || 'Đã đặt';
    const price = inferPackagePrice_(data.packageName, data.duration);

    sheet.appendRow([
      submittedAt,
      data.bookingCode || '',
      status,
      "'" + (data.dateIso || ''),
      "'" + (data.startTime || ''),
      "'" + (data.endTime || ''),
      data.timeRange || ((data.startTime || '') + ' – ' + (data.endTime || '')),
      data.packageName || '',
      Number(data.duration || 0) || '',
      data.fullName || '',
      "'" + (data.phone || ''),
      data.email || '',
      data.birthYear || '',
      data.gender || '',
      data.bodyMetrics || '',
      data.postureHabit || '',
      data.areas || '',
      data.tension || '',
      data.safetyCheck || '',
      data.notes || '',
      price
    ]);

    const newRowIdx = sheet.getLastRow();
    sheet.getRange(newRowIdx, 21).setNumberFormat('#,##0"đ"').setFontWeight('bold');
    sheet.getRange(newRowIdx, 3).setFontWeight('bold');

    const ownerSubject =
      '[L Well] Lịch hẹn mới ' + (data.bookingCode || '') + ' — ' +
      (data.fullName || 'Khách hàng') + ' (' + (data.dateIso || '') + ' · ' + (data.timeRange || '') + ')';

    const ownerBody = [
      'L WELL — THÔNG BÁO LỊCH ĐẶT PHÒNG RIÊNG 1–1 MỚI',
      '================================================',
      '• Thời gian đặt : ' + submittedAt,
      '• Mã đặt hẹn    : ' + (data.bookingCode || ''),
      '• Trạng thái    : ' + status,
      '• Giá trị buổi  : ' + (price ? price.toLocaleString('vi-VN') + 'đ' : 'Theo gói'),
      '',
      'THÔNG TIN KHÁCH HÀNG & LỊCH HẸN:',
      '• Họ và tên     : ' + (data.fullName || ''),
      '• SĐT / Zalo    : ' + (data.phone || ''),
      '• Email         : ' + (data.email || 'Không cung cấp'),
      '• Gói buổi      : ' + (data.packageName || ''),
      '• Ngày hẹn      : ' + (data.dateFormatted || data.dateIso || ''),
      '• Khung giờ     : ' + (data.timeRange || '') + ' (' + (data.duration || '') + ' phút)',
      '',
      'KHẢO SÁT THỂ TRẠNG TRƯỚC BUỔI HẸN:',
      '• Năm sinh / Giới tính : ' + (data.birthYear || '') + ' / ' + (data.gender || ''),
      '• Chiều cao / Cân nặng : ' + (data.bodyMetrics || ''),
      '• Đặc thù tư thế       : ' + (data.postureHabit || ''),
      '• Vùng cơ căng mỏi     : ' + (data.areas || ''),
      '• Mức độ căng mỏi      : ' + (data.tension || ''),
      '• Sàng lọc an toàn     : ' + (data.safetyCheck || ''),
      '• Ghi chú riêng        : ' + (data.notes || ''),
      '================================================',
      'Mẹo quản trị: Đổi cột Trạng thái (cột C) sang "Đã hoàn thành", "Đã hủy" hoặc "Khách dời lịch" ngay trên Google Sheets.'
    ].join('\n');

    MailApp.sendEmail({
      to: OWNER_EMAIL,
      subject: ownerSubject,
      body: ownerBody,
      name: 'L Well Booking System'
    });

    if (SEND_CLIENT_CONFIRMATION_BY_GAS && data.email && String(data.email).indexOf('@') > -1) {
      MailApp.sendEmail({
        to: String(data.email).trim(),
        subject: '[L Well] Xác nhận lịch hẹn 1–1 (' + (data.bookingCode || '') + ')',
        body: data.fullSummary || ownerBody,
        name: 'L Well — Giãn Cơ & Phục Hồi 1–1'
      });
    }

    return jsonResponse_({ status: 'ok', bookingCode: data.bookingCode || '' });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.message });
  } finally {
    lock.releaseLock();
  }
}
