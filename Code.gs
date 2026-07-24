function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Hệ Thống Quản Lý Kho Dăm - Hòa Nhơn')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function kiemTraVaTaoTieuDeSheets() {
  var cache = CacheService.getScriptCache();
  if (cache.get('sheets_ready_v4') === '1') return;

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetGD = ss.getSheetByName("DATA_GIAODICH") || ss.insertSheet("DATA_GIAODICH");
  if (sheetGD.getLastRow() === 0) {
    sheetGD.appendRow(["Mã phiếu", "Thời gian", "Loại", "Hình thức N/X", "Đợt vét bãi", "Kho xuất", "Kho nhập", "Khối lượng ướt (MT)", "Độ khô", "Tỷ lệ tiêu hao", "Khối lượng khô (BDMT)", "Trạng thái", "Mã phiếu gốc", "Diễn giải độ khô"]);
    sheetGD.getRange(1, 1, 1, 14).setFontWeight("bold").setBackground("#006b5a").setFontColor("#ffffff");
  } else if (sheetGD.getLastColumn() < 14) {
    sheetGD.getRange(1, 14).setValue("Diễn giải độ khô").setFontWeight("bold").setBackground("#006b5a").setFontColor("#ffffff");
  }

  var sheetCfg = ss.getSheetByName("SYS_CAUHINH") || ss.insertSheet("SYS_CAUHINH");
  if (sheetCfg.getLastRow() === 0) {
    sheetCfg.appendRow(["Loại cấu hình", "Kỳ Vét Bãi", "Khoảng Thời Gian", "Mức Tiêu Hao"]);
    sheetCfg.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#0056b3").setFontColor("#ffffff");
  }

  var sheetDK = ss.getSheetByName("Nhapdokho") || ss.insertSheet("Nhapdokho");
  if (sheetDK.getLastRow() === 0) {
    sheetDK.appendRow(["Ngày nhập", "Hình thức", "Độ Khô", "Độ Ấm"]);
    sheetDK.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#d9822b").setFontColor("#ffffff");
  }

  var sheetDM = ss.getSheetByName("SYS_DANHMUCKHO") || ss.insertSheet("SYS_DANHMUCKHO");
  if (sheetDM.getLastRow() === 0) {
    sheetDM.appendRow(["Mã kho", "Tên Nhà Máy", "Tên Kho Hàng", "Ngày Khởi Tạo", "Trạng thái"]);
    sheetDM.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#20c997").setFontColor("#ffffff");
  }

  cache.put('sheets_ready_v4', '1', 21600);
}

function taiDanhSachKyVetBaiCache() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetCfg = ss.getSheetByName("SYS_CAUHINH");
  var arrKy = [];
  if (!sheetCfg || sheetCfg.getLastRow() <= 1) return arrKy;
  var data = sheetCfg.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    var loaiCfg = String(data[i][0]).trim().toLowerCase();
    if (loaiCfg === "thông số kho" || loaiCfg === "thong so kho") {
      var tenKy = String(data[i][1]).trim();
      var rawTimeStr = String(data[i][2]);
      var parts = rawTimeStr.split(" - ");
      var tieuHaoVal = 0.0315;
      var m = String(data[i][3]).match(/[\d.]+/);
      if (m) tieuHaoVal = parseFloat(m[0]) / 100;

      if (parts.length === 2) {
        var tuStr = parts[0].replace("Từ:", "").replace("Từ", "").trim();
        var denStr = parts[1].replace("Đến:", "").replace("Đến", "").trim();
        var tuTime = new Date(tuStr).setHours(0,0,0,0);
        var denTime = new Date(denStr).setHours(23,59,59,999);

        if (!isNaN(tuTime) && !isNaN(denTime)) {
          arrKy.push({ tenKy: tenKy, tu: tuTime, den: denTime, tieuHao: tieuHaoVal, isLocked: false });
        }
      }
    }
  }

  arrKy.sort(function(a, b) { return a.tu - b.tu; });
  for (var j = 0; j < arrKy.length; j++) arrKy[j].isLocked = (j < arrKy.length - 1);
  return arrKy;
}

function kiemTraKhoaKyVetBaiPure(ngayTime, arrKyCache) {
  var t = new Date(ngayTime).setHours(0,0,0,0);
  for (var i = 0; i < arrKyCache.length; i++) {
    if (t >= arrKyCache[i].tu && t <= arrKyCache[i].den) return arrKyCache[i].isLocked;
  }
  return false;
}

function layThongSoVaTieuHaoCache(ngay, arrKyCache) {
  var t = new Date(ngay).setHours(0,0,0,0);
  var kq = { dotVetBai: "Mặc định", tieuHao: 0.0315 };

  var matchedKys = [];
  for (var i = 0; i < arrKyCache.length; i++) {
    if (t >= arrKyCache[i].tu && t <= arrKyCache[i].den) matchedKys.push(arrKyCache[i]);
  }

  if (matchedKys.length > 0) {
    matchedKys.sort(function(a, b) { return b.tu - a.tu; });
    kq.dotVetBai = matchedKys[0].tenKy;
    kq.tieuHao = matchedKys[0].tieuHao;
    return kq;
  }

  if (arrKyCache.length > 0) {
    var latestKy = arrKyCache[arrKyCache.length - 1];
    kq.dotVetBai = latestKy.tenKy;
    kq.tieuHao = latestKy.tieuHao;
  }
  return kq;
}

function chuanHoaNgay(val) {
  if (!val) return "";
  if (val instanceof Date) return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  if (typeof val === 'number') {
    var d = new Date((val - (25567 + 2)) * 86400 * 1000);
    return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  var s = String(val).trim();
  var parts = s.split(/[\/\-]/);
  if (parts.length === 3) {
    if (parts[0].length === 4) return parts[0] + "-" + parts[1].padStart(2, '0') + "-" + parts[2].padStart(2, '0');
    else {
      var p1 = parseInt(parts[0], 10), p2 = parseInt(parts[1], 10), p3 = parts[2].length === 2 ? "20" + parts[2] : parts[2];
      if (p1 > 12) return p3 + "-" + String(p2).padStart(2, '0') + "-" + String(p1).padStart(2, '0');
      else return p3 + "-" + String(p1).padStart(2, '0') + "-" + String(p2).padStart(2, '0');
    }
  }
  return s;
}

function tinhDoKhoTrungBinhTheoKho(khoName, ngay) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetGD = ss.getSheetByName("DATA_GIAODICH");
  if (!sheetGD || sheetGD.getLastRow() <= 1) return 0.45;
  var data = sheetGD.getDataRange().getValues();
  var dtCheck = new Date(ngay);
  var m = dtCheck.getMonth(), y = dtCheck.getFullYear();
  var tTuoi = 0, tKho = 0, count = 0;

  for (var i = 1; i < data.length; i++) {
    var dt = new Date(data[i][1]);
    var kN = String(data[i][6]).trim();
    if (data[i][2] === "NHẬP" && kN === khoName && dt.getMonth() === m && dt.getFullYear() === y) {
      var uot = parseFloat(data[i][7]) || 0;
      var kho = parseFloat(data[i][10]) || 0;
      if (uot > 0 && kho > 0) {
        tTuoi += uot;
        tKho += kho;
        count++;
      }
    }
  }
  return (tTuoi > 0 && tKho > 0) ? (tKho / tTuoi) : 0.45;
}

function xuLyXacDinhDoKho(loaiPhieu, hinhThuc, khoLienQuan, ngay, doKhoInput, optionChon) {
  var val = parseFloat(doKhoInput);

  if (!isNaN(val) && val > 0) {
    if (val > 1) val = val / 100;
    return { doKho: val, dienGiai: "Tự điền độ khô (" + (val * 100).toFixed(2) + "%)" };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var targetDateStr = chuanHoaNgay(ngay);

  if (loaiPhieu === "NHẬP" && hinhThuc === "TP") {
    var sheetDK = ss.getSheetByName("Nhapdokho");
    var foundVal = null;
    if (sheetDK && sheetDK.getLastRow() > 1) {
      var dataDK = sheetDK.getDataRange().getValues();
      for (var i = 1; i < dataDK.length; i++) {
        if (dataDK[i][0] && chuanHoaNgay(dataDK[i][0]) === targetDateStr) {
          var v = parseFloat(dataDK[i][2]);
          if (!isNaN(v) && v > 0) {
            foundVal = v > 1 ? v / 100 : v;
            break;
          }
        }
      }
    }

    if (foundVal !== null) {
      return { doKho: foundVal, dienGiai: "Tham chiếu Nhapdokho ngày " + targetDateStr };
    } else {
      if (optionChon === "1") {
        if (sheetDK && sheetDK.getLastRow() > 1) {
          var dataDK = sheetDK.getDataRange().getValues();
          var targetTime = new Date(ngay).getTime();
          var closestVal = 0.45, closestDate = "";
          var minDiff = Infinity;
          for (var i = 1; i < dataDK.length; i++) {
            if (dataDK[i][0]) {
              var dTime = new Date(dataDK[i][0]).getTime();
              var diff = targetTime - dTime;
              if (diff > 0 && diff < minDiff) {
                minDiff = diff;
                var v = parseFloat(dataDK[i][2]);
                closestVal = v > 1 ? v / 100 : v;
                closestDate = chuanHoaNgay(dataDK[i][0]);
              }
            }
          }
          return { doKho: closestVal, dienGiai: "Lấy độ khô ngày trước đó (" + closestDate + ")" };
        }
      } else if (optionChon === "2") {
        var tb = tinhDoKhoTrungBinhTheoKho(khoLienQuan, ngay);
        return { doKho: tb, dienGiai: "Độ khô trung bình tháng (" + (tb * 100).toFixed(2) + "%)" };
      }
      return { doKho: 0.45, dienGiai: "Mặc định 45% (Chưa có dữ liệu độ khô ngày " + targetDateStr + ")" };
    }
  }

  if (loaiPhieu === "XUẤT" && hinhThuc === "TT") {
    var tbKho = tinhDoKhoTrungBinhTheoKho(khoLienQuan, ngay);
    return { doKho: tbKho, dienGiai: "Độ khô trung bình kho xuất bán [" + khoLienQuan + "] (" + (tbKho * 100).toFixed(2) + "%)" };
  }

  // Mở rộng: gộp thêm "TC" (Xuất trung chuyển) để tránh rơi về mặc định 45% khi không nhập tay độ khô.
  if (loaiPhieu === "XUẤT" || hinhThuc.indexOf("MUON") === 0 || hinhThuc === "DC" || hinhThuc === "Khác" || hinhThuc === "XB" || hinhThuc === "TC") {
    var tbKhoXuat = tinhDoKhoTrungBinhTheoKho(khoLienQuan, ngay);
    return { doKho: tbKhoXuat, dienGiai: "Độ khô trung bình kho xuất [" + khoLienQuan + "] (" + (tbKhoXuat * 100).toFixed(2) + "%)" };
  }

  return { doKho: 0.45, dienGiai: "Mặc định 45%" };
}

function xuLyNhapSanPhamSanXuat(ngayNhap, optionChon) {
  try {
    var idFileCan = "1vqMVxccBA7zlAMHrGsVBydGFwZJ6QuDZW10zJ74V29g";
    var ssCan = SpreadsheetApp.openById(idFileCan);
    var sheetCan = ssCan.getSheetByName("PhieuCan_DN") || ssCan.getSheets()[0];

    if (!sheetCan) return { status: "error", message: "Không tìm thấy sheet PhieuCan_DN trong file trạm cân!" };

    var dataCan = sheetCan.getDataRange().getValues();
    if (dataCan.length <= 1) return { status: "success", tongKhoiLuongUot: 0, doKho: 0.45, dotVetBai: "Mặc định", tongGoKeo: 0, dienGiaiDoKho: "Mặc định 45%" };

    var targetDateStr = chuanHoaNgay(ngayNhap);
    var arrKyCache = taiDanhSachKyVetBaiCache();
    var thongSo = layThongSoVaTieuHaoCache(ngayNhap, arrKyCache);

    var tongKhoiLuongGoKeo = 0;
    var colDateIdx = 1;
    var colWeightIdx = 9;

    for (var i = 1; i < dataCan.length; i++) {
      var row = dataCan[i];
      if (row[colDateIdx] !== undefined && row[colDateIdx] !== "") {
        var cellDateStr = chuanHoaNgay(row[colDateIdx]);
        if (cellDateStr === targetDateStr) {
          tongKhoiLuongGoKeo += parseFloat(row[colWeightIdx]) || 0;
        }
      }
    }

    var khoiLuongDamTuoi = (tongKhoiLuongGoKeo - (tongKhoiLuongGoKeo * thongSo.tieuHao)) / 1000;

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetDK = ss.getSheetByName("Nhapdokho");
    var hasExactDateDK = false;
    if (sheetDK && sheetDK.getLastRow() > 1) {
      var dataDK = sheetDK.getDataRange().getValues();
      for (var i = 1; i < dataDK.length; i++) {
        if (dataDK[i][0] && chuanHoaNgay(dataDK[i][0]) === targetDateStr) {
          hasExactDateDK = true;
          break;
        }
      }
    }

    // NẾU CHƯA CÓ ĐỘ KHÔ -> VẪN TRẢ VỀ DỮ LIỆU TẤN TƯƠI ĐỂ LƯU TẠM
    if (!hasExactDateDK && !optionChon) {
      return {
        status: "need_dokho_choice",
        message: "⚠️ Chưa có độ khô ngày " + targetDateStr + " trong sheet Nhapdokho!",
        ngayNhap: ngayNhap,
        dotVetBai: thongSo.dotVetBai,
        tieuHao: thongSo.tieuHao,
        tongGoKeo: tongKhoiLuongGoKeo,
        tongKhoiLuongUot: khoiLuongDamTuoi
      };
    }

    var refDK = xuLyXacDinhDoKho("NHẬP", "TP", "", ngayNhap, 0, optionChon);
    var bdmt = khoiLuongDamTuoi * refDK.doKho;

    return {
      status: "success",
      ngayNhap: ngayNhap,
      dotVetBai: thongSo.dotVetBai,
      tieuHao: thongSo.tieuHao,
      tongGoKeo: tongKhoiLuongGoKeo,
      tongKhoiLuongUot: khoiLuongDamTuoi,
      doKho: refDK.doKho,
      dienGiaiDoKho: refDK.dienGiai,
      bdmt: bdmt
    };
  } catch (err) {
    return { status: "error", message: "Lỗi: " + err.toString() };
  }
}

function layDanhSachTenKho() {
  var cache = CacheService.getScriptCache();
  var cachedKho = cache.get('danh_sach_ten_kho');
  if (cachedKho) { try { return JSON.parse(cachedKho); } catch(e) {} }

  kiemTraVaTaoTieuDeSheets();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetDM = ss.getSheetByName("SYS_DANHMUCKHO");
  var khoList = [];
  if (sheetDM && sheetDM.getLastRow() > 1) {
    var data = sheetDM.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][2] && khoList.indexOf(data[i][2]) === -1) khoList.push(data[i][2]);
    }
  }
  cache.put('danh_sach_ten_kho', JSON.stringify(khoList), 300);
  return khoList;
}

function xoaCacheKho() { CacheService.getScriptCache().remove('danh_sach_ten_kho'); }

function getDataForGiaoDichForm(loai, tab, tuNgayStr, denNgayStr) {
  var khoList = layDanhSachTenKho();
  var danhSach = layDanhSachGiaoDichTheoBoLoc(loai, tab, tuNgayStr, denNgayStr);
  return { khoList: khoList, danhSach: danhSach };
}

// GHI CHÚ SỬA LỖI: Trước đây hàm này bị khai báo 2 lần (định nghĩa sau đè định nghĩa trước,
// khiến bản đầu tiên trở thành code chết / gây nhầm lẫn khi bảo trì). Đã gộp lại thành 1 bản
// duy nhất, đầy đủ trường dữ liệu (kỳ bãi, nguồn độ khô, trạng thái khóa...).
function layDanhSachGiaoDichTheoBoLoc(loaiPhieu, tabPhieu, tuNgay, denNgay) {
  kiemTraVaTaoTieuDeSheets();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetGD = ss.getSheetByName("DATA_GIAODICH");
  if (!sheetGD || sheetGD.getLastRow() <= 1) return [];
  var data = sheetGD.getDataRange().getValues();
  var list = [];
  var tuDate = tuNgay ? new Date(tuNgay).setHours(0,0,0,0) : (new Date().getTime() - 30*24*60*60*1000);
  var denDate = denNgay ? new Date(denNgay).setHours(23,59,59,999) : null;

  var arrKyCache = taiDanhSachKyVetBaiCache();

  for (var i = data.length - 1; i >= 1; i--) {
    var loaiVal = data[i][2];
    var hinhThucVal = data[i][3];
    var matchTab = false;

    if (loaiPhieu === "NHẬP") {
      if (tabPhieu === "Dăm sản xuất" && hinhThucVal === "TP") matchTab = true;
      if (tabPhieu === "Nhập khác" && hinhThucVal !== "TP") matchTab = true;
    } else {
      if (tabPhieu === "Xuất bán" && hinhThucVal === "TT") matchTab = true;
      if (tabPhieu === "Xuất khác" && hinhThucVal !== "TT" && hinhThucVal !== "TC") matchTab = true;
      if (tabPhieu === "Xuất trung chuyển" && hinhThucVal === "TC") matchTab = true;
    }

    if (loaiVal === loaiPhieu && matchTab && data[i][1]) {
      var dObj = new Date(data[i][1]);
      var dTime = dObj.setHours(0,0,0,0);
      if (tuDate && dTime < tuDate) continue;
      if (denDate && dTime > denDate) continue;

      list.push({
        maPhieu: data[i][0],
        ngay: Utilities.formatDate(dObj, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm"),
        hinhThuc: hinhThucVal,
        dotVetBai: data[i][4],
        khoXuat: data[i][5],
        khoNhap: data[i][6],
        mt: parseFloat(data[i][7]) || 0,
        doKho: parseFloat(data[i][8]) || 0,
        bdmt: parseFloat(data[i][10]) || 0,
        nguonDK: data[i][13] || "Mặc định/Thủ công",
        isLocked: kiemTraKhoaKyVetBaiPure(dObj, arrKyCache)
      });
    }
  }
  return list;
}

function taoMaPhieuMoi(prefix) {
  var tsp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmmss");
  var randSuffix = Math.floor(Math.random() * 9000) + 1000; // 4 số ngẫu nhiên, tránh trùng mã khi thao tác cùng giây
  return prefix + tsp + "_" + randSuffix;
}

function xuLySuaXoaGiaoDich(dataEdit) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("DATA_GIAODICH");
  var data = sheet.getDataRange().getValues();
  var rowIdx = -1;

  if (dataEdit.maPhieu) {
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(dataEdit.maPhieu).trim()) { rowIdx = i + 1; break; }
    }
  }

  var ngayCheck = dataEdit.ngay || (rowIdx > -1 ? data[rowIdx-1][1] : new Date());
  var arrKyCache = taiDanhSachKyVetBaiCache();
  if (kiemTraKhoaKyVetBaiPure(ngayCheck, arrKyCache)) return "❌ Khóa bảo mật: Phiếu thuộc kỳ cũ!";

  if (dataEdit.hanhDong === "XOA") {
    if (rowIdx > -1) { sheet.deleteRow(rowIdx); return "🗑️ Đã xóa phiếu."; }
    return "❌ Không tìm thấy.";
  } else {
    var ngay = new Date(dataEdit.ngay);
    var thongSo = layThongSoVaTieuHaoCache(ngay, arrKyCache);
    var mt = parseFloat(dataEdit.khoiLuongMT) || 0;
    var dienGiaiDK = dataEdit.dienGiaiDoKho || "";

    if (dataEdit.loai === "NHẬP" && dataEdit.hinhThuc !== "TP") {
      var dCheck = parseFloat(dataEdit.doKho);
      if (isNaN(dCheck) || dCheck <= 0) {
        return "❌ Lỗi: Nhập hình thức [" + dataEdit.hinhThuc + "] bắt buộc phải điền độ khô, không được để trống!";
      }
    }

    if (dataEdit.hinhThuc === "TP" && mt === 0) {
      var kqScan = xuLyNhapSanPhamSanXuat(dataEdit.ngay, dataEdit.optionChon);
      if (kqScan.status === "error") return "❌ " + kqScan.message;
      mt = kqScan.tongKhoiLuongUot;
      if (!dienGiaiDK) dienGiaiDK = kqScan.dienGiaiDoKho;
    }

    var khoLienQuan = (dataEdit.loai === "NHẬP") ? (dataEdit.khoNhap || "") : (dataEdit.khoXuat || "");
    var refDK = xuLyXacDinhDoKho(dataEdit.loai, dataEdit.hinhThuc, khoLienQuan, ngay, dataEdit.doKho, dataEdit.optionChon);
    var doKho = refDK.doKho;
    if (!dienGiaiDK) dienGiaiDK = refDK.dienGiai;

    var tyLeTieuHao = thongSo.tieuHao || 0.0315;
    var dotVetBai = thongSo.dotVetBai;
    var bdmt = mt * doKho;

    var khoXuatVal = "Không có", khoNhapVal = "Không có";
    if (dataEdit.loai === "NHẬP") {
      khoNhapVal = dataEdit.khoNhap || "Không có";
      if (dataEdit.hinhThuc !== "TP" && dataEdit.hinhThuc !== "Nhập khác") khoXuatVal = dataEdit.khoXuat || "Không có";
    } else {
      khoXuatVal = dataEdit.khoXuat || "Không có";
      if (dataEdit.hinhThuc === "TC") khoNhapVal = dataEdit.khoNhap || "Không có";
    }

    var ngayFormatted = Utilities.formatDate(ngay, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");

    if (rowIdx > -1 && dataEdit.hanhDong === "SUA") {
      sheet.getRange(rowIdx, 2, 1, 11).setValues([[
        ngayFormatted, dataEdit.loai, dataEdit.hinhThuc, dotVetBai,
        khoXuatVal, khoNhapVal, mt, doKho, tyLeTieuHao, bdmt, "Hợp lệ"
      ]]);
      sheet.getRange(rowIdx, 14).setValue(dienGiaiDK);
      return "✏️ Đã cập nhật phiếu thành công.";
    } else {
      // ============================================
      // KIỂM TRA TRÙNG DỮ LIỆU NHẬP "TP" (DĂM SẢN XUẤT) THEO NGÀY + KHO NHẬP
      // Phòng trường hợp người dùng bấm "Tải dữ liệu phiếu cân" rồi Lưu nhiều lần
      // cho cùng 1 ngày (kg/MT của ngày đó sẽ bị cộng trùng vào tồn kho nếu không chặn).
      // Chỉ áp dụng khi TẠO MỚI (không áp dụng khi SỬA phiếu đã có).
      // ============================================
      if (dataEdit.hinhThuc === "TP" && !dataEdit.boQuaTrung) {
        var ngayKiemTra = Utilities.formatDate(ngay, Session.getScriptTimeZone(), "yyyy-MM-dd");
        var maTrungLap = [];
        for (var r = 1; r < data.length; r++) {
          if (String(data[r][2]).trim() === "NHẬP" && String(data[r][3]).trim() === "TP" && String(data[r][6]).trim() === khoNhapVal) {
            var dRow = new Date(data[r][1]);
            if (!isNaN(dRow.getTime()) && Utilities.formatDate(dRow, Session.getScriptTimeZone(), "yyyy-MM-dd") === ngayKiemTra) {
              maTrungLap.push(String(data[r][0]));
            }
          }
        }
        if (maTrungLap.length > 0) {
          return "⚠️TRUNG_LAP_TP::Đã có " + maTrungLap.length + " phiếu Nhập Dăm sản xuất (TP) ngày " + ngayKiemTra +
                 " tại kho [" + khoNhapVal + "] (Mã: " + maTrungLap.join(", ") +
                 "). Có thể bạn đã tải & lưu dữ liệu phiếu cân ngày này rồi. Bạn có chắc muốn tạo thêm phiếu trùng này không?";
        }
      }

      var prefix = dataEdit.loai === "NHẬP" ? "NK_" : "XK_";
      var maPhieuChinh = taoMaPhieuMoi(prefix);

      sheet.appendRow([
        maPhieuChinh, ngayFormatted, dataEdit.loai, dataEdit.hinhThuc, dotVetBai,
        khoXuatVal, khoNhapVal, mt, doKho, tyLeTieuHao, bdmt, "Hợp lệ", "", dienGiaiDK
      ]);

      // GHI CHÚ SỬA LỖI QUAN TRỌNG:
      // Bản gốc tự sinh thêm 1 dòng "NHẬP - TC" y hệt (cùng Kho xuất/Kho nhập/BDMT) cho mỗi
      // phiếu "Xuất trung chuyển". Vì hàm tính Báo Cáo Tồn Kho cộng/trừ dựa trên MỌI dòng có
      // cột Kho xuất/Kho nhập (không lọc theo "Loại"), việc sinh thêm dòng này khiến tồn kho
      // bị CỘNG DỒN GẤP ĐÔI cho mọi giao dịch trung chuyển. Một dòng XUẤT-TC (Kho xuất->Kho nhập)
      // đã đủ để phản ánh đúng dịch chuyển hàng hóa, nên không cần sinh thêm dòng NHẬP song song.
      if (dataEdit.loai === "XUẤT" && dataEdit.hinhThuc === "TC" && khoNhapVal !== "Không có") {
        return "✅ Xuất trung chuyển sang [" + khoNhapVal + "] thành công!";
      }
      return "✅ Đã tạo mới phiếu " + dataEdit.loai + " thành công.";
    }
  }
}

function xuLyHoanThanhDonHangXuatBan(dataParam) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetGD = ss.getSheetByName("DATA_GIAODICH");
  if (!sheetGD || sheetGD.getLastRow() <= 1) return "❌ Chưa có dữ liệu giao dịch!";

  var khoXuatBan = dataParam.khoXuatBan;
  var tuNgayTime = new Date(dataParam.tuNgay).getTime();
  var denNgayTime = new Date(dataParam.denNgay).getTime();

  // Ngày lập phiếu lấy đúng thời điểm "đến ngày" của Hoàn thành đơn hàng
  var ngayLapPhieuStr = Utilities.formatDate(new Date(dataParam.denNgay), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
  var arrKyCache = taiDanhSachKyVetBaiCache();
  var thongSo = layThongSoVaTieuHaoCache(dataParam.denNgay, arrKyCache);

  var data = sheetGD.getDataRange().getValues();
  var tongDamKhoXuatBan = 0;
  var tongDamTuoiXuatBan = 0;
  var tongDamKhoNhapKhoBan = 0;
  var tongDamTuoiNhapKhoBan = 0;
  var khoXuatTrungChuyenGanNhat = "KHO_TRUNG_CHUYEN_MAC_DINH";

  // Lọc phiếu nhập/xuất tại kho xuất bán trong khoảng thời gian từ ngày đến ngày (có cả giờ)
  for (var i = 1; i < data.length; i++) {
    var dt = new Date(data[i][1]).getTime();
    if (dt >= tuNgayTime && dt <= denNgayTime) {
      var loai = data[i][2];
      var hinhThuc = data[i][3];
      var kX = String(data[i][5]).trim();
      var kN = String(data[i][6]).trim();
      var mt = parseFloat(data[i][7]) || 0;
      var bdmt = parseFloat(data[i][10]) || 0;

      // Tổng xuất bán (TT) tại kho xuất bán
      if (loai === "XUẤT" && hinhThuc === "TT" && kX === khoXuatBan) {
        tongDamKhoXuatBan += bdmt;
        tongDamTuoiXuatBan += mt;
      }

      // Tổng nhập tại kho xuất bán
      if (loai === "NHẬP" && kN === khoXuatBan) {
        tongDamKhoNhapKhoBan += bdmt;
        tongDamTuoiNhapKhoBan += mt;
        if (hinhThuc === "TC") {
          khoXuatTrungChuyenGanNhat = kX; // Ghi nhận kho xuất trung chuyển trước đây
        }
      }
    }
  }

  if (tongDamKhoXuatBan === 0) return "⚠️ Không tìm thấy phát sinh Xuất bán nào tại kho [" + khoXuatBan + "] trong khoảng thời gian này!";

  // Tính độ khô trung bình nhập kho xuất bán (tổng khô nhập / tổng tươi nhập) làm mẫu quy đổi chuẩn
  var doKhoTrungBinhNhapKhoXuatBan = tongDamTuoiNhapKhoBan > 0 ? (tongDamKhoNhapKhoBan / tongDamTuoiNhapKhoBan) : 0.45;

  var ketQuaLog = "📋 KẾT QUẢ HOÀN THÀNH ĐƠN HÀNG XUẤT BÁN:\n";
  var soPhieuTaoRa = 0;

  // ==========================================
  // 1. CHÊNH LỆCH TẤN TƯƠI DO ẨM
  // Công thức: (Dăm khô xuất bán / Độ khô trung bình nhập kho xuất bán) - Dăm tươi nhập kho "xuất bán"
  // ==========================================
  var chenhLechTuoi = (tongDamKhoXuatBan / doKhoTrungBinhNhapKhoXuatBan) - tongDamTuoiNhapKhoBan;
  var maPhieuDC = taoMaPhieuMoi("XK_DC_");

  if (chenhLechTuoi > 0) {
    // Dương: Lập phiếu DC, kho xuất = kho trung chuyển, kho nhập = kho xuất bán, dăm khô = 0
    sheetGD.appendRow([
      maPhieuDC, ngayLapPhieuStr, "XUẤT", "DC", thongSo.dotVetBai,
      khoXuatTrungChuyenGanNhat, khoXuatBan, chenhLechTuoi, 0, thongSo.tieuHao, 0, "Hoàn thành đơn hàng", "", "Chênh lệch tấn tươi do ẩm (Dương)"
    ]);
    ketQuaLog += "- Lập phiếu ĐC (Tấn tươi dương, khô = 0): +" + chenhLechTuoi.toFixed(2) + " MT\n";
    soPhieuTaoRa++;
  } else if (chenhLechTuoi < 0) {
    // Âm: Lập phiếu DC, kho xuất = kho xuất bán, kho nhập = kho xuất trung chuyển trước đây, ghi nhận lượng hàng dương
    var amtAm = Math.abs(chenhLechTuoi);
    sheetGD.appendRow([
      maPhieuDC, ngayLapPhieuStr, "XUẤT", "DC", thongSo.dotVetBai,
      khoXuatBan, khoXuatTrungChuyenGanNhat, amtAm, 0, thongSo.tieuHao, 0, "Hoàn thành đơn hàng", "", "Chênh lệch tấn tươi do ẩm (Âm - trả ngược, khô = 0)"
    ]);
    ketQuaLog += "- Lập phiếu ĐC (Tấn tươi âm ghi dương, khô = 0): +" + amtAm.toFixed(2) + " MT\n";
    soPhieuTaoRa++;
  }

  // ==========================================
  // 2. CHÊNH LỆCH TẤN KHÔ (BDMT)
  // Công thức: Tấn khô xuất bán - Tấn khô nhập trung chuyển kho xuất bán
  // ==========================================
  var chenhLechKho = tongDamKhoXuatBan - tongDamKhoNhapKhoBan;
  var maPhieuTC = taoMaPhieuMoi("XK_TC_CL_");

  if (Math.abs(chenhLechKho) > 0.001) {
    var doKhoTC = tinhDoKhoTrungBinhTheoKho(khoXuatTrungChuyenGanNhat, dataParam.denNgay);
    if (doKhoTC <= 0) doKhoTC = 0.45;

    if (chenhLechKho > 0) {
      // Dương: Tiếp tục xuất trung chuyển từ kho xuất trung chuyển ra kho xuất bán lượng khô dăm dương, tươi = khô / độ khô trung chuyển
      var tuoiTC = chenhLechKho / doKhoTC;
      sheetGD.appendRow([
        maPhieuTC, ngayLapPhieuStr, "XUẤT", "TC", thongSo.dotVetBai,
        khoXuatTrungChuyenGanNhat, khoXuatBan, tuoiTC, doKhoTC, thongSo.tieuHao, chenhLechKho, "Hoàn thành đơn hàng", "", "Bổ sung chênh lệch tấn khô dương (TC)"
      ]);
      ketQuaLog += "- Xuất TC bù khô dương: +" + chenhLechKho.toFixed(2) + " BDMT\n";
      soPhieuTaoRa++;
    } else {
      // Âm: Xuất trung chuyển ngược lại từ kho xuất bán về kho xuất trung chuyển lượng khô âm (ghi dương), tươi tính theo độ khô trung chuyển
      var amtKhoAm = Math.abs(chenhLechKho);
      var tuoiTCAm = amtKhoAm / doKhoTC;
      sheetGD.appendRow([
        maPhieuTC, ngayLapPhieuStr, "XUẤT", "TC", thongSo.dotVetBai,
        khoXuatBan, khoXuatTrungChuyenGanNhat, tuoiTCAm, doKhoTC, thongSo.tieuHao, amtKhoAm, "Hoàn thành đơn hàng", "", "Thu hồi chênh lệch tấn khô âm (TC ngược)"
      ]);
      ketQuaLog += "- Xuất TC ngược bù khô âm: +" + amtKhoAm.toFixed(2) + " BDMT\n";
      soPhieuTaoRa++;
    }
  }

  return "✅ Hoàn thành đơn hàng thành công! Đã tự động sinh " + soPhieuTaoRa + " phiếu điều chỉnh.\n\n" + ketQuaLog;
}

function layDanhSachDanhMucKho() {
  kiemTraVaTaoTieuDeSheets();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetDM = ss.getSheetByName("SYS_DANHMUCKHO");
  if (!sheetDM || sheetDM.getLastRow() <= 1) return [];
  var data = sheetDM.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < data.length; i++) {
    list.push({ maKho: data[i][0], tenNhaMay: data[i][1], tenKho: data[i][2], ngayKhoiTao: Utilities.formatDate(new Date(data[i][3]), Session.getScriptTimeZone(), "yyyy-MM-dd") });
  }
  return list;
}

function xuLyDanhMucKho(dataDM) {
  kiemTraVaTaoTieuDeSheets();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetDM = ss.getSheetByName("SYS_DANHMUCKHO");
  if (dataDM.hanhDong === "XOA") {
    var data = sheetDM.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(dataDM.maKho).trim()) { sheetDM.deleteRow(i + 1); xoaCacheKho(); return "🗑️ Đã xóa kho."; }
    }
  } else if (dataDM.hanhDong === "THEM") {
    sheetDM.appendRow(["KHO_" + new Date().getTime(), dataDM.tenNhaMay, dataDM.tenKho, new Date(dataDM.ngayKhoiTao), "Hoạt động"]);
    xoaCacheKho();
    return "✅ Đã thêm kho.";
  }
  return "❌ Lỗi.";
}

function layDanhSachKyVetBai() {
  kiemTraVaTaoTieuDeSheets();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetCfg = ss.getSheetByName("SYS_CAUHINH");
  if (!sheetCfg || sheetCfg.getLastRow() <= 1) return [];
  var data = sheetCfg.getDataRange().getValues();
  var list = [];
  for (var i = 1; i < data.length; i++) {
    var loaiCfg = String(data[i][0]).trim().toLowerCase();
    if (loaiCfg === "thông số kho" || loaiCfg === "thong so kho") {
      list.push({ rowIndex: i + 1, kyVetBai: data[i][1], thoiGian: data[i][2], tieuHao: data[i][3] });
    }
  }
  for (var j = 0; j < list.length; j++) { list[j].isLocked = (j < list.length - 1); }
  return list.reverse();
}

function xuLyKyVetBai(dataEdit) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetCfg = ss.getSheetByName("SYS_CAUHINH");

  if (dataEdit.hanhDong === "XOA") {
    sheetCfg.deleteRow(parseInt(dataEdit.rowIndex));
    return "🗑️ Đã xóa kỳ.";
  } else if (dataEdit.hanhDong === "THEM") {
    if (!dataEdit.tuNgay) return "❌ Lỗi: Bạn chưa chọn Ngày và Giờ bắt đầu cho kỳ mới!";
    var tuMoi = new Date(dataEdit.tuNgay);
    var denMoi = new Date(tuMoi.getTime() + (730 * 24 * 60 * 60 * 1000));
    var data = sheetCfg.getDataRange().getValues();
    var lastKyRowIdx = -1, lastKyOldStr = "";

    for (var i = 1; i < data.length; i++) {
      var loaiCfg = String(data[i][0]).trim().toLowerCase();
      if (loaiCfg === "thông số kho" || loaiCfg === "thong so kho") {
         lastKyRowIdx = i + 1;
         lastKyOldStr = String(data[i][2]);
      }
    }

    if (lastKyRowIdx > -1) {
        var parts = lastKyOldStr.split(" - ");
        if (parts.length > 0) {
            var oldTuStr = parts[0].trim();
            var newDenStr = "Đến: " + Utilities.formatDate(tuMoi, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
            sheetCfg.getRange(lastKyRowIdx, 3).setValue(oldTuStr + " - " + newDenStr);
        }
    }

    var strTuMoi = "Từ: " + Utilities.formatDate(tuMoi, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
    var strDenMoi = "Đến: " + Utilities.formatDate(denMoi, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");

    sheetCfg.appendRow(["Thông Số Kho", dataEdit.kyVetBai, strTuMoi + " - " + strDenMoi, "Tiêu hao: " + dataEdit.tieuHao + "%"]);
    return "✅ Đã tạo kỳ mới thành công!";
  }
  return "❌ Lỗi.";
}

function layDanhSachDoKhoTheoBoLoc(tuNgay, denNgay) {
  kiemTraVaTaoTieuDeSheets();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetDK = ss.getSheetByName("Nhapdokho");
  if (!sheetDK || sheetDK.getLastRow() <= 1) return [];
  var data = sheetDK.getDataRange().getValues();
  var list = [];
  var tuDate = tuNgay ? new Date(tuNgay).setHours(0,0,0,0) : (new Date().getTime() - 7*24*60*60*1000);
  var denDate = denNgay ? new Date(denNgay).setHours(23,59,59,999) : null;
  var arrKyCache = taiDanhSachKyVetBaiCache();

  for (var i = 1; i < data.length; i++) {
    if (data[i][0]) {
      var dObj = new Date(data[i][0]);
      var dTime = dObj.setHours(0,0,0,0);
      if (tuDate && dTime < tuDate) continue;
      if (denDate && dTime > denDate) continue;
      list.push({
        ngay: Utilities.formatDate(dObj, Session.getScriptTimeZone(), "yyyy-MM-dd"),
        hinhThuc: data[i][1] || "NKSX",
        doKho: parseFloat(data[i][2]) || 0,
        doAm: parseFloat(data[i][3]) || 0,
        isLocked: kiemTraKhoaKyVetBaiPure(dObj, arrKyCache)
      });
    }
  }
  return list;
}

function xuLySuaXoaDoKho(dataEdit) {
  var target = String(dataEdit.ngay).trim();
  var arrKyCache = taiDanhSachKyVetBaiCache();
  if (kiemTraKhoaKyVetBaiPure(target, arrKyCache)) return "❌ Khóa bảo mật: Ngày thuộc kỳ cũ!";
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Nhapdokho");
  var data = sheet.getDataRange().getValues();
  var rowIdx = -1;
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] && Utilities.formatDate(new Date(data[i][0]), Session.getScriptTimeZone(), "yyyy-MM-dd") === target) { rowIdx = i + 1; break; }
  }
  if (dataEdit.hanhDong === "XOA") {
    if (rowIdx > -1) { sheet.deleteRow(rowIdx); return "🗑️ Đã xóa."; }
  } else {
    var dk = parseFloat(dataEdit.doKho) || 0, da = parseFloat(dataEdit.doAm) || 0;
    if (dk > 1) dk = dk / 100; if (da > 1) da = da / 100;
    if (rowIdx > -1) {
      sheet.getRange(rowIdx, 3).setValue(dk); sheet.getRange(rowIdx, 4).setValue(da);
      return "✏️ Đã cập nhật.";
    } else {
      sheet.appendRow([new Date(target), dataEdit.hinhThuc || "NKSX", dk, da]);
      return "✅ Đã thêm.";
    }
  }
}

function processFormData(action, data) {
  kiemTraVaTaoTieuDeSheets();
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    if (action === "Danhmuckho") return xuLyDanhMucKho(data);
    else if (action === "Thongsokho") return xuLyKyVetBai(data);
    else if (action === "Nhapdokho") return xuLySuaXoaDoKho(data);
    else if (action === "Nhapkho" || action === "Xuatkho") return xuLySuaXoaGiaoDich(data);
    else if (action === "Hoanthanhdonhang") return xuLyHoanThanhDonHangXuatBan(data);
    else if (action === "Baocaotonkho") {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DATA_GIAODICH");
      var dataGD = sheet.getDataRange().getValues();
      var ton = {};
      for (var i = 1; i < dataGD.length; i++) {
        var kX = String(dataGD[i][5]).trim();
        var kN = String(dataGD[i][6]).trim();
        var bdmt = parseFloat(dataGD[i][10]) || 0;
        if (kX && kX !== "Không có" && kX !== "") ton[kX] = (ton[kX] || 0) - bdmt;
        if (kN && kN !== "Không có" && kN !== "") ton[kN] = (ton[kN] || 0) + bdmt;
      }
      var res = "📊 TỒN KHO THỰC TẾ (BDMT - CỘNG DỒN LŨY KẾ):\n";
      var hasData = false;
      for (var k in ton) {
        hasData = true;
        res += "- Kho [" + k + "]: " + ton[k].toFixed(2) + " BDMT\n";
      }
      if (!hasData) res += "Chưa có phát sinh giao dịch nhập xuất nào.";
      return res;
    }
  } catch (e) {
    return "❌ Lỗi: " + e.toString();
  } finally {
    lock.releaseLock();
  }
}
