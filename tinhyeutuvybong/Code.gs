/**
 * NHẬT KÝ LỜI NHẮN – dán toàn bộ file này vào Google Apps Script
 * (Google Sheet > Tiện ích mở rộng > Apps Script), rồi Triển khai > Quản lý
 * các bản triển khai > (bút chì) > Phiên bản: "Phiên bản mới" > Triển khai.
 * Làm như vậy thì link /exec giữ nguyên, không phải sửa data.js.
 *
 * Lời nhắn được lưu vào trang tính "NhatKy" của chính Google Sheet này,
 * nên máy nào, tài khoản nào mở web cũng đọc được cùng một cuốn nhật ký.
 * Chỉ ai nhập đúng mã bí mật trên web mới đọc / viết được.
 */

// ====== MÃ BÍ MẬT ======
// Ở đây chỉ lưu chuỗi băm SHA-256 của mã, giống hệt chuỗi trong index.html,
// nên mã hai đứa đang dùng trên web vẫn dùng được, không lộ mã thật.
const MA_BAM = "51d657aa51ffc67a6feaeb357e7debe253b0f0ab13cf1623fae450aad2d8eced";

// Muốn đổi mã: ghi mã mới vào MA_MOI, chọn hàm taoMaBam rồi bấm Chạy,
// chép chuỗi hiện ra trong Nhật ký thực thi vào MA_BAM ở trên VÀ vào index.html
// (thay chuỗi 51d657aa…), xoá MA_MOI đi rồi triển khai phiên bản mới.
const MA_MOI = "";
function taoMaBam() {
  Logger.log(bam_(MA_MOI));
}

const TEN_TRANG = "NhatKy";
const TOI_DA_TRA_VE = 500; // chỉ gửi về web 500 lời nhắn gần nhất cho nhẹ
const TOI_DA_CHUYEN = 500; // số lời nhắn cũ tối đa nhận một lần từ một máy

function doPost(e) {
  let d;
  try {
    d = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, loi: "du_lieu_loi" });
  }
  if (!d || bam_(d.key) !== MA_BAM) return json_({ ok: false, loi: "sai_ma" });

  if (d.action === "list") return json_({ ok: true, list: docTatCa_(TOI_DA_TRA_VE) });

  if (d.action === "add") {
    const loiNhan = gon_(d.loiNhan, 1000);
    if (!loiNhan) return json_({ ok: false, loi: "trong" });
    khoa_(() => ghi_([[new Date(), oChu_(gon_(d.nguoi, 40)), oChu_(gon_(d.tamTrang, 16)), oChu_(loiNhan)]]));
    return json_({ ok: true, list: docTatCa_(TOI_DA_TRA_VE) });
  }

  // Lời nhắn cũ trước đây chỉ lưu trong trình duyệt của một máy:
  // đưa lên Sheet, giữ nguyên thời gian viết, bỏ qua lời nhắn đã có.
  if (d.action === "import") {
    const ds = Array.isArray(d.entries) ? d.entries.slice(0, TOI_DA_CHUYEN) : [];
    khoa_(() => {
      const daCo = new Set(docTatCa_().map(dauVet_));
      const moi = [];
      ds.forEach(x => {
        if (!x) return;
        const loiNhan = gon_(x.loiNhan, 1000);
        if (!loiNhan) return;
        let t = new Date(x.t);
        if (isNaN(t.getTime())) t = new Date();
        const r = { t: t.toISOString(), nguoi: gon_(x.nguoi, 40), tamTrang: gon_(x.tamTrang, 16), loiNhan };
        const v = dauVet_(r);
        if (daCo.has(v)) return;
        daCo.add(v);
        moi.push([t, oChu_(r.nguoi), oChu_(r.tamTrang), oChu_(loiNhan)]);
      });
      if (moi.length) ghi_(moi);
    });
    return json_({ ok: true, list: docTatCa_(TOI_DA_TRA_VE) });
  }

  return json_({ ok: false, loi: "khong_ro" });
}

// Mở link Web App trên trình duyệt để kiểm tra đã chạy chưa
function doGet() {
  return json_({ ok: true, ghiChu: "Nhật ký đang chạy ♡" });
}

function trang_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TEN_TRANG);
  if (!sh) {
    sh = ss.insertSheet(TEN_TRANG);
    sh.appendRow(["Thời gian", "Người viết", "Tâm trạng", "Lời nhắn"]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function ghi_(rows) {
  const sh = trang_();
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
}

function khoa_(viec) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    viec();
  } finally {
    lock.releaseLock();
  }
}

// toiDa bỏ trống = đọc hết
function docTatCa_(toiDa) {
  const sh = trang_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const from = toiDa ? Math.max(2, last - toiDa + 1) : 2;
  return sh.getRange(from, 1, last - from + 1, 4).getValues()
    .filter(r => r[3] !== "")
    .map(r => ({
      t: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      nguoi: String(r[1]),
      tamTrang: String(r[2]),
      loiNhan: String(r[3]),
    }));
}

// Nhận diện một lời nhắn (thời gian tính tới giây) để không chép trùng
function dauVet_(r) {
  return Math.floor(new Date(r.t).getTime() / 1000) + "|" + r.nguoi + "|" + r.loiNhan;
}

function gon_(v, max) {
  return String(v == null ? "" : v).trim().slice(0, max);
}

// Dấu ' ở đầu bắt Google Sheet giữ nguyên chữ: không hiểu "=..." thành công thức,
// không đổi "12/3" thành ngày tháng. Dấu này không nằm trong giá trị đọc ra.
function oChu_(s) {
  return "'" + s;
}

function bam_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s == null ? "" : s), Utilities.Charset.UTF_8)
    .map(b => (b & 255).toString(16).padStart(2, "0"))
    .join("");
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
