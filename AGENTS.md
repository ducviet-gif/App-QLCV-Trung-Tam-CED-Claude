# QUY TẮC & NGỮ CẢNH DỰ ÁN: APP QLCV TRUNG TÂM CED

> **Tệp này được Antigravity tự động nạp trong mọi cuộc hội thoại của dự án.**
> Để xem chi tiết nghiệp vụ từng phân hệ và cấu trúc dữ liệu, đọc thêm [`HO_SO_NGHIEP_VU.md`](./HO_SO_NGHIEP_VU.md).

---

## 1. Bối cảnh & Mục tiêu dự án
- **Tên dự án:** Hệ thống Quản lý Công việc, Hợp đồng, Tuyển sinh & Dự án CNTT — **Phiên bản mở rộng cho Toàn Trung tâm CED** (Ban Giám đốc và tất cả các phòng ban).
- **Nguồn kế thừa:** Nhân bản độc lập từ bản ổn định **`v94`** (tag `v94-backup`) của dự án gốc `App QLCV CED`.
- **Thư mục dự án:** `D:\@App\App QLCV Trung Tam CED - Claude`
- **Kho GitHub riêng:** `https://github.com/ducviet-gif/App-QLCV-Trung-Tam-CED-Claude.git` (nhánh `main`)
- **Cấu hình Google Apps Script (đã kết nối & xác thực Clasp, chuyển sang từ ngày 07/12/2026, bản v21):**
  - **Script ID:** `1RfqBSgk9E6GW09BXbrlKci4bvD0gsdlBUcl9frt4bihuVbIYxlp3woeJ`
  - **Deployment ID cố định:** `AKfycbzFB-xVJVJu4JhNLbFYO0ue9095Fx0sFVkX7jhiQl2ddTfWt0zK9WG3HAwplBVc1rY_hQ`
  - **Link Dev cố định (`@HEAD`):** `https://script.google.com/macros/s/AKfycbyyIyYtIhd2E6PuBdObIh8mDLmCsGMYGd5hLrdsdkYF/dev`
  - **Link Web App cố định (`/exec`):** `https://script.google.com/macros/s/AKfycbzFB-xVJVJu4JhNLbFYO0ue9095Fx0sFVkX7jhiQl2ddTfWt0zK9WG3HAwplBVc1rY_hQ/exec`

> **CẢNH BÁO AN TOÀN TUYỆT ĐỐI:**
> - **KHÔNG BAO GIỜ** dùng các Script ID cũ (`14gbH0N_1Mk-mAGLuyPIqSuye2pyIDEXPcKcFGe6S5IDyvWgz2nS51xkr`, `1yHYt4TOA_rNaVQWkscMwvbq3cK3xvykJ0tj0mn_WNUaXKyRfICDPeN49`) hoặc các kho GitHub cũ (`App-QLCV-CED`, `App-QLCV-Trung-Tam-CED`) trong dự án này.
> - Luôn triển khai vào đúng Deployment ID cố định `AKfycbzFB-xVJVJu4JhNLbFYO0ue9095Fx0sFVkX7jhiQl2ddTfWt0zK9WG3HAwplBVc1rY_hQ` (lệnh `clasp create-deployment -i <Deployment ID>`) để giữ nguyên đường dẫn Web App cho toàn Trung tâm.
> - **Quyền truy cập Web App cố định (`appsscript.json`):** Luôn giữ nguyên `"executeAs": "USER_DEPLOYING"` và `"access": "ANYONE_ANONYMOUS"` để người dùng mở thẳng Link `/exec` vào màn hình đăng nhập nội bộ mà không bị bắt đăng nhập Google hay dính lỗi đa tài khoản Google.

---

## 2. Nguyên tắc phối hợp cố định với người dùng (BẮT BUỘC TUÂN THỦ)
1. **Đề xuất giải pháp nghiệp vụ trước khi thực hiện:**
   - Với mọi yêu cầu chỉnh sửa/nâng cấp chức năng, **luôn trình bày phương án giải pháp ở góc độ nghiệp vụ** (không đi sâu mô tả giải pháp kỹ thuật/code) để người dùng xem lại, góp ý và xác nhận (`ok`) **trước khi sửa mã nguồn hay triển khai**.
2. **Triển khai tự động & giữ nguyên đường dẫn cố định:**
   - Sau khi người dùng xác nhận (`ok`): thực hiện sửa mã, kiểm thử, đẩy mã lên Apps Script (`clasp push`), cập nhật vào **đúng Deployment ID cố định** (không tạo deployment mới làm đổi URL), đồng bộ GitHub (`git push origin main`).
   - Sau mỗi lần deploy, luôn **ghi chú rõ số phiên bản, danh sách cập nhật chính**, và hiển thị lại **đường dẫn truy cập** (cả Link Dev và Link Web App cố định).
3. **Quy ước hiển thị & dữ liệu chung toàn hệ thống:**
   - **Định dạng ngày tháng:** Luôn hiển thị theo chuẩn Việt Nam `ngày/tháng/năm` (`dd/MM/yyyy`), tên file xuất dùng `dd-MM-yyyy`.
   - **Định dạng số & tiền tệ:** Dùng dấu `.` ngăn cách hàng nghìn (ví dụ: `1.000`, `123.456.789`).
   - **Danh sách công việc:** Mặc định **ẩn việc đã hoàn thành** (`hideCompleted: true`), sắp xếp mặc định theo **Độ ưu tiên (Cao → Trung bình → Thấp) rồi đến Hạn hoàn thành (sớm → xa → không hạn)**, giữ chống nhảy dòng/highlight dòng vừa sửa.
   - **Khi thêm nhiệm vụ mới:** Hạn mặc định cộng 15 ngày (để trống = không có hạn); trọng số 5 sao hiển thị là *"Rất quan trọng"*; bỏ tên phòng khi chọn nhiệm vụ cha tạo Cấp 2.
   - **Trọng tâm mở rộng ở dự án này:** Nâng cấp từ bản dùng nội bộ phòng sang **mô hình toàn Trung tâm** — bổ sung vai trò **Ban Giám đốc (Giám đốc / Phó Giám đốc)**, quản lý đa phòng ban, phân quyền dữ liệu theo phòng & vai trò, dashboard điều hành cấp Trung tâm.

---

## 3. Tóm tắt kiến trúc 6 phân hệ & 21 tệp mã nguồn
Ứng dụng chạy trên **Google Apps Script + Google Sheets** (Backend) và **Alpine.js + Tailwind CSS + SheetJS (XLSX)** (Frontend), tổ chức module hóa thành 21 tệp:

- **Backend (6 tệp `.js` + `appsscript.json`):**
  - `Code.js`: Điểm vào `doGet`, nạp module `include`, nhận diện thông minh các Sheet (`findSheet`), tổng hợp dữ liệu khởi tạo `fetchAllAppData`, ghi log hệ thống `logSystemAction`.
  - `TaskService.js`: Nghiệp vụ Nhiệm vụ (Cấp 1–Cấp 2, checklist, theo dõi sao, ý kiến chỉ đạo, nhập/xuất batch, thông báo email), Hợp đồng chung & Hóa đơn đầu vào–đầu ra, cấu hình hệ thống & tài khoản.
  - `EnrollmentService.js`: Nghiệp vụ Phân hệ **Hợp đồng Tuyển sinh 2026** (`TS_TienDoHopDong`, `TS_SoLieuGoc`), cập nhật hàng loạt, đồng bộ ĐH Vùng/phân hiệu.
  - `ProjectService.js`: Nghiệp vụ Phân hệ **Dự án CNTT & Gói thầu** (`DM_DU_AN`, `DM_GOI_THAU`, `CHECKLIST_DU_AN`, `QUY_TRINH_MAU`), sắp xếp/chèn bước checklist.
  - `CacheService.js`: Bộ nhớ đệm chia mảnh (chunked cache) tăng tốc tải dữ liệu.
  - `SeedData.js`, `ProjectSeedData.js`: Dữ liệu mẫu/gốc tuyển sinh và quy trình mẫu dự án CNTT (căn cứ Luật Đấu thầu VBHN 74, NĐ 214/2025, NĐ 349/2026, TT 79/2025).

- **Frontend (14 tệp `.html`):**
  - Khung & dùng chung: `Index.html`, `styles.html`, `AppCommonJs.html` (`window.AppCommonModule`).
  - Phân hệ Nhiệm vụ + Báo cáo + Hợp đồng/Hóa đơn (Tab 1–4): `ViewTasks.html`, `ModalsTasks.html`, `AppTasksJs.html` (`window.AppTasksModule`).
  - Phân hệ HĐ Tuyển sinh (Tab 5): `ViewEnrollment.html`, `ModalsEnrollment.html`, `AppEnrollmentJs.html` (`window.AppEnrollmentModule`).
  - Phân hệ Dự án CNTT (Tab 6): `ViewProjects.html`, `ModalsProjects.html`, `AppProjectsJs.html` (`window.AppProjectsModule`), `ProjectSeedDataJs.html`.

> **Lưu ý kỹ thuật cốt lõi khi chỉnh sửa:**
> 3 module client (`AppCommonModule`, `AppTasksModule`, `AppEnrollmentModule`, `AppProjectsModule`) được hợp nhất vào `appManager` bằng `Object.defineProperties` để **bảo toàn toàn bộ getter reactive** của Alpine.js. Luôn giữ nguyên cơ chế này và không làm vỡ cấu trúc đóng thẻ trong `Index.html`.
