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

- **Backend (7 tệp `.js` + `appsscript.json`):**
  - `AuthService.js` (từ v22): Đăng nhập phía máy chủ, phiên đăng nhập, mã hóa mật khẩu, kiểm tra quyền, lọc dữ liệu theo người dùng, khóa ghi dữ liệu (xem mục 4).
  - `Code.js`: Điểm vào `doGet`, nạp module `include`, nhận diện thông minh các Sheet (`findSheet_`), tổng hợp dữ liệu khởi tạo `fetchAllAppData` (đọc bộ đệm dữ liệu thô rồi lọc theo người dùng), ghi log hệ thống `logSystemAction_`.
  - `TaskService.js`: Nghiệp vụ Nhiệm vụ (Cấp 1–Cấp 2, checklist, theo dõi sao, ý kiến chỉ đạo, nhập/xuất batch, thông báo email), Hợp đồng chung & Hóa đơn đầu vào–đầu ra, cấu hình hệ thống & tài khoản.
  - `EnrollmentService.js`: Nghiệp vụ Phân hệ **Hợp đồng Tuyển sinh 2026** (`TS_TienDoHopDong`, `TS_SoLieuGoc`), cập nhật hàng loạt, đồng bộ ĐH Vùng/phân hiệu.
  - `ProjectService.js`: Nghiệp vụ Phân hệ **Dự án CNTT & Gói thầu** (`DM_DU_AN`, `DM_GOI_THAU`, `CHECKLIST_DU_AN`, `QUY_TRINH_MAU`), sắp xếp/chèn bước checklist.
  - `CacheService.js`: Bộ nhớ đệm nén + chia mảnh; bộ đệm dữ liệu thô dùng chung `RAW_APP_DATA_V1` (10 phút), tự xóa khi có thao tác ghi.
  - `SeedData.js`, `ProjectSeedData.js`: Dữ liệu mẫu/gốc tuyển sinh và quy trình mẫu dự án CNTT (căn cứ Luật Đấu thầu VBHN 74, NĐ 214/2025, NĐ 349/2026, TT 79/2025).

- **Frontend (14 tệp `.html`):**
  - Khung & dùng chung: `Index.html`, `styles.html`, `AppCommonJs.html` (`window.AppCommonModule`).
  - Phân hệ Nhiệm vụ + Báo cáo + Hợp đồng/Hóa đơn (Tab 1–4): `ViewTasks.html`, `ModalsTasks.html`, `AppTasksJs.html` (`window.AppTasksModule`).
  - Phân hệ HĐ Tuyển sinh (Tab 5): `ViewEnrollment.html`, `ModalsEnrollment.html`, `AppEnrollmentJs.html` (`window.AppEnrollmentModule`).
  - Phân hệ Dự án CNTT (Tab 6): `ViewProjects.html`, `ModalsProjects.html`, `AppProjectsJs.html` (`window.AppProjectsModule`). (`ProjectSeedDataJs.html` không còn được nạp từ v23 — dữ liệu Dự án đến từ máy chủ sau khi đăng nhập.)

> **Lưu ý kỹ thuật cốt lõi khi chỉnh sửa:**
> 3 module client (`AppCommonModule`, `AppTasksModule`, `AppEnrollmentModule`, `AppProjectsModule`) được hợp nhất vào `appManager` bằng `Object.defineProperties` để **bảo toàn toàn bộ getter reactive** của Alpine.js. Luôn giữ nguyên cơ chế này và không làm vỡ cấu trúc đóng thẻ trong `Index.html`.

---

## 4. Mô hình đăng nhập & phân quyền (từ v22) — BẮT BUỘC GIỮ NGUYÊN
- **Đăng nhập phía máy chủ:** `login(username, password, remember)` trong `AuthService.js` kiểm tra mật khẩu và cấp **mã phiên (token)** lưu ở PropertiesService (12 giờ, hoặc 7 ngày nếu "Ghi nhớ"). Trình duyệt chỉ giữ token, **không bao giờ giữ mật khẩu hay danh sách mật khẩu**. Sai 5 lần → khóa 10 phút.
- **Mật khẩu:** lưu dạng băm có muối `sha256$salt$hex` (`PASSWORD_HASH_ENABLED_ = true`); mật khẩu cũ dạng thường được tự chuyển sang dạng băm khi người dùng đăng nhập thành công. Tối thiểu 6 ký tự; mật khẩu yếu/mặc định buộc đổi ở lần đăng nhập đầu. Trình duyệt không nhận lại cột mật khẩu; ô mật khẩu để trống khi sửa nhân sự = giữ nguyên.
- **Quy ước gọi máy chủ:** `Index.html` bọc `google.script.run` để **tự chèn token làm tham số đầu tiên** của mọi hàm. Vì vậy mọi hàm công khai phía máy chủ có dạng `ham(token, ...thamSoGoc)` và mở đầu bằng `const currentUser = requireUser_(token);`.
- **Không bao giờ tin `currentUser` gửi từ trình duyệt:** người dùng hiện tại luôn lấy từ `requireUser_(token)`. Tham số `_clientUser` cũ (nếu còn) bị bỏ qua; khi sửa/viết mới không truyền `self.currentUser` lên máy chủ.
- **Hàm nội bộ** đặt tên kết thúc bằng `_` (không gọi được từ trình duyệt). Mọi hàm ghi dữ liệu gọi `acquireWriteLock_()` ngay sau bước kiểm tra quyền (khóa ghi toàn hệ thống + xóa bộ đệm dữ liệu thô).
- **Kiểm tra quyền phía máy chủ:** `requireMenu_` (quyền phân hệ theo `allowedMenus`), `requireAdmin_`; dữ liệu trả về luôn qua `scopeAppDataForUser_` (nhiệm vụ theo phòng/vai trò, nội dung Cấp 2 của phòng khác được ẩn nhưng vẫn tính số liệu, hợp đồng theo quyền phân hệ/cán bộ quản lý, tuyển sinh & dự án theo quyền phân hệ).
- **Chống ghi đè khi nhiều người cùng sửa:** form Sửa nhiệm vụ gửi kèm `_orig`; checklist và ý kiến chỉ đạo gửi kèm bản gốc. Máy chủ gộp thay đổi không trùng trường, còn trùng trường thì báo "… vừa được X cập nhật, vui lòng tải lại".
