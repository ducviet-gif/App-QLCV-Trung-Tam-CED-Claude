# HỒ SƠ NGHIỆP VỤ & KIẾN TRÚC HỆ THỐNG (KẾ THỪA TỪ BẢN `v94`)

Tài liệu này tổng hợp đầy đủ các nghiệp vụ đã xây dựng và vận hành ổn định trong hệ thống **App QLCV CED** (mốc chốt backup `v94` ngày 05/12/2026), làm nền tảng để nâng cấp sang phiên bản **Toàn Trung tâm CED** (Ban Giám đốc và các phòng ban).

---

## 1. Tổng quan 6 Phân hệ chức năng hiện có

| STT | Mã menu (`allowedMenus`) | Tên phân hệ trên giao diện | Chức năng cốt lõi đã hoàn thiện |
| :---: | :---: | :--- | :--- |
| **1** | `work` | **1. DANH SÁCH CÔNG VIỆC** | Quản lý toàn bộ nhiệm vụ Cấp 1 & Cấp 2 (cha – con); mở rộng/thu gọn Cấp 2; 4 hộp tiêu điểm (Quá hạn, Sắp đến hạn 5 ngày, Mới cập nhật, Có ý kiến chỉ đạo); lọc đa tiêu chí; gắn sao theo dõi; checklist việc con (cho phép sửa sau khi tạo); ý kiến chỉ đạo nhiều lượt; lịch sử thay đổi; nhập Excel mẫu & **xuất Excel 2 chế độ (Toàn bộ nhiệm vụ / Đang lọc đủ mọi trang kèm Cấp 2)**; ẩn/hiện cột lưu theo tài khoản; chống nhảy dòng & tự định vị sau khi sửa. |
| **2** | `personal` | **2. VIỆC CỦA TÔI** | Tổng hợp riêng các nhiệm vụ mà người đăng nhập giữ vai trò **Chủ trì** hoặc **Phối hợp**; thẻ thống kê nhanh (tổng việc, chủ trì, phối hợp, đang làm, hoàn thành, chậm, % hoàn thành); bộ lọc đa tiêu chí; xuất Excel 2 chế độ (Toàn bộ việc của tôi / Đang lọc). |
| **3** | `stats` | **3. BÁO CÁO THỐNG KÊ** | Thống kê tiến độ theo đơn vị/cá nhân/trọng số KPI; hỗ trợ **Xuất báo cáo Word** trực tiếp. |
| **4** | `contracts` | **4. QUẢN LÝ HỢP ĐỒNG** | Quản lý Hợp đồng chung và **Hóa đơn Đầu vào / Đầu ra** gắn theo từng hợp đồng; **nghiệp vụ kiểm soát chặn xuất hóa đơn đầu ra** khi hợp đồng chưa có hóa đơn đầu vào; quản lý trạng thái hóa đơn (*Chưa xuất / Đã xuất nháp / Đã xuất chính thức*) và danh mục đối tác. |
| **5** | `enrollment` | **5. HĐ TUYỂN SINH** | Quản lý tiến độ hợp đồng tuyển sinh theo năm (hiện có dữ liệu 244+ cơ sở đào tạo); tự động nhận diện **3 Đại học Vùng** và **11 trường có phân hiệu**, liên kết & tích sẵn trường trực thuộc, nút `+`/`-` mở rộng dòng con (`1.1`, `1.2`...); chỉnh sửa tên trường đồng bộ 2 chiều giữa 2 bảng; đồng nhất 3 trạng thái (*Đang dự thảo / Đã gửi bản mềm / Đã nhận bản cứng*) & tự quy đổi từ dữ liệu gốc; nhãn Phụ lục `"Không"`; popup xác nhận khi cập nhật bàn giao (tránh click nhầm); theo dõi **Bàn giao Viettel** và cột Ghi chú; định dạng số tiền chuẩn dấu `.` và tổng số liệu gốc nghiệm thu; xuất Excel đa tab (Đang lọc, Danh bạ, Số liệu gốc, Bàn giao, Bàn giao Viettel). |
| **6** | `projects` | **6. DỰ ÁN CNTT** | Quản lý danh mục Dự án CNTT, Gói thầu và **Checklist quy trình đấu thầu/đầu tư CNTT** (căn cứ Luật Đấu thầu VBHN 74, NĐ 214/2025, NĐ 349/2026, TT 79/2025); khởi tạo dự án/gói thầu từ quy trình mẫu; sao chép gói thầu sang dự án khác; sắp xếp thứ tự/di chuyển/chèn bước checklist; tô màu xanh dương cho bước đã hoàn thành; so sánh nội dung file Word (tối ưu cho file nặng bằng xử lý bất đồng bộ & phân trang bảng); xuất Excel danh sách dự án & tiến độ từng dự án. |

---

## 2. Cơ sở dữ liệu Google Sheets (12 bảng chuẩn)

Hệ thống tự động nhận diện Sheet linh hoạt (hỗ trợ cả tên tiếng Anh và tiếng Việt) và tự khởi tạo nếu chưa có:

1. **`Tasks` (`NhiemVu`)**: 23 cột — `id`, `department`, `workType`, `year`, `month`, `week`, `title`, `lead`, `collab`, `deadline`, `actualDate`, `priority`, `status`, `result`, `product`, `issues`, `solution`, `directionsList` (JSON), `weight` (1–5 sao), `watchers` (JSON), `checklist` (JSON), `createdAt`, `parent_id`.
2. **`Config` (`CauHinh`)**: Lưu danh mục phòng ban, loại công việc, đối tác, hình thức/loại hợp đồng và danh sách **Tài khoản nhân sự** (`id`, `name`, `role`, `dept`, `username`, `password`, `status`, `theme`, `readNotifs`, `email`, `allowedMenus`).
3. **`History` (`LichSu`)**: Nhật ký lịch sử thao tác chi tiết toàn hệ thống (`id`, `taskId`/đối tượng, người thực hiện, vai trò, hành động, chi tiết thay đổi, thời gian).
4. **`Contracts` (`HopDong`)**: Danh sách hợp đồng chung.
5. **`Invoices` (`HoaDon`)**: Danh sách hóa đơn đầu vào (`IN`) / đầu ra (`OUT`) liên kết `contractId`.
6. **`Partners`**: Danh mục đối tác hợp đồng.
7. **`TS_TienDoHopDong`**: Tiến độ hợp đồng tuyển sinh theo trường & năm, thông tin ĐH Vùng/phân hiệu, 3 giai đoạn, phụ lục, bàn giao, bàn giao Viettel, ghi chú.
8. **`TS_SoLieuGoc`**: Số liệu gốc nguyện vọng, đơn giá, thành tiền Trung tâm & Viettel theo trường/năm.
9. **`DM_DU_AN`**: Danh mục dự án CNTT (mã DA, tên, loại hình, chủ đầu tư, ngân sách, hạn, giai đoạn, trạng thái).
10. **`DM_GOI_THAU`**: Danh mục gói thầu thuộc từng dự án.
11. **`CHECKLIST_DU_AN`**: Chi tiết các bước thực hiện checklist của dự án/gói thầu (căn cứ pháp lý, mẫu TT 79/2025, điểm mới NĐ 349/2026, đơn vị, chủ trì, cấp phê duyệt, số văn bản, trạng thái).
12. **`QUY_TRINH_MAU`**: Bộ quy trình mẫu chuẩn dùng để sinh tự động checklist khi tạo dự án/gói thầu mới.

---

## 3. Hiện trạng phân quyền & Tính năng hệ thống chung
- **Xác thực & Tài khoản (từ v22):** Đăng nhập do máy chủ kiểm tra (`AuthService.js`), cấp phiên đăng nhập 12 giờ (7 ngày nếu chọn "Ghi nhớ"); mật khẩu trong Sheet `Config` lưu dạng mã hóa một chiều (không ai đọc được mật khẩu gốc, kể cả Admin); sai 5 lần khóa 10 phút; mật khẩu tối thiểu 6 ký tự, mật khẩu mặc định buộc đổi khi đăng nhập lần đầu; Admin có thể đặt lại mật khẩu. Trình duyệt không lưu mật khẩu. Hỗ trợ đổi mật khẩu (phải nhập mật khẩu hiện tại), kích hoạt/khóa tài khoản, chọn 10 giao diện màu (theme) lưu riêng theo tài khoản, lưu trạng thái thông báo đã đọc và ẩn/hiện cột bảng theo từng tài khoản.
- **Vai trò hiện tại (4 vai trò):** `Admin`, `Trưởng phòng`, `Trưởng nhóm`, `Chuyên viên`.
  - Phân quyền menu theo mảng `allowedMenus` (`['work', 'personal', 'stats', 'contracts', 'enrollment', 'projects']`).
  - Quyền sửa/xóa nhiệm vụ: `Admin`, `Trưởng phòng` phụ trách phòng đó, hoặc `Chủ trì` nhiệm vụ đó (`saveTaskToSheet` trong `TaskService.js`).
  - Quyền Tải mẫu Excel / Nhập Excel hàng loạt: `Admin` và `Trưởng phòng`.
- **Thông báo Email (`notifyTaskEmail`):** Tự động gửi email thông báo khi tạo mới/cập nhật/chỉ đạo nhiệm vụ tới các cá nhân liên quan có khai báo email trong `Config`.
- **Phân quyền phía máy chủ (từ v22):** Mọi thao tác đều được máy chủ kiểm tra lại theo tài khoản đang đăng nhập (không dựa vào thông tin trình duyệt gửi lên). Mỗi người chỉ nhận dữ liệu trong phạm vi được xem: nhiệm vụ theo phòng/vai trò (Cấp 2 của phòng khác chỉ hiện số liệu, ẩn nội dung), hợp đồng theo quyền phân hệ hoặc cán bộ quản lý, tuyển sinh và dự án theo quyền phân hệ. Xóa trường tuyển sinh, xóa bước checklist dự án, khởi tạo lại CSDL dự án: chỉ Admin.
- **Nhiều người cùng thao tác (từ v23–v24):** Các thao tác ghi được xếp hàng lần lượt. Khi hai người cùng sửa một nhiệm vụ / checklist / ý kiến chỉ đạo: thay đổi ở các trường khác nhau được gộp; nếu cùng sửa một trường, người lưu sau được báo "vừa được X cập nhật, vui lòng tải lại".
- **Bộ nhớ đệm (`CacheService.js`):** Dữ liệu toàn hệ thống được nén và lưu đệm 10 phút ở máy chủ, lọc theo từng người dùng mỗi lần tải; tự xóa ngay khi có thao tác ghi. Sửa tay trực tiếp trên Google Sheet sẽ hiện trong tối đa 10 phút (Admin bấm nút "Tải lại" để đọc ngay).
- **Nhập dữ liệu năm tuyển sinh (từ v24):** Cập nhật trường đã có (cùng mã trường + năm), chỉ thêm trường chưa có; ô trống trong file nhập không xóa dữ liệu đang có; báo số dòng trùng sẵn trên Sheet (không tự xóa).

---

## 4. Định hướng nâng cấp sang phiên bản Toàn Trung tâm CED
Khi phát triển trong dự án mới này, các hạng mục trọng tâm cần thiết kế mở rộng từ nền tảng `v94` bao gồm:
1. **Bổ sung vai trò Lãnh đạo Trung tâm:** `Giám đốc`, `Phó Giám đốc` (Ban Giám đốc) với quyền xem tổng hợp toàn Trung tâm, giao nhiệm vụ trực tiếp cho các phòng/cá nhân, ghi nhận & theo dõi tiến độ thực hiện ý kiến chỉ đạo.
2. **Phân quyền dữ liệu đa phòng ban:**
   - Kiểm soát phạm vi xem/sửa theo phòng ban (Phòng chỉ xem dữ liệu của phòng mình + các nhiệm vụ có phối hợp liên phòng, trong khi Ban Giám đốc & Admin xem toàn Trung tâm).
   - Phân quyền chi tiết theo từng phân hệ nghiệp vụ đặc thù (Hợp đồng, Tuyển sinh, Dự án CNTT, Kế hoạch – Tài chính, Hành chính – Tổng hợp...).
3. **Dashboard điều hành cấp Trung tâm cho Ban Giám đốc:**
   - So sánh tiến độ hoàn thành, tỷ lệ chậm hạn, khối lượng công việc trọng điểm theo từng phòng ban.
   - Bảng theo dõi tình hình thực hiện chỉ đạo của Giám đốc/Phó Giám đốc.
4. **Quy trình phối hợp liên phòng:** Phân tách rõ Phòng chủ trì, Phòng phối hợp và theo dõi phản hồi/báo cáo tiến độ của từng phòng trong cùng một nhiệm vụ cấp Trung tâm.
