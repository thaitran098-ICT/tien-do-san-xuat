# Hướng dẫn cài đặt (dành cho IT)

## 0. Chuẩn bị
- File > Tạo bản sao Google Sheet để dự phòng. Tắt chia sẻ "Bất kỳ ai có đường liên kết".
- Nên làm ngoài giờ sản xuất.
- Muốn tập trước trên bản sao: làm các bước dưới trên bản sao, KHÔNG bấm Nhập LSX và KHÔNG bật tự quét (bản sao dùng chung thư mục Drive thật).

## 1. Thay code trong Apps Script
1. Mục Trình kích hoạt (biểu tượng đồng hồ): xóa trigger quét 15 phút cũ (bước 2 sẽ bật lại).
2. Dán `Code.gs` đè lên file mã chính, dán `NhapLSX.gs` đè lên file nhập LSX. Xóa mọi file .gs cũ khác để không trùng hàm.
3. File HTML `Index` cũ không còn dùng, có thể xóa.
4. Dịch vụ (Services): phải có **Drive API**.
5. Cài đặt dự án: múi giờ (GMT+07:00). Bấm Lưu.

## 2. Cài đặt trên Sheet
1. Tải lại trang Google Sheet, đợi menu **Quản lý SX**.
2. Chọn **1. Cài đặt / cập nhật cấu trúc**, cấp quyền khi được hỏi (nếu chỉ cấp quyền xong thì bấm lại lần nữa).
3. Chọn **2. Tạo hoặc đặt lại Admin**. Mật khẩu: từ 8 ký tự, có hoa, thường, số, ký tự đặc biệt.
4. Chọn **Bật tự quét 15 phút** (không làm trên bản sao).

Cài đặt sẽ thêm cột vào cuối `DonHang` (In_G1, In_G2, In_Ko5..., An) và tạo tab `TaiKhoan`. Không đổi tên các tiêu đề cột.

## 3. Triển khai máy chủ
1. Triển khai > **Bản triển khai mới** > Ứng dụng web (app cũ vẫn chạy trong lúc thử).
2. Thực thi bằng: **Tôi**. Quyền truy cập: **Bất kỳ ai**.
3. Copy link kết thúc bằng `/exec`. Mở thử: thấy `{"ok":true,...}` là được.

Sau này sửa code: Quản lý bản triển khai > Sửa > Phiên bản mới (giữ nguyên link).

## 4. Đưa web lên GitHub
1. Mở `index.html` bằng Notepad, thay `DAN_LINK_EXEC_VAO_DAY` bằng link `/exec` (giữ hai dấu nháy). Lưu dạng UTF-8.
2. github.com > New repository (ví dụ `tien-do-san-xuat`), chọn **Public**.
3. Add file > Upload files: `index.html`, `manifest.webmanifest`, `icon-180.png`, `icon-192.png`, `icon-512.png` > Commit.
   Không tải lên Excel, ảnh chụp, hay dữ liệu khách hàng.
4. Settings > Pages > Deploy from a branch > `main` / `(root)` > Save. Đợi vài phút.
5. Link web: `https://TEN-TAI-KHOAN.github.io/tien-do-san-xuat/`

## 5. Cài lên điện thoại
- iPhone (Safari): Chia sẻ > Thêm vào MH chính.
- Android (Chrome): menu ⋮ > Thêm vào màn hình chính.

## 6. Kiểm tra trước khi giao
- [ ] Đăng nhập Admin; nhân viên đăng ký; Admin duyệt và gán khâu
- [ ] Bấm Hoàn thành / Hủy đúng thứ tự
- [ ] Lệnh 2 máy: mỗi máy chỉ bấm phần mình
- [ ] Thợ in chỉ thấy lệnh máy mình
- [ ] Tạo LSX, Nhập LSX (1 file Excel mẫu), kiểm tra ngày giao
- [ ] Ẩn / Bỏ ẩn
- [ ] iPhone, Android, máy tính

## 7. Khi đã ổn
- Báo mọi người dùng link mới. Không dùng song song lâu: app cũ không hiểu trạng thái in riêng từng máy.
- Quản lý bản triển khai > lưu trữ bản triển khai cũ; gỡ app khỏi Google Sites.
- Xóa tab `PhanQuyen` (còn mật khẩu cũ dạng chữ thường). Lịch sử phiên bản của Sheet vẫn lưu, nên đổi mật khẩu đó ở nơi khác.
