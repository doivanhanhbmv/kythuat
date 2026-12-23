# Quản lý thiết bị kỹ thuật nhà ga

## Thành phần
- GitHub Pages: hosting giao diện tĩnh.
- Supabase: đăng nhập, PostgreSQL database, phân quyền RLS.
- Hai vai trò: `master` và `user`.

## Thiết lập Supabase
1. Tạo project tại https://supabase.com.
2. Mở SQL Editor, chạy toàn bộ `supabase/schema.sql`.
3. Vào Authentication > Users, tạo user Master bằng email/mật khẩu.
4. Lấy UUID của user Master. Chạy SQL (thay UUID):
   ```sql
   insert into public.profiles(id, full_name, role)
   values ('UUID-MASTER', 'Quản trị hệ thống', 'master');
   ```
5. Tạo user thường tại Authentication > Users. Sau đó thêm profile:
   ```sql
   insert into public.profiles(id, full_name, role)
   values ('UUID-USER', 'Tên nhân viên', 'user');
   ```
6. Vào Project Settings > API, sao chép Project URL và publishable/anon key vào `config.js`.
   Không sử dụng `service_role` key ở trình duyệt.

## Đưa lên GitHub Pages
1. Tạo GitHub repository mới, ví dụ `ga-management`.
2. Upload toàn bộ nội dung thư mục này lên repository.
3. Vào Settings > Pages > Build and deployment, chọn Deploy from a branch.
4. Chọn branch `main`, folder `/ (root)`, nhấn Save.
5. Truy cập URL GitHub Pages được cấp.

## Lưu ý trước khi dùng thật
- Bản khởi đầu này cần hoàn thiện kiểm soát quyền cập nhật trạng thái theo cột, quy trình tạo tài khoản Master/User an toàn, sao lưu và kiểm thử RLS trước khi dùng dữ liệu vận hành thật.
- GitHub Pages là hosting công khai cho mã giao diện; không đưa dữ liệu nội bộ, mật khẩu, khóa bí mật hoặc thông tin nhạy cảm vào repository.
- Nếu dữ liệu thiết bị/sự cố thuộc phạm vi nội bộ hoặc an ninh nhà ga, cần được đơn vị phụ trách CNTT/an toàn thông tin phê duyệt trước khi đưa lên dịch vụ cloud bên ngoài.
- Bản hiện tại chưa có upload ảnh, báo cáo Excel, lịch bảo trì định kỳ hoặc màn hình quản trị tài khoản trong giao diện.

## Ảnh kiểm tra thiết bị (bổ sung)
- Chạy file `supabase/photos.sql` một lần trong Supabase > SQL Editor để tạo bảng `device_photos`, kho ảnh riêng tư `device-photos` và các quy tắc phân quyền.
- Ảnh kiểm tra hằng ngày: tối đa 5 ảnh/thiết bị/ngày (giờ Việt Nam), tự xóa sau 00:00.
- Ảnh hư hỏng: tối đa 2 ảnh/thiết bị, giữ đến khi thiết bị trở lại "Bình thường".
- Cả Master và User đều được tải ảnh và báo hỏng.

## Checklist kiểm tra hằng ngày (bổ sung)
- Chạy `supabase/checklist.sql` một lần trong Supabase > SQL Editor (sau `photos.sql`).
- Master cấu hình checklist riêng cho từng thiết bị (Đạt/Không đạt, nhập số có ngưỡng, ghi chú chữ).
- Mỗi thiết bị kiểm tra 2 lần/ngày (Lần 1, Lần 2); phiếu lưu tên người thực hiện và giờ.
- Master vào "Báo cáo tháng" để tải file Excel (.xlsx) theo tháng.
