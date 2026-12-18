# Sổ nhập xuất hàng (Vercel + Google Sheets)

## 1. Tạo Google Sheet
1. Vào sheets.google.com, tạo bảng tính mới.
2. Đổi tên tab đầu tiên thành `Data` (đúng chữ hoa chữ thường).
3. Copy **ID** của sheet: đoạn nằm giữa `/d/` và `/edit` trên thanh địa chỉ.

## 2. Tạo tài khoản dịch vụ Google
1. Vào console.cloud.google.com, tạo project mới.
2. Menu "APIs & Services" > "Library", tìm **Google Sheets API**, bấm Enable.
3. "APIs & Services" > "Credentials" > "Create credentials" > "Service account". Đặt tên, bấm Done.
4. Mở service account vừa tạo > tab "Keys" > "Add key" > "Create new key" > JSON. File JSON được tải về.
5. Trong file JSON, lấy `client_email` và `private_key`.
6. Quay lại Google Sheet, bấm Share, thêm `client_email` với quyền **Editor**.

## 3. Đưa lên Vercel
1. Đưa thư mục này lên GitHub (hoặc dùng `npx vercel` trong thư mục).
2. Trên vercel.com: Add New > Project > chọn repo > Deploy.
3. Vào Settings > Environment Variables, thêm:
   - `SHEET_ID`: ID của Google Sheet
   - `GOOGLE_CLIENT_EMAIL`: `client_email` trong file JSON
   - `GOOGLE_PRIVATE_KEY`: `private_key` trong file JSON (dán nguyên, gồm cả BEGIN và END)
   - `APP_PASSWORD`: mật khẩu chung để mọi người vào sổ
   - `SHEET_TAB`: chỉ cần nếu tab không tên `Data`
4. Vào Deployments > Redeploy để nhận biến môi trường.

## Ghi chú
- Mỗi dòng nhập/xuất là một dòng trong Google Sheet. Bạn có thể xem và tải Sheet về Excel bất kỳ lúc nào.
- Máy chủ kiểm tra ngày theo giờ Việt Nam: chỉ thêm, sửa, xoá được dòng của hôm nay.
- Đừng sửa tay cột `id`, `date` trong Sheet. Sửa tay trong Sheet vẫn được, và không bị khoá.
- Xoá một dòng sẽ để lại một dòng trống trong Sheet, trang web bỏ qua dòng trống.
