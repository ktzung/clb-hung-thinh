# CLB Hưng Thịnh — bảng quỹ công khai

Trang tĩnh **chỉ xem**, hiển thị danh sách hội viên, nhật ký thu chi và tình
trạng nộp quỹ của CLB Pickleball Hưng Thịnh.

- Không có tài khoản, không có quyền sửa: mọi nút thêm/sửa/xoá, ô chọn tháng,
  mục cấu trúc quỹ và nhập/xuất JSON đều được gỡ khỏi bản phát hành.
- Số điện thoại, địa chỉ, ngày sinh và ghi chú nghiệp vụ của hội viên bị loại ở
  bước đóng gói (`tools/build_public.py`).
- Nguồn số liệu: file Excel quỹ của CLB. Cập nhật = sửa Excel → chạy
  `python3 tools/extract_from_excel.py` → `python3 tools/build_public.py` → push.

Trang này thuộc quyền quản lý của Ban chủ nhiệm CLB.
