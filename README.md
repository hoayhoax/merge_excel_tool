# Excel Merge Tool

## Mô tả
Tool Python để merge data từ file clone cá nhân vào file gốc (master) dựa trên tên assignee.

## Cách cài đặt

### Bước 1: Cài Python
Tải và cài đặt Python từ https://www.python.org/downloads/
(Nhớ tick vào "Add Python to PATH" khi cài)

### Bước 2: Cài thư viện cần thiết
Mở Command Prompt (cmd) và chạy:
```bash
pip install openpyxl
```

### Bước 3: Chạy tool
Double-click vào file `excel_merge_tool.py` hoặc chạy từ cmd:
```bash
python excel_merge_tool.py
```

## Cách sử dụng

1. **Chọn File gốc (Master)**: Click "Browse..." và chọn file Excel gốc mà cả team dùng chung

2. **Chọn File clone của bạn**: Click "Browse..." và chọn file Excel clone mà bạn đã điền data

3. **Cài đặt**:
   - **Tên Sheet**: Tên sheet cần merge (mặc định "Sheet1")
   - **Dòng tiêu đề**: Số dòng chứa header (mặc định 1)
   - **Tên của bạn (Assignee)**: Nhập CHÍNH XÁC tên của bạn như trong file (ví dụ: "Nguyễn Văn A")
   - **Cột Assignee**: Cột chứa tên assignee (ví dụ: M)
   - **Các cột cần merge**: Các cột bạn đã điền data, cách nhau bởi dấu phẩy (ví dụ: G, H, I)

4. **Preview**: Click để xem trước những gì sẽ được merge (không thay đổi file)

5. **Merge Data**: Click để thực hiện merge (file gốc sẽ được backup tự động)

## Ví dụ

### Tình huống:
- File gốc: `project_tracking.xlsx`
- Cột M: Assignee (chứa tên: Hùng, Lan, Mai, ...)
- Bạn tên "Hùng", đã clone file và điền data vào cột G, H, I

### Cách làm:
1. Chọn file gốc `project_tracking.xlsx`
2. Chọn file clone của bạn `project_tracking_hung.xlsx`
3. Nhập tên: `Hùng`
4. Cột Assignee: `M`
5. Các cột cần merge: `G, H, I`
6. Click "Merge Data"

## Lưu ý

- Tool sẽ tự động tạo backup file gốc trước khi merge (tên file + "_backup.xlsx")
- Tên assignee phải CHÍNH XÁC (kể cả khoảng trắng, viết hoa/thường)
- Tool chỉ merge data của BẠN, không ảnh hưởng đến data của người khác
- Nên dùng Preview trước để kiểm tra

## Xử lý lỗi thường gặp

### "Không tìm thấy sheet"
- Kiểm tra tên sheet có đúng không (phân biệt hoa thường)

### "Không tìm thấy dòng nào của assignee"
- Kiểm tra tên bạn nhập có khớp CHÍNH XÁC với tên trong file không
- Kiểm tra cột Assignee có đúng không

### File không mở được sau khi merge
- Đóng file Excel trước khi chạy tool
- Kiểm tra file backup nếu có lỗi
