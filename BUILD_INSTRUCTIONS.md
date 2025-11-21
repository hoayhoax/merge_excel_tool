# Hướng dẫn Build EXE để share cho Team

## Tại sao cần build EXE?
- Team member không cần cài Python
- Không lộ source code
- Chỉ cần double-click để chạy
- File duy nhất, dễ share

---

## Cách 1: Dùng file BAT (Đơn giản nhất)

### Bước 1: Chuẩn bị
Đảm bảo máy bạn đã cài:
- Python 3.8+ 
- pip

### Bước 2: Build
1. Đặt tất cả files vào cùng 1 folder:
   - excel_merge_tool.py
   - build_exe.bat

2. Double-click `build_exe.bat`

3. Chờ vài phút, file EXE sẽ được tạo tại:
   ```
   dist/ExcelMergeTool.exe
   ```

4. Copy file `ExcelMergeTool.exe` và share cho team!

---

## Cách 2: Build thủ công (Chi tiết hơn)

### Bước 1: Cài PyInstaller
```bash
pip install pyinstaller
```

### Bước 2: Build EXE
```bash
# Cách đơn giản
pyinstaller --onefile --windowed --name "ExcelMergeTool" excel_merge_tool.py

# Hoặc dùng spec file (nhiều tùy chọn hơn)
pyinstaller ExcelMergeTool.spec
```

### Bước 3: Lấy file EXE
File EXE nằm trong folder `dist/`

---

## Cách 3: Dùng auto-py-to-exe (Có giao diện)

### Bước 1: Cài đặt
```bash
pip install auto-py-to-exe
```

### Bước 2: Chạy
```bash
auto-py-to-exe
```

### Bước 3: Cấu hình trong giao diện
- Script Location: chọn `excel_merge_tool.py`
- One File: chọn "One File"
- Console Window: chọn "Window Based (hide console)"
- Click "CONVERT .PY TO .EXE"

---

## Tùy chọn nâng cao

### Thêm Icon cho EXE
1. Chuẩn bị file icon (.ico)
2. Thêm vào lệnh build:
```bash
pyinstaller --onefile --windowed --icon=myicon.ico --name "ExcelMergeTool" excel_merge_tool.py
```

### Giảm kích thước file EXE
```bash
pip install pyinstaller[encryption]
pyinstaller --onefile --windowed --key=YOUR_SECRET_KEY excel_merge_tool.py
```

### Nếu EXE bị antivirus chặn
Đây là vấn đề phổ biến với PyInstaller. Cách xử lý:
1. Thêm exception trong antivirus
2. Hoặc dùng Nuitka thay PyInstaller (compile thành C)

---

## Cách share cho Team

### Option A: Share trực tiếp
- Copy file `ExcelMergeTool.exe` vào shared folder
- Gửi qua email/chat

### Option B: Đóng gói với hướng dẫn
Tạo folder chứa:
```
ExcelMergeTool/
├── ExcelMergeTool.exe
└── README.txt (hướng dẫn sử dụng)
```
Nén thành .zip và share

### Option C: Dùng Inno Setup (Tạo installer chuyên nghiệp)
- Tạo file setup.exe với wizard cài đặt
- Có thể thêm shortcut desktop, Start menu

---

## Lưu ý quan trọng

1. **Build trên Windows**: EXE chỉ chạy được trên Windows
2. **Cùng phiên bản Windows**: Nên build trên Windows cũ hơn (Win 10) để tương thích với nhiều máy
3. **Antivirus**: Một số antivirus có thể báo false positive, cần whitelist
4. **Kích thước file**: EXE sẽ khoảng 15-30MB do đóng gói cả Python runtime

---

## Troubleshooting

### Lỗi "ModuleNotFoundError" khi chạy EXE
Thêm hidden imports:
```bash
pyinstaller --onefile --windowed --hidden-import=openpyxl excel_merge_tool.py
```

### EXE không chạy, flash rồi tắt
Build không có --windowed để xem lỗi:
```bash
pyinstaller --onefile excel_merge_tool.py
```
Chạy từ cmd để xem error message

### File EXE quá lớn
Dùng UPX để nén:
```bash
pip install pyinstaller
# UPX sẽ tự động được dùng nếu có trong PATH
```
