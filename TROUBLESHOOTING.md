# Troubleshooting - Xử lý lỗi VBA Manager

## Vấn đề 1: GUI không quét ra VBA

### Nguyên nhân có thể:
1. **File không phải .docm/.dotm**: File .docx thông thường không chứa VBA
2. **Đường dẫn sai**: Đường dẫn không tồn tại hoặc không có quyền truy cập
3. **File Word bị lỗi**: File bị corrupt hoặc không có VBA project

### Cách khắc phục:

**Bước 1: Kiểm tra file**
```bash
# Chạy script test
python test_scan.py "C:\path\to\folder"
```

**Bước 2: Kiểm tra extension**
- Đảm bảo file có đuôi `.docm` hoặc `.dotm`
- File `.docx` KHÔNG chứa VBA

**Bước 3: Chạy GUI ở debug mode**
```bash
# Double click file này để xem console output
run_gui_debug.bat
```

**Bước 4: Kiểm tra trong Word**
- Mở file Word
- Nhấn Alt+F11 để mở VBA Editor
- Kiểm tra xem có module nào không

### Ví dụ lỗi thường gặp:

**Lỗi: "Không tìm thấy VBA project"**
```
Nguyên nhân: File không chứa VBA macros
Giải pháp: Chỉ quét file .docm/.dotm có macro
```

**Lỗi: "Permission denied"**
```
Nguyên nhân: Không có quyền đọc file
Giải pháp: Chạy với quyền Administrator hoặc thay đổi permissions
```

**Lỗi: "oletools not found"**
```
Nguyên nhân: Chưa cài oletools
Giải pháp: pip install oletools
```

## Vấn đề 2: Không thấy console output

### Console bị ẩn

**Giải pháp 1: Dùng file debug**
```bash
run_gui_debug.bat
```

**Giải pháp 2: Chạy từ terminal**
```bash
python gui.py
```

**Giải pháp 3: Xem log trong GUI**
- Chuyển sang tab "Log" trong GUI
- Tất cả output sẽ hiển thị ở đây

## Vấn đề 3: Lỗi encoding

### Lỗi: "charmap codec can't encode character"

**Đã sửa trong code:**
- Tất cả file operations đều có `errors='ignore'`
- Ký tự đặc biệt sẽ được bỏ qua

**Nếu vẫn lỗi:**
```bash
# Set encoding cho Windows
set PYTHONIOENCODING=utf-8
python gui.py
```

## Vấn đề 4: Export VBA thất bại

### Không extract được file .bas/.frm/.frx

**Kiểm tra:**
1. File Word có thực sự chứa VBA không?
2. Có bật checkbox "Trích xuất file gốc" không?
3. Thư mục đích có quyền ghi không?

**Debug:**
```python
# Test trực tiếp
from vba_file_extractor import VBAFileExtractor

extractor = VBAFileExtractor()
files = extractor.extract_vba_files_from_word("path/to/file.docm", "output_dir")
print(files)
```

## Vấn đề 5: GUI không phản hồi

### Đang xử lý file lớn

**Giải pháp:**
- Đợi progress bar hoàn thành
- Xem tab "Log" để biết tiến trình
- Chia nhỏ file thành nhiều batch

### Lỗi threading

**Giải pháp:**
- Đóng GUI và mở lại
- Dùng CLI thay vì GUI:
  ```bash
  python cli.py scan "C:\path" -r
  ```

## Vấn đề 6: Thiếu dependencies

### Module not found

**Cài đặt đầy đủ:**
```bash
pip install -r requirements.txt
```

**Hoặc cài từng package:**
```bash
pip install oletools
pip install olefile
pip install tabulate
pip install colorama
```

## Vấn đề 7: File quá lớn

### Out of memory

**Giải pháp:**
1. Xử lý từng file một thay vì toàn bộ thư mục
2. Tắt "Quét đệ quy" nếu có nhiều file
3. Dùng CLI để có control tốt hơn

## Debug Mode

### Bật debug output

**Trong GUI:**
- Tất cả log đã được in ra console
- Chạy `run_gui_debug.bat` để xem

**Trong CLI:**
- CLI đã có output chi tiết
- Dùng `-v` flag (nếu có) để verbose mode

### Xem traceback chi tiết

**Đã tích hợp:**
- Mọi exception đều có traceback
- Hiển thị trong log và messagebox

## Test từng chức năng

### 1. Test scan
```bash
python test_scan.py "C:\Documents"
```

### 2. Test CLI
```bash
python cli.py scan "C:\Documents" -r
```

### 3. Test import
```python
python -c "from scanner import WordScanner; print('OK')"
python -c "from vba_analyzer import VBAAnalyzer; print('OK')"
python -c "from vba_file_extractor import VBAFileExtractor; print('OK')"
```

## Liên hệ và báo lỗi

### Thu thập thông tin khi báo lỗi:

1. **Python version:**
   ```bash
   python --version
   ```

2. **Installed packages:**
   ```bash
   pip list | findstr "oletools olefile tabulate colorama"
   ```

3. **Lỗi chi tiết:**
   - Chạy `run_gui_debug.bat`
   - Copy toàn bộ output
   - Copy traceback từ tab Log

4. **File mẫu:**
   - Nếu có thể, cung cấp file Word gây lỗi (không chứa thông tin nhạy cảm)

## Tips

### Tăng tốc độ quét

1. Tắt "Quét đệ quy" nếu không cần
2. Chỉ quét thư mục có file Word
3. Loại trừ thư mục không cần thiết

### Tối ưu memory

1. Quét từng file một
2. Không export tất cả cùng lúc
3. Dùng CLI cho file lớn

### Backup an toàn

1. Export ra thư mục mới trước
2. Kiểm tra kết quả
3. Mới copy vào project
