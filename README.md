# VBA Manager - Công cụ quản lý VBA trong Word

Ứng dụng Python giúp quản lý, phân tích và phân loại tất cả VBA macros/tools trong các file Word (.docm, .dotm) trên máy tính.

## Tính năng

- **🖥️ Giao diện GUI**: Giao diện đồ họa thân thiện, dễ sử dụng (NEW!)
- **Quét và tìm kiếm**: Tìm tất cả file Word có VBA trong thư mục
- **Phân tích VBA**: Phân tích cấu trúc code, nhận diện Sub, Function, Class, Property
- **Phân loại tự động**: Tự động phân loại tools theo chức năng (Xử lý văn bản, Định dạng, Bảng biểu, File I/O, v.v.)
- **⭐ Export file VBA nguyên bản**: Trích xuất file .bas, .frm, .frx từ OLE structure (NEW!)
- **⭐ Trích xuất UserForms**: Tự động nhận diện UserForms, phân loại module thuộc UserForm nào, và export có tổ chức
- **📁 Sao chép vào dự án**: Tự động sao chép file VBA vào thư mục dự án với tổ chức theo loại (NEW!)
- **Tìm kiếm**: Tìm kiếm từ khóa trong tất cả VBA code
- **Thống kê**: Báo cáo thống kê về components, complexity, dependencies

## Cài đặt

```bash
# Cài đặt dependencies
pip install -r requirements.txt
```

## Sử dụng

### 🖥️ Giao diện GUI (Khuyến nghị!)

**Cách 1: Sử dụng file batch**
```bash
# Double-click file này trên Windows
run_gui.bat
```

**Cách 2: Chạy trực tiếp**
```bash
python gui.py
```

**Các tính năng chính trong GUI:**
1. **Quét VBA Files** - Tìm tất cả file Word có VBA
2. **Phân tích VBA** - Phân tích chi tiết cấu trúc code
3. **Phân loại Tools** - Tự động phân loại theo chức năng
4. **Trích xuất UserForms** - Export UserForms có tổ chức
5. **⭐ Export VBA Files** - Trích xuất file .bas/.frm/.frx nguyên bản
6. **⭐ Sao chép vào dự án** - Copy file vào thư mục dự án có tổ chức

👉 Xem hướng dẫn chi tiết: [GUI_GUIDE.md](GUI_GUIDE.md)

---

### 💻 Command Line Interface (CLI)

### 1. Quét file Word có VBA

```bash
python cli.py scan C:\Documents -r
```

Options:
- `-r, --recursive`: Quét đệ quy trong thư mục con
- `-o, --output`: Lưu kết quả ra file JSON

### 2. Phân tích VBA code

```bash
python cli.py analyze C:\Documents -r -o analysis.json
```

Phân tích chi tiết:
- Các Sub procedures
- Các Functions
- Properties
- Constants và Variables
- Thống kê theo loại và visibility

### 3. Phân loại VBA tools

```bash
python cli.py classify C:\Documents -r -o classification.json
```

Tự động phân loại theo:
- Xử lý văn bản
- Định dạng
- Thao tác bảng
- File I/O
- Xử lý dữ liệu
- Tự động hóa UI
- Quản lý tài liệu
- Tạo báo cáo
- Cơ sở dữ liệu
- Email
- Tùy chỉnh Ribbon
- Tiện ích

### 4. Export VBA ra files

```bash
python cli.py export C:\Documents -o exported_vba -r
```

Export tất cả VBA modules ra các file:
- `.bas` - Standard modules
- `.cls` - Class modules
- `.frm` - UserForms

### 5. Tìm kiếm trong VBA

```bash
python cli.py search "ActiveDocument" C:\Documents -r
```

Options:
- `-c, --case-sensitive`: Phân biệt hoa thường
- `-m, --max-results`: Số kết quả tối đa mỗi file (mặc định: 10)

### 6. ⭐ Trích xuất UserForms có tổ chức

```bash
python cli.py extract-userforms C:\Documents -o extracted_userforms -r
```

Tính năng đặc biệt:
- Tự động nhận diện tất cả UserForms
- Phân tích các module liên quan đến mỗi UserForm
- Export theo cấu trúc thư mục có tổ chức
- Tạo file `_info.json` với metadata cho mỗi UserForm
- Tạo file `INDEX.json` tổng hợp

Cấu trúc output:
```
extracted_userforms/
├── INDEX.json                    # Tổng hợp tất cả UserForms
├── Document1/
│   ├── UserForm1/
│   │   ├── UserForm1.frm        # Code của UserForm
│   │   ├── UserForm1.frx        # Designer code (nếu có)
│   │   ├── _info.json           # Metadata: controls, related modules
│   │   └── related_modules/     # Modules được gọi từ UserForm
│   │       ├── Module1.bas
│   │       └── Helper.cls
│   └── UserForm2/
│       └── ...
└── Document2/
    └── ...
```

Options:
- `-r, --recursive`: Quét đệ quy
- `-q, --quiet`: Không hiển thị bảng thông tin chi tiết
- `-o, --output`: Thư mục đích (bắt buộc)

## Ví dụ

### Quét tất cả VBA trong thư mục Documents

```bash
python cli.py scan "C:\Users\YourName\Documents" -r -o scan_results.json
```

### Phân loại và xuất báo cáo

```bash
python cli.py classify "C:\Users\YourName\Documents" -r -o vba_classification.json
```

### Tìm tất cả code liên quan đến Table

```bash
python cli.py search "Table" "C:\Users\YourName\Documents" -r -m 20
```

### Export tất cả VBA để backup

```bash
python cli.py export "C:\Users\YourName\Documents" -o "D:\VBA_Backup" -r
```

### ⭐ Trích xuất UserForms với phân loại module

```bash
python cli.py extract-userforms "C:\Users\YourName\Documents" -o "D:\UserForms_Organized" -r
```

Kết quả sẽ tự động:
- Phân loại module thuộc UserForm nào
- Tạo thư mục riêng cho mỗi UserForm
- Lưu các module liên quan vào thư mục `related_modules`
- Tạo file `_info.json` với thông tin chi tiết về controls và dependencies

## Cấu trúc dự án

```
VBAtool/
├── gui.py                   # 🖥️ Giao diện GUI (NEW!)
├── cli.py                   # 💻 Giao diện dòng lệnh
├── scanner.py               # Module quét và trích xuất VBA từ Word
├── vba_analyzer.py          # Module phân tích cấu trúc VBA
├── classifier.py            # Module phân loại VBA tools
├── userform_extractor.py    # Module trích xuất UserForms có tổ chức
├── vba_file_extractor.py    # ⭐ Module trích xuất file VBA nguyên bản (NEW!)
├── requirements.txt         # Dependencies
├── run_gui.bat             # Launcher cho GUI (Windows)
├── README.md               # Tài liệu chính
├── GUI_GUIDE.md            # Hướng dẫn sử dụng GUI
└── example_usage.md        # Ví dụ sử dụng CLI
```

## Yêu cầu hệ thống

- Python 3.7+
- Windows (khuyến nghị cho việc làm việc với Word files)
- Các thư viện: oletools, tabulate, colorama

## Lưu ý

- App chỉ hoạt động với file Word có macro (.docm, .dotm)
- File .docx thông thường không chứa VBA nên sẽ bị bỏ qua
- Để phân tích chính xác nhất, cần cài đặt thư viện `oletools`

## Debug và Troubleshooting

### GUI không quét ra VBA?

**Chạy debug mode:**
```bash
run_gui_debug.bat
```

**Test quét:**
```bash
python test_scan.py "C:\path\to\folder"
```

### Các vấn đề thường gặp

📖 Xem hướng dẫn chi tiết: [TROUBLESHOOTING.md](TROUBLESHOOTING.md)

**Lỗi phổ biến:**
- Không tìm thấy VBA → Kiểm tra file .docm/.dotm
- Module not found → `pip install -r requirements.txt`
- Encoding error → Đã sửa trong code mới nhất
- GUI không phản hồi → Xem tab Log hoặc dùng CLI

## License

MIT License
