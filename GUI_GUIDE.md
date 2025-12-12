# Hướng dẫn sử dụng VBA Manager GUI

## Khởi động

### Cách 1: Sử dụng file batch (Windows)
```bash
# Double-click file này
run_gui.bat
```

### Cách 2: Chạy trực tiếp
```bash
python gui.py
```

## Giao diện chính

Giao diện VBA Manager gồm 4 phần chính:

### 1. Cấu hình (Input Section)

**Thư mục quét:**
- Click "Thêm thư mục" để chọn thư mục chứa file Word
- Click "Thêm file" để chọn file Word cụ thể (.docm, .dotm)
- Click "Xóa" để xóa mục đã chọn

**Thư mục đích:**
- Click "Chọn..." để chọn nơi lưu kết quả export

**Tùy chọn:**
- ☑ **Quét đệ quy**: Quét cả thư mục con
- ☑ **Tổ chức theo loại**: Tự động tạo thư mục Modules/, Classes/, Forms/
- ☑ **Trích xuất file gốc (.bas/.frm/.frx)**: Sao chép file VBA nguyên bản thay vì chỉ text

### 2. Chức năng (Actions)

**6 chức năng chính:**

#### 1. Quét VBA Files
- Quét tất cả file Word trong danh sách
- Hiển thị số lượng modules trong mỗi file
- Kết quả hiển thị trong tab "Danh sách Files"

#### 2. Phân tích VBA
- Phân tích chi tiết cấu trúc code
- Nhận diện Sub, Function, Property, Class
- Hiển thị số lượng components trong mỗi module
- Kết quả hiển thị trong tab "Log"

#### 3. Phân loại Tools
- Tự động phân loại VBA tools theo chức năng:
  - Xử lý văn bản
  - Định dạng
  - Thao tác bảng
  - File I/O
  - Database
  - Email
  - v.v.
- Hiển thị số lượng tools trong mỗi nhóm

#### 4. Trích xuất UserForms
- Tự động nhận diện tất cả UserForms
- Phân tích module liên quan đến mỗi UserForm
- Export có tổ chức theo cấu trúc:
  ```
  UserForms/
  ├── Document1/
  │   ├── UserForm1/
  │   │   ├── UserForm1.frm
  │   │   ├── _info.json
  │   │   └── related_modules/
  │   └── UserForm2/
  └── Document2/
  ```
- Tạo file INDEX.json tổng hợp

#### 5. Export VBA Files ⭐
- **Tính năng MỚI**: Trích xuất file VBA nguyên bản!
- Nếu bật "Trích xuất file gốc":
  - Sao chép trực tiếp file .bas, .frm, .frx từ OLE structure
  - Giữ nguyên định dạng và metadata
  - Có thể import trực tiếp vào VBA Editor
- Nếu tắt:
  - Export dưới dạng text thông thường
- Cấu trúc output:
  ```
  VBA_Export/
  ├── Document1/
  │   ├── Module1.bas
  │   ├── Class1.cls
  │   ├── UserForm1.frm
  │   └── UserForm1.frx
  └── Document2/
  ```

#### 6. Sao chép vào dự án ⭐
- Sao chép file VBA đã export vào thư mục dự án của bạn
- Nếu bật "Tổ chức theo loại":
  ```
  YourProject/
  ├── Modules/
  │   ├── Module1.bas
  │   └── Module2.bas
  ├── Classes/
  │   └── Class1.cls
  └── Forms/
      ├── UserForm1.frm
      └── UserForm1.frx
  ```
- Nếu tắt: Sao chép tất cả vào cùng thư mục

### 3. Kết quả (Results)

**Tab 1: Danh sách Files**
- Hiển thị cây thư mục file Word và modules
- Thông tin: Tên, Loại, Số modules, Đường dẫn
- Có thể expand/collapse để xem chi tiết

**Tab 2: Log**
- Hiển thị log chi tiết của tất cả thao tác
- Tự động scroll xuống dòng mới nhất
- Có thể copy log để lưu lại

### 4. Status Bar
- Hiển thị trạng thái hiện tại
- Progress bar khi đang xử lý

## Workflow đề xuất

### Workflow 1: Quét và Export VBA nguyên bản

1. **Thêm thư mục/file**
   - Click "Thêm thư mục" hoặc "Thêm file"
   - Chọn nơi chứa file Word có VBA

2. **Cấu hình**
   - Chọn thư mục đích
   - Bật "Quét đệ quy" nếu có nhiều thư mục con
   - Bật "Trích xuất file gốc (.bas/.frm/.frx)" ✓
   - Bật "Tổ chức theo loại" ✓

3. **Quét files**
   - Click "1. Quét VBA Files"
   - Đợi quét xong, kiểm tra kết quả trong tab "Danh sách Files"

4. **Export**
   - Click "5. Export VBA Files"
   - File .bas, .frm, .frx sẽ được trích xuất vào thư mục đích

5. **Sao chép vào dự án**
   - Click "6. Sao chép vào dự án"
   - Chọn thư mục VBA project của bạn
   - Files sẽ được tổ chức vào Modules/, Classes/, Forms/

### Workflow 2: Phân tích và quản lý UserForms

1. **Quét files** (bước 1-3 như trên)

2. **Trích xuất UserForms**
   - Click "4. Trích xuất UserForms"
   - Xem kết quả trong thư mục UserForms/
   - Mở INDEX.json để xem tổng quan

3. **Kiểm tra module liên quan**
   - Vào từng thư mục UserForm
   - Xem file _info.json để biết:
     - Controls trong UserForm
     - Modules liên quan
   - Kiểm tra thư mục related_modules/

### Workflow 3: Phân tích và phân loại tools

1. **Quét files**

2. **Phân tích**
   - Click "2. Phân tích VBA"
   - Xem log để biết số components trong mỗi module

3. **Phân loại**
   - Click "3. Phân loại Tools"
   - Xem log để biết tools được phân vào nhóm nào

4. **Export và tổ chức**
   - Export theo workflow 1
   - Tự sắp xếp code theo phân loại

## Tính năng nổi bật

### ⭐ Trích xuất file VBA nguyên bản

**Lợi ích:**
- File .bas, .frm, .frx có thể import trực tiếp vào VBA Editor
- Giữ nguyên format và metadata
- Không mất thông tin khi chuyển đổi

**Cách sử dụng:**
1. Bật checkbox "Trích xuất file gốc (.bas/.frm/.frx)"
2. Click "5. Export VBA Files"
3. Files được trích xuất từ OLE structure của Word

**Khác biệt với export text:**
- Export text: Chỉ lưu source code dưới dạng UTF-8
- Export file gốc: Sao chép nguyên file từ vbaProject.bin

### ⭐ Tổ chức theo loại

**Khi BẬT:**
```
YourProject/
├── Modules/      # .bas files
├── Classes/      # .cls files
└── Forms/        # .frm, .frx files
```

**Khi TẮT:**
```
YourProject/
├── Module1.bas
├── Class1.cls
├── UserForm1.frm
└── UserForm1.frx
```

### ⭐ Xử lý đa luồng

- Tất cả thao tác chạy trong background thread
- GUI không bị đóng băng khi xử lý
- Có thể cancel bằng cách đóng cửa sổ

## Tips và Tricks

### 1. Quét nhanh
- Tắt "Quét đệ quy" nếu chỉ quét một thư mục
- Thêm file trực tiếp thay vì thư mục

### 2. Export hiệu quả
- Luôn bật "Trích xuất file gốc" để có file .bas/.frm/.frx chính xác
- Bật "Tổ chức theo loại" để dễ quản lý

### 3. Xem log chi tiết
- Chuyển sang tab "Log" để xem tiến trình
- Copy log để lưu lại hoặc báo lỗi

### 4. Xử lý file lớn
- Chia nhỏ thành nhiều batch
- Export từng Word file riêng lẻ

## Troubleshooting

### GUI không mở được
```bash
# Kiểm tra Python đã cài chưa
python --version

# Cài đặt dependencies
pip install -r requirements.txt
```

### Lỗi "Không tìm thấy VBA project"
- File Word phải có extension .docm hoặc .dotm
- File .docx thông thường không chứa VBA
- Kiểm tra file có thực sự chứa macro không

### Lỗi "Module olefile not found"
```bash
pip install olefile
```

### Export file gốc bị lỗi
- Thử tắt "Trích xuất file gốc" và export dưới dạng text
- Kiểm tra file Word không bị corrupt
- Update oletools: `pip install --upgrade oletools`

### Sao chép vào dự án thất bại
- Phải Export VBA trước khi sao chép
- Kiểm tra quyền ghi vào thư mục đích
- Đảm bảo không có file đang mở trong VBA Editor

## Phím tắt

- **Ctrl+O**: Thêm file (không có - cần thêm vào code)
- **Ctrl+W**: Đóng cửa sổ
- **F5**: Refresh (không có - cần thêm vào code)

## Các file tạo ra

### Export VBA Files
```
VBA_Export/
├── Document1/
│   ├── Module1.bas
│   ├── Class1.cls
│   └── UserForm1.frm
└── Document2/
```

### Extract UserForms
```
UserForms/
├── INDEX.json
├── Document1/
│   └── UserForm1/
│       ├── UserForm1.frm
│       ├── _info.json
│       └── related_modules/
└── Document2/
```

## Kết hợp với CLI

GUI và CLI có thể dùng kết hợp:

```bash
# Dùng GUI để quét và phân tích
# Sau đó dùng CLI để export với options nâng cao

python cli.py extract-userforms "C:\Documents" -o output -r -q
```

## Yêu cầu hệ thống

- Python 3.7+
- Windows (khuyến nghị)
- Màn hình: 1200x800 trở lên
- RAM: 2GB+ (cho file Word lớn)
