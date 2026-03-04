# 📁 Tạo Folder & File từ Excel

Công cụ tự động đọc file Excel và tạo cấu trúc thư mục + file `.md` tương ứng.

---

## 📋 Yêu cầu

- **Windows 10** trở lên
- **Python 3.8+** ([Tải tại đây](https://www.python.org/downloads/))

> ⚠️ Khi cài Python, **nhớ tick ✅ "Add Python to PATH"** ở màn hình đầu tiên.

---

## 🚀 Hướng dẫn cài đặt (chỉ cần làm 1 lần)

### Bước 1: Tải project về

Tải toàn bộ thư mục này về máy (hoặc clone từ Git), ví dụ đặt ở `D:\gsheet-folder-spliter`.

### Bước 2: Mở Terminal

- Nhấn phím `Windows`, gõ **cmd**, nhấn Enter.
- Di chuyển đến thư mục project:

```
cd D:\gsheet-folder-spliter
```

### Bước 3: Tạo môi trường ảo (virtual environment)

```
python -m venv venv
```

### Bước 4: Kích hoạt môi trường ảo

```
venv\Scripts\activate
```

> Khi kích hoạt thành công, bạn sẽ thấy `(venv)` xuất hiện ở đầu dòng lệnh.

### Bước 5: Cài thư viện cần thiết

```
pip install openpyxl
```

---

## ▶️ Cách chạy

### 1. Chuẩn bị file Excel

Đặt file Excel (ví dụ: `Find University Practice.xlsx`) vào **cùng thư mục** với file `generate_folders.py`.

> **Cấu trúc file Excel:**
>
> | Cột B (Tên trường) | Cột C (GPA) | Cột D (TOEFL) | ... |
> |---|---|---|---|
> | Amherst College | 3.89 | 100 | ... |
> | MIT | 4.0 | 110 | ... |
>
> - **Cột B** → Tạo tên thư mục: `Ten_truong_Amherst_College/`
> - **Cột C trở đi** → Tạo file `.md` với tên = header, nội dung = data trong ô

### 2. Chạy chương trình

Mở Terminal, kích hoạt môi trường ảo (nếu chưa), rồi chạy:

```
venv\Scripts\activate
python generate_folders.py
```

### 3. Chọn chức năng từ menu

```
==================================================
  FOLDER GENERATOR FROM EXCEL
==================================================
  1. Generate all folders & files
  2. Delete all (with confirmation)
  0. Exit
==================================================
Choose an option:
```

| Phím | Chức năng |
|---|---|
| `1` | Tạo toàn bộ thư mục và file `.md` vào thư mục `result/` |
| `2` | Xoá toàn bộ thư mục `result/` (sẽ hỏi xác nhận y/n) |
| `0` | Thoát chương trình |

### 4. Xem kết quả

Sau khi chạy xong, mở thư mục `result/` để xem kết quả:

```
result/
├── Ten_truong_Amherst_College/
│   ├── GPA.md              ← nội dung: 3.89
│   ├── TOEFL.md            ← nội dung: 100
│   └── ...
├── Ten_truong_MIT/
│   ├── GPA.md              ← nội dung: 4.0
│   └── ...
└── ...
```

---

## ⚙️ Tuỳ chỉnh

Nếu muốn thay đổi file Excel hoặc sheet, mở file `generate_folders.py` và sửa 3 dòng đầu:

```python
EXCEL_FILE = 'Find University Practice.xlsx'   # Tên file Excel
SHEET_NAME = 'Chọn tên học sinh'               # Tên sheet
OUTPUT_DIR = 'result'                          # Thư mục kết quả
FOLDER_COL = 2                                 # Cột dùng làm tên folder (2 = cột B)
```

---

## 📌 Mô tả các hàm trong code

| Hàm | Nhiệm vụ |
|---|---|
| `remove_diacritics()` | Bỏ dấu tiếng Việt |
| `sanitize_name()` | Làm sạch tên file/folder |
| `make_label()` | Ghép header + data thành label |
| `load_worksheet()` | Load worksheet từ Excel |
| `get_headers()` | Đọc headers từ row 1 |
| `get_md_columns()` | Xác định cột nào tạo file `.md` |
| `create_folder_for_row()` | Tạo folder cho 1 row |
| `create_md_files_for_row()` | Tạo các file `.md` trong folder |
| `generate_all()` | Điều phối toàn bộ quá trình tạo |
| `delete_all()` | Xoá toàn bộ output (có confirm y/n) |