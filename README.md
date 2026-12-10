# Công cụ phân tích và báo cáo dữ liệu nhân sự

Công cụ Python đọc file Excel (`.xlsx`) danh sách cán bộ, kiểm tra chất lượng dữ
liệu, thống kê và vẽ biểu đồ. Dự án dùng để thực hành phân tích dữ liệu nhân sự
trên **dữ liệu giả lập**, không dùng dữ liệu cán bộ thật.

Dự án có 4 phần:

- **`app.py`**: chương trình dòng lệnh. Hỏi đường dẫn file, tóm tắt dữ liệu, cho
  chọn tính năng, rồi xuất báo cáo Excel và biểu đồ HTML. File này cũng chứa toàn
  bộ các hàm phân tích mà giao diện và notebook dùng lại.
- **`ui.py`**: giao diện web (Streamlit). Tải file lên, xem tóm tắt, bảng và biểu
  đồ theo từng tab, tải báo cáo Excel về máy. Chạy ngay trên máy, không cần Docker
  hay máy chủ.
- **`phan_tich.ipynb`**: notebook chạy từng bước, xem bảng và biểu đồ ngay trong
  VS Code, kèm thêm các phân tích mở rộng.
- **`create_gialap.py`**: tạo file dữ liệu giả `gialap.xlsx` để thực hành.

| Phân tích | `app.py` (dòng lệnh) | `ui.py` (giao diện) | Notebook |
|---|:---:|:---:|:---:|
| Cán bộ chưa có số điện thoại (liệt kê họ tên, địa chỉ) | ✓ | ✓ | ✓ |
| Kiểm tra ngày sinh: tuổi phải từ 12 trở lên | ✓ | ✓ | ✓ |
| Cơ cấu nhân sự theo phòng ban và giới tính | | ✓ | ✓ |
| Thâm niên công tác | | ✓ | ✓ |
| Kiểm tra ngày vào làm hợp lệ | | ✓ | ✓ |

**Công nghệ:** Python, pandas (xử lý bảng), openpyxl (đọc/ghi Excel), Plotly
(biểu đồ), Streamlit (giao diện web), Faker (sinh dữ liệu giả tiếng Việt),
Jupyter (notebook).

---

## 1. Cấu trúc dự án

```text
quan-ly-nhan-su/
├── app.py                 # Các hàm phân tích + chương trình dòng lệnh
├── ui.py                  # Giao diện web (Streamlit)
├── phan_tich.ipynb        # Notebook phân tích từng bước, có biểu đồ
├── create_gialap.py       # Tạo file dữ liệu giả gialap.xlsx
├── gialap.xlsx            # Dữ liệu mẫu: 200 cán bộ giả
├── requirements.txt       # Danh sách thư viện cần cài
├── tests/
│   ├── test_app.py        # Kiểm thử phần phân tích và tạo dữ liệu giả
│   └── test_ui.py         # Kiểm thử giao diện
├── .streamlit/
│   └── config.toml        # Cấu hình giao diện: cỡ chữ, màu; chỉ mở trên máy này
├── .vscode/
│   └── settings.json      # Để VS Code tự chọn môi trường .venv
├── .gitignore
└── README.md
```

Các thư mục được tạo ra khi chạy (không đưa lên git):

| Thư mục | Tạo ra khi nào |
|---|---|
| `.venv/` | Khi tạo môi trường ảo (bước cài đặt) |
| `gialap_bao_cao/` | Khi xuất báo cáo từ `app.py` hoặc notebook. Tên thư mục là `<tên file Excel>_bao_cao` |

---

## 2. Quickstart

Cần có sẵn **Python 3.10 trở lên** và **Visual Studio Code**. Mở thư mục dự án
trong VS Code, mở Terminal (`` Ctrl+` ``), rồi chạy:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
streamlit run ui.py
```

Trình duyệt tự mở trang `http://localhost:8501` với dữ liệu mẫu `gialap.xlsx`.
Nhấn `Ctrl+C` trong Terminal để tắt.

Muốn dùng bản dòng lệnh thì chạy `python app.py`, khi được hỏi thì nhập
`gialap.xlsx` rồi chọn `3`. Kết quả nằm trong thư mục `gialap_bao_cao/`.

---

## 3. Hướng dẫn chi tiết

### 3.1. Cài đặt

**Bước 1. Cài công cụ**

1. Cài [Python](https://www.python.org/downloads/) bản 3.10 trở lên. Trên
   Windows, khi cài nhớ tích ô **Add python.exe to PATH**.
2. Cài [Visual Studio Code](https://code.visualstudio.com/).
3. Trong VS Code, vào tab Extensions (`Ctrl+Shift+X`), cài 2 extension của
   Microsoft: **Python** và **Jupyter**.

**Bước 2. Mở dự án**

Trong VS Code chọn **File > Open Folder**, chọn thư mục `quan-ly-nhan-su`. Mở
Terminal bằng **Terminal > New Terminal**.

**Bước 3. Tạo môi trường ảo**

Môi trường ảo (`.venv`) giữ thư viện của dự án tách riêng, không ảnh hưởng Python
chung của máy.

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
```

Kích hoạt thành công thì đầu dòng lệnh có chữ `(.venv)`.

> Nếu gặp lỗi *"running scripts is disabled on this system"*, chạy lệnh dưới đây
> rồi kích hoạt lại. Lệnh chỉ có tác dụng trong cửa sổ Terminal hiện tại:
>
> ```powershell
> Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
> .\.venv\Scripts\Activate.ps1
> ```

**Bước 4. Cài thư viện**

```powershell
pip install -r requirements.txt
```

Lệnh này cài pandas, openpyxl, plotly, streamlit, faker, ipykernel và nbformat.

**Bước 5. Kiểm tra cài đặt**

```powershell
python -m unittest discover -s tests -v
```

Dòng cuối hiện `OK` là cài đặt thành công.

### 3.2. Tạo dữ liệu giả `gialap.xlsx`

Dự án đã có sẵn `gialap.xlsx`. Chỉ cần làm bước này khi muốn tạo lại dữ liệu,
hoặc muốn làm giả dữ liệu từ một file xuất ra từ hệ thống thật.

```powershell
python create_gialap.py
```

Chương trình cho chọn 1 trong 2 cách:

**Cách 1. Tạo từ đầu** (mặc định): nhấn Enter 2 lần để tạo 200 hồ sơ trong
sheet `gialap`. Có thể nhập số hồ sơ khác.

**Cách 2. Giữ cấu trúc file có sẵn**: dùng khi đã xuất danh sách cán bộ từ hệ
thống quản lý ra Excel.

1. Nhập đường dẫn file Excel nguồn.
2. Nhập số thứ tự các sheet chứa dữ liệu cán bộ, cách nhau bằng dấu phẩy (ví dụ
   `1,3`).
3. Với mỗi sheet, nhập số dòng chứa tiêu đề cột (mặc định là dòng 1).
4. Nhập số hồ sơ giả muốn tạo (mặc định 20).

Chương trình xóa toàn bộ dữ liệu thật bên dưới dòng tiêu đề, giữ nguyên tiêu đề
và định dạng, rồi điền dữ liệu giả vào các cột nhận diện được: STT, mã cán bộ,
họ tên, giới tính, ngày sinh, số điện thoại, địa chỉ, email, phòng ban, chức vụ,
ngày vào làm, trạng thái, CCCD/CMND. Cột không nhận diện được sẽ để trống. Sheet
không chọn được giữ nguyên. Kết quả lưu thành `gialap.xlsx` cạnh file nguồn, file
nguồn không bị sửa.

> Sheet không chọn vẫn giữ nguyên dữ liệu gốc. Hãy mở `gialap.xlsx` kiểm tra lại
> trước khi chia sẻ, để chắc không còn thông tin cán bộ thật.

**Dữ liệu giả trông như thế nào:** họ tên 3 chữ với tên đệm khớp giới tính, số di
động 10 chữ số đầu 03/05/07/08/09, địa chỉ dạng "Số nhà + tên đường + tỉnh/thành",
email dạng `ho.dem.ten1@example.com`. Chương trình dùng seed cố định, nên chạy
nhiều lần trong cùng một ngày sẽ ra cùng một bộ dữ liệu.

**Các tình huống lỗi được cố ý chèn vào** để kiểm tra báo cáo có phát hiện đúng
không. Với 200 hồ sơ:

| Tình huống | Số hồ sơ |
|---|---|
| Thiếu số điện thoại (ô trống, chuỗi rỗng, chỉ có dấu cách) | 20 |
| Dưới 12 tuổi | 10 |
| Ngày sinh trống hoặc ghi sai (`30/02/1990`, `không rõ`...) | 8 |
| Vừa tròn 12 tuổi đúng ngày tạo file (phải được tính là **đạt**) | 1 |
| Ngày vào làm sai: 2 để trống, 2 sau ngày tạo file, 2 vào làm khi chưa đủ 18 tuổi | 6 |

Với số hồ sơ khác 200, số ca lỗi tính theo tỉ lệ (10% thiếu số điện thoại, 5%
dưới 12 tuổi, 4% ngày sinh lỗi, 3% ngày vào làm sai), ít nhất 1 ca mỗi loại. Cần
từ 4 hồ sơ trở lên mới chèn được các tình huống này.

### 3.3. Chạy chương trình phân tích `app.py`

```powershell
python app.py
```

Chương trình chạy theo các bước:

1. **Nhập đường dẫn file Excel**, ví dụ `gialap.xlsx`, hoặc dán đường dẫn đầy đủ
   (có hay không có dấu ngoặc kép đều được).
2. **Tóm tắt dữ liệu:** in danh sách sheet kèm số dòng, số cột. Nếu file có nhiều
   sheet, nhập số thứ tự sheet cần phân tích. Sau đó in số cán bộ và tên người
   đầu tiên.
3. **Chọn tính năng:**
   - `1`: liệt kê cán bộ chưa có số điện thoại (họ tên, địa chỉ).
   - `2`: kiểm tra ngày sinh. Đạt khi từ 12 tuổi trở lên. Không đạt khi dưới 12
     tuổi, hoặc ngày sinh trống/không đọc được.
   - `3`: chạy cả hai.
4. **Nhận diện cột:** chương trình tự tìm các cột họ tên, địa chỉ, số điện thoại,
   ngày sinh theo tên cột tiếng Việt phổ biến (ví dụ "Họ và tên", "SĐT", "Ngày
   tháng năm sinh"). Nếu không tìm được, chương trình in danh sách cột để bạn chọn
   bằng số thứ tự.
5. **Xuất báo cáo** vào thư mục `<tên file>_bao_cao/` nằm cạnh file Excel đầu vào:

| File | Nội dung |
|---|---|
| `bao_cao_nhan_su.xlsx` | Sheet `Tong quan` (các con số tổng hợp), `Thieu so dien thoai`, `Kiem tra ngay sinh`. Cột "Dòng Excel" cho biết dòng tương ứng trong file gốc. |
| `bieu_do_so_dien_thoai.html` | Biểu đồ số người đã có / chưa có số điện thoại |
| `bieu_do_kiem_tra_tuoi.html` | Biểu đồ kết quả kiểm tra ngày sinh |

Mở file `.html` bằng trình duyệt để xem biểu đồ. Có thể rê chuột lên cột để xem
số liệu.

### 3.4. Dùng giao diện web `ui.py`

```powershell
streamlit run ui.py
```

Trình duyệt tự mở `http://localhost:8501`. Nếu không tự mở, hãy copy địa chỉ đó
vào trình duyệt. Trang chạy ngay trên máy bạn: file tải lên không bị gửi đi đâu.
Nhấn `Ctrl+C` trong Terminal để tắt.

**Thanh bên trái:**

1. **Dữ liệu:** chọn *File mẫu gialap.xlsx* hoặc *Tải file lên* rồi chọn file
   `.xlsx`. Nếu file có nhiều sheet thì chọn sheet. **Ngày kiểm tra** là ngày dùng
   để tính tuổi và thâm niên, mặc định là hôm nay.
2. **Báo cáo:** nút **Tải báo cáo Excel** tải về một file gồm sheet tổng quan và
   kết quả của tất cả các phân tích.

**Phần chính:** dòng tóm tắt (tên file, sheet, người đầu tiên, ngày kiểm tra), 5
thẻ chỉ số tổng hợp, và 6 tab:

| Tab | Nội dung |
|---|---|
| Số điện thoại | Biểu đồ đã có / chưa có, danh sách người chưa có số điện thoại |
| Ngày sinh | Biểu đồ kết quả kiểm tra, phân bố tuổi, danh sách người không đạt |
| Cơ cấu phòng ban | Biểu đồ cột chồng theo giới tính, bảng số liệu (chỉ tính người đang công tác) |
| Thâm niên | Phân bố theo nhóm thâm niên, bảng thâm niên theo phòng ban |
| Ngày vào làm | Số ca theo từng loại lỗi, danh sách cần xem lại |
| Dữ liệu gốc | Toàn bộ sheet đang phân tích |

Rê chuột lên biểu đồ để xem số liệu. Bấm vào tiêu đề cột của bảng để sắp xếp.

**Nhận diện cột:** giao diện tự tìm 8 cột theo tên cột tiếng Việt phổ biến: họ
tên, địa chỉ, số điện thoại, ngày sinh, giới tính, phòng ban, ngày vào làm, trạng
thái (ví dụ "Họ và tên", "SĐT", "Ngày tháng năm sinh", "Đơn vị"). Tab **Dữ liệu
gốc** cho biết cột nào đã được nhận diện. File thiếu cột nào thì các tab cần cột
đó hiện thông báo thay vì báo lỗi. Muốn phân tích được, hãy đổi tên cột trong
file Excel cho khớp.

**Đổi cỡ chữ, màu:** chỉnh mục `[theme]` trong `.streamlit/config.toml`, ví dụ
`baseFontSize` (cỡ chữ), `baseFontWeight` (độ đậm), `primaryColor` (màu chủ đạo).

### 3.5. Phân tích bằng notebook `phan_tich.ipynb`

Notebook dùng lại các hàm trong `app.py`, nên kết quả giống hệt giao diện và
chương trình dòng lệnh. Notebook hợp để thử nghiệm: sửa code trong từng ô và xem
kết quả ngay.

1. Mở `phan_tich.ipynb` trong VS Code.
2. Bấm **Select Kernel** ở góc trên bên phải, chọn **Python Environments**, rồi
   chọn **.venv**.
3. Bấm **Run All**, hoặc chạy từng ô bằng `Shift+Enter`.

| Mục | Nội dung |
|---|---|
| 1 | Cài đặt và đọc file. Đổi `FILE_EXCEL` để phân tích file khác. `NGAY_KIEM_TRA` là ngày dùng để tính tuổi và thâm niên. |
| 2 | Nhận diện cột. Cột nào hiện `None` thì gán tay, ví dụ `COT["phone"] = "Điện thoại di động"`. |
| 3 | Cán bộ chưa có số điện thoại, kèm biểu đồ |
| 4 | Kiểm tra ngày sinh, kèm biểu đồ kết quả và phân bố tuổi |
| 5 | Cơ cấu nhân sự đang công tác theo phòng ban và giới tính |
| 6 | Thâm niên công tác theo nhóm và theo phòng ban |
| 7 | Ngày vào làm không hợp lệ: trống, sau ngày kiểm tra, hoặc vào làm khi chưa đủ 18 tuổi |
| 8 | Kiểm tra nhanh: so kết quả với các con số đã biết của file mẫu |
| 9 | Xuất báo cáo Excel và biểu đồ HTML, giống `app.py` |

Mục 8 chỉ áp dụng cho `gialap.xlsx` tạo **cùng ngày** với ngày chạy notebook,
vì tuổi được tính theo ngày hiện tại. Nếu mục 8 báo lệch, chạy lại
`python create_gialap.py` để tạo lại dữ liệu rồi chạy lại notebook.

### 3.6. Chạy kiểm thử

```powershell
python -m unittest discover -s tests -v
```

Kiểm thử bao gồm: nhận diện cột, tính tuổi, phát hiện thiếu số điện thoại và
ngày sinh không hợp lệ, cơ cấu phòng ban, thâm niên, kiểm tra ngày vào làm, xuất
báo cáo, chạy `app.py` từ đầu đến cuối, tạo dữ liệu giả theo cả 2 cách, và chạy
giao diện `ui.py` (không cần mở trình duyệt).

### 3.7. Xử lý lỗi thường gặp

| Lỗi | Cách xử lý |
|---|---|
| `running scripts is disabled on this system` khi kích hoạt `.venv` | Xem ghi chú ở Bước 3, mục 3.1 |
| `streamlit : The term 'streamlit' is not recognized` | Chưa kích hoạt `.venv`. Kích hoạt lại, hoặc chạy `python -m streamlit run ui.py` |
| Lần đầu chạy Streamlit hỏi email (`Email:`) | Không bắt buộc: nhấn Enter để bỏ qua. Câu hỏi chỉ xuất hiện một lần |
| Trang giao diện không tự mở | Mở trình duyệt, vào `http://localhost:8501`. Nếu cổng đã bận, Streamlit dùng cổng khác (8502...) và in địa chỉ ra Terminal |
| `ModuleNotFoundError: No module named 'pandas'` (hoặc thư viện khác) | Chưa kích hoạt `.venv`, hoặc chưa cài thư viện. Kích hoạt `.venv` rồi chạy lại `pip install -r requirements.txt` |
| Notebook báo `notebook controller is DISPOSED` | Nhấn `Ctrl+Shift+P`, chọn **Developer: Reload Window**, rồi chọn lại kernel `.venv`. Nếu vẫn lỗi, cập nhật extension **Jupyter** trong tab Extensions |
| Notebook báo `NameError: name ... is not defined` | Ô số 1 chưa chạy, hoặc kernel vừa khởi động lại. Chạy lại ô số 1, hoặc bấm **Run All** |
| `Không tìm thấy file` khi nhập đường dẫn | Kiểm tra lại đường dẫn. Đường dẫn tương đối như `gialap.xlsx` tính từ thư mục đang mở Terminal |
| `Không đọc được file Excel` | File đang mở trong Excel hoặc bị hỏng. Đóng Excel rồi chạy lại |
| `Chương trình hiện hỗ trợ file .xlsx.` | File cũ dạng `.xls`. Mở bằng Excel, chọn **Save As > Excel Workbook (.xlsx)** |

---

## Lưu ý về dữ liệu cá nhân

- Chỉ dùng dữ liệu giả lập khi thực hành. Dùng `create_gialap.py` (cách 2) để
  thay dữ liệu thật bằng dữ liệu giả trước khi làm việc với file.
- Không tải dữ liệu nhân sự thật lên các dịch vụ AI công cộng.
- Không chia sẻ thư mục báo cáo nếu được tạo từ dữ liệu thật, vì báo cáo chứa họ
  tên, địa chỉ, ngày sinh của cán bộ.
