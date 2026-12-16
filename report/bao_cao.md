<div align="center">

**ĐẠI HỌC BÁCH KHOA HÀ NỘI**<br>
**TRƯỜNG CÔNG NGHỆ THÔNG TIN VÀ TRUYỀN THÔNG**

<br>

<img src="../images/logo_soict.png" alt="Logo Trường Công nghệ Thông tin và Truyền thông, Đại học Bách khoa Hà Nội" width="360">

# BÁO CÁO PROJECT 1

## XÂY DỰNG CÔNG CỤ HỖ TRỢ PHÂN TÍCH<br>VÀ BÁO CÁO DỮ LIỆU NHÂN SỰ

<br>

<table>
  <tr><td><b>Sinh viên thực hiện</b></td><td>……</td></tr>
  <tr><td><b>MSSV</b></td><td>……</td></tr>
  <tr><td><b>Lớp</b></td><td>……</td></tr>
  <tr><td><b>Giảng viên hướng dẫn</b></td><td>……</td></tr>
  <tr><td><b>Mã nguồn</b></td><td><a href="../README.md">README.md</a> của dự án</td></tr>
</table>

<br>

*Hà Nội, tháng 12 năm 2026*

</div>

---

## MỤC LỤC

- [GIỚI THIỆU](#giới-thiệu)
- [TÁC GIẢ](#tác-giả)
- [MÔI TRƯỜNG HOẠT ĐỘNG](#môi-trường-hoạt-động)
- [HƯỚNG DẪN CÀI ĐẶT VÀ CHẠY THỬ](#hướng-dẫn-cài-đặt-và-chạy-thử)
- [NGUYÊN LÝ CƠ BẢN](#nguyên-lý-cơ-bản)
  - [TÍCH HỢP HỆ THỐNG](#tích-hợp-hệ-thống)
  - [CÁC THUẬT TOÁN CƠ BẢN](#các-thuật-toán-cơ-bản)
  - [THIẾT KẾ CƠ SỞ DỮ LIỆU](#thiết-kế-cơ-sở-dữ-liệu)
  - [CÁC PAYLOAD](#các-payload)
  - [ĐẶC TẢ HÀM](#đặc-tả-hàm)
  - [PHÁT SINH](#phát-sinh)
- [KẾT QUẢ](#kết-quả)
- [KẾT LUẬN](#kết-luận)
- [PHỤ LỤC: DANH SÁCH KIỂM THỬ TỰ ĐỘNG](#phụ-lục-danh-sách-kiểm-thử-tự-động)

## GIỚI THIỆU

__Đề bài:__ Project 1. Xây dựng công cụ hỗ trợ phân tích và báo cáo dữ liệu nhân
sự. Từ khóa: Excel, Python, pandas, openpyxl, calamine, plotly.

- Chương trình hỏi đường dẫn file Excel, tóm tắt dữ liệu (số cán bộ, tên người
  đầu tiên), cho người dùng chọn tính năng, rồi thống kê và vẽ biểu đồ.
- Tính năng 1: liệt kê cán bộ chưa có số điện thoại, hiển thị họ tên và địa chỉ.
- Tính năng 2: kiểm tra ngày sinh, tuổi phải từ 12 trở lên.
- Dữ liệu dùng để thử là dữ liệu giả lập, lưu trong file `gialap.xlsx`.

__Hướng tiếp cận:__

- Đọc file Excel bằng **pandas**, dùng **openpyxl** làm engine đọc/ghi `.xlsx`.
- Tự nhận diện cột theo tên cột tiếng Việt (bỏ dấu, so khớp với danh sách tên gọi
  khác nhau như "Họ và tên", "SĐT", "Ngày tháng năm sinh"), nên chạy được với
  nhiều mẫu file mà không phải sửa code.
- Tách riêng phần **phân tích** (`app.py`) khỏi phần **giao diện**. Cùng một bộ
  hàm phân tích được dùng lại ở 3 nơi: chương trình dòng lệnh, notebook và giao
  diện web.
- Sinh dữ liệu giả bằng **Faker** (tiếng Việt), **cố ý chèn sẵn các ca lỗi** với
  số lượng biết trước, để kiểm chứng công cụ phát hiện đúng và đủ.
- Vẽ biểu đồ bằng **Plotly**, làm giao diện web bằng **Streamlit**.

__Sản phẩm:__

1. Liệt kê cán bộ chưa có số điện thoại (họ tên, địa chỉ, dòng trong file Excel).
2. Kiểm tra ngày sinh: đủ 12 tuổi, dưới 12 tuổi, hoặc ngày sinh trống/sai.
3. Cơ cấu nhân sự đang công tác theo phòng ban và giới tính.
4. Thâm niên công tác theo nhóm năm và theo phòng ban.
5. Kiểm tra ngày vào làm: trống, sau ngày kiểm tra, hoặc vào làm khi chưa đủ 18
   tuổi.
6. Xuất báo cáo ra file Excel và biểu đồ HTML.

Sản phẩm có 3 cách dùng:

| Thành phần | Mô tả | Tính năng |
|---|---|---|
| `app.py` | Chương trình dòng lệnh, đúng luồng của đề bài | 1, 2, 6 |
| `ui.py` | Giao diện web chạy trên máy (Streamlit) | 1–6 |
| `phan_tich.ipynb` | Notebook chạy từng bước, xem bảng và biểu đồ ngay | 1–6 |

- Ảnh chụp minh họa:\
  ![Giao diện web, tab Cơ cấu phòng ban](../images/03_co_cau_phong_ban.png)

## TÁC GIẢ

- Tên nhóm: ……
- Thành viên trong nhóm

  |STT|Họ tên|MSSV|Công việc|
  |--:|--|--|--|
  |1|……|……|Toàn bộ dự án|

## MÔI TRƯỜNG HOẠT ĐỘNG

- **Phần cứng:** một máy tính cá nhân. Không cần máy chủ, không cần cơ sở dữ
  liệu, không cần mạng sau khi đã cài thư viện.
- **Hệ điều hành:** đã chạy thử trên Windows 10 Pro 64-bit. Code thuần Python nên
  chạy được trên macOS và Linux.
- **Phần mềm:**

  |Thành phần|Phiên bản đã dùng|Vai trò|
  |--|--|--|
  |Python|3.14.5 (yêu cầu ≥ 3.10)|Ngôn ngữ lập trình|
  |Visual Studio Code|extension Python, Jupyter|Soạn code, chạy notebook|
  |pandas|3.1.2|Đọc Excel, xử lý bảng, thống kê|
  |openpyxl|3.1.5|Engine đọc/ghi `.xlsx`, giữ định dạng khi tạo dữ liệu giả|
  |plotly|7.2.0|Vẽ biểu đồ tương tác, xuất HTML|
  |streamlit|1.68.0|Giao diện web chạy trên máy|
  |Faker|40.69.0|Sinh họ tên, địa chỉ tiếng Việt giả|
  |ipykernel, nbformat|7.4.0, 5.11.1|Chạy notebook trong VS Code|

- **Mạng:** giao diện web chỉ mở trên `localhost` (cấu hình trong
  `.streamlit/config.toml`), máy khác trong mạng LAN không truy cập được. Đã tắt
  gửi thống kê sử dụng của Streamlit. File tải lên chỉ xử lý trong bộ nhớ.

Sơ đồ tích hợp:

```mermaid
flowchart LR
    U([Người dùng])
    G["create_gialap.py<br/>Sinh dữ liệu giả"]
    X[("File Excel<br/>gialap.xlsx")]
    A["app.py<br/>Hàm phân tích"]
    C["app.py<br/>Dòng lệnh"]
    N["phan_tich.ipynb<br/>Notebook"]
    W["ui.py<br/>Giao diện web"]
    R[("Báo cáo<br/>.xlsx + .html")]
    G --> X
    X --> A
    A --> C & N & W
    U --> C & N & W
    C & N & W --> R
```

## HƯỚNG DẪN CÀI ĐẶT VÀ CHẠY THỬ

### Cấu trúc thư mục

```text
quan-ly-nhan-su/
├── app.py                 # Các hàm phân tích + chương trình dòng lệnh
├── ui.py                  # Giao diện web (Streamlit)
├── phan_tich.ipynb        # Notebook phân tích từng bước
├── create_gialap.py       # Tạo file dữ liệu giả gialap.xlsx
├── gialap.xlsx            # Dữ liệu mẫu: 200 cán bộ giả
├── requirements.txt       # Danh sách thư viện
├── tests/
│   ├── test_app.py        # Kiểm thử phân tích và sinh dữ liệu giả
│   └── test_ui.py         # Kiểm thử giao diện
├── images/                # Ảnh chụp dùng trong README và báo cáo
├── report/
│   └── bao_cao.md         # Báo cáo này
├── .streamlit/config.toml # Cấu hình giao diện, chỉ mở trên localhost
├── .vscode/settings.json  # VS Code tự chọn môi trường .venv
└── README.md
```

Thư mục `.venv/` (môi trường ảo) và `gialap_bao_cao/` (báo cáo xuất ra) được tạo
khi chạy, không đưa lên git.

### Cài đặt

1. Cài [Python](https://www.python.org/downloads/) bản 3.10 trở lên (trên Windows
   tích ô **Add python.exe to PATH**) và
   [Visual Studio Code](https://code.visualstudio.com/) cùng 2 extension
   **Python** và **Jupyter** của Microsoft.
2. Mở thư mục dự án trong VS Code, mở Terminal (`` Ctrl+` ``), tạo môi trường ảo
   và cài thư viện:

   ```powershell
   py -m venv .venv
   .\.venv\Scripts\Activate.ps1
   pip install -r requirements.txt
   ```

   Nếu gặp lỗi *"running scripts is disabled on this system"*, chạy
   `Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass` rồi kích hoạt
   lại `.venv`.

3. (Không bắt buộc) Tạo lại dữ liệu giả. Dự án đã có sẵn `gialap.xlsx`.

   ```powershell
   python create_gialap.py
   ```

   Nhấn Enter 2 lần để tạo 200 hồ sơ. Chương trình còn cách 2: giữ nguyên tiêu
   đề và định dạng của một file Excel xuất từ hệ thống thật, xóa dữ liệu thật và
   điền dữ liệu giả vào. File nguồn không bị sửa.

### Chạy thử

**Giao diện web:**

```powershell
streamlit run ui.py
```

Trình duyệt mở `http://localhost:8501` và tự nạp file mẫu `gialap.xlsx`. Có thể
chọn **Tải file lên** ở thanh bên để phân tích file khác. Nhấn `Ctrl+C` trong
Terminal để tắt.

**Dòng lệnh:**

```powershell
python app.py
```

Nhập `gialap.xlsx`, chọn `3` (chạy cả hai tính năng). Báo cáo nằm trong thư mục
`gialap_bao_cao/`.

**Notebook:** mở `phan_tich.ipynb`, chọn kernel `.venv`, bấm **Run All**.

### Self Test

Chạy `python app.py`, nhập `gialap.xlsx`, chọn `3`. Sản phẩm vận hành đúng khi in
ra các con số khớp với số ca lỗi đã cài sẵn trong dữ liệu giả:

```text
Tóm tắt các sheet:
  1. gialap: 200 dòng dữ liệu, 11 cột
Số cán bộ/dòng dữ liệu: 200
Tên người đầu tiên: Trần Minh Linh
Cán bộ chưa có số điện thoại: 20
Cán bộ dưới 12 tuổi hoặc thiếu ngày sinh hợp lệ: 18
- Đủ 12 tuổi trở lên: 182
- Dưới 12 tuổi: 10
- Thiếu/ngày sinh không hợp lệ: 8
Đã xuất báo cáo: gialap_bao_cao\bao_cao_nhan_su.xlsx
```

Hoặc chạy bộ kiểm thử tự động, dòng cuối phải là `OK` (17 test):

```powershell
python -m unittest discover -s tests -v
```

### Lỗi thường gặp

| Lỗi | Cách xử lý |
|---|---|
| `streamlit` is not recognized | Chưa kích hoạt `.venv`. Kích hoạt lại, hoặc chạy `python -m streamlit run ui.py` |
| `ModuleNotFoundError: No module named 'pandas'` | Kích hoạt `.venv` rồi chạy lại `pip install -r requirements.txt` |
| Lần đầu chạy Streamlit hỏi `Email:` | Nhấn Enter để bỏ qua |
| Notebook báo `notebook controller is DISPOSED` | `Ctrl+Shift+P` → **Developer: Reload Window**, chọn lại kernel `.venv`, cập nhật extension Jupyter |
| Notebook báo `NameError` | Chạy lại ô số 1, hoặc bấm **Run All** |
| `Không đọc được file Excel` | File đang mở trong Excel hoặc bị hỏng. Đóng Excel rồi chạy lại |
| `Chương trình hiện hỗ trợ file .xlsx.` | Mở file `.xls` bằng Excel, **Save As > Excel Workbook (.xlsx)** |

## NGUYÊN LÝ CƠ BẢN

### TÍCH HỢP HỆ THỐNG

Dự án không có phần cứng riêng hay máy chủ. Mọi thành phần chạy trên cùng một máy
tính:

| Thành phần phần mềm | Vai trò |
|---|---|
| `app.py` (các hàm) | **Lõi phân tích.** Đọc workbook, nhận diện cột, tính tuổi, thâm niên, kiểm tra dữ liệu, xuất báo cáo. Không phụ thuộc giao diện |
| `app.py` (hàm `run`) | **Giao diện dòng lệnh.** Hỏi đường dẫn, chọn sheet, chọn tính năng, in kết quả |
| `ui.py` | **Giao diện web.** Streamlit chạy một web server nhỏ trên `localhost:8501`, trình duyệt là phía hiển thị |
| `phan_tich.ipynb` | **Môi trường thử nghiệm.** Gọi lại các hàm của `app.py`, hiển thị bảng và biểu đồ trong từng ô |
| `create_gialap.py` | **Sinh dữ liệu giả** có kiểm soát số ca lỗi |
| `tests/` | **Kiểm thử tự động** cho lõi phân tích, sinh dữ liệu và giao diện |

Luồng xử lý khi dùng giao diện web:

```mermaid
sequenceDiagram
    autonumber
    actor NguoiDung as Người dùng
    participant Web as ui.py
    participant Core as app.py
    participant Excel as File Excel
    NguoiDung->>Web: Chọn file, chọn ngày kiểm tra
    Web->>Core: read_workbook(file)
    Core->>Excel: pandas.read_excel(sheet_name=None)
    Excel-->>Core: Các sheet (DataFrame)
    Web->>Core: find_column() cho 8 trường
    Core-->>Web: Tên cột nhận diện được
    Web->>Core: analyze_missing_phones, analyze_birth_dates, ...
    Core-->>Web: Bảng kết quả và số lượng
    Web-->>NguoiDung: Thẻ chỉ số, biểu đồ Plotly, bảng
    NguoiDung->>Web: Bấm "Tải báo cáo Excel"
    Web-->>NguoiDung: File .xlsx tạo trong bộ nhớ
```

### CÁC THUẬT TOÁN CƠ BẢN

**1. Nhận diện cột theo tên tiếng Việt** (`normalize_header`, `find_column`)

- Chuẩn hóa tên cột: chuyển chữ thường, tách dấu theo Unicode NFD rồi bỏ các ký
  tự dấu, đổi `đ` thành `d`, thay mọi ký tự không phải chữ/số bằng dấu cách. Ví
  dụ `"Số điện thoại (*)"` → `"so dien thoai"`.
- Mỗi trường có một danh sách tên gọi (`ALIASES`). Ví dụ trường số điện thoại:
  `so dien thoai`, `dien thoai`, `sdt`, `phone`, `mobile`.
- Ưu tiên **khớp chính xác**. Nếu không có, lấy các cột **chứa** một tên gọi, rồi
  chọn cột có tên ngắn nhất (để `"Ngày sinh"` thắng `"Nơi sinh và ngày sinh"`).
- Không tìm được thì trả về `None`: dòng lệnh cho người dùng chọn cột bằng số thứ
  tự, giao diện web hiện thông báo thay vì báo lỗi.

**2. Phát hiện thiếu số điện thoại** (`analyze_missing_phones`)

Một ô bị coi là thiếu khi ô trống (`NaN`), hoặc sau khi cắt khoảng trắng hai đầu
thì là chuỗi rỗng (bắt được ô chỉ gõ dấu cách). Cột "Dòng Excel" bằng chỉ số dòng
cộng 2 (1 dòng tiêu đề, và Excel đánh số từ 1).

**3. Tính tuổi** (`calculate_age`)

```text
tuổi = năm_kiểm_tra − năm_sinh − (1 nếu chưa tới sinh nhật trong năm, ngược lại 0)
```

"Chưa tới sinh nhật" so sánh cặp (tháng, ngày). Ngày sinh được đọc bằng
`pd.to_datetime(..., dayfirst=True, errors="coerce")`: hiểu định dạng
ngày/tháng/năm kiểu Việt Nam, còn ngày sai như `30/02/1990` hay `không rõ` trả về
`NaT` thay vì làm chương trình dừng. Kết quả: **đạt** khi tuổi ≥ 12, **dưới 12
tuổi**, hoặc **thiếu/không hợp lệ** khi không đọc được.

**4. Thâm niên** (`seniority_years`, `analyze_seniority`)

Thâm niên (năm) = số ngày từ ngày vào làm đến ngày kiểm tra / 365,25. Giá trị âm
(ngày vào làm sau ngày kiểm tra) hoặc không đọc được thì bỏ qua. Chia 5 nhóm bằng
`pd.cut` với các mốc 0, 1, 3, 5, 10 năm (khoảng nửa mở `[a, b)`). Chỉ tính cán bộ
**đang công tác**, tức bỏ các dòng có trạng thái "Đã nghỉ việc" (`active_staff`).

**5. Kiểm tra ngày vào làm** (`check_hire_date`)

```mermaid
flowchart TD
    S([Ngày sinh, ngày vào làm]) --> A{Đọc được<br/>ngày vào làm?}
    A -- Không --> M[Trống/không đọc được]
    A -- Có --> B{Sau ngày<br/>kiểm tra?}
    B -- Có --> F[Sau ngày kiểm tra]
    B -- Không --> C{Tính được tuổi<br/>lúc vào làm?}
    C -- Không --> K["Không kiểm tra được<br/>(ngày sinh lỗi)"]
    C -- Có --> D{Tuổi lúc vào làm<br/>từ 18 trở lên?}
    D -- Không --> U[Vào làm khi chưa đủ 18 tuổi]
    D -- Có --> OK[Hợp lệ]
```

**6. Sinh dữ liệu giả có kiểm soát** (`generate_records` trong `create_gialap.py`)

- Dùng `random.Random(2026)` và `fake.seed_instance(2026)`: chạy lại trong cùng
  một ngày luôn ra cùng một bộ dữ liệu, nên các con số kiểm thử cố định.
- Chọn ngẫu nhiên, không trùng, các dòng sẽ bị cài lỗi theo tỉ lệ: 10% thiếu số
  điện thoại, 5% dưới 12 tuổi, 4% ngày sinh sai, 3% ngày vào làm sai; tối thiểu 1
  ca mỗi loại. Thêm 1 người **vừa tròn 12 tuổi** đúng ngày tạo file để kiểm tra
  giá trị biên.
- Họ tên ghép từ họ (Faker) + tên đệm theo giới tính + tên (Faker), không trùng
  nhau. Số di động 10 chữ số với đầu số thật (032, 090, 098…). Email dùng tên
  miền `example.com`. Khoảng 8% cán bộ có trạng thái "Đã nghỉ việc".

### THIẾT KẾ CƠ SỞ DỮ LIỆU

Dự án không dùng hệ quản trị cơ sở dữ liệu. Dữ liệu đầu vào là **một sheet
Excel**, mỗi dòng là một cán bộ. Cấu trúc sheet `gialap` trong `gialap.xlsx`:

```mermaid
erDiagram
    CAN_BO {
        string Ma_can_bo "CB0001, CB0002, ..."
        string Ho_ten "3 chữ, tên đệm theo giới tính"
        string Gioi_tinh "Nam hoặc Nữ"
        date Ngay_sinh "có thể trống hoặc sai"
        string So_dien_thoai "10 số, có thể trống"
        string Dia_chi "Số nhà, đường, tỉnh/thành"
        string Phong_ban "5 phòng"
        string Chuc_vu "Nhân viên đến Trưởng phòng"
        date Ngay_vao_lam "có thể trống hoặc sau hôm nay"
        string Email "ho.dem.tenN@example.com"
        string Trang_thai "Đang công tác hoặc Đã nghỉ việc"
    }
```

Các trường mà công cụ cần và tên cột nhận diện được (không phân biệt hoa thường,
có dấu hay không dấu):

| Trường | Dùng cho tính năng | Tên cột nhận diện được |
|---|---|---|
| `name` | tất cả | Họ và tên, Họ tên, Tên cán bộ, Họ tên cán bộ, Name, Full name |
| `address` | 1 | Địa chỉ, Nơi ở, Address |
| `phone` | 1 | Số điện thoại, Điện thoại, SĐT, Phone, Mobile |
| `birth_date` | 2, 5 | Ngày sinh, Ngày tháng năm sinh, DOB, Date of birth |
| `gender` | 3 | Giới tính, Gender |
| `department` | 3, 4 | Phòng ban, Đơn vị, Bộ phận, Department |
| `hire_date` | 4, 5 | Ngày vào làm, Ngày vào, Ngày tuyển dụng, Hire date |
| `status` | 3, 4 (lọc người đang công tác) | Trạng thái, Status |

**File cấu hình** `.streamlit/config.toml`:

| Mục | Khóa | Ý nghĩa |
|---|---|---|
| `[browser]` | `gatherUsageStats = false` | Không gửi thống kê sử dụng |
| `[server]` | `address = "localhost"` | Chỉ mở trên máy này |
| `[theme]` | `primaryColor`, `baseFontSize`, `baseFontWeight`, `headingFontSizes`… | Màu chủ đạo, cỡ và độ đậm chữ |

### CÁC PAYLOAD

Dự án không có API hay giao tiếp mạng. Dữ liệu trao đổi giữa các module là
**DataFrame** của pandas, và đầu ra cuối cùng là các file báo cáo.

**Dữ liệu trả về giữa các hàm:**

| Hàm | Trả về |
|---|---|
| `read_workbook` | `dict` {tên sheet: DataFrame} |
| `analyze_missing_phones` | DataFrame: `Dòng Excel`, `Họ tên`, `Địa chỉ` |
| `analyze_birth_dates` | DataFrame `Dòng Excel`, `Họ tên`, `Ngày sinh`, `Tuổi`, `Kết quả`; và dict số lượng 3 nhóm |
| `analyze_structure` | DataFrame phòng ban × giới tính, có dòng và cột `Tổng` |
| `analyze_seniority` | Series số người theo 5 nhóm; DataFrame theo phòng ban (`Số người`, `Trung bình (năm)`, `Cao nhất (năm)`); số người không tính được |
| `analyze_hire_dates` | DataFrame `Dòng Excel`, `Họ tên`, `Ngày sinh`, `Ngày vào làm`, `Kết quả`; và dict số lượng 5 trạng thái |

**File báo cáo do `app.py` xuất ra** (thư mục `<tên file>_bao_cao/`):

| File | Nội dung |
|---|---|
| `bao_cao_nhan_su.xlsx` | Sheet `Tong quan` (cột `Chỉ số`, `Giá trị`), `Thieu so dien thoai`, `Kiem tra ngay sinh` |
| `bieu_do_so_dien_thoai.html` | Biểu đồ cột: đã có / chưa có số điện thoại |
| `bieu_do_kiem_tra_tuoi.html` | Biểu đồ cột: kết quả kiểm tra ngày sinh |

Nút **Tải báo cáo Excel** trên giao diện web tạo một file gồm sheet `Tong quan` và
một sheet cho mỗi phân tích, kể cả 3 phân tích mở rộng.

### ĐẶC TẢ HÀM

Các hàm chính, viết theo dạng chú thích `@param` (tham số vào) và `@return`
(kết quả ra). Mọi hàm phân tích nhận vào một `DataFrame` (bảng dữ liệu của một
sheet) cùng tên các cột cần dùng, đã tìm bằng `find_column`.

```python
# ---------------------------- app.py: đọc file, nhận diện cột ----------------------------

def normalize_header(value: object) -> str:
    """
    Chuẩn hóa tên cột để so khớp: chữ thường, bỏ dấu, đổi "đ" thành "d",
    thay ký tự đặc biệt bằng dấu cách.
    @param  value   Tên cột gốc (chuỗi hoặc giá trị bất kỳ). Ví dụ "Số điện thoại (*)".
    @return Chuỗi đã chuẩn hóa. Ví dụ "so dien thoai".
    """

def find_column(frame: pd.DataFrame, field: str) -> str | None:
    """
    Tìm cột ứng với một trường dữ liệu theo danh sách tên gọi ALIASES.
    @param  frame   Bảng dữ liệu của một sheet.
    @param  field   Khóa trường: "name", "address", "phone", "birth_date",
                    "gender", "department", "hire_date" hoặc "status".
    @return Tên cột gốc trong frame, hoặc None nếu không nhận diện được.
    """

def read_workbook(path: Path) -> dict[str, pd.DataFrame]:
    """
    Đọc toàn bộ các sheet của file Excel.
    @param  path    Đường dẫn file .xlsx (hoặc đối tượng file trong bộ nhớ).
    @return Từ điển {tên sheet: DataFrame}. Dòng đầu mỗi sheet là tiêu đề cột.
    """

# ---------------------------- app.py: tính năng 1 và 2 ----------------------------

def calculate_age(birth_date: object, today: date | None = None) -> int | None:
    """
    Tính tuổi tròn.
    @param  birth_date  Ngày sinh: kiểu ngày, hoặc chuỗi dạng ngày/tháng/năm.
    @param  today       Ngày kiểm tra. Mặc định là hôm nay.
    @return Số tuổi, hoặc None nếu ngày sinh trống hay không đọc được.
    """

def analyze_missing_phones(frame: pd.DataFrame, phone_column: str,
                           name_column: str, address_column: str) -> pd.DataFrame:
    """
    Tính năng 1: liệt kê cán bộ chưa có số điện thoại.
    @param  frame           Bảng dữ liệu cán bộ.
    @param  phone_column    Tên cột số điện thoại.
    @param  name_column     Tên cột họ tên.
    @param  address_column  Tên cột địa chỉ.
    @return DataFrame gồm các cột "Dòng Excel", "Họ tên", "Địa chỉ"; mỗi dòng là
            một cán bộ có ô số điện thoại trống hoặc chỉ có dấu cách.
    """

def analyze_birth_dates(frame: pd.DataFrame, name_column: str, birth_date_column: str,
                        today: date | None = None) -> tuple[pd.DataFrame, dict[str, int]]:
    """
    Tính năng 2: kiểm tra ngày sinh, yêu cầu từ 12 tuổi trở lên.
    @param  frame               Bảng dữ liệu cán bộ.
    @param  name_column         Tên cột họ tên.
    @param  birth_date_column   Tên cột ngày sinh.
    @param  today               Ngày kiểm tra. Mặc định là hôm nay.
    @return (report, counts):
            report: DataFrame "Dòng Excel", "Họ tên", "Ngày sinh", "Tuổi", "Kết quả"
                    của những người không đạt;
            counts: số người ở 3 nhóm "Đủ 12 tuổi trở lên", "Dưới 12 tuổi",
                    "Thiếu/ngày sinh không hợp lệ".
    """

# ---------------------------- app.py: 3 phân tích mở rộng ----------------------------

def active_staff(frame: pd.DataFrame, status_column: str | None) -> pd.DataFrame:
    """
    Lọc cán bộ đang công tác.
    @param  frame           Bảng dữ liệu cán bộ.
    @param  status_column   Tên cột trạng thái, hoặc None nếu file không có cột này.
    @return Các dòng có trạng thái khác "Đã nghỉ việc". Nếu status_column là None
            thì trả lại nguyên frame.
    """

def analyze_structure(frame: pd.DataFrame, department_column: str,
                      gender_column: str) -> pd.DataFrame:
    """
    Cơ cấu nhân sự theo phòng ban và giới tính.
    @param  frame               Bảng cán bộ (nên lọc qua active_staff trước).
    @param  department_column   Tên cột phòng ban.
    @param  gender_column       Tên cột giới tính.
    @return Bảng chéo: mỗi dòng một phòng ban, mỗi cột một giới tính, thêm cột
            và dòng "Tổng"; sắp giảm dần theo tổng số người.
    """

def analyze_seniority(frame: pd.DataFrame, hire_date_column: str,
                      department_column: str | None = None,
                      today: date | None = None) -> tuple[pd.Series, pd.DataFrame | None, int]:
    """
    Thâm niên công tác = (ngày kiểm tra - ngày vào làm) / 365,25 năm.
    @param  frame               Bảng cán bộ (nên lọc qua active_staff trước).
    @param  hire_date_column    Tên cột ngày vào làm.
    @param  department_column   Tên cột phòng ban. None thì bỏ qua bảng theo phòng ban.
    @param  today               Ngày kiểm tra. Mặc định là hôm nay.
    @return (counts, by_department, missing):
            counts: số người ở 5 nhóm "Dưới 1 năm", "1–3 năm", "3–5 năm",
                    "5–10 năm", "Từ 10 năm";
            by_department: "Số người", "Trung bình (năm)", "Cao nhất (năm)" theo
                    phòng ban, hoặc None;
            missing: số người không tính được (ngày trống, sai, hoặc sau ngày kiểm tra).
    """

def check_hire_date(birth_date: object, hire_date: object,
                    today: date | None = None) -> str:
    """
    Phân loại ngày vào làm của một cán bộ.
    @param  birth_date  Ngày sinh.
    @param  hire_date   Ngày vào làm.
    @param  today       Ngày kiểm tra. Mặc định là hôm nay.
    @return Một trong 5 trạng thái: "Hợp lệ", "Vào làm khi chưa đủ 18 tuổi",
            "Sau ngày kiểm tra", "Trống/không đọc được",
            "Không kiểm tra được (ngày sinh lỗi)".
    """

def analyze_hire_dates(frame: pd.DataFrame, name_column: str, birth_date_column: str,
                       hire_date_column: str,
                       today: date | None = None) -> tuple[pd.DataFrame, dict[str, int]]:
    """
    Kiểm tra ngày vào làm của toàn bộ cán bộ bằng check_hire_date.
    @param  frame               Bảng dữ liệu cán bộ.
    @param  name_column         Tên cột họ tên.
    @param  birth_date_column   Tên cột ngày sinh.
    @param  hire_date_column    Tên cột ngày vào làm.
    @param  today               Ngày kiểm tra. Mặc định là hôm nay.
    @return (report, counts):
            report: DataFrame "Dòng Excel", "Họ tên", "Ngày sinh", "Ngày vào làm",
                    "Kết quả" của các dòng không hợp lệ;
            counts: số người ở từng trạng thái trong 5 trạng thái.
    """

# ---------------------------- app.py: xuất báo cáo ----------------------------

def export_reports(output_directory: Path, source_name: str,
                   phone_report: pd.DataFrame | None = None,
                   age_report: pd.DataFrame | None = None,
                   age_counts: dict[str, int] | None = None,
                   phone_counts: tuple[int, int] | None = None) -> Path:
    """
    Ghi báo cáo Excel và biểu đồ HTML.
    @param  output_directory    Thư mục lưu kết quả; tự tạo nếu chưa có.
    @param  source_name         Tên file Excel nguồn, ghi vào sheet "Tong quan".
    @param  phone_report        Kết quả analyze_missing_phones, hoặc None.
    @param  age_report          Bảng report của analyze_birth_dates, hoặc None.
    @param  age_counts          Bảng counts của analyze_birth_dates, hoặc None.
    @param  phone_counts        (số người thiếu số điện thoại, tổng số cán bộ), hoặc None.
    @return Đường dẫn file bao_cao_nhan_su.xlsx. Biểu đồ chỉ được vẽ cho phần có dữ liệu.
    """

# ---------------------------- create_gialap.py ----------------------------

def create_sample_gialap(output_path: Path = Path("gialap.xlsx"), record_count: int = 200,
                         today: date | None = None, overwrite: bool = False) -> Path:
    """
    Cách 1: tạo file dữ liệu giả từ đầu, có sẵn các ca lỗi.
    @param  output_path     Đường dẫn file kết quả.
    @param  record_count    Số hồ sơ cần tạo (lớn hơn 0).
    @param  today           Ngày dùng để tính tuổi khi sinh dữ liệu. Mặc định là hôm nay.
    @param  overwrite       True: cho phép ghi đè file đã có.
    @return Đường dẫn file đã tạo. Báo lỗi FileExistsError nếu file đã có mà
            overwrite là False.
    """

def create_gialap(source_path: Path, sheet_header_rows: dict[str, int],
                  record_count: int = 20, output_path: Path | None = None,
                  overwrite: bool = False, today: date | None = None) -> Path:
    """
    Cách 2: giữ tiêu đề và định dạng của file thật, thay toàn bộ dữ liệu bằng dữ liệu giả.
    @param  source_path         File Excel nguồn (không bị sửa).
    @param  sheet_header_rows   {tên sheet: số dòng tiêu đề}. Sheet không có trong
                                danh sách được giữ nguyên.
    @param  record_count        Số hồ sơ giả ghi vào mỗi sheet (các sheet dùng chung
                                một bộ hồ sơ).
    @param  output_path         File kết quả. Mặc định là gialap.xlsx cạnh file nguồn.
    @param  overwrite           True: cho phép ghi đè file đã có.
    @param  today               Ngày dùng để tính tuổi khi sinh dữ liệu.
    @return Đường dẫn file đã tạo. Báo lỗi ValueError nếu file kết quả trùng file nguồn.
    """
```

Tham số `today` có ở mọi hàm liên quan đến ngày tháng: kiểm thử truyền một ngày cố
định nên kết quả không đổi theo ngày chạy, còn giao diện web truyền ngày người
dùng chọn ở ô **Ngày kiểm tra**.

### PHÁT SINH

- __Lỗi: `UnicodeEncodeError` khi in tiếng Việt ra Terminal Windows__
  - Chi tiết: chạy `python app.py` bị dừng ngay ở lệnh `print` đầu tiên có dấu.
  - Nguyên nhân: console Windows mặc định dùng bảng mã cp1252, không có ký tự
    tiếng Việt.
  - Giải pháp: khi chạy trực tiếp, `app.py` gọi `reconfigure(encoding="utf-8")`
    cho `sys.stdout` và `sys.stderr`.

- __Lỗi: notebook báo `notebook controller is DISPOSED`__
  - Chi tiết: bấm chạy ô trong VS Code thì báo lỗi, không chạy được.
  - Nguyên nhân: extension Jupyter của VS Code bản cũ, mất kết nối với kernel.
  - Giải pháp: Reload Window, chọn lại kernel `.venv`, cập nhật extension. Thêm
    `.vscode/settings.json` để VS Code tự chọn `.venv`.

- __Lỗi: notebook báo `NameError: name 'Path' is not defined`__
  - Chi tiết: sau khi kernel khởi động lại, chạy một ô có dùng `Path` thì báo
    lỗi, dù trước đó notebook vẫn chạy bình thường.
  - Nguyên nhân: các lệnh `import` nằm rải rác ở nhiều ô; sau khi khởi động lại
    kernel, chạy một ô ở giữa thì thiếu import.
  - Giải pháp: gom toàn bộ import và cấu hình vào ô số 1.

- __Vấn đề: Faker tiếng Việt sinh dữ liệu trông không giống thật__
  - Chi tiết: có tên theo thứ tự kiểu phương Tây, kèm tiền tố, tên đệm không khớp
    giới tính; số điện thoại không đúng dạng di động Việt Nam.
  - Giải pháp: chỉ lấy họ và tên từ Faker, tự ghép họ + tên đệm theo giới tính +
    tên; tự sinh số điện thoại từ danh sách đầu số thật.

- __Lỗi: giao diện web dừng khi gặp ô ngày trống__
  - Chi tiết: mở tab Ngày vào làm với file có ô ngày vào làm trống thì trang báo
    lỗi `ValueError: NaTType does not support strftime` thay vì hiện bảng.
  - Nguyên nhân: gọi `strftime` trên giá trị `NaT` (ngày rỗng của pandas).
  - Giải pháp: kiểm tra `NaT` trước khi định dạng, hiển thị ô trống.

- __Vấn đề bảo mật: Streamlit mặc định mở ra cả mạng LAN__
  - Chi tiết: khi chạy, Streamlit in thêm "Network URL"; máy khác cùng mạng truy
    cập được và xem được dữ liệu nhân sự.
  - Giải pháp: đặt `server.address = "localhost"` và tắt `gatherUsageStats` trong
    `.streamlit/config.toml`.

- __Vấn đề: ngày vào làm trước cả ngày sinh bị xếp chung nhóm "chưa đủ 18 tuổi"__
  - Chi tiết: trong file mẫu có 3 người như vậy (dòng Excel 109, 133, 155). Tuổi
    lúc vào làm tính ra số âm nên rơi vào nhóm "Vào làm khi chưa đủ 18 tuổi".
  - Nguyên nhân: người có ngày sinh bị cài lỗi được gán ngày vào làm ngẫu nhiên
    trong 15 năm gần đây, không ràng buộc với ngày sinh.
  - Giải pháp: chưa có. Có thể tách thêm trạng thái "Vào làm trước ngày sinh".

- __Vấn đề: thâm niên cao nhất của Phòng Công nghệ thông tin là 39,7 năm__
  - Chi tiết: ở tab Thâm niên, bảng theo phòng ban cho Phòng Công nghệ thông tin
    "Cao nhất 39,7 năm", trong khi dữ liệu giả chỉ sinh ngày vào làm trong 15 năm
    gần đây.
  - Nguyên nhân: con số đến từ một ca **cố ý cài lỗi** (dòng 179: vào làm năm 1987
    khi mới 14 tuổi). Phân tích thâm niên hiện chưa loại các ngày vào làm không
    hợp lệ.
  - Giải pháp: chưa có. Có thể chỉ tính thâm niên cho các dòng "Hợp lệ" ở bước
    kiểm tra ngày vào làm.

## KẾT QUẢ

Chạy trên file mẫu `gialap.xlsx` (200 cán bộ), ngày kiểm tra 16/12/2026. Các con
số khớp với số ca lỗi đã cài sẵn khi sinh dữ liệu.

| Chỉ số | Kết quả |
|---|---|
| Tổng số cán bộ / đang công tác | 200 / 185 (15 người đã nghỉ việc) |
| Người đầu tiên trong danh sách | Trần Minh Linh |
| Chưa có số điện thoại | 20 |
| Kiểm tra ngày sinh | 182 đạt, 10 dưới 12 tuổi, 8 trống hoặc sai |
| Cơ cấu đang công tác | 101 nam, 84 nữ, 5 phòng ban |
| Thâm niên (người đang công tác) | Dưới 1 năm: 18; 1–3 năm: 24; 3–5 năm: 31; 5–10 năm: 61; từ 10 năm: 48; 3 người không tính được |
| Ngày vào làm cần xem lại | 25: 13 chưa đủ 18 tuổi, 2 sau ngày kiểm tra, 2 trống, 8 không kiểm tra được do ngày sinh lỗi |
| Kiểm thử tự động | 17/17 test đạt |

13 ca "chưa đủ 18 tuổi" gồm 2 ca cài lỗi ngày vào làm, 10 người dưới 12 tuổi và 1
người vừa tròn 12 tuổi: công cụ bắt được cả những ca không được cài trực tiếp.

**Tab Số điện thoại:** 20 cán bộ chưa có số điện thoại, kèm họ tên, địa chỉ và
dòng trong file Excel để tìm lại nhanh.

![Tab Số điện thoại](../images/01_so_dien_thoai.png)

**Tab Ngày sinh:** 18 trường hợp không đạt chia theo nguyên nhân, và phân bố tuổi
của toàn bộ cán bộ.

![Tab Ngày sinh](../images/02_ngay_sinh.png)

**Tab Cơ cấu phòng ban:** 185 cán bộ đang công tác theo phòng ban và giới tính.
Phòng Hành chính đông nhất (43 người); Phòng Công nghệ thông tin chênh lệch giới
tính nhiều nhất (25 nam, 11 nữ).

![Tab Cơ cấu phòng ban](../images/03_co_cau_phong_ban.png)

**Tab Thâm niên:** nhóm 5–10 năm đông nhất (61 người). Phòng Nhân sự có thâm niên
trung bình cao nhất (7,6 năm).

![Tab Thâm niên](../images/04_tham_nien.png)

**Tab Ngày vào làm:** 25 trường hợp cần xem lại, theo từng loại lỗi.

![Tab Ngày vào làm](../images/05_ngay_vao_lam.png)

**Tab Dữ liệu gốc:** toàn bộ sheet đang phân tích và các cột đã được nhận diện.

![Tab Dữ liệu gốc](../images/06_du_lieu_goc.png)

## KẾT LUẬN

### Kết quả đạt được

- Hoàn thành đúng luồng của đề bài: hỏi đường dẫn file, tóm tắt dữ liệu, chọn
  tính năng, thống kê và vẽ biểu đồ.
- Hai tính năng bắt buộc cho kết quả khớp hoàn toàn với số ca lỗi đã cài trong dữ
  liệu giả, kể cả trường hợp biên vừa tròn 12 tuổi.
- Bổ sung ba phân tích mở rộng (cơ cấu phòng ban, thâm niên, ngày vào làm), giao
  diện web trực quan và notebook để thử nghiệm.
- Có 17 test tự động cho phần phân tích, sinh dữ liệu và giao diện.
- Đảm bảo an toàn dữ liệu: chỉ dùng dữ liệu giả, giao diện chỉ mở trên máy cá nhân.

### Hạn chế

- Mới đọc được file `.xlsx`; file `.xls` cũ phải chuyển định dạng trước.
- Chưa dùng thư viện **calamine** nêu trong từ khóa đề bài; công cụ hiện đọc file
  bằng engine mặc định của pandas (openpyxl).
- Chỉ kiểm tra số điện thoại có hay không, chưa kiểm tra đúng định dạng.
- Chưa tách riêng trường hợp ngày vào làm trước ngày sinh, và thâm niên chưa loại
  các ngày vào làm không hợp lệ (xem mục [PHÁT SINH](#phát-sinh)).

### Hướng phát triển

- Dùng `python-calamine` (`pd.read_excel(..., engine="calamine")`) để đọc file
  nhanh hơn và hỗ trợ thêm `.xls`, `.ods`.
- Kiểm tra định dạng số điện thoại, email, số định danh; phát hiện hồ sơ trùng.
- Xuất báo cáo PDF; lưu lịch sử các lần kiểm tra để so sánh theo thời gian.

## LƯU Ý VỀ DỮ LIỆU CÁ NHÂN

- Chỉ dùng dữ liệu giả lập khi thực hành. Dùng `create_gialap.py` (cách 2) để thay
  dữ liệu thật bằng dữ liệu giả trước khi làm việc với file.
- Không tải dữ liệu nhân sự thật lên các dịch vụ AI công cộng.
- Không chia sẻ thư mục báo cáo nếu được tạo từ dữ liệu thật, vì báo cáo chứa họ
  tên, địa chỉ, ngày sinh của cán bộ.

## PHỤ LỤC: DANH SÁCH KIỂM THỬ TỰ ĐỘNG

Chạy bằng lệnh `python -m unittest discover -s tests -v`. Kết quả: 17/17 test đạt.

| STT | Nhóm | Nội dung kiểm tra |
|--:|--|--|
| 1 | Phân tích | Nhận diện được các tên cột tiếng Việt |
| 2 | Phân tích | Tính tuổi đúng theo sinh nhật trong năm đã qua hay chưa |
| 3 | Phân tích | Danh sách thiếu số điện thoại có họ tên và địa chỉ |
| 4 | Phân tích | Kiểm tra ngày sinh liệt kê người dưới 12 tuổi và ngày không đọc được |
| 5 | Phân tích | Xuất được file Excel báo cáo và biểu đồ HTML |
| 6 | Phân tích | Chương trình dòng lệnh đọc file giả và xuất cả hai báo cáo |
| 7 | Sinh dữ liệu | Cách 2: xóa dữ liệu cũ, ghi dữ liệu giả, giữ định dạng |
| 8 | Sinh dữ liệu | Không ghi đè file nguồn hoặc file đã tồn tại |
| 9 | Sinh dữ liệu | File mẫu có 200 dòng và đủ các tình huống lỗi |
| 10 | Sinh dữ liệu | Chạy `create_gialap.py` tạo được file mẫu mặc định |
| 11 | Mở rộng | Lọc bỏ người đã nghỉ việc |
| 12 | Mở rộng | Đếm đúng cơ cấu theo phòng ban và giới tính |
| 13 | Mở rộng | Chia nhóm thâm niên, bỏ qua ngày trống hoặc sau ngày kiểm tra |
| 14 | Mở rộng | Phát hiện đúng từng loại lỗi ngày vào làm |
| 15 | Giao diện | File mẫu: hiện đủ thẻ chỉ số, các tab và nút tải báo cáo |
| 16 | Giao diện | File thiếu cột: hiện thông báo thay vì báo lỗi |
| 17 | Giao diện | Chế độ tải file: chờ người dùng chọn file |
