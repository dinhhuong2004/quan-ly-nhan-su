"""Tạo file gialap.xlsx chứa dữ liệu cán bộ GIẢ để thực hành phân tích.

Hai cách dùng:
  1. Tạo file mẫu từ đầu (mặc định 200 hồ sơ).
  2. Lấy một file Excel xuất từ hệ thống thật, giữ nguyên cấu trúc (sheet,
     tiêu đề, định dạng), xóa dữ liệu cán bộ và điền dữ liệu giả vào.

Dữ liệu giả sinh bằng thư viện Faker (tiếng Việt) và có cố ý chèn các
"tình huống lỗi" mà báo cáo cần phát hiện:
  - thiếu số điện thoại (ô trống, chuỗi rỗng, chỉ có dấu cách);
  - ngày sinh dưới 12 tuổi;
  - ngày sinh bỏ trống hoặc ghi sai, không đọc được;
  - một người vừa tròn 12 tuổi đúng ngày tạo file (trường hợp biên, phải ĐẠT).
"""

from __future__ import annotations

import random
from copy import copy
from datetime import date, timedelta
from pathlib import Path
from typing import Callable

from faker import Faker
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from app import normalize_header

SEED = 2026  # cùng seed => cùng dữ liệu mỗi lần chạy, dễ đối chiếu kết quả

HEADERS = (
    "Mã cán bộ", "Họ tên", "Giới tính", "Ngày sinh", "Số điện thoại", "Địa chỉ",
    "Phòng ban", "Chức vụ", "Ngày vào làm", "Email", "Trạng thái",
)
COLUMN_WIDTHS = (12, 26, 10, 14, 16, 45, 26, 18, 14, 34, 16)

PHONG_BAN = ("Phòng Hành chính", "Phòng Nhân sự", "Phòng Kế toán",
             "Phòng Công nghệ thông tin", "Phòng Kinh doanh")
CHUC_VU = ("Nhân viên", "Chuyên viên", "Chuyên viên chính", "Phó phòng", "Trưởng phòng")
# Tên đệm theo giới tính (Faker tiếng Việt không phân biệt nên tự khai báo)
DEM_NAM = ("Văn", "Đức", "Quang", "Minh", "Hữu", "Công", "Thanh", "Xuân", "Quốc", "Tuấn")
DEM_NU = ("Thị", "Thu", "Ngọc", "Thanh", "Minh", "Phương", "Thùy", "Hồng", "Kim", "Bích")
DAU_SO = ("032", "035", "038", "056", "070", "077", "081", "085", "090", "091", "096", "098")
SDT_THIEU = (None, "", "   ")  # các kiểu "chưa điền" hay gặp trong file Excel
NGAY_SINH_LOI = (None, "30/02/1990", "không rõ", "15/13/1985")

# Tỉ lệ tình huống lỗi. Với 200 hồ sơ: 20 thiếu SĐT, 10 dưới 12 tuổi, 8 ngày sinh lỗi.
TI_LE_THIEU_SDT = 0.10
TI_LE_DUOI_12_TUOI = 0.05
TI_LE_NGAY_SINH_LOI = 0.04
# Ngày vào làm sai (chỉ chèn ở người có ngày sinh hợp lệ), chia đều 3 kiểu:
# để trống, sau ngày tạo file, vào làm khi chưa đủ 18 tuổi. 200 hồ sơ => 6 ca.
TI_LE_NGAY_VAO_LOI = 0.03
NGAY_VAO_LOI = ("trong", "tuong_lai", "chua_du_18")
SO_HO_SO_TOI_THIEU = 4  # ít hơn thì không đủ chỗ chèn đủ các tình huống


# ---------------------------------------------------------------------------
# Sinh hồ sơ giả
# ---------------------------------------------------------------------------

def _years_ago(today: date, years: int) -> date:
    """Ngày này của `years` năm trước (29/02 lùi về 28/02)."""
    try:
        return today.replace(year=today.year - years)
    except ValueError:
        return today.replace(year=today.year - years, day=28)


def _so_ca(record_count: int, ti_le: float) -> int:
    if record_count < SO_HO_SO_TOI_THIEU:
        return 0
    return max(1, round(record_count * ti_le))


def _random_date(rng: random.Random, start: date, end: date) -> date:
    return start + timedelta(days=rng.randint(0, (end - start).days))


def generate_records(
    record_count: int,
    today: date | None = None,
    seed: int = SEED,
) -> list[dict[str, object]]:
    """Sinh danh sách hồ sơ giả, đã chèn sẵn các tình huống lỗi."""
    today = today or date.today()
    rng = random.Random(seed)
    fake = Faker("vi_VN")
    fake.seed_instance(seed)

    # Chọn ngẫu nhiên (nhưng cố định theo seed) dòng nào mang tình huống nào,
    # để các ca lỗi nằm rải rác trong file như dữ liệu thật.
    so_duoi_12 = _so_ca(record_count, TI_LE_DUOI_12_TUOI)
    so_ngay_loi = _so_ca(record_count, TI_LE_NGAY_SINH_LOI)
    so_bien = 1 if record_count >= SO_HO_SO_TOI_THIEU else 0
    dong_ngay_sinh = rng.sample(range(record_count), so_bien + so_duoi_12 + so_ngay_loi)
    dong_dung_12_tuoi = set(dong_ngay_sinh[:so_bien])
    dong_duoi_12 = set(dong_ngay_sinh[so_bien:so_bien + so_duoi_12])
    dong_ngay_loi = dong_ngay_sinh[so_bien + so_duoi_12:]
    dong_thieu_sdt = rng.sample(range(record_count), _so_ca(record_count, TI_LE_THIEU_SDT))
    dong_binh_thuong = [i for i in range(record_count) if i not in dong_ngay_sinh]
    dong_ngay_vao_loi = rng.sample(
        dong_binh_thuong, min(len(dong_binh_thuong), _so_ca(record_count, TI_LE_NGAY_VAO_LOI))
    )

    ngay_tron_12_tuoi = _years_ago(today, 12)
    records = []
    used_names: set[str] = set()

    for i in range(record_count):
        nam = rng.random() < 0.5
        while True:  # họ tên không trùng nhau để dễ tra cứu
            ho = fake.last_name()
            dem = rng.choice(DEM_NAM if nam else DEM_NU)
            ten = fake.first_name_male() if nam else fake.first_name_female()
            ho_ten = f"{ho} {dem} {ten}"
            if len({ho, dem, ten}) == 3 and ho_ten not in used_names:
                used_names.add(ho_ten)
                break

        # Ngày sinh
        if i in dong_dung_12_tuoi:
            ngay_sinh = ngay_tron_12_tuoi
        elif i in dong_duoi_12:
            ngay_sinh = _random_date(rng, ngay_tron_12_tuoi + timedelta(days=1), today)
        elif i in dong_ngay_loi:
            ngay_sinh = NGAY_SINH_LOI[dong_ngay_loi.index(i) % len(NGAY_SINH_LOI)]
        else:  # cán bộ bình thường: 20 đến 60 tuổi
            ngay_sinh = _random_date(rng, _years_ago(today, 60), _years_ago(today, 20))

        # Số điện thoại
        if i in dong_thieu_sdt:
            sdt = SDT_THIEU[dong_thieu_sdt.index(i) % len(SDT_THIEU)]
        else:
            sdt = rng.choice(DAU_SO) + f"{rng.randint(0, 9_999_999):07d}"

        # Ngày vào làm: người bình thường vào làm từ 18 tuổi, trong 15 năm gần đây.
        # (Người có ngày sinh dưới 12 tuổi/sai giữ ngày ngẫu nhiên: phân tích sẽ tự bắt.)
        if i in dong_ngay_vao_loi:
            kieu = NGAY_VAO_LOI[dong_ngay_vao_loi.index(i) % len(NGAY_VAO_LOI)]
            if kieu == "trong":
                ngay_vao_lam = None
            elif kieu == "tuong_lai":
                ngay_vao_lam = today + timedelta(days=rng.randint(30, 365))
            else:
                ngay_vao_lam = _random_date(rng, _years_ago(ngay_sinh, -10), _years_ago(ngay_sinh, -17))
        elif i not in dong_ngay_sinh:
            bat_dau = max(_years_ago(ngay_sinh, -18), _years_ago(today, 15))
            ngay_vao_lam = _random_date(rng, bat_dau, today - timedelta(days=30))
        else:
            ngay_vao_lam = _random_date(rng, _years_ago(today, 15), today - timedelta(days=30))

        email_name = normalize_header(ho_ten).replace(" ", ".")
        records.append({
            "ma": f"CB{i + 1:04d}",
            "ho_ten": ho_ten,
            "gioi_tinh": "Nam" if nam else "Nữ",
            "ngay_sinh": ngay_sinh,
            "sdt": sdt,
            "dia_chi": f"Số {rng.randint(1, 300)} {fake.street_name()}, {fake.administrative_unit()}",
            "phong_ban": rng.choice(PHONG_BAN),
            "chuc_vu": rng.choice(CHUC_VU),
            "ngay_vao_lam": ngay_vao_lam,
            "email": f"{email_name}{i + 1}@example.com",
            "trang_thai": "Đã nghỉ việc" if rng.random() < 0.08 else "Đang công tác",
            "cccd": "0" + "".join(str(rng.randint(0, 9)) for _ in range(11)),
        })
    return records


# ---------------------------------------------------------------------------
# Kiểm tra đường dẫn file đầu ra
# ---------------------------------------------------------------------------

def _check_output(destination: Path, overwrite: bool) -> Path:
    destination = destination.expanduser().resolve()
    if destination.suffix.lower() != ".xlsx":
        raise ValueError("File đầu ra phải có phần mở rộng .xlsx.")
    if destination.exists() and not overwrite:
        raise FileExistsError(f"File đầu ra đã tồn tại: {destination}")
    return destination


# ---------------------------------------------------------------------------
# Cách 1: tạo file mẫu từ đầu
# ---------------------------------------------------------------------------

FIELD_ORDER = ("ma", "ho_ten", "gioi_tinh", "ngay_sinh", "sdt", "dia_chi",
               "phong_ban", "chuc_vu", "ngay_vao_lam", "email", "trang_thai")


def create_sample_gialap(
    output_path: Path = Path("gialap.xlsx"),
    record_count: int = 200,
    today: date | None = None,
    overwrite: bool = False,
) -> Path:
    if record_count < 1:
        raise ValueError("Số hồ sơ phải lớn hơn 0.")
    destination = _check_output(output_path, overwrite)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "gialap"
    sheet.append(HEADERS)
    for record in generate_records(record_count, today):
        sheet.append([record[field] for field in FIELD_ORDER])

    # Trang trí: tiêu đề nổi bật, cố định dòng tiêu đề, bật bộ lọc, định dạng ngày.
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="2F75B5")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for column in ("D", "I"):
        for cell in sheet[column][1:]:
            cell.number_format = "dd/mm/yyyy"
    for cell, width in zip(sheet[1], COLUMN_WIDTHS):
        sheet.column_dimensions[cell.column_letter].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    destination.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(destination)
    return destination


# ---------------------------------------------------------------------------
# Cách 2: giữ cấu trúc file Excel có sẵn, thay dữ liệu bằng dữ liệu giả
# ---------------------------------------------------------------------------

# Tiêu đề cột (đã bỏ dấu, viết thường) chứa từ khóa nào thì điền trường đó.
# Thứ tự quan trọng: "ngay sinh" phải xét trước "ngay vao".
COLUMN_KEYWORDS = (
    ("ma", ("ma can bo", "ma nhan vien", "ma nv", "ma cb")),
    ("ho_ten", ("ho ten", "ho va ten", "ten can bo", "name")),
    ("gioi_tinh", ("gioi tinh",)),
    ("ngay_sinh", ("ngay sinh", "nam sinh", "birth", "dob")),
    ("sdt", ("dien thoai", "sdt", "phone", "mobile")),
    ("dia_chi", ("dia chi", "noi o", "address")),
    ("email", ("email", "e mail")),
    ("phong_ban", ("phong ban", "don vi", "bo phan")),
    ("chuc_vu", ("chuc vu", "vi tri")),
    ("ngay_vao_lam", ("ngay vao", "ngay tuyen dung")),
    ("trang_thai", ("trang thai",)),
    ("cccd", ("cccd", "cmnd", "can cuoc")),
)


def field_for_header(header: object) -> str | None:
    """Đoán cột Excel ứng với trường dữ liệu giả nào. None = để trống."""
    if header is None:
        return None
    text = normalize_header(header)
    if text in ("stt", "tt", "so thu tu"):
        return "stt"
    for field, keywords in COLUMN_KEYWORDS:
        if any(keyword in text for keyword in keywords):
            return field
    return None


def create_gialap(
    source_path: Path,
    sheet_header_rows: dict[str, int],
    record_count: int = 20,
    output_path: Path | None = None,
    overwrite: bool = False,
    today: date | None = None,
) -> Path:
    """Sao chép file nguồn ra gialap.xlsx, thay dữ liệu các sheet đã chọn.

    `sheet_header_rows`: {tên sheet: số dòng tiêu đề}. Sheet không có trong
    danh sách được giữ nguyên. File nguồn không bị sửa.
    """
    source_path = source_path.expanduser().resolve()
    if not source_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file nguồn: {source_path}")
    if not sheet_header_rows:
        raise ValueError("Cần chọn ít nhất một sheet.")
    destination = (output_path or source_path.with_name("gialap.xlsx")).expanduser().resolve()
    if destination == source_path:
        raise ValueError("File đầu ra không được trùng với file nguồn.")
    _check_output(destination, overwrite)

    workbook = load_workbook(source_path)
    missing = set(sheet_header_rows) - set(workbook.sheetnames)
    if missing:
        raise ValueError(f"Không tìm thấy sheet: {', '.join(sorted(missing))}")

    records = generate_records(record_count, today)
    for sheet_name, header_row in sheet_header_rows.items():
        sheet = workbook[sheet_name]
        headers = [cell.value for cell in sheet[header_row]]
        fields = [field_for_header(header) for header in headers]

        # Nhớ định dạng của dòng dữ liệu đầu tiên để áp lại cho dữ liệu giả.
        template = [sheet.cell(header_row + 1, col)._style for col in range(1, len(headers) + 1)]

        # Xóa toàn bộ dữ liệu thật bên dưới dòng tiêu đề.
        if sheet.max_row > header_row:
            sheet.delete_rows(header_row + 1, sheet.max_row - header_row)

        for i, record in enumerate(records):
            row = header_row + 1 + i
            for col, field in enumerate(fields, start=1):
                cell = sheet.cell(row, col)
                cell._style = copy(template[col - 1])
                if field == "stt":
                    cell.value = i + 1
                elif field is not None:
                    cell.value = record[field]
                if isinstance(cell.value, date) and cell.number_format == "General":
                    cell.number_format = "dd/mm/yyyy"

    destination.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(destination)
    return destination


# ---------------------------------------------------------------------------
# Giao diện dòng lệnh
# ---------------------------------------------------------------------------

def _ask_overwrite(path: Path, input_fn: Callable[[str], str]) -> bool | None:
    """True = ghi đè, False = file chưa có, None = người dùng hủy."""
    if not path.exists():
        return False
    answer = input_fn(f"File {path} đã tồn tại. Ghi đè? (c/k): ").strip().lower()
    if answer in ("c", "co", "y", "yes"):
        return True
    print("Đã hủy, không ghi đè file hiện có.")
    return None


def _ask_count(input_fn: Callable[[str], str], default: int) -> int | None:
    raw = input_fn(f"Số hồ sơ muốn tạo (mặc định {default}): ").strip()
    if not raw:
        return default
    if raw.isdigit() and int(raw) > 0:
        return int(raw)
    print("Số hồ sơ phải là số nguyên lớn hơn 0.")
    return None


def _print_cases(record_count: int) -> None:
    if record_count < SO_HO_SO_TOI_THIEU:
        print(f"Lưu ý: cần từ {SO_HO_SO_TOI_THIEU} hồ sơ trở lên mới chèn được các tình huống lỗi.")
        return
    print("Các tình huống đã chèn để kiểm tra báo cáo:")
    print(f"  - Thiếu số điện thoại: {_so_ca(record_count, TI_LE_THIEU_SDT)}")
    print(f"  - Dưới 12 tuổi: {_so_ca(record_count, TI_LE_DUOI_12_TUOI)}")
    print(f"  - Ngày sinh trống/sai: {_so_ca(record_count, TI_LE_NGAY_SINH_LOI)}")
    print(f"  - Ngày vào làm sai (trống / sau hôm nay / chưa đủ 18 tuổi): "
          f"{_so_ca(record_count, TI_LE_NGAY_VAO_LOI)}")
    print("  - Vừa tròn 12 tuổi hôm nay (phải ĐẠT): 1")


def main(input_fn: Callable[[str], str] = input) -> None:
    print("Chọn cách tạo file gialap.xlsx:")
    print("  1. Tạo danh sách cán bộ giả từ đầu")
    print("  2. Giữ cấu trúc một file Excel có sẵn, thay dữ liệu bằng dữ liệu giả")
    mode = input_fn("Lựa chọn (mặc định 1): ").strip() or "1"

    if mode == "1":
        record_count = _ask_count(input_fn, 200)
        output_path = Path.cwd() / "gialap.xlsx"
        overwrite = None if record_count is None else _ask_overwrite(output_path, input_fn)
        if overwrite is None:
            return
        try:
            result = create_sample_gialap(output_path, record_count, overwrite=overwrite)
        except (OSError, ValueError) as error:
            print(f"Không tạo được file: {error}")
            return
        print(f"Đã tạo sheet 'gialap' với {record_count} hồ sơ giả: {result}")
        _print_cases(record_count)
        return

    if mode != "2":
        print("Lựa chọn không hợp lệ.")
        return

    raw_path = input_fn("Nhập đường dẫn file Excel nguồn (.xlsx): ").strip().strip("\"'")
    source_path = Path(raw_path).expanduser()
    try:
        workbook = load_workbook(source_path, read_only=True)
        sheet_names = workbook.sheetnames
        workbook.close()
    except (OSError, ValueError) as error:
        print(f"Không mở được file Excel: {error}")
        return

    print("\nCác sheet trong file:")
    for index, name in enumerate(sheet_names, start=1):
        print(f"  {index}. {name}")
    raw = input_fn("Nhập số thứ tự các sheet chứa dữ liệu cán bộ, cách nhau dấu phẩy (vd: 1,3): ")
    chosen = [part.strip() for part in raw.split(",") if part.strip()]
    if not chosen or not all(p.isdigit() and 1 <= int(p) <= len(sheet_names) for p in chosen):
        print("Lựa chọn sheet không hợp lệ.")
        return

    sheet_header_rows = {}
    for part in chosen:
        name = sheet_names[int(part) - 1]
        raw_row = input_fn(f"Sheet '{name}' có tiêu đề ở dòng nào? (mặc định 1): ").strip()
        sheet_header_rows[name] = int(raw_row) if raw_row.isdigit() and int(raw_row) > 0 else 1

    record_count = _ask_count(input_fn, 20)
    output_path = source_path.with_name("gialap.xlsx")
    overwrite = None if record_count is None else _ask_overwrite(output_path, input_fn)
    if overwrite is None:
        return
    try:
        result = create_gialap(source_path, sheet_header_rows, record_count, output_path, overwrite)
    except (OSError, ValueError) as error:
        print(f"Không tạo được file: {error}")
        return
    print(f"Đã tạo file giả lập: {result}")
    _print_cases(record_count)
    print("Các sheet không chọn được giữ nguyên: hãy kiểm tra trước khi chia sẻ file.")


if __name__ == "__main__":
    import sys

    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    main()
