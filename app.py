from __future__ import annotations

import re
import unicodedata
from datetime import date
from pathlib import Path
from typing import Callable

import pandas as pd
import plotly.graph_objects as go


ALIASES = {
    "name": ("ho va ten", "ho ten", "ten can bo", "ho ten can bo", "name", "full name"),
    "address": ("dia chi", "noi o", "address"),
    "phone": ("so dien thoai", "dien thoai", "sdt", "phone", "mobile"),
    "birth_date": ("ngay sinh", "ngay thang nam sinh", "dob", "date of birth"),
}


def normalize_header(value: object) -> str:
    text = unicodedata.normalize("NFD", str(value).strip().lower())
    text = "".join(char for char in text if unicodedata.category(char) != "Mn")
    text = text.replace("đ", "d")
    return re.sub(r"[^a-z0-9]+", " ", text).strip()


def find_column(frame: pd.DataFrame, field: str) -> str | None:
    aliases = tuple(normalize_header(alias) for alias in ALIASES[field])
    normalized_columns = {column: normalize_header(column) for column in frame.columns}

    for alias in aliases:
        for column, normalized in normalized_columns.items():
            if normalized == alias:
                return column

    matches = [
        (column, normalized)
        for column, normalized in normalized_columns.items()
        if any(alias in normalized for alias in aliases)
    ]
    if matches:
        return min(matches, key=lambda match: len(match[1]))[0]
    return None


def read_workbook(path: Path) -> dict[str, pd.DataFrame]:
    return pd.read_excel(path, sheet_name=None)


def calculate_age(birth_date: object, today: date | None = None) -> int | None:
    parsed = pd.to_datetime(birth_date, errors="coerce", dayfirst=True)
    if pd.isna(parsed):
        return None

    current_date = today or date.today()
    birthday = parsed.date()
    return (
        current_date.year
        - birthday.year
        - ((current_date.month, current_date.day) < (birthday.month, birthday.day))
    )


def analyze_missing_phones(
    frame: pd.DataFrame,
    phone_column: str,
    name_column: str,
    address_column: str,
) -> pd.DataFrame:
    phone_values = frame[phone_column].astype("string").str.strip()
    missing = frame[phone_column].isna() | phone_values.eq("").fillna(False)
    rows = frame.loc[missing]
    return pd.DataFrame(
        {
            "Dòng Excel": rows.index + 2,
            "Họ tên": rows[name_column],
            "Địa chỉ": rows[address_column],
        }
    ).reset_index(drop=True)


def analyze_birth_dates(
    frame: pd.DataFrame,
    name_column: str,
    birth_date_column: str,
    today: date | None = None,
) -> tuple[pd.DataFrame, dict[str, int]]:
    ages = frame[birth_date_column].map(lambda value: calculate_age(value, today))
    statuses = ages.map(
        lambda age: "Đủ 12 tuổi trở lên"
        if pd.notna(age) and age >= 12
        else "Dưới 12 tuổi"
        if pd.notna(age)
        else "Thiếu/ngày sinh không hợp lệ"
    )
    invalid = ages.isna() | ages.lt(12)
    report = pd.DataFrame(
        {
            "Dòng Excel": frame.index[invalid] + 2,
            "Họ tên": frame.loc[invalid, name_column].values,
            "Ngày sinh": frame.loc[invalid, birth_date_column].values,
            "Tuổi": ages.loc[invalid].values,
            "Kết quả": statuses.loc[invalid].values,
        }
    )
    counts = {
        "Đủ 12 tuổi trở lên": int(statuses.eq("Đủ 12 tuổi trở lên").sum()),
        "Dưới 12 tuổi": int(statuses.eq("Dưới 12 tuổi").sum()),
        "Thiếu/ngày sinh không hợp lệ": int(
            statuses.eq("Thiếu/ngày sinh không hợp lệ").sum()
        ),
    }
    return report.reset_index(drop=True), counts


def choose_column(
    frame: pd.DataFrame,
    field: str,
    label: str,
    input_fn: Callable[[str], str] = input,
) -> str | None:
    detected = find_column(frame, field)
    if detected is not None:
        print(f"Đã nhận diện cột {label}: {detected}")
        return detected

    print(f"Chưa tự nhận diện được cột {label}. Các cột hiện có:")
    for index, column in enumerate(frame.columns, start=1):
        print(f"  {index}. {column}")
    while True:
        choice = input_fn(f"Chọn số thứ tự cột {label} (0 để bỏ qua): ").strip()
        if choice == "0":
            return None
        if choice.isdigit() and 1 <= int(choice) <= len(frame.columns):
            return str(frame.columns[int(choice) - 1])
        print("Lựa chọn không hợp lệ, vui lòng thử lại.")


def choose_sheet(
    sheets: dict[str, pd.DataFrame],
    input_fn: Callable[[str], str] = input,
) -> tuple[str, pd.DataFrame]:
    sheet_names = list(sheets)
    if len(sheet_names) == 1:
        return sheet_names[0], sheets[sheet_names[0]]

    while True:
        choice = input_fn("Chọn sheet cần phân tích (nhập số thứ tự): ").strip()
        if choice.isdigit() and 1 <= int(choice) <= len(sheet_names):
            sheet = sheet_names[int(choice) - 1]
            return sheet, sheets[sheet]
        print("Lựa chọn không hợp lệ, vui lòng thử lại.")


def choose_features(input_fn: Callable[[str], str] = input) -> set[str]:
    print("\nChọn tính năng phân tích:")
    print("  1. Liệt kê cán bộ chưa có số điện thoại")
    print("  2. Kiểm tra ngày sinh và tuổi (yêu cầu từ 12 tuổi)")
    print("  3. Chạy cả hai tính năng")
    while True:
        choice = input_fn("Lựa chọn (1/2/3): ").strip()
        if choice == "1":
            return {"phone"}
        if choice == "2":
            return {"birth_date"}
        if choice == "3":
            return {"phone", "birth_date"}
        print("Lựa chọn không hợp lệ, vui lòng nhập 1, 2 hoặc 3.")


def _write_chart(path: Path, title: str, labels: list[str], values: list[int]) -> None:
    figure = go.Figure(data=[go.Bar(x=labels, y=values, marker_color="#2878B5")])
    figure.update_layout(title=title, xaxis_title="Nhóm", yaxis_title="Số cán bộ")
    figure.write_html(path, include_plotlyjs=True)


def export_reports(
    output_directory: Path,
    source_name: str,
    phone_report: pd.DataFrame | None = None,
    age_report: pd.DataFrame | None = None,
    age_counts: dict[str, int] | None = None,
    phone_counts: tuple[int, int] | None = None,
) -> Path:
    output_directory.mkdir(parents=True, exist_ok=True)
    workbook_path = output_directory / "bao_cao_nhan_su.xlsx"
    summary_rows = [{"Chỉ số": "File nguồn", "Giá trị": source_name}]

    if phone_counts is not None:
        missing_count, total_count = phone_counts
        summary_rows.extend(
            [
                {"Chỉ số": "Tổng số cán bộ", "Giá trị": total_count},
                {"Chỉ số": "Chưa có số điện thoại", "Giá trị": missing_count},
            ]
        )
        _write_chart(
            output_directory / "bieu_do_so_dien_thoai.html",
            "Tình trạng số điện thoại",
            ["Đã có số điện thoại", "Chưa có số điện thoại"],
            [total_count - missing_count, missing_count],
        )

    if age_counts is not None:
        summary_rows.extend(
            {"Chỉ số": label, "Giá trị": count}
            for label, count in age_counts.items()
        )
        _write_chart(
            output_directory / "bieu_do_kiem_tra_tuoi.html",
            "Kết quả kiểm tra ngày sinh",
            list(age_counts),
            list(age_counts.values()),
        )

    with pd.ExcelWriter(workbook_path, engine="openpyxl") as writer:
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Tong quan", index=False)
        if phone_report is not None:
            phone_report.to_excel(writer, sheet_name="Thieu so dien thoai", index=False)
        if age_report is not None:
            age_report.to_excel(writer, sheet_name="Kiem tra ngay sinh", index=False)

    return workbook_path


def run(input_fn: Callable[[str], str] = input) -> None:
    raw_path = input_fn("Nhập đường dẫn file Excel (.xlsx): ").strip().strip('"').strip("'")
    if not raw_path:
        print("Chưa nhập đường dẫn file.")
        return

    path = Path(raw_path).expanduser()
    if not path.is_file():
        print(f"Không tìm thấy file: {path}")
        return
    if path.suffix.lower() != ".xlsx":
        print("Chương trình hiện hỗ trợ file .xlsx.")
        return

    try:
        sheets = read_workbook(path)
    except (FileNotFoundError, PermissionError, OSError, ValueError, ImportError) as error:
        print(f"Không đọc được file Excel: {error}")
        return

    if not sheets:
        print("File Excel không có sheet dữ liệu.")
        return

    print("\nTóm tắt các sheet:")
    for index, (sheet_name, frame) in enumerate(sheets.items(), start=1):
        print(f"  {index}. {sheet_name}: {len(frame)} dòng dữ liệu, {len(frame.columns)} cột")

    sheet_name, frame = choose_sheet(sheets, input_fn)
    name_column = find_column(frame, "name")
    print(f"\nSheet đang phân tích: {sheet_name}")
    print(f"Số cán bộ/dòng dữ liệu: {len(frame)}")
    if len(frame) == 0:
        print("Sheet không có dòng dữ liệu để phân tích.")
        return
    if name_column is not None:
        print(f"Tên người đầu tiên: {frame[name_column].iloc[0]}")
    else:
        print("Chưa nhận diện được cột họ tên; chương trình sẽ hỏi chọn cột khi cần.")

    features = choose_features(input_fn)
    phone_report = None
    age_report = None
    phone_counts = None
    age_counts = None

    if "phone" in features:
        phone_column = choose_column(frame, "phone", "số điện thoại", input_fn)
        name_column = name_column or choose_column(frame, "name", "họ tên", input_fn)
        address_column = choose_column(frame, "address", "địa chỉ", input_fn)
        if phone_column and name_column and address_column:
            phone_report = analyze_missing_phones(
                frame, phone_column, name_column, address_column
            )
            phone_counts = (len(phone_report), len(frame))
            print(f"Cán bộ chưa có số điện thoại: {len(phone_report)}")
        else:
            print("Bỏ qua tính năng số điện thoại do thiếu cột bắt buộc.")

    if "birth_date" in features:
        name_column = name_column or choose_column(frame, "name", "họ tên", input_fn)
        birth_date_column = choose_column(frame, "birth_date", "ngày sinh", input_fn)
        if name_column and birth_date_column:
            age_report, age_counts = analyze_birth_dates(
                frame, name_column, birth_date_column
            )
            print(f"Cán bộ dưới 12 tuổi hoặc thiếu ngày sinh hợp lệ: {len(age_report)}")
            for label, count in age_counts.items():
                print(f"- {label}: {count}")
        else:
            print("Bỏ qua tính năng kiểm tra ngày sinh do thiếu cột bắt buộc.")

    if phone_report is None and age_report is None:
        print("Không có kết quả để xuất.")
        return

    output_directory = path.with_name(f"{path.stem}_bao_cao")
    try:
        report_path = export_reports(
            output_directory,
            path.name,
            phone_report,
            age_report,
            age_counts,
            phone_counts,
        )
    except (PermissionError, OSError, ValueError, ImportError) as error:
        print(f"Không xuất được báo cáo: {error}")
        return

    print(f"\nĐã xuất báo cáo: {report_path}")
    print(f"Biểu đồ HTML: {output_directory}")


if __name__ == "__main__":
    import sys

    # Windows console may default to cp1252, which cannot print Vietnamese text.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    run()
