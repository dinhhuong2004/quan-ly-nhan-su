from datetime import date
from contextlib import redirect_stdout
from io import StringIO
import os
from pathlib import Path
import tempfile
import unittest

import pandas as pd
from openpyxl import load_workbook

from app import (
    active_staff,
    analyze_birth_dates,
    analyze_hire_dates,
    analyze_seniority,
    analyze_structure,
    analyze_missing_phones,
    calculate_age,
    export_reports,
    find_column,
    read_workbook,
    run,
)
from create_gialap import create_gialap, create_sample_gialap, main as create_gialap_main


class AnalysisTests(unittest.TestCase):
    def test_find_column_matches_vietnamese_headers(self) -> None:
        frame = pd.DataFrame(columns=["Họ và tên cán bộ", "Số điện thoại", "Ngày sinh"])

        self.assertEqual(find_column(frame, "name"), "Họ và tên cán bộ")
        self.assertEqual(find_column(frame, "phone"), "Số điện thoại")
        self.assertEqual(find_column(frame, "birth_date"), "Ngày sinh")

    def test_calculate_age_accounts_for_whether_birthday_has_passed(self) -> None:
        reference = date(2026, 12, 10)

        self.assertEqual(calculate_age("10/12/2014", reference), 12)
        self.assertEqual(calculate_age("11/12/2014", reference), 11)
        self.assertIsNone(calculate_age("not a date", reference))

    def test_missing_phone_report_includes_name_and_address(self) -> None:
        frame = pd.DataFrame(
            {
                "Họ tên": ["An", "Bình", "Chi"],
                "Địa chỉ": ["Hà Nội", "Đà Nẵng", "Huế"],
                "Số điện thoại": ["0900000001", " ", None],
            }
        )

        report = analyze_missing_phones(frame, "Số điện thoại", "Họ tên", "Địa chỉ")

        self.assertEqual(report["Họ tên"].tolist(), ["Bình", "Chi"])
        self.assertEqual(report["Địa chỉ"].tolist(), ["Đà Nẵng", "Huế"])
        self.assertEqual(report["Dòng Excel"].tolist(), [3, 4])

    def test_birth_date_report_lists_underage_and_unreadable_dates(self) -> None:
        frame = pd.DataFrame(
            {
                "Họ tên": ["An", "Bình", "Chi", "Dung"],
                "Ngày sinh": ["10/12/2014", "11/12/2014", None, "không rõ"],
            }
        )

        report, counts = analyze_birth_dates(
            frame, "Họ tên", "Ngày sinh", today=date(2026, 12, 10)
        )

        self.assertEqual(report["Họ tên"].tolist(), ["Bình", "Chi", "Dung"])
        self.assertEqual(report["Kết quả"].tolist(), [
            "Dưới 12 tuổi",
            "Thiếu/ngày sinh không hợp lệ",
            "Thiếu/ngày sinh không hợp lệ",
        ])
        self.assertEqual(counts["Đủ 12 tuổi trở lên"], 1)
        self.assertEqual(counts["Dưới 12 tuổi"], 1)
        self.assertEqual(counts["Thiếu/ngày sinh không hợp lệ"], 2)

    def test_export_creates_excel_report_and_html_chart(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            output_directory = Path(temporary_directory) / "reports"
            phone_report = pd.DataFrame(
                [{"Dòng Excel": 2, "Họ tên": "An", "Địa chỉ": "Hà Nội"}]
            )

            workbook_path = export_reports(
                output_directory,
                "gialap.xlsx",
                phone_report=phone_report,
                phone_counts=(1, 2),
            )

            self.assertTrue(workbook_path.is_file())
            self.assertTrue((output_directory / "bieu_do_so_dien_thoai.html").is_file())
            with pd.ExcelFile(workbook_path) as workbook:
                self.assertIn("Thieu so dien thoai", workbook.sheet_names)

    def test_cli_reads_fake_workbook_and_exports_both_reports(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            source_path = Path(temporary_directory) / "gialap.xlsx"
            pd.DataFrame(
                {
                    "Họ tên": ["An", "Bình"],
                    "Địa chỉ": ["Hà Nội", "Đà Nẵng"],
                    "Số điện thoại": ["0900000001", None],
                    "Ngày sinh": ["10/12/1990", "11/12/2018"],
                }
            ).to_excel(source_path, index=False)
            prompts = iter([str(source_path), "3"])
            output = StringIO()

            with redirect_stdout(output):
                run(lambda _prompt: next(prompts))

            report_directory = Path(temporary_directory) / "gialap_bao_cao"
            self.assertTrue((report_directory / "bao_cao_nhan_su.xlsx").is_file())
            self.assertTrue((report_directory / "bieu_do_so_dien_thoai.html").is_file())
            self.assertTrue((report_directory / "bieu_do_kiem_tra_tuoi.html").is_file())
            self.assertIn("Tên người đầu tiên: An", output.getvalue())

    def test_create_gialap_clears_old_rows_and_writes_fake_records(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            source_path = Path(temporary_directory) / "nguon.xlsx"
            workbook = pd.ExcelWriter(source_path, engine="openpyxl")
            pd.DataFrame(
                {
                    "Họ và tên": ["Người thật 1", "Người thật 2"],
                    "Địa chỉ": ["Địa chỉ thật 1", "Địa chỉ thật 2"],
                    "Số điện thoại": ["0912345678", "0987654321"],
                    "Ngày sinh": ["01/01/1980", "02/02/1981"],
                    "Mã cán bộ": ["CB001", "CB002"],
                    "Trường chưa hỗ trợ": ["Thông tin 1", "Thông tin 2"],
                }
            ).to_excel(workbook, sheet_name="CanBo", index=False)
            pd.DataFrame({"Danh mục": ["Giữ nguyên"]}).to_excel(
                workbook, sheet_name="DanhMuc", index=False
            )
            workbook.close()

            output_path = create_gialap(
                source_path, {"CanBo": 1}, record_count=3
            )

            self.assertEqual(output_path.name, "gialap.xlsx")
            result = load_workbook(output_path, data_only=True)
            try:
                sheet = result["CanBo"]
                self.assertEqual(sheet.max_row, 4)
                self.assertEqual(sheet["A1"].value, "Họ và tên")
                names = [sheet.cell(row, 1).value for row in range(2, 5)]
                self.assertTrue(all(names))
                self.assertNotIn("Người thật 1", names)
                self.assertNotIn("Địa chỉ thật 1", [sheet.cell(r, 2).value for r in range(2, 5)])
                self.assertRegex(sheet["C2"].value, r"^0\d{9}$")
                self.assertEqual(sheet["E2"].value, "CB0001")
                self.assertIsNone(sheet["F2"].value)
                self.assertEqual(sheet["A5"].value, None)
                self.assertEqual(result["DanhMuc"]["A2"].value, "Giữ nguyên")
            finally:
                result.close()

    def test_create_gialap_refuses_to_overwrite_source_or_existing_output(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            source_path = Path(temporary_directory) / "nguon.xlsx"
            pd.DataFrame({"Họ tên": ["Người thật"]}).to_excel(
                source_path, index=False
            )

            with self.assertRaises(ValueError):
                create_gialap(
                    source_path,
                    {"Sheet1": 1},
                    output_path=source_path,
                    overwrite=True,
                )

            output_path = Path(temporary_directory) / "gialap.xlsx"
            output_path.write_text("already exists", encoding="utf-8")
            with self.assertRaises(FileExistsError):
                create_gialap(
                    source_path,
                    {"Sheet1": 1},
                    output_path=output_path,
                )

    def test_create_sample_gialap_has_200_rows_and_all_required_test_cases(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            output_path = Path(temporary_directory) / "gialap.xlsx"
            create_sample_gialap(
                output_path,
                today=date(2026, 12, 10),
            )

            workbook = load_workbook(output_path, data_only=True)
            try:
                sheet = workbook["gialap"]
                self.assertEqual(sheet.max_row, 201)
                self.assertEqual(sheet["A1"].value, "Mã cán bộ")
                self.assertEqual(sheet["B1"].value, "Họ tên")
                self.assertEqual(sheet["D1"].value, "Ngày sinh")
                self.assertEqual(sheet["E1"].value, "Số điện thoại")
                self.assertEqual(sheet.freeze_panes, "A2")
                self.assertTrue(sheet.auto_filter.ref)
            finally:
                workbook.close()

            frame = pd.read_excel(output_path, sheet_name="gialap")
            self.assertEqual(frame["Mã cán bộ"].nunique(), 200)
            self.assertEqual(frame["Họ tên"].nunique(), 200)
            self.assertTrue(frame["Địa chỉ"].notna().all())

            phone_column = find_column(frame, "phone")
            name_column = find_column(frame, "name")
            address_column = find_column(frame, "address")
            birth_date_column = find_column(frame, "birth_date")
            self.assertIsNotNone(phone_column)
            self.assertIsNotNone(name_column)
            self.assertIsNotNone(address_column)
            self.assertIsNotNone(birth_date_column)

            missing_phones = analyze_missing_phones(
                frame,
                phone_column,
                name_column,
                address_column,
            )
            birth_report, age_counts = analyze_birth_dates(
                frame,
                name_column,
                birth_date_column,
                today=date(2026, 12, 10),
            )

            self.assertEqual(len(missing_phones), 20)
            self.assertTrue(missing_phones["Họ tên"].notna().all())
            self.assertTrue(missing_phones["Địa chỉ"].notna().all())
            self.assertEqual(age_counts["Dưới 12 tuổi"], 10)
            self.assertEqual(age_counts["Thiếu/ngày sinh không hợp lệ"], 8)
            self.assertEqual(age_counts["Đủ 12 tuổi trở lên"], 182)
            valid_phones = frame[phone_column].dropna().astype(str).str.strip()
            valid_phones = valid_phones[valid_phones != ""]
            self.assertTrue(valid_phones.str.fullmatch(r"0[35789]\d{8}").all())
            self.assertTrue(frame[name_column].str.split().str.len().ge(3).all())
            self.assertTrue(
                any(
                    frame.loc[index, birth_date_column].date() == date(2014, 12, 10)
                    for index in frame.index
                    if pd.notna(frame.loc[index, birth_date_column])
                    and not isinstance(frame.loc[index, birth_date_column], str)
                )
            )
            self.assertEqual(len(birth_report), 18)

    def test_create_gialap_cli_creates_default_sample(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            previous_directory = Path.cwd()
            prompts = iter(["1", ""])
            output = StringIO()
            try:
                os.chdir(temporary_directory)
                with redirect_stdout(output):
                    create_gialap_main(lambda _prompt: next(prompts))
            finally:
                os.chdir(previous_directory)

            generated_file = Path(temporary_directory) / "gialap.xlsx"
            self.assertTrue(generated_file.is_file())
            self.assertIn("200 hồ sơ giả", output.getvalue())



class ExtendedAnalysisTests(unittest.TestCase):
    TODAY = date(2026, 12, 10)

    def setUp(self) -> None:
        self.frame = pd.DataFrame(
            {
                "Họ tên": ["A", "B", "C", "D", "E", "F"],
                "Giới tính": ["Nam", "Nữ", "Nữ", "Nam", "Nam", "Nữ"],
                "Phòng ban": ["Kế toán", "Kế toán", "Nhân sự", "Nhân sự", "Nhân sự", "Kế toán"],
                "Trạng thái": ["Đang công tác"] * 5 + ["Đã nghỉ việc"],
                "Ngày sinh": ["01/01/1990", "01/01/1990", "01/01/2000", "không rõ", "01/01/1990", "01/01/1990"],
                "Ngày vào làm": ["10/06/2026", "01/01/2016", "01/01/2017", "01/01/2020", None, "01/01/2030"],
            }
        )

    def test_active_staff_drops_people_who_left(self) -> None:
        self.assertEqual(active_staff(self.frame, "Trạng thái")["Họ tên"].tolist(), list("ABCDE"))
        self.assertEqual(len(active_staff(self.frame, None)), 6)

    def test_structure_counts_by_department_and_gender(self) -> None:
        table = analyze_structure(active_staff(self.frame, "Trạng thái"), "Phòng ban", "Giới tính")

        self.assertEqual(table.index[0], "Nhân sự")  # phòng đông nhất đứng đầu
        self.assertEqual(table.loc["Nhân sự", "Nam"], 2)
        self.assertEqual(table.loc["Kế toán", "Nữ"], 1)
        self.assertEqual(table.loc["Tổng", "Tổng"], 5)

    def test_seniority_groups_and_skips_missing_or_future_dates(self) -> None:
        counts, by_department, missing = analyze_seniority(
            self.frame, "Ngày vào làm", "Phòng ban", today=self.TODAY
        )

        self.assertEqual(counts["Dưới 1 năm"], 1)  # A: 0,5 năm
        self.assertEqual(counts["5–10 năm"], 2)  # C: 9,9 năm; D: 6,9 năm
        self.assertEqual(counts["Từ 10 năm"], 1)  # B: 10,9 năm
        self.assertEqual(counts.sum(), 4)
        self.assertEqual(missing, 2)  # E trống, F sau ngày kiểm tra
        self.assertEqual(by_department.loc["Kế toán", "Số người"], 2)

    def test_hire_dates_flag_each_problem_type(self) -> None:
        report, counts = analyze_hire_dates(
            self.frame, "Họ tên", "Ngày sinh", "Ngày vào làm", today=self.TODAY
        )
        result = dict(zip(report["Họ tên"], report["Kết quả"]))

        self.assertEqual(
            result,
            {
                "C": "Vào làm khi chưa đủ 18 tuổi",
                "D": "Không kiểm tra được (ngày sinh lỗi)",
                "E": "Trống/không đọc được",
                "F": "Sau ngày kiểm tra",
            },
        )
        self.assertEqual(counts["Hợp lệ"], 2)
        self.assertEqual(report.loc[report["Họ tên"] == "C", "Dòng Excel"].item(), 4)


if __name__ == "__main__":
    unittest.main()
