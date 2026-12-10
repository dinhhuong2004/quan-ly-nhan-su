"""Kiểm thử giao diện Streamlit (ui.py) bằng AppTest: chạy trang không cần trình duyệt."""

from pathlib import Path
import re
import tempfile
import unittest

import pandas as pd
from streamlit.testing.v1 import AppTest

PROJECT_DIR = Path(__file__).resolve().parent.parent
UI_FILE = PROJECT_DIR / "ui.py"
SAMPLE_LINE = 'SAMPLE_FILE = Path(__file__).with_name("gialap.xlsx")'


def card_values(app: AppTest) -> dict[str, str]:
    """Đọc các thẻ chỉ số (nhãn -> giá trị) từ phần HTML của trang."""
    html = " ".join(element.proto.body for element in app.get("html"))
    return dict(re.findall(r'class="hrm-label">([^<]+)</div><div class="hrm-value">([^<]+)</div>', html))


def run_app() -> AppTest:
    return AppTest.from_file(str(UI_FILE), default_timeout=60).run()


def run_app_with_sample(sample_path: Path) -> AppTest:
    """Chạy ui.py nhưng dùng `sample_path` làm "file mẫu"."""
    source = UI_FILE.read_text(encoding="utf-8")
    assert SAMPLE_LINE in source
    source = source.replace(SAMPLE_LINE, f"SAMPLE_FILE = Path({str(sample_path)!r})")
    source = source.replace(
        "from __future__ import annotations\n",
        f"from __future__ import annotations\nimport sys\nsys.path.insert(0, {str(PROJECT_DIR)!r})\n",
        1,
    )
    return AppTest.from_string(source, default_timeout=60).run()


class UiTests(unittest.TestCase):
    def test_sample_file_shows_summary_tabs_and_download(self) -> None:
        app = run_app()

        self.assertFalse(app.exception)
        metrics = card_values(app)
        self.assertEqual(metrics["Tổng số cán bộ"], "200")
        self.assertEqual(metrics["Chưa có số điện thoại"], "20")
        self.assertEqual(metrics["Ngày sinh không đạt"], "18")
        self.assertEqual(
            [tab.label.split(" ", 1)[1] for tab in app.tabs],
            ["Số điện thoại", "Ngày sinh", "Cơ cấu phòng ban", "Thâm niên", "Ngày vào làm", "Dữ liệu gốc"],
        )
        self.assertEqual(len(app.get("download_button")), 1)
        # Không còn mục chọn cột ở thanh bên: chỉ có ô chọn nguồn dữ liệu và ngày kiểm tra
        self.assertEqual(len(app.selectbox), 0)

    def test_missing_column_shows_hint_instead_of_error(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "thieu_cot.xlsx"
            pd.DataFrame(
                {
                    "Họ tên": ["An", "Bình"],
                    "Địa chỉ": ["Hà Nội", "Huế"],
                    "Số điện thoại": ["0900000001", None],
                    "Ngày sinh": ["01/01/1990", "01/01/2020"],
                }
            ).to_excel(path, index=False)

            app = run_app_with_sample(path)

        self.assertFalse(app.exception)
        metrics = card_values(app)
        self.assertEqual(metrics["Chưa có số điện thoại"], "1")
        self.assertEqual(metrics["Ngày vào làm cần xem lại"], "–")
        hints = " ".join(info.value for info in app.info)
        self.assertIn("Phòng ban", hints)
        self.assertIn("Ngày vào làm", hints)

    def test_upload_mode_waits_for_a_file(self) -> None:
        app = run_app()
        app = app.radio[0].set_value("Tải file lên").run()

        self.assertFalse(app.exception)
        self.assertEqual([info.value for info in app.info], ["Chọn một file .xlsx để bắt đầu."])


if __name__ == "__main__":
    unittest.main()
