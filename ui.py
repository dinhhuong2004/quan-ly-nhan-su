"""Giao diện web phân tích dữ liệu nhân sự.

Chạy:  streamlit run ui.py
Trình duyệt tự mở trang http://localhost:8501. Dữ liệu chỉ xử lý trên máy này.
Mọi phép phân tích dùng lại các hàm trong app.py. Các cột (họ tên, ngày sinh...)
được tự nhận diện theo tên cột, xem app.ALIASES.
Cỡ chữ, độ đậm, màu chủ đạo: xem .streamlit/config.toml.
"""

from __future__ import annotations

import io
from datetime import date, datetime
from html import escape
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

from app import (
    ALIASES,
    HIRE_OK,
    HIRE_STATUSES,
    SENIORITY_GROUPS,
    active_staff,
    analyze_birth_dates,
    analyze_hire_dates,
    analyze_missing_phones,
    analyze_seniority,
    analyze_structure,
    calculate_age,
    find_column,
    read_workbook,
)

SAMPLE_FILE = Path(__file__).with_name("gialap.xlsx")
MAU = "#2878B5"
MAU_GIOI_TINH = {"Nam": "#257de0", "Nữ": "#f47230"}
CHU = "#1f2328"  # màu chữ trên biểu đồ

FIELD_LABELS = {
    "name": "Họ tên",
    "address": "Địa chỉ",
    "phone": "Số điện thoại",
    "birth_date": "Ngày sinh",
    "gender": "Giới tính",
    "department": "Phòng ban",
    "hire_date": "Ngày vào làm",
    "status": "Trạng thái",
}


# ---------------------------------------------------------------------------
# Tiện ích
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner="Đang đọc file Excel...")
def load_workbook_bytes(data: bytes) -> dict[str, pd.DataFrame]:
    return read_workbook(io.BytesIO(data))


def _format_cell(value: object) -> str:
    if value is None or value is pd.NaT or (isinstance(value, float) and pd.isna(value)):
        return ""
    if isinstance(value, (datetime, date)):  # pd.Timestamp là một datetime
        return value.strftime("%d/%m/%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def show_table(frame: pd.DataFrame, index: bool = False) -> None:
    """Hiện bảng; cột có ngày tháng, chữ lẫn số hoặc ô trống được đổi sang chữ để hiển thị gọn."""
    display = frame.copy()
    for column in display.columns:
        series = display[column]
        if (series.dtype == object or pd.api.types.is_datetime64_any_dtype(series)
                or series.isna().any()):
            display[column] = series.map(_format_cell)
    st.dataframe(display, hide_index=not index, width="stretch")


def style(fig, height: int = 360):
    """Chữ trên biểu đồ to, đậm, rõ; nền trắng; lưới nhạt."""
    fig.update_layout(
        height=height,
        font=dict(size=15, color=CHU),
        title=dict(font=dict(size=18, color=CHU), x=0, xanchor="left"),
        plot_bgcolor="white",
        margin=dict(t=60, r=30, b=10, l=10),
        hoverlabel=dict(font_size=15),
        legend=dict(font=dict(size=15)),
    )
    fig.update_xaxes(tickfont=dict(size=14, color=CHU), title_font=dict(size=15),
                     gridcolor="#e5e5e5", zerolinecolor="#cccccc")
    fig.update_yaxes(tickfont=dict(size=14, color=CHU), title_font=dict(size=15),
                     gridcolor="#e5e5e5", zerolinecolor="#cccccc")
    return fig


def bar_chart(labels, values, title: str, horizontal: bool = False, axis_title: str = ""):
    labels, values = list(labels), list(values)
    if horizontal:  # đảo để mục đầu danh sách nằm trên cùng
        labels, values = labels[::-1], values[::-1]
        fig = px.bar(x=values, y=labels, orientation="h", text=values, title=f"<b>{title}</b>")
        fig.update_layout(xaxis_title="Số cán bộ", yaxis_title="", yaxis_ticksuffix="   ")
        hover = "%{y}: <b>%{x}</b><extra></extra>"
    else:
        fig = px.bar(x=labels, y=values, text=values, title=f"<b>{title}</b>")
        fig.update_layout(xaxis_title=axis_title, yaxis_title="Số cán bộ")
        hover = "%{x}: <b>%{y}</b><extra></extra>"
    fig.update_traces(marker_color=MAU, textposition="outside", cliponaxis=False,
                      textfont=dict(size=15, color=CHU), texttemplate="<b>%{text}</b>",
                      hovertemplate=hover)
    return style(fig)


def chart(fig) -> None:
    with st.container(border=True):
        st.plotly_chart(fig, width="stretch", config={"displaylogo": False})


def need(columns: dict[str, str | None], *fields: str) -> bool:
    """Báo thiếu cột (nếu có). Trả về True khi đủ cột để phân tích."""
    missing = [FIELD_LABELS[field] for field in fields if columns[field] is None]
    if missing:
        st.info(f"File không có cột **{', '.join(missing)}** nên chưa xem được phân tích này. "
                "Kiểm tra lại tên cột trong file Excel (xem danh sách ở tab **Dữ liệu gốc**).")
    return not missing


def cards(items: list[tuple[str, object, str]]) -> None:
    """Hàng thẻ chỉ số (nhãn, giá trị, ghi chú): chữ tự xuống dòng, các thẻ cao bằng nhau."""
    html = "".join(
        f'<div class="hrm-card"><div class="hrm-label">{label}</div>'
        f'<div class="hrm-value">{value}</div><div class="hrm-note">{note}</div></div>'
        for label, value, note in items
    )
    st.html(f'<div class="hrm-cards">{html}</div>')


CARD_CSS = """
<style>
/* Đẩy nội dung lên sát đầu trang (mặc định Streamlit chừa ~6rem phía trên) */
[data-testid="stMainBlockContainer"] {padding-top: 2.5rem; padding-bottom: 2rem;}
[data-testid="stSidebarUserContent"] {padding-top: 0.5rem;}
[data-testid="stHeader"] {height: 2.5rem; background: transparent;}
h1 {padding-top: 0 !important;}
.hrm-cards {display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 14px;
             margin: 4px 0 8px 0;}
.hrm-card {border: 1px solid #d6dbe1; border-radius: 10px; padding: 10px 16px; background: #fff;
           display: flex; flex-direction: column; gap: 4px;}
.hrm-label {font-weight: 600; font-size: 1rem; color: #1f2328; line-height: 1.3;}
/* Màn hình hẹp: nhãn có thể 2 dòng, chừa sẵn chỗ để các con số vẫn thẳng hàng */
@media (max-width: 1600px) {.hrm-card .hrm-label {min-height: 2.6em;}}
.hrm-value {font-weight: 700; font-size: 1.9rem; color: #2878B5; line-height: 1.15;}
.hrm-note {font-size: 0.85rem; color: #57606a; line-height: 1.3;}
.hrm-info {display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 14px;
           border: 1px solid #d6dbe1; border-radius: 10px; padding: 8px 16px; background: #f6f8fa;}
.hrm-info .hrm-label {font-weight: 500; font-size: 0.9rem; color: #57606a;}
.hrm-info .hrm-text {font-weight: 700; font-size: 1.05rem; color: #1f2328;}
</style>
"""


def info_bar(items: list[tuple[str, object]]) -> None:
    html = "".join(f'<div><div class="hrm-label">{label}</div><div class="hrm-text">{value}</div></div>'
                   for label, value in items)
    st.html(f'<div class="hrm-info">{html}</div>')


def section(title: str, note: str = "") -> None:
    st.subheader(title)
    if note:
        st.markdown(note)


def build_report(sections: dict[str, pd.DataFrame]) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for sheet_name, frame in sections.items():
            frame.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# Thanh bên: chọn dữ liệu
# ---------------------------------------------------------------------------

st.set_page_config(page_title="Phân tích dữ liệu nhân sự", page_icon="📊", layout="wide")
st.html(CARD_CSS)
st.title("Phân tích dữ liệu nhân sự")
st.markdown("Kiểm tra chất lượng dữ liệu và thống kê nhân sự từ file Excel.")

with st.sidebar:
    st.header("1. Dữ liệu")
    options = ["Tải file lên"] + (["File mẫu gialap.xlsx"] if SAMPLE_FILE.is_file() else [])
    source = st.radio("Nguồn dữ liệu", options, index=len(options) - 1)
    if source == "Tải file lên":
        uploaded = st.file_uploader("Chọn file Excel (.xlsx)", type=["xlsx"])
        if uploaded is None:
            st.info("Chọn một file .xlsx để bắt đầu.")
            st.stop()
        file_name, data = uploaded.name, uploaded.getvalue()
    else:
        file_name, data = SAMPLE_FILE.name, SAMPLE_FILE.read_bytes()

    try:
        sheets = load_workbook_bytes(data)
    except Exception as error:  # file hỏng, không phải Excel...
        st.error(f"Không đọc được file Excel: {error}")
        st.stop()
    if not sheets:
        st.error("File Excel không có sheet nào.")
        st.stop()

    sheet_name = st.selectbox("Sheet", list(sheets)) if len(sheets) > 1 else next(iter(sheets))
    frame = sheets[sheet_name]
    today = st.date_input("Ngày kiểm tra (để tính tuổi, thâm niên)", value=date.today(),
                          format="DD/MM/YYYY")

if frame.empty:
    st.warning(f"Sheet '{sheet_name}' không có dòng dữ liệu nào.")
    st.stop()

# ---------------------------------------------------------------------------
# Tự nhận diện cột và chạy các phân tích (phân tích nào thiếu cột thì bỏ qua)
# ---------------------------------------------------------------------------

c: dict[str, str | None] = {field: find_column(frame, field) for field in ALIASES}
staff = active_staff(frame, c["status"])
phones = (analyze_missing_phones(frame, c["phone"], c["name"], c["address"])
          if c["phone"] and c["name"] and c["address"] else None)
births = (analyze_birth_dates(frame, c["name"], c["birth_date"], today)
          if c["name"] and c["birth_date"] else None)
hires = (analyze_hire_dates(frame, c["name"], c["birth_date"], c["hire_date"], today)
         if c["name"] and c["birth_date"] and c["hire_date"] else None)
structure = (analyze_structure(staff, c["department"], c["gender"])
             if c["department"] and c["gender"] else None)
seniority = (analyze_seniority(staff, c["hire_date"], c["department"], today)
             if c["hire_date"] else None)

# ---------------------------------------------------------------------------
# Tóm tắt
# ---------------------------------------------------------------------------

first_name = frame[c["name"]].iloc[0] if c["name"] else "–"
info_bar([
    ("File", escape(file_name)),
    ("Sheet", f"{escape(str(sheet_name))} ({len(frame)} dòng, {len(frame.columns)} cột)"),
    ("Người đầu tiên", escape(str(first_name))),
    ("Ngày kiểm tra", f"{today:%d/%m/%Y}"),
])
cards([
    ("Tổng số cán bộ", len(frame), "Số dòng dữ liệu trong sheet"),
    ("Đang công tác", len(staff) if c["status"] else "–", "Không tính người đã nghỉ việc"),
    ("Chưa có số điện thoại", len(phones) if phones is not None else "–",
     "Ô trống hoặc chỉ có dấu cách"),
    ("Ngày sinh không đạt", len(births[0]) if births else "–",
     "Dưới 12 tuổi, hoặc trống/không đọc được"),
    ("Ngày vào làm cần xem lại", len(hires[0]) if hires else "–",
     "Trống, sau ngày kiểm tra, hoặc chưa đủ 18 tuổi"),
])

# ---------------------------------------------------------------------------
# Các tab phân tích
# ---------------------------------------------------------------------------

tabs = st.tabs([":material/call: Số điện thoại", ":material/cake: Ngày sinh",
                ":material/apartment: Cơ cấu phòng ban", ":material/hourglass_top: Thâm niên",
                ":material/event: Ngày vào làm", ":material/table: Dữ liệu gốc"])

with tabs[0]:
    section("Cán bộ chưa có số điện thoại")
    if need(c, "phone", "name", "address"):
        missing = len(phones)
        chart(bar_chart(["Đã có số điện thoại", "Chưa có số điện thoại"],
                        [len(frame) - missing, missing],
                        f"Tình trạng số điện thoại ({missing} / {len(frame)} chưa có)"))
        st.markdown(f"**Danh sách {missing} cán bộ chưa có số điện thoại**")
        show_table(phones)

with tabs[1]:
    section("Kiểm tra ngày sinh", "Đạt khi cán bộ **từ 12 tuổi trở lên** tính đến ngày kiểm tra.")
    if need(c, "name", "birth_date"):
        report, counts = births
        left, right = st.columns(2)
        with left:
            chart(bar_chart(counts.keys(), counts.values(), "Kết quả kiểm tra ngày sinh",
                            horizontal=True))
        with right:
            ages = frame[c["birth_date"]].map(lambda value: calculate_age(value, today)).dropna()
            fig = px.histogram(x=ages, nbins=30, title="<b>Phân bố tuổi (ngày sinh hợp lệ)</b>")
            fig.update_traces(marker_color=MAU, marker_line_color="white", marker_line_width=1,
                              hovertemplate="Tuổi %{x}: <b>%{y}</b> người<extra></extra>")
            fig.add_vline(x=12, line_color="#C0392B", line_dash="dash", line_width=2,
                          annotation_text="<b>12 tuổi</b>", annotation_font_size=14,
                          annotation_font_color="#C0392B")
            fig.update_layout(xaxis_title="Tuổi", yaxis_title="Số cán bộ", bargap=0.05)
            chart(style(fig))
        st.markdown(f"**Danh sách {len(report)} cán bộ không đạt**")
        show_table(report)

with tabs[2]:
    section("Cơ cấu nhân sự theo phòng ban và giới tính",
            "Chỉ tính cán bộ **đang công tác** (không tính người đã nghỉ việc).")
    if need(c, "department", "gender"):
        body = structure.drop(index="Tổng").drop(columns="Tổng")
        long = body.reset_index().melt(id_vars=c["department"], var_name="Giới tính",
                                       value_name="Số cán bộ")
        fig = px.bar(long, x="Số cán bộ", y=c["department"], color="Giới tính", orientation="h",
                     text="Số cán bộ", color_discrete_map=MAU_GIOI_TINH,
                     category_orders={c["department"]: list(body.index)},
                     title=f"<b>Cơ cấu {len(staff)} cán bộ đang công tác</b>")
        fig.update_traces(marker_line_color="white", marker_line_width=2, textposition="inside",
                          texttemplate="<b>%{text}</b>", insidetextfont=dict(size=15, color=CHU),
                          hovertemplate="%{y} · %{fullData.name}: <b>%{x}</b><extra></extra>")
        fig.update_layout(yaxis_title="", yaxis_ticksuffix="   ", legend_title_text="<b>Giới tính</b>")
        chart(style(fig, height=400))
        st.markdown("**Bảng số liệu**")
        show_table(structure.reset_index().rename(columns={c["department"]: "Phòng ban"}))

with tabs[3]:
    section("Thâm niên công tác",
            "Số năm từ ngày vào làm đến ngày kiểm tra, chỉ tính cán bộ **đang công tác**.")
    if need(c, "hire_date"):
        counts, by_department, unknown = seniority
        chart(bar_chart(SENIORITY_GROUPS, counts.values, "Phân bố thâm niên",
                        axis_title="Thâm niên"))
        if unknown:
            st.markdown(f"⚠️ **{unknown} cán bộ** không tính được thâm niên (ngày vào làm trống, "
                        "sai hoặc sau ngày kiểm tra). Xem tab **Ngày vào làm**.")
        if by_department is not None:
            st.markdown("**Thâm niên theo phòng ban**")
            show_table(by_department.reset_index())

with tabs[4]:
    section("Kiểm tra ngày vào làm",
            "Hợp lệ khi: có giá trị đọc được, **không sau** ngày kiểm tra, "
            "và lúc vào làm cán bộ **đã đủ 18 tuổi**.")
    if need(c, "name", "birth_date", "hire_date"):
        report, counts = hires
        problems = [status for status in HIRE_STATUSES if status != HIRE_OK]
        chart(bar_chart(problems, [counts[s] for s in problems],
                        f"Ngày vào làm cần xem lại ({len(report)} / {len(frame)} cán bộ)",
                        horizontal=True))
        st.markdown(f"**Danh sách {len(report)} cán bộ cần xem lại**")
        show_table(report)

with tabs[5]:
    section(f"Dữ liệu gốc: {len(frame)} dòng")
    detected = [f"{label}: **{c[field]}**" if c[field] else f"{label}: *không có*"
                for field, label in FIELD_LABELS.items()]
    st.markdown("Cột được tự nhận diện: " + " · ".join(detected))
    show_table(frame)

# ---------------------------------------------------------------------------
# Tải báo cáo
# ---------------------------------------------------------------------------

summary = [("File nguồn", file_name), ("Sheet", sheet_name),
           ("Ngày kiểm tra", today.strftime("%d/%m/%Y")), ("Tổng số cán bộ", len(frame))]
sections: dict[str, pd.DataFrame] = {}
if c["status"]:
    summary.append(("Đang công tác", len(staff)))
if phones is not None:
    summary.append(("Chưa có số điện thoại", len(phones)))
    sections["Thieu so dien thoai"] = phones
if births:
    summary += list(births[1].items())
    sections["Kiem tra ngay sinh"] = births[0]
if structure is not None:
    sections["Co cau phong ban"] = structure.reset_index()
if seniority:
    sections["Tham nien"] = seniority[0].rename("Số cán bộ").rename_axis("Thâm niên").reset_index()
    if seniority[1] is not None:
        sections["Tham nien theo phong ban"] = seniority[1].reset_index()
if hires:
    summary += [(f"Ngày vào làm: {k}", v) for k, v in hires[1].items()]
    sections["Kiem tra ngay vao lam"] = hires[0]
sections = {"Tong quan": pd.DataFrame(summary, columns=["Chỉ số", "Giá trị"]), **sections}

with st.sidebar:
    st.header("2. Báo cáo")
    st.download_button("Tải báo cáo Excel", icon=":material/download:", data=build_report(sections),
                       file_name=f"{Path(file_name).stem}_bao_cao.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       type="primary", width="stretch")
    st.caption("Gồm sheet tổng quan và kết quả của tất cả các phân tích.")
