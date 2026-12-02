"""Streamlit: nhập số liệu trạm 220kV YTW vào cột E của file xlsx.

Cài:  pip install -r requirements.txt
Chạy: streamlit run app.py
"""
import base64
import io
import json
import os
import re

import streamlit as st

try:
    import openpyxl
    import pandas as pd
except ModuleNotFoundError as e:  # thiếu requirements.txt khi deploy
    st.error(
        f"Thiếu thư viện: {e.name}. Hãy đặt file requirements.txt (streamlit, openpyxl, "
        "pandas, anthropic) cùng thư mục với app.py rồi deploy/reboot lại app."
    )
    st.stop()

DATA_COL = 5  # cột E
TEMPLATE_NAME = "yt_latest.xlsx"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TEMPLATE = os.path.join(BASE_DIR, TEMPLATE_NAME)
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def build_spec():
    """Danh sách (thiết bị, thông số, đơn vị, số dòng trong file mẫu)."""
    spec, row = [], 6
    for dev in ["231", "272", "232", "212", "271"]:
        for par, unit in [("I", "A"), ("U", "kV"), ("P", "MW"), ("Q", "Mvar"), ("F", "Hz")]:
            spec.append((dev, par, unit, row))
            row += 1
    for dev in ["T1", "T2"]:
        for par in ["TOP OIL", "WINDING", "BOTTOM OIL"]:
            spec.append((dev, par, "°C", row))
            row += 1
    for dev in ["431", "432"]:
        for par, unit in [("I", "A"), ("U", "kV"), ("P", "MW"), ("Q", "Mvar")]:
            spec.append((dev, par, unit, row))
            row += 1
    for par in ["C21", "C22", "C29", "C41", "C42"]:
        spec.append(("TC", par, "kV", row))
        row += 1
    return spec


SPEC = build_spec()


def make_df(values):
    rows = [
        {"Thiết bị": d, "Thông số": p, "Đơn vị": u, "Giá trị": values.get(f"{d}|{p}")}
        for d, p, u, _ in SPEC
    ]
    df = pd.DataFrame(rows)
    df["Giá trị"] = pd.to_numeric(df["Giá trị"], errors="coerce")
    return df


def write_workbook(template_bytes, df):
    """Ghi đè cột E của file mẫu bằng số liệu trong df, trả về bytes xlsx."""
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    ws = wb.active
    for m in list(ws.merged_cells.ranges):  # tránh lỗi MergedCell read-only
        ws.unmerge_cells(str(m))
    for (_, _, unit, row), val in zip(SPEC, df["Giá trị"]):
        if pd.isna(val):
            ws.cell(row=row, column=DATA_COL).value = None
        elif unit == "°C":
            ws.cell(row=row, column=DATA_COL).value = int(round(val))  # làm tròn nhiệt độ MBA
        else:
            ws.cell(row=row, column=DATA_COL).value = float(val)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def extract_from_image(img_bytes, media_type, api_key, model):
    """Dùng Claude đọc số liệu từ ảnh màn hình, trả về dict {'231|I': 82.45, ...}."""
    import anthropic

    keys = [f"{d}|{p}" for d, p, _, _ in SPEC]
    prompt = (
        "Đây là ảnh màn hình SCADA trạm 220kV YTW. Hãy đọc số liệu hiện tại.\n"
        "Quy ước bay: D08=231, D07=272, D06=232, D04=212, D02=271. "
        "Đọc lần lượt từ phải sang trái (D08 -> D02), không nhầm bay.\n"
        "T1, T2 là TOP OIL / WINDING / BOTTOM OIL. TC là điện áp thanh cái "
        "C21, C22, C29, C41, C42 (kV). 431 và 432 chỉ lấy I, U, P, Q.\n"
        "Chỉ trả về MỘT đối tượng JSON, khóa dạng 'thiết bị|thông số' gồm: "
        + ", ".join(keys)
        + ". Giá trị là số (giữ dấu âm); không đọc rõ thì để null. Không giải thích thêm."
    )
    client = anthropic.Anthropic(api_key=api_key)
    msg = client.messages.create(
        model=model,
        max_tokens=2000,
        messages=[{
            "role": "user",
            "content": [
                {"type": "image", "source": {
                    "type": "base64", "media_type": media_type,
                    "data": base64.b64encode(img_bytes).decode()}},
                {"type": "text", "text": prompt},
            ],
        }],
    )
    text = "".join(b.text for b in msg.content if b.type == "text")
    text = re.sub(r"```json|```", "", text).strip()
    return json.loads(text)


# ------------------------------- Giao diện -------------------------------
st.set_page_config(page_title="Nhập số liệu YTW", layout="wide")
st.title("Nhập số liệu trạm 220kV YTW vào file xlsx")

if "vals" not in st.session_state:
    st.session_state.vals = {}
    st.session_state.ver = 0

with st.sidebar:
    api_key = st.text_input("Anthropic API key (tùy chọn)", type="password",
                            value=os.getenv("ANTHROPIC_API_KEY", ""))
    model = st.text_input("Model", value="claude-sonnet-5-5")

tpl = st.file_uploader(f"File xlsx mẫu (bỏ trống để dùng {TEMPLATE_NAME} cạnh app.py)",
                       type=["xlsx"])
template_bytes = None
if tpl:
    template_bytes = tpl.getvalue()
elif os.path.exists(DEFAULT_TEMPLATE):
    with open(DEFAULT_TEMPLATE, "rb") as f:
        template_bytes = f.read()
else:
    st.warning("Chưa có file mẫu: hãy tải lên file xlsx.")

img = st.file_uploader("Ảnh màn hình (tùy chọn, để tự đọc số liệu)",
                       type=["jpg", "jpeg", "png", "webp"])
if img and st.button("Đọc số liệu từ ảnh"):
    if not api_key:
        st.error("Cần nhập API key ở thanh bên.")
    else:
        with st.spinner("Đang đọc ảnh..."):
            try:
                st.session_state.vals = extract_from_image(img.getvalue(), img.type, api_key, model)
                st.session_state.ver += 1  # làm mới bảng
            except Exception as e:
                st.error(f"Lỗi khi đọc ảnh: {e}")

st.caption("Kiểm tra và sửa số liệu trong bảng (nhiệt độ T1/T2 sẽ được làm tròn khi ghi file).")
edited = st.data_editor(
    make_df(st.session_state.vals),
    hide_index=True,
    height=600,
    disabled=["Thiết bị", "Thông số", "Đơn vị"],
    column_config={"Giá trị": st.column_config.NumberColumn(format="%.2f")},
    key=f"editor_{st.session_state.ver}",
)

if template_bytes:
    result = write_workbook(template_bytes, edited)
    st.download_button("Tải file xlsx đã nhập", data=result,
                       file_name="yt_latest.xlsx", mime=XLSX_MIME)
    if st.button(f"Ghi đè trực tiếp vào {TEMPLATE_NAME} (trên máy chạy app)"):
        with open(DEFAULT_TEMPLATE, "wb") as f:
            f.write(result)
        st.success(f"Đã ghi đè {TEMPLATE_NAME}")
