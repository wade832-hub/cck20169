import hashlib
import json
from copy import deepcopy
from datetime import date
from io import BytesIO

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

# --- 內建預設行程（週一到週五鍵為字串 "0".."4"）---
_BUILTIN_SCHEDULE = {
    str(i): [{"time": "09:30-11:10", "school": "北辰國小"}] for i in range(5)
}


def parse_uploaded_config(obj):
    """支援新格式 { "schedule": {...}, "excluded_dates": [...] }；舊格式整份即週行程。"""
    if not isinstance(obj, dict):
        raise ValueError("設定檔必須是 JSON 物件")
    excluded = []
    if isinstance(obj.get("schedule"), dict):
        schedule_part = obj["schedule"]
        for x in obj.get("excluded_dates") or []:
            s = str(x)[:10]
            excluded.append(date.fromisoformat(s))
        return schedule_part, excluded
    return obj, []


def apply_schedule_to_session_state(schedule):
    """將週行程寫入 widget 的 session_state，匯入後側邊欄才會更新。"""
    for i in range(5):
        day_defaults = schedule.get(str(i), [])
        if not isinstance(day_defaults, list):
            day_defaults = []
        n = len(day_defaults) if day_defaults else 1
        n = int(max(0, min(5, n)))
        st.session_state[f"num_{i}"] = n
        for j in range(5):
            if j < len(day_defaults) and isinstance(day_defaults[j], dict):
                st.session_state[f"t_{i}_{j}"] = str(
                    day_defaults[j].get("time", "09:30-11:10")
                )
                st.session_state[f"s_{i}_{j}"] = str(
                    day_defaults[j].get("school", "北辰國小")
                )
            else:
                st.session_state.pop(f"t_{i}_{j}", None)
                st.session_state.pop(f"s_{i}_{j}", None)


# --- 核心邏輯：設定 Word 格子文字 ---
def set_cell_text(cell, text):
    cell._element.clear_content()
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(str(text))
    run.font.name = "標楷體"
    run.font.size = Pt(14)
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "標楷體")
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


# --- Streamlit 網頁介面 ---
st.set_page_config(page_title="巡輔簽到表產生器", layout="wide")
st.title("📝 巡輔簽到表自動產生器")

if "schedule_defaults" not in st.session_state:
    st.session_state.schedule_defaults = deepcopy(_BUILTIN_SCHEDULE)
if "excluded_dates" not in st.session_state:
    st.session_state.excluded_dates = []

# ==========================================
# 1. 設定檔讀取區 (解決不想重打的問題)
# ==========================================
st.sidebar.markdown("### 📂 載入舊設定")
uploaded_config = st.sidebar.file_uploader(
    "如果您有下載過設定檔 (.json)，請在此上傳：", type=["json"]
)

if uploaded_config is not None:
    raw = uploaded_config.getvalue()
    sig = hashlib.sha256(raw).hexdigest()
    if st.session_state.get("_config_upload_sig") != sig:
        try:
            loaded_obj = json.loads(raw.decode("utf-8"))
            sched, excl = parse_uploaded_config(loaded_obj)
            apply_schedule_to_session_state(sched)
            st.session_state.schedule_defaults = deepcopy(sched)
            st.session_state.excluded_dates = excl
            st.session_state._config_upload_sig = sig
            st.sidebar.success("✅ 設定檔讀取成功！側邊欄行程已套用。")
        except Exception as e:
            st.sidebar.error(f"❌ 設定檔格式錯誤：{e}")
else:
    st.session_state.pop("_config_upload_sig", None)

default_schedule = st.session_state.schedule_defaults

# ==========================================
# 2. 行程設定區
# ==========================================
st.sidebar.header("⚙️ 每週固定行程設定")
weekdays = ["週一", "週二", "週三", "週四", "週五"]
current_schedule = {}

for i, day_name in enumerate(weekdays):
    day_defaults = default_schedule.get(str(i), [])

    with st.sidebar.expander(f"{day_name} 行程", expanded=False):
        default_count = len(day_defaults) if len(day_defaults) > 0 else 1
        num_sessions = st.number_input(
            f"{day_name} 場次", 0, 5, default_count, key=f"num_{i}"
        )

        day_data = []
        for j in range(num_sessions):
            st.markdown(f"**場次 {j + 1}**")
            def_t = (
                day_defaults[j]["time"]
                if j < len(day_defaults) and isinstance(day_defaults[j], dict)
                else "09:30-11:10"
            )
            def_s = (
                day_defaults[j]["school"]
                if j < len(day_defaults) and isinstance(day_defaults[j], dict)
                else "北辰國小"
            )

            c1, c2 = st.columns([1, 1])
            with c1:
                t = st.text_input("時間", def_t, key=f"t_{i}_{j}")
            with c2:
                s = st.text_input("學校", def_s, key=f"s_{i}_{j}")
            day_data.append({"time": t, "school": s})
        current_schedule[str(i)] = day_data

# ==========================================
# 3. 匯出設定按鈕 (讓老師可以存檔)
# ==========================================
st.sidebar.markdown("---")
st.sidebar.markdown("### 💾 儲存您的設定")
st.sidebar.info(
    "設定好上方行程與排除日期後，點擊下方按鈕下載設定檔。"
    "下次只要「載入舊設定」就不用重打囉！（也相容僅含週行程的舊版 JSON）"
)
export_payload = {
    "schedule": current_schedule,
    "excluded_dates": sorted(
        {d.isoformat() for d in st.session_state.get("excluded_dates", [])}
    ),
}
json_str = json.dumps(export_payload, ensure_ascii=False, indent=4)
st.sidebar.download_button(
    label="📥 下載目前設定檔 (.json)",
    data=json_str,
    file_name="我的行程設定.json",
    mime="application/json",
)

# ==========================================
# 4. 主畫面 (日期與產生)
# ==========================================
col1, col2 = st.columns(2)
with col1:
    start_date = st.date_input("開始日期", date(2025, 12, 1))
with col2:
    end_date = st.date_input("結束日期", date(2025, 12, 31))

st.markdown("#### 🗓️ 排除特定日期")
st.caption(
    "用日曆選一天後按「加入排除清單」，產生報表時會略過這些日期（例如國定假日、調課日）。"
)
wk_zh = ["一", "二", "三", "四", "五", "六", "日"]


def _fmt_excluded(d):
    return f"{d.year}/{d.month}/{d.day}（週{wk_zh[d.weekday()]}）"


ex1, ex2, ex3 = st.columns([2, 1, 2])
with ex1:
    pick_exclude = st.date_input(
        "用日曆選擇要排除的日期",
        value=None,
        min_value=start_date,
        max_value=end_date,
        key="exclude_date_picker",
        help="僅能選在「開始／結束日期」範圍內的日期；若要擴大範圍請先調整上方起訖日。",
    )
with ex2:
    st.write("")
    st.write("")
    if st.button("加入排除清單", key="btn_add_exclude"):
        if pick_exclude is None:
            st.warning("請先在日曆選擇一個日期。")
        else:
            lst = st.session_state.excluded_dates
            if pick_exclude not in lst:
                lst.append(pick_exclude)
                lst.sort()
            st.rerun()

excluded_sorted = sorted(st.session_state.get("excluded_dates", []))
if excluded_sorted:
    st.markdown("**目前已排除：** " + "、".join(_fmt_excluded(d) for d in excluded_sorted))
    remove_opts = st.multiselect(
        "若要取消排除，請選取日期後按下方按鈕",
        options=excluded_sorted,
        format_func=_fmt_excluded,
        key="exclude_remove_multiselect",
    )
    if st.button("移除選取的排除日期", key="btn_remove_exclude"):
        for d in remove_opts:
            st.session_state.excluded_dates.remove(d)
        st.rerun()
else:
    st.info("尚未設定排除日期。")

exclude_set = set(st.session_state.get("excluded_dates", []))

template_file = st.file_uploader("請上傳巡輔簽到表範本 (.docx)", type=["docx"])

if st.button("🚀 產生並預覽報表", type="primary"):
    if template_file is not None:
        try:
            doc = Document(template_file)
            table = doc.tables[0]

            footer_idx = -1
            for i, row in enumerate(table.rows):
                row_text = "".join([c.text for c in row.cells])
                if "交通費" in row_text:
                    footer_idx = i
                    break

            if footer_idx == -1:
                st.error("❌ 找不到含有『交通費』的列，請檢查範本格式！")
            else:
                template_row = table.rows[1]
                current_insert_idx = footer_idx
                date_range = pd.date_range(start_date, end_date)
                weekday_map = ["一", "二", "三", "四", "五", "六", "日"]

                for curr_date in date_range:
                    d_only = (
                        curr_date.date()
                        if hasattr(curr_date, "date")
                        else pd.Timestamp(curr_date).date()
                    )
                    if d_only in exclude_set:
                        continue

                    w_idx = int(pd.Timestamp(curr_date).weekday())
                    str_w_idx = str(w_idx)

                    if w_idx < 5 and str_w_idx in current_schedule:
                        day_sessions = current_schedule[str_w_idx]
                        if not day_sessions:
                            continue

                        roc_year = int(pd.Timestamp(curr_date).year) - 1911
                        m = int(pd.Timestamp(curr_date).month)
                        day = int(pd.Timestamp(curr_date).day)
                        day_text = f"{roc_year}.{m}.{day}\n({weekday_map[w_idx]})"
                        day_first_cell = None

                        for i, s in enumerate(day_sessions):
                            new_tr = deepcopy(template_row._tr)
                            table.rows[current_insert_idx]._tr.addprevious(new_tr)
                            curr_row = table.rows[current_insert_idx]
                            cells = curr_row.cells

                            if i == 0:
                                set_cell_text(cells[0], day_text)
                                day_first_cell = cells[0]
                            else:
                                day_first_cell.merge(cells[0])
                                set_cell_text(day_first_cell, day_text)

                            set_cell_text(cells[1], s["time"])
                            set_cell_text(cells[2], s["school"])
                            current_insert_idx += 1

                row_to_del = table.rows[1]
                row_to_del._element.getparent().remove(row_to_del._element)

                bio = BytesIO()
                doc.save(bio)

                st.success("✅ 報表製作成功！")
                st.download_button(
                    label="📥 下載產出的 Word 檔",
                    data=bio.getvalue(),
                    file_name=f"{start_date}_簽到表.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
        except Exception as e:
            st.error(f"發生錯誤：{e}")
    else:
        st.warning("⚠️ 請記得上傳 Word 範本檔案喔！")
