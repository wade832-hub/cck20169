import streamlit as st
import pandas as pd
import json
from datetime import date
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from copy import deepcopy
from io import BytesIO

# --- 核心邏輯：設定 Word 格子文字 ---
def set_cell_text(cell, text):
    cell._element.clear_content()
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(str(text))
    run.font.name = '標楷體'
    run.font.size = Pt(14)
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '標楷體')
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

# --- Streamlit 網頁介面 ---
st.set_page_config(page_title="巡輔簽到表產生器", layout="wide")
st.title("📝 巡輔簽到表自動產生器")

# ==========================================
# 1. 設定檔讀取區 (解決不想重打的問題)
# ==========================================
st.sidebar.markdown("### 📂 載入舊設定")
uploaded_config = st.sidebar.file_uploader("如果您有下載過設定檔 (.json)，請在此上傳：", type=["json"])

# 預設行程結構 (空的)
default_schedule = {str(i): [{"time": "09:30-11:10", "school": "北辰國小"}] for i in range(5)}

# 如果有上傳設定檔，就覆蓋預設值
if uploaded_config is not None:
    try:
        loaded_data = json.load(uploaded_config)
        default_schedule = loaded_data
        st.sidebar.success("✅ 設定檔讀取成功！")
    except:
        st.sidebar.error("❌ 設定檔格式錯誤")

# ==========================================
# 2. 行程設定區
# ==========================================
st.sidebar.header("⚙️ 每週固定行程設定")
weekdays = ["週一", "週二", "週三", "週四", "週五"]
current_schedule = {}

for i, day_name in enumerate(weekdays):
    # 取得這一天的預設資料 (來自設定檔 或 預設值)
    day_defaults = default_schedule.get(str(i), [])
    
    with st.sidebar.expander(f"{day_name} 行程", expanded=False):
        # 決定場次數量 (預設為讀取到的長度，若無則為 1)
        default_count = len(day_defaults) if len(day_defaults) > 0 else 1
        num_sessions = st.number_input(f"{day_name} 場次", 0, 5, default_count, key=f"num_{i}")
        
        day_data = []
        for j in range(num_sessions):
            st.markdown(f"**場次 {j+1}**")
            # 取得該場次的預設值
            def_t = day_defaults[j]["time"] if j < len(day_defaults) else "09:30-11:10"
            def_s = day_defaults[j]["school"] if j < len(day_defaults) else "北辰國小"
            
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
st.sidebar.info("設定好上方行程後，點擊下方按鈕下載設定檔。下次只要「載入舊設定」就不用重打囉！")
json_str = json.dumps(current_schedule, ensure_ascii=False, indent=4)
st.sidebar.download_button(
    label="📥 下載目前設定檔 (.json)",
    data=json_str,
    file_name="我的行程設定.json",
    mime="application/json"
)

# ==========================================
# 4. 主畫面 (日期與產生)
# ==========================================
col1, col2 = st.columns(2)
with col1:
    start_date = st.date_input("開始日期", date(2025, 12, 1))
with col2:
    end_date = st.date_input("結束日期", date(2025, 12, 31))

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
                    w_idx = curr_date.weekday()
                    str_w_idx = str(w_idx) # 對應 JSON 的 key (字串)
                    
                    if w_idx < 5 and str_w_idx in current_schedule: 
                        day_sessions = current_schedule[str_w_idx]
                        if not day_sessions: continue

                        roc_year = curr_date.year - 1911
                        day_text = f"{roc_year}.{curr_date.month}.{curr_date.day}\n({weekday_map[w_idx]})"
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
                            
                            set_cell_text(cells[1], s['time'])
                            set_cell_text(cells[2], s['school'])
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
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
        except Exception as e:
            st.error(f"發生錯誤：{e}")
    else:
        st.warning("⚠️ 請記得上傳 Word 範本檔案喔！")