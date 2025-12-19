import streamlit as st
import pandas as pd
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
    """設定儲存格文字、字體(標楷體)與置中"""
    # clear_content() 會清除格子內所有段落，包含合併後產生的空行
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

# 側邊欄：設定固定行程
st.sidebar.header("⚙️ 每週固定行程設定")
weekdays = ["週一", "週二", "週三", "週四", "週五"]
schedule = {}

# 建立週一到週五的輸入框
for i, day_name in enumerate(weekdays):
    with st.sidebar.expander(f"{day_name} 行程"):
        num_sessions = st.number_input(f"{day_name} 場次", 0, 5, 1, key=f"num_{i}")
        day_data = []
        for j in range(num_sessions):
            st.markdown(f"**場次 {j+1}**")
            # 改為兩個欄位：時間、學校
            c1, c2 = st.columns([1, 1])
            with c1:
                t = st.text_input("時間", "09:30-11:10", key=f"t_{i}_{j}")
            with c2:
                s = st.text_input("學校", "北辰國小", key=f"s_{i}_{j}")
            day_data.append({"time": t, "school": s})
        schedule[i] = day_data

# 主畫面：日期與檔案
st.info("請先在左側設定每週行程，再選擇日期範圍與上傳範本。")
col1, col2 = st.columns(2)
with col1:
    start_date = st.date_input("開始日期", date(2025, 12, 1))
with col2:
    end_date = st.date_input("結束日期", date(2025, 12, 31))

template_file = st.file_uploader("請上傳巡輔簽到表範本 (.docx)", type=["docx"])

# --- 按鈕觸發後的執行邏輯 ---
if st.button("🚀 產生並預覽報表", type="primary"):
    if template_file is not None:
        try:
            doc = Document(template_file)
            table = doc.tables[0]
            
            # 1. 尋找「交通費」所在的列 (Footer)
            footer_idx = -1
            for i, row in enumerate(table.rows):
                # 將該列所有文字接起來檢查
                row_text = "".join([c.text for c in row.cells])
                if "交通費" in row_text:
                    footer_idx = i
                    break
            
            if footer_idx == -1:
                st.error("❌ 找不到含有『交通費』的列，請檢查範本格式！")
            else:
                template_row = table.rows[1] # 假設第二列是範本格式
                
                # 用來追蹤目前要插入的列索引 (從原本 footer 的位置開始插)
                current_insert_idx = footer_idx 

                # 生成日期範圍
                date_range = pd.date_range(start_date, end_date)
                weekday_map = ["一", "二", "三", "四", "五", "六", "日"]
                
                for curr_date in date_range:
                    w_idx = curr_date.weekday()
                    # 只處理平日 (0-4) 且有排程的
                    if w_idx < 5 and w_idx in schedule: 
                        day_sessions = schedule[w_idx]
                        if not day_sessions: continue # 如果當天沒排行程就跳過

                        roc_year = curr_date.year - 1911
                        day_text = f"{roc_year}.{curr_date.month}.{curr_date.day}\n({weekday_map[w_idx]})"
                        
                        # 用來記住這一天的「第一格」，之後合併用
                        day_first_cell = None 
                        
                        for i, s in enumerate(day_sessions):
                            # 複製範本列並插入到目前位置
                            new_tr = deepcopy(template_row._tr)
                            table.rows[current_insert_idx]._tr.addprevious(new_tr)
                            
                            # 取得剛剛插入的那一列
                            curr_row = table.rows[current_insert_idx]
                            cells = curr_row.cells
                            
                            # --- 核心合併邏輯 (修正版) ---
                            if i == 0:
                                # 第一場：先填字
                                set_cell_text(cells[0], day_text)
                                day_first_cell = cells[0]
                            else:
                                # 第二場以後：先合併
                                day_first_cell.merge(cells[0])
                                # 【關鍵修正】：合併後，立刻對合併後的大格子「重新」設定文字
                                # 這樣 set_cell_text 裡面的 clear_content() 會把多餘的空行全部清掉
                                set_cell_text(day_first_cell, day_text)
                            # -----------------------------
                            
                            # 填入時間與學校
                            set_cell_text(cells[1], s['time'])
                            set_cell_text(cells[2], s['school'])
                            
                            # 插入完一列後，索引往下移一格，準備插下一列
                            current_insert_idx += 1

                # 迴圈結束後，刪除最原始的範本列
                row_to_del = table.rows[1]
                row_to_del._element.getparent().remove(row_to_del._element)
                
                # 儲存到記憶體供下載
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
            st.error("請確認範本檔沒有被開啟，且格式正確。")
    else:
        st.warning("⚠️ 請記得上傳 Word 範本檔案喔！")