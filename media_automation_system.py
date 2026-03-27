import streamlit as st
import pandas as pd
import numpy as np
import io
import os
import json
from datetime import datetime

# PPT 與 數據視覺化
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import matplotlib.pyplot as plt
import seaborn as sns

# AI 與 Google API
import google.generativeai as genai
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from google.oauth2 import service_account

# --- 1. 基礎頁面配置 ---
st.set_page_config(
    page_title="Media AI Automation System",
    page_icon="📊",
    layout="wide"
)

# 預設的 Google Drive 資料夾 ID
DEFAULT_FOLDER_ID = "1ognV1Zceg7YjgH8UpvqVdg62zwAEq9nm"

# --- 2. Google Drive 服務類別 ---
class GoogleDriveService:
    """處理 Google Drive API 的上傳邏輯"""
    def __init__(self, credentials_info):
        self.scopes = ['https://www.googleapis.com/auth/drive']
        self.creds = service_account.Credentials.from_service_account_info(
            credentials_info, scopes=self.scopes
        )
        self.service = build('drive', 'v3', credentials=self.creds)

    def upload_file(self, file_bytes, file_name, folder_id, mime_type):
        file_metadata = {
            'name': file_name,
            'parents': [folder_id]
        }
        media = MediaIoBaseUpload(
            io.BytesIO(file_bytes), 
            mimetype=mime_type, 
            resumable=True
        )
        file = self.service.files().create(
            body=file_metadata, 
            media_body=media, 
            fields='id'
        ).execute()
        return file.get('id')

# --- 3. 欄位映射與數據處理 ---
# 定義標準化欄位與其可能的別名 (根據提供之 Google Sheet 擴充)
COLUMN_MAPPING = {
    'Date': ['日期', 'Date', 'Day', 'Month', '統計日期', 'Day of Year'],
    'Media': ['媒體', 'Media', 'Platform', 'Channel', 'Source', '來源'],
    'Campaign': ['廣告活動', 'Campaign', 'Campaign Name', '活動名稱', 'CID'],
    'Audience': ['受眾', 'Audience', 'Targeting', 'TA', 'Target'],
    'Creative': ['素材', 'Creative', 'Ad Group', 'Ad Name', 'Banner'],
    'Spend': ['消費', 'Spent', 'Cost', 'Spend', '金額', '消費金額'],
    'Impressions': ['曝光', 'Imp.', 'Impressions', 'Views', '曝光數', '投遞數'],
    'Clicks': ['點擊', 'Clicks', 'Click', 'Link Clicks', '點擊數', '連結點擊'],
    'Conversions': ['轉換', 'Conv.', 'Conversions', 'Results', '成果', '目標達成']
}

def smart_mapping(df):
    """將異質標題自動對齊為標準化標題"""
    new_cols = {}
    for col in df.columns:
        clean_name = str(col).strip()
        for standard, aliases in COLUMN_MAPPING.items():
            if any(alias.lower() == clean_name.lower() for alias in aliases):
                new_cols[col] = standard
                break
    return df.rename(columns=new_cols)

# --- 4. AI 洞察分析 ---
def get_ai_analysis(df, api_key):
    """利用 Gemini API 產出分析內容"""
    if not api_key:
        return None
    
    genai.configure(api_key=api_key)
    model = genai.GenerativeModel('gemini-2.5-flash-preview-09-2025')
    
    # 準備數據摘要給 AI
    summary_data = df.groupby('Media')[['Spend', 'Clicks', 'Conversions']].sum().to_dict()
    
    prompt = f"""
    你是一位資深的媒體代理商分析師。請分析以下數據並給出專業洞察。
    數據摘要：{summary_data}
    
    請務必以 JSON 格式回覆，格式如下：
    {{
      "overall": "本月整體趨勢分析...",
      "media_insight": "各媒體(FB, Google, LINE等)的成效優劣比對...",
      "optimization": "針對下個月預算分配的具體建議..."
    }}
    請使用繁體中文。
    """
    try:
        response = model.generate_content(prompt)
        # 清除可能存在的 Markdown 標記
        clean_text = response.text.replace('```json', '').replace('```', '').strip()
        return json.loads(clean_text)
    except Exception as e:
        return {
            "overall": f"分析產出失敗: {str(e)}",
            "media_insight": "無資料",
            "optimization": "請重新執行"
        }

# --- 5. PPT 生成邏輯 (符合用戶格式) ---
def create_ppt_report(df, insights):
    """產出 PPT：上半部圖表，下半部 AI Finding"""
    prs = Presentation()
    
    # 定義樣式顏色
    THEME_COLOR = RGBColor(0, 112, 192) # 專業藍

    # Slide 1: 封面
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "Monthly Media Performance Report"
    slide.placeholders[1].text = f"報告時間：{datetime.now().strftime('%Y-%m-%d')}\n系統自動生成 AI 報表"

    # Slide 2: Overall Trend
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "01. Overall Performance Trend"
    
    # 繪製趨勢圖
    plt.figure(figsize=(8, 3))
    df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
    trend = df.groupby('Date')[['Spend', 'Conversions']].sum()
    sns.lineplot(data=trend, x=trend.index, y='Spend', label='Spend', color='blue', marker='o')
    plt.title("Daily Performance Trend")
    plt.xticks(rotation=45)
    
    img_buf = io.BytesIO()
    plt.savefig(img_buf, format='png', bbox_inches='tight')
    plt.close()
    slide.shapes.add_picture(img_buf, Inches(1), Inches(1.2), width=Inches(8))

    # 添加 AI Finding (下半部)
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(5.2), Inches(9), Inches(2))
    tf = txBox.text_frame
    p = tf.add_paragraph()
    p.text = "💡 AI Finding & Analysis:"
    p.font.bold = True
    p.font.color.rgb = THEME_COLOR
    p2 = tf.add_paragraph()
    p2.text = insights['overall'] if insights else "分析生成中..."
    p2.font.size = Pt(14)

    # Slide 3: Media Comparison
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "02. Media Mix & Efficiency"
    
    # 繪製媒體佔比圖
    media_perf = df.groupby('Media')[['Spend', 'Conversions']].sum().reset_index()
    plt.figure(figsize=(8, 3))
    sns.barplot(data=media_perf, x='Media', y='Spend', palette='muted')
    plt.title("Spend by Media Channel")
    
    img_buf2 = io.BytesIO()
    plt.savefig(img_buf2, format='png', bbox_inches='tight')
    plt.close()
    slide.shapes.add_picture(img_buf2, Inches(1), Inches(1.2), width=Inches(8))

    # 添加 AI Finding (下半部)
    txBox2 = slide.shapes.add_textbox(Inches(0.5), Inches(5.2), Inches(9), Inches(2))
    tf2 = txBox2.text_frame
    p_m = tf2.add_paragraph()
    p_m.text = "💡 Media Insight:"
    p_m.font.bold = True
    p_m.font.color.rgb = THEME_COLOR
    p_m2 = tf2.add_paragraph()
    p_m2.text = insights['media_insight'] if insights else "分析生成中..."
    p_m2.font.size = Pt(14)

    output = io.BytesIO()
    prs.save(output)
    return output.getvalue()

# --- 6. Streamlit 介面 ---
st.title("🚀 媒體代理商 AI 自動化報表與分析系統")
st.markdown("---")

# 側邊欄：設定 API Key 與 Google Drive 權限
with st.sidebar:
    st.header("🔑 系統授權設定")
    user_api_key = st.text_input("Gemini API Key", type="password", help="用於產出 AI 分析 Findings")
    
    st.divider()
    st.subheader("📁 雲端存儲設定")
    st.caption("請上傳 Service Account JSON 以自動同步至 Drive")
    g_json = st.file_uploader("上傳 Google Credentials", type=['json'])
    drive_folder_id = st.text_input("目標資料夾 ID", value=DEFAULT_FOLDER_ID)
    
    st.divider()
    st.caption("資深開發工程師 | v2.0 Production")

# 分頁導覽
tab1, tab2, tab3 = st.tabs(["1. 原始檔彙整", "2. 數據核對", "3. 產出報告並同步"])

if 'master_df' not in st.session_state:
    st.session_state.master_df = None
if 'raw_files_dict' not in st.session_state:
    st.session_state.raw_files_dict = {}

# --- Tab 1: 檔案彙整 ---
with tab1:
    st.header("Step 1: 上傳各媒體 Raw Data")
    uploaded_files = st.file_uploader("請拖入 FB, Google, LINE 等媒體下載的 Excel/CSV", accept_multiple_files=True)
    
    if uploaded_files:
        temp_dfs = []
        for f in uploaded_files:
            # 判斷格式並讀取
            if f.name.endswith('.csv'):
                df = pd.read_csv(f, encoding_errors='ignore')
            else:
                df = pd.read_excel(f)
            
            st.session_state.raw_files_dict[f.name] = df
            
            # 智慧 Mapping
            mapped_df = smart_mapping(df)
            
            # 補齊標準欄位 (若缺失則填 0 或 空格)
            for col in COLUMN_MAPPING.keys():
                if col not in mapped_df.columns:
                    mapped_df[col] = 0 if col in ['Spend', 'Clicks', 'Conversions', 'Impressions'] else ""
            
            temp_dfs.append(mapped_df[list(COLUMN_MAPPING.keys())])
        
        st.session_state.master_df = pd.concat(temp_dfs, ignore_index=True)
        st.success(f"✅ 成功彙整 {len(uploaded_files)} 個原始檔案！")
        st.dataframe(st.session_state.master_df, use_container_width=True)
        
        # 下載功能
        excel_buf = io.BytesIO()
        with pd.ExcelWriter(excel_buf, engine='openpyxl') as writer:
            st.session_state.master_df.to_excel(writer, index=False)
        st.download_button("📥 下載 Media Template (Excel)", data=excel_buf.getvalue(), file_name="media_template.xlsx")

# --- Tab 2: 數據核對 ---
with tab2:
    st.header("Step 2: 數據正確性自檢 (CheckSum)")
    if st.session_state.master_df is not None:
        m_df = st.session_state.master_df
        
        # 原始總金額計算
        total_raw_spend = 0
        for fname, df in st.session_state.raw_files_dict.items():
            # 找出數值欄位
            numeric_cols = df.select_dtypes(include=[np.number])
            # 嘗試找可能的 Spend 欄位加總
            total_raw_spend += numeric_cols.get('Spend', numeric_cols.get('Spent', pd.Series([0]))).sum()
        
        total_mapped_spend = m_df['Spend'].sum()
        
        c1, c2, c3 = st.columns(3)
        c1.metric("原始檔總金額", f"${total_raw_spend:,.0f}")
        c2.metric("彙整表總金額", f"${total_mapped_spend:,.0f}")
        
        if abs(total_raw_spend - total_mapped_spend) < 1:
            st.success("🎉 CheckSum 成功：彙整後數據與原始檔完全吻合！")
        else:
            st.error("⚠️ CheckSum 失敗：金額存在落差，請檢查 Mapping 是否正確。")
            
        st.divider()
        st.subheader("By Media 數據摘要")
        st.table(m_df.groupby('Media')[['Spend', 'Impressions', 'Clicks', 'Conversions']].sum())
    else:
        st.info("請先完成第一步上傳資料。")

# --- Tab 3: 產出與存檔 ---
with tab3:
    st.header("Step 3: 產出 AI Report 並存入雲端")
    if st.session_state.master_df is not None:
        if st.button("🚀 啟動 AI 分析與自動同步"):
            if not user_api_key:
                st.warning("請先在左側邊欄設定 Gemini API Key")
                st.stop()
                
            with st.spinner("AI 正在解析數據並產出簡報..."):
                # 1. AI 洞察
                insights = get_ai_analysis(st.session_state.master_df, user_api_key)
                
                # 2. 生成 PPT 與 Excel
                ppt_bytes = create_ppt_report(st.session_state.master_df, insights)
                
                excel_out = io.BytesIO()
                with pd.ExcelWriter(excel_out, engine='openpyxl') as writer:
                    st.session_state.master_df.to_excel(writer, index=False)
                excel_bytes = excel_out.getvalue()
                
                # 3. 自動上傳 Google Drive
                if g_json and drive_folder_id:
                    try:
                        creds_info = json.load(g_json)
                        drive_service = GoogleDriveService(creds_info)
                        
                        ts = datetime.now().strftime("%m%d_%H%M")
                        # 上傳檔案
                        drive_service.upload_file(excel_bytes, f"Media_Template_{ts}.xlsx", drive_folder_id, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                        drive_service.upload_file(ppt_bytes, f"AI_Report_{ts}.pptx", drive_folder_id, 'application/vnd.openxmlformats-officedocument.presentationml.presentation')
                        
                        st.success(f"☁️ 任務成功！檔案已存入 Google Drive (ID: {drive_folder_id})")
                    except Exception as e:
                        st.error(f"雲端同步失敗：{str(e)}")
                else:
                    st.warning("未偵測到 Google Drive 憑證，改為提供本地下載連結。")
                
                # 4. 提供下載
                st.download_button("🎁 下載 AI Report (PPTX)", data=ppt_bytes, file_name="Media_AI_Report.pptx")
                st.download_button("📊 下載 Media Template (Excel)", data=excel_bytes, file_name="Consolidated_Template.xlsx")
                
                if insights:
                    st.divider()
                    st.subheader("AI 洞察預覽")
                    st.info(insights.get('overall', ''))
                    st.write("**媒體策略：**", insights.get('media_insight', ''))
    else:
        st.info("尚未有彙整資料。")