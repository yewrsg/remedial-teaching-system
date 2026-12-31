import streamlit as st

# 1. 網頁基本設定（隱藏側邊欄、設定標題與圖示）
st.set_page_config(
    page_title="系統維護中｜學習扶助輔導資料登錄系統",
    page_icon="🛠️",
    layout="centered",
    initial_sidebar_state="collapsed"
)

# 2. 自訂 CSS 樣式（打造簡潔、置中、無干擾的維護公告卡片）
st.markdown("""
    <style>
        /* 隱藏 Streamlit 預設選單、頁尾與頂部工具列 */
        #MainMenu {visibility: hidden;}
        footer {visibility: hidden;}
        header {visibility: hidden;}
        
        /* 整體背景與字體 */
        .stApp {
            background-color: #f4f6f9;
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft JhengHei", sans-serif;
        }
        
        /* 維護公告卡片容器 */
        .maintenance-card {
            background-color: #ffffff;
            padding: 3rem 2rem;
            border-radius: 16px;
            box-shadow: 0 10px 25px rgba(0, 0, 0, 0.08);
            text-align: center;
            margin-top: 10vh;
            border-top: 6px solid #f59e0b;
        }
        
        .icon-box {
            font-size: 4rem;
            margin-bottom: 1rem;
        }
        
        .main-title {
            color: #1f2937;
            font-size: 1.8rem;
            font-weight: 700;
            margin-bottom: 1rem;
            letter-spacing: 0.05em;
        }
        
        .sub-text {
            color: #4b5563;
            font-size: 1.15rem;
            line-height: 1.8;
            margin-bottom: 1.5rem;
        }
        
        .status-badge {
            display: inline-block;
            background-color: #fef3c7;
            color: #92400e;
            padding: 0.4rem 1.2rem;
            border-radius: 9999px;
            font-size: 0.9rem;
            font-weight: 600;
        }
    </style>
""", unsafe_allow_html=True)

# 3. 顯示維護公告內容
st.markdown("""
    <div class="maintenance-card">
        <div class="icon-box">🚧</div>
        <div class="main-title">網頁維護中，今日暫停填報</div>
        <div class="sub-text">
            造成您的困擾，非常抱歉。
        </div>
        <div class="status-badge">系統維護作業進行中</div>
    </div>
""", unsafe_allow_html=True)
