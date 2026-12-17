"""
共享主题样式（内部工具风 · 白底 · 细边框 · 无动画）
──────────────────────────────────────────────
从 app.py 抽出的全局 CSS，供主站与独立历史价站共用。
用法：import theme; theme.inject()

改配色只需要动下面 :root 里的 --accent 一族，其余颜色都是中性灰阶。
类名（title-bar / hc-icon / homecard-marker / modswitch-marker / backbtn-marker）
与 app.py、history_app.py 里的 HTML 一一对应，改名会掉样式。
"""

import streamlit as st

THEME_CSS = """
<style>
    :root {
        --accent:       #12996b;   /* 主色：按钮底、选中态、关键数字 */
        --accent-hover: #0e8459;
        --accent-soft:  #e9f6f0;   /* 主色的浅底：指标卡、选中行 */
        --bg:           #f6f7f9;   /* 页面底色 */
        --card:         #ffffff;   /* 卡片/表格底色 */
        --muted-bg:     #f2f4f7;   /* 侧边栏、代码块底色 */
        --line:         #e4e7ec;   /* 常规边框 */
        --line-strong:  #d0d5dd;   /* 输入框边框、悬停边框 */
        --text:         #1f2328;
        --text-sub:     #667085;
    }

    /* ---------- 全局 ---------- */
    .stApp {
        font-family: -apple-system, BlinkMacSystemFont, 'PingFang SC',
                     'Microsoft YaHei', 'Segoe UI', sans-serif;
        background-color: var(--bg);
    }
    footer { visibility: hidden; }
    #MainMenu { visibility: hidden; }
    header[data-testid="stHeader"] { background: transparent; }

    .block-container { padding-top: 2rem; max-width: 1280px; }

    h1, h2, h3, h4 {
        color: var(--text);
        font-weight: 600;
        letter-spacing: 0;
    }

    /* ---------- 侧边栏 ---------- */
    [data-testid="stSidebar"] {
        background-color: var(--muted-bg);
        border-right: 1px solid var(--line);
    }
    [data-testid="stSidebar"] label {
        font-size: 13px !important;
        font-weight: 500;
        color: var(--text-sub) !important;
    }
    [data-testid="stSidebar"] hr {
        border: none !important;
        border-top: 1px solid var(--line) !important;
        margin: 14px 0 !important;
    }
    [data-testid="stSidebar"] .stButton button {
        background: var(--card) !important;
        color: var(--text) !important;
        border: 1px solid var(--line-strong) !important;
        font-size: 14px !important;
        font-weight: 500;
        height: 36px !important;
        min-height: 36px !important;
    }
    [data-testid="stSidebar"] .stButton button:hover {
        border-color: var(--accent) !important;
        color: var(--accent) !important;
    }

    /* ---------- 页头横幅 ----------
       coin / title-en / cursor-blink 是旧游戏风的装饰件（金币 emoji、像素英文、闪烁光标），
       内部工具里是纯噪音。HTML 还在 app.py 里，这里直接隐藏，不用改页面代码。 */
    .coin, .title-en, .cursor-blink { display: none !important; }

    .title-bar {
        background: var(--card);
        border: 1px solid var(--line);
        border-left: 3px solid var(--accent);
        border-radius: 6px;
        padding: 14px 20px;
        display: flex;
        align-items: center;
        gap: 12px;
        flex-wrap: wrap;
    }
    .title-cn {
        font-size: 19px;
        font-weight: 600;
        color: var(--text);
        letter-spacing: 0;
    }
    .subtitle {
        font-size: 13px;
        color: var(--text-sub);
        font-weight: 400;
        margin-top: 10px;
        margin-bottom: 0;
    }
    .home-hero { padding: 22px 20px; }
    .home-hero .title-cn { font-size: 22px; }
    .home-hint { text-align: left; font-size: 13px; margin-top: 12px; }

    /* ---------- 首页模块卡：整卡可点（透明按钮覆盖整卡） ---------- */
    .homecard-marker { display: none; }
    [data-testid="stVerticalBlock"]:has(> .element-container:first-child .homecard-marker) {
        background: var(--card);
        border: 1px solid var(--line);
        border-radius: 8px;
        padding: 22px 22px;
        min-height: 190px;
        position: relative;
        cursor: pointer;
        transition: border-color .15s, box-shadow .15s;
    }
    [data-testid="stVerticalBlock"]:has(> .element-container:first-child .homecard-marker):hover {
        border-color: var(--line-strong);
        box-shadow: 0 1px 3px rgba(16, 24, 40, .08);
    }
    [data-testid="stVerticalBlock"]:has(> .element-container:first-child .homecard-marker) > .element-container {
        margin: 0 !important;
        /* element-container 自带 position:relative，会劫持透明按钮的定位（塌成一条线），
           必须强制 static，让按钮相对整张卡片定位 */
        position: static !important;
    }
    [data-testid="stVerticalBlock"]:has(> .element-container:first-child .homecard-marker) .stButton {
        margin: 0 !important;
    }
    [data-testid="stVerticalBlock"]:has(> .element-container:first-child .homecard-marker) .stButton button {
        position: absolute;
        top: 0; left: 0; right: 0; bottom: 0;
        width: 100% !important;
        height: 100% !important;
        min-height: 0 !important;
        opacity: 0;
        z-index: 6;
        border-radius: 8px;
    }
    .hc-icon {
        width: 38px; height: 38px;
        border-radius: 8px;
        background: var(--accent-soft);
        display: flex; align-items: center; justify-content: center;
        font-size: 19px;
        margin-bottom: 14px;
    }
    .hc-title {
        font-size: 16px;
        font-weight: 600;
        letter-spacing: 0;
        color: var(--text);
        margin-bottom: 8px;
    }
    .hc-desc {
        font-size: 13px;
        color: var(--text-sub);
        line-height: 1.7;
        font-weight: 400;
        margin-bottom: 16px;
    }
    .hc-enter {
        display: inline-flex;
        align-items: center;
        font-size: 13px;
        font-weight: 500;
        letter-spacing: 0;
        color: var(--accent);
        background: transparent;
        border: 1px solid var(--accent);
        border-radius: 6px;
        padding: 5px 14px;
    }

    /* ---------- 返回首页按钮 ---------- */
    .backbtn-marker { display: none; }
    [data-testid="stVerticalBlock"]:has(> .element-container:first-child .backbtn-marker) > .element-container {
        margin: 0 !important;
    }
    [data-testid="stVerticalBlock"]:has(> .element-container:first-child .backbtn-marker) .stButton button {
        height: 32px !important;
        min-height: 32px !important;
        font-size: 13px !important;
        font-weight: 500;
        letter-spacing: 0;
        padding: 0 14px !important;
        border-radius: 6px !important;
        background: var(--card) !important;
        color: var(--text-sub) !important;
        border: 1px solid var(--line-strong) !important;
        box-shadow: none !important;
        width: auto;
        display: inline-flex;
        align-items: center;
    }
    [data-testid="stVerticalBlock"]:has(> .element-container:first-child .backbtn-marker) .stButton button:hover {
        color: var(--accent) !important;
        border-color: var(--accent) !important;
    }

    /* ---------- 轮次切换按钮组：实底=选中 · 白底=未选中 ----------
       注意：1.60 里 button 被 tooltip span 包了几层，必须用后代选择器！ ---------- */
    .modswitch-marker { display: none; }
    [data-testid="stVerticalBlock"]:has(> .element-container .modswitch-marker) .stButton button {
        width: 100% !important;
        height: 38px !important;
        min-height: 38px !important;
        border-radius: 6px !important;
        font-size: 14px !important;
        letter-spacing: 0;
    }
    [data-testid="stVerticalBlock"]:has(> .element-container .modswitch-marker) .stButton button[data-testid="stBaseButton-primary"] {
        background: var(--accent) !important;
        color: #fff !important;
        border: 1px solid var(--accent) !important;
        box-shadow: none !important;
    }
    [data-testid="stVerticalBlock"]:has(> .element-container .modswitch-marker) .stButton button:not([data-testid="stBaseButton-primary"]) {
        background: var(--card) !important;
        color: var(--text) !important;
        border: 1px solid var(--line-strong) !important;
        box-shadow: none !important;
    }
    [data-testid="stVerticalBlock"]:has(> .element-container .modswitch-marker) .stButton button:not([data-testid="stBaseButton-primary"]):hover {
        border-color: var(--accent) !important;
        color: var(--accent) !important;
    }

    /* ---------- 按钮（全局） ---------- */
    .stButton button, [data-testid="stDownloadButton"] button {
        font-family: inherit !important;
        font-size: 14px !important;
        font-weight: 500;
        letter-spacing: 0;
        border-radius: 6px !important;
        height: 36px !important;
        min-height: 36px !important;
        transition: background .15s, border-color .15s, color .15s;
    }
    .stButton button p, [data-testid="stDownloadButton"] button p {
        color: inherit !important;
        font-family: inherit !important;
    }
    button[data-testid="stBaseButton-primary"] {
        background: var(--accent) !important;
        color: #fff !important;
        border: 1px solid var(--accent) !important;
        box-shadow: none !important;
    }
    button[data-testid="stBaseButton-primary"]:hover {
        background: var(--accent-hover) !important;
        border-color: var(--accent-hover) !important;
    }
    button[data-testid="stBaseButton-secondary"] {
        background: var(--card) !important;
        color: var(--text) !important;
        border: 1px solid var(--line-strong) !important;
        box-shadow: none !important;
    }
    button[data-testid="stBaseButton-secondary"]:hover {
        border-color: var(--accent) !important;
        color: var(--accent) !important;
    }
    /* 下载按钮不再用亮黄抢视线：跟次级按钮同形，只留一个主色文字提示 */
    [data-testid="stDownloadButton"] button {
        background: var(--card) !important;
        color: var(--accent) !important;
        border: 1px solid var(--accent) !important;
        box-shadow: none !important;
    }
    [data-testid="stDownloadButton"] button:hover {
        background: var(--accent-soft) !important;
    }

    /* ---------- Tabs：下划线式，选中态用主色文字 ---------- */
    .stTabs [role="tablist"] {
        gap: 4px;
        border-bottom: 1px solid var(--line);
        background: transparent;
        padding: 0;
        display: flex;
    }
    .stTabs [role="tab"] {
        flex: 0 0 auto;
        border-radius: 0 !important;
        padding: 9px 16px !important;
        font-family: inherit;
        font-size: 14px;
        font-weight: 500;
        letter-spacing: 0;
        background: transparent !important;
        color: var(--text-sub) !important;
        border: none !important;
        border-bottom: 2px solid transparent !important;
        justify-content: center;
        box-shadow: none;
        transition: color .15s, border-color .15s;
    }
    .stTabs [role="tab"]:hover {
        color: var(--text) !important;
        background: transparent !important;
    }
    .stTabs [role="tab"][aria-selected="true"] {
        color: var(--accent) !important;
        border-bottom: 2px solid var(--accent) !important;
        background: transparent !important;
        box-shadow: none;
    }
    .stTabs [role="tab"] p { color: inherit; }
    /* 隐藏默认下划线指示器（1.60 新结构），改用上面的 border-bottom */
    .stTabs .react-aria-SelectionIndicator { display: none !important; }

    /* ---------- 指标卡 ---------- */
    div[data-testid="stMetric"] {
        background: var(--card);
        border: 1px solid var(--line);
        border-radius: 6px;
        padding: 14px 16px;
        box-shadow: none;
    }
    div[data-testid="stMetricLabel"] {
        color: var(--text-sub);
        font-weight: 500;
        font-size: 13px;
    }
    div[data-testid="stMetricValue"] {
        color: var(--text);
        font-family: inherit;
        font-weight: 600;
        letter-spacing: 0;
        font-size: 26px;
    }
    div[data-testid="stMetricDelta"] { font-size: 13px; }

    /* ---------- 数据表 ---------- */
    div[data-testid="stDataFrame"] {
        background: var(--card);
        border: 1px solid var(--line);
        border-radius: 6px;
        overflow: hidden;
        box-shadow: none;
    }

    /* ---------- 上传框（1.60 外层是 div 不是 section） ---------- */
    [data-testid="stFileUploader"] > div {
        border: 1px dashed var(--line-strong) !important;
        border-radius: 6px !important;
        background: var(--muted-bg) !important;
    }
    [data-testid="stFileUploader"] button {
        font-family: inherit !important;
        border: 1px solid var(--line-strong) !important;
        border-radius: 6px !important;
        background: var(--card) !important;
        color: var(--text) !important;
        box-shadow: none !important;
    }

    /* ---------- 输入框 / 数字框 ---------- */
    .stTextInput input, .stNumberInput input {
        border: 1px solid var(--line-strong) !important;
        border-radius: 6px !important;
        background: var(--card) !important;
        height: 36px;
        font-weight: 400;
        font-size: 14px;
    }
    .stTextInput input:focus, .stNumberInput input:focus, .stTextArea textarea:focus {
        border-color: var(--accent) !important;
        box-shadow: 0 0 0 3px var(--accent-soft) !important;
    }
    .stTextArea textarea {
        border: 1px solid var(--line-strong) !important;
        border-radius: 6px !important;
        background: var(--card) !important;
        font-size: 14px;
    }
    /* 数字框：隐藏 −/+ 按钮（1.60 改名 stNumberInputStepUp/Down） */
    [data-testid="stNumberInputStepUp"], [data-testid="stNumberInputStepDown"] {
        display: none !important;
    }
    .stNumberInput input { padding-right: 20px !important; }
    /* 密码框（Naver Secret）：描边挪到外层容器 */
    [data-testid="stTextInputRootElement"]:has(input[type="password"]) {
        border: 1px solid var(--line-strong) !important;
        border-radius: 6px !important;
        background: var(--card) !important;
        height: 36px;
        align-items: center;
    }
    [data-testid="stTextInputRootElement"]:has(input[type="password"]) input {
        border: none !important;
        box-shadow: none !important;
        background: transparent !important;
        border-radius: 0 !important;
        height: 32px !important;
    }
    [data-testid="stTextInputRootElement"]:has(input[type="password"]):focus-within {
        border-color: var(--accent) !important;
        box-shadow: 0 0 0 3px var(--accent-soft) !important;
    }

    /* ---------- 下拉框 / 多选框（1.60 React Aria 结构） ---------- */
    [data-testid="stSelectbox"] [role="group"],
    [data-testid="stMultiSelect"] [role="group"],
    div[data-baseweb="select"] > div {
        border-radius: 6px !important;
        min-height: 36px;
        border: 1px solid var(--line-strong) !important;
        background: var(--card) !important;
        font-weight: 400;
        font-size: 14px;
    }
    div[data-baseweb="popover"] > ul {
        border-radius: 6px;
        border: 1px solid var(--line-strong);
        box-shadow: 0 4px 12px rgba(16, 24, 40, .1);
    }

    /* ---------- 提示条 / 展开器 ---------- */
    div[data-testid="stAlert"], .stAlert {
        border-radius: 6px !important;
        border: 1px solid var(--line) !important;
        box-shadow: none;
        font-size: 13px;
    }
    [data-testid="stExpander"] {
        border-radius: 6px !important;
        border: 1px solid var(--line) !important;
        background: var(--card) !important;
    }
    [data-testid="stExpander"] summary {
        font-family: inherit;
        font-size: 14px;
        font-weight: 500;
    }
    pre {
        border-radius: 6px !important;
        border: 1px solid var(--line) !important;
        background: var(--muted-bg) !important;
    }
    code { font-size: 13px; }

    /* ---------- 进度条 ---------- */
    [data-testid="stProgress"] .react-aria-ProgressBar {
        border: none;
        border-radius: 4px;
        background: var(--muted-bg);
        height: 8px;
        padding: 0;
    }
    [data-testid="stProgress"] .react-aria-ProgressBar > div:last-child {
        background: var(--accent) !important;
        border-radius: 4px;
    }

    hr { border: none; border-top: 1px solid var(--line); }
</style>
"""


def inject():
    st.markdown(THEME_CSS, unsafe_allow_html=True)
