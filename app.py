import qrcode
import os
import streamlit as st
import uuid
import json
import datetime
import gspread
from google.oauth2.service_account import Credentials
from google import genai
from google.genai import types
import PyPDF2
import docx
import pptx
import re
import io
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font, Border, Side, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont

# 🌟 網路穩定指令：強制關閉 Websocket 壓縮與跨域限制
os.environ["STREAMLIT_SERVER_ENABLE_WEBSOCKET_COMPRESSION"] = "false"
os.environ["STREAMLIT_SERVER_ENABLE_CORS"] = "false"
os.environ["STREAMLIT_SERVER_ENABLE_XSRF_PROTECTION"] = "false"

# 🌟 讀取機密設定：先找環境變數，再找 Streamlit 的 st.secrets（兩種部署方式都適用）
def get_secret(name):
    val = os.environ.get(name)
    if val:
        return val
    try:
        val = st.secrets[name]
    except Exception:
        return None
    if val is None:
        return None
    # 若使用者把 JSON 貼成 TOML 表格，轉回 JSON 字串
    if hasattr(val, "items"):
        return json.dumps({k: v for k, v in val.items()})
    return str(val)

# 🌟 取得 App 對外網址（用於產生測驗連結與 QR code）
# 優先順序：APP_URL（Streamlit Cloud 等）> SPACE_ID（Hugging Face）> localhost
def get_app_url():
    app_url = get_secret("APP_URL")
    if app_url:
        return app_url.strip().rstrip("/")
    space_id = os.getenv("SPACE_ID")
    if space_id:
        return f"https://{space_id.replace('/', '-')}.hf.space"
    return "http://localhost:8501"

# ==========================================
# 1. 系統初始化與設定
# ==========================================
# 🌟 修改：系統網頁標籤名稱
st.set_page_config(page_title="新人訓練測驗系統", layout="wide")

# 🌟 修正：注入 CSS 語法，全域放大字體 + 縮小勾選框感應範圍 + 終極修正手機版複選題 (包含下拉選單預覽)
st.markdown("""
<style>
    /* 放大一般文字、輸入框標籤、勾選框文字 */
    p, label, .stMarkdown, .stText {
        font-size: 18px !important;
    }
    /* 放大按鈕內的文字 */
    button p {
        font-size: 18px !important;
    }
    /* 放大表格內的文字 */
    .stDataFrame {
        font-size: 16px !important;
    }
    /* 將勾選框的感應範圍縮到「只包含框框與文字」，並限制最大寬度以符合螢幕 */
    div[data-testid="stCheckbox"] {
        width: fit-content !important;
        max-width: 100% !important; /* 確保不超過螢幕寬度 */
        display: inline-block !important;
    }
    
    /* 確保勾選框內的文字能夠自動向下換行 */
    div[data-testid="stCheckbox"] label {
        white-space: normal !important;
        word-break: break-word !important;
        line-height: 1.5 !important;
    }
    
    /* === 1. 讓已選擇的標籤 (Tag) 自動換行 === */
    span[data-baseweb="tag"] {
        height: auto !important;
        min-height: 32px;
        padding-top: 4px !important;
        padding-bottom: 4px !important;
    }
    span[data-baseweb="tag"] span {
        white-space: normal !important;
        word-break: break-word !important;
        overflow: visible !important;
        text-overflow: clip !important;
    }
    
    /* === 2. 徹底隱藏會跑位的懸浮提示框 (Tooltip) === */
    div[data-baseweb="tooltip"] {
        display: none !important;
    }

</style>
""", unsafe_allow_html=True)

if "is_admin_unlocked" not in st.session_state:
    st.session_state.is_admin_unlocked = False

# ==========================================
# 2. 雲端資料庫連線 (Google Sheets)
# ==========================================
# ⚠️ 注意：請把下面這行網址換成您自己的 Google 試算表網址！
GOOGLE_SHEET_URL = "https://docs.google.com/spreadsheets/d/1otOy1LQHhtirGiyKghmJhFHsKkWjpi2TS47VUsbyh0Y/edit?gid=1972597817#gid=1972597817"

# 🌟 安全讀取題目文字：相容缺少 question 欄位（或 AI 用了不同欄位名稱）的舊資料
def get_q_text(q, default="⚠️ 題目讀取異常"):
    for key in ("question", "q", "text", "title", "題目"):
        val = q.get(key)
        if val:
            return str(val)
    return default

class MissingCredentialsError(Exception):
    pass

# 🌟 連線函式：失敗時丟出例外（例外不會被快取，修正設定後不需重啟 App）
@st.cache_resource
def _connect_gspread():
    creds_json = get_secret("GCP_CREDENTIALS")
    if not creds_json:
        raise MissingCredentialsError("找不到 Google API 憑證 (GCP_CREDENTIALS)。")
    creds_dict = json.loads(creds_json)
    scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
    credentials = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    client = gspread.authorize(credentials)
    return client.open_by_url(GOOGLE_SHEET_URL)

def init_gspread():
    try:
        return _connect_gspread()
    except MissingCredentialsError as e:
        st.error(str(e))
        return None
    except Exception as e:
        st.error(f"Google Sheets 連線失敗：{e}")
        return None

# ==========================================
# 🌟 快取引擎
# ==========================================
@st.cache_data(ttl=60, show_spinner=False)
def fetch_all_quizzes():
    sheet = init_gspread()
    if sheet:
        try:
            return sheet.worksheet("Quizzes").get_all_records()
        except Exception:
            return []
    return []

@st.cache_data(ttl=60, show_spinner=False)
def fetch_all_records():
    sheet = init_gspread()
    if sheet:
        try:
            return sheet.worksheet("Records").get_all_records()
        except Exception:
            return []
    return []

# ==========================================
# 🌟 Excel 報表生成引擎
# ==========================================
@st.cache_data(show_spinner=False)
def generate_excel_bytes(data_list, quiz_title):
    wb = Workbook()
    ws = wb.active
    ws.title = "成績明細"

    base_font = Font(name='微軟正黑體', size=12)
    title_font = Font(name='微軟正黑體', size=14, bold=True, color='FFFFFF') 
    header_font = Font(name='微軟正黑體', size=12, bold=True, color='000000') 
    
    title_fill = PatternFill(start_color='4F81BD', end_color='4F81BD', fill_type='solid') 
    header_fill = PatternFill(start_color='DCE6F1', end_color='DCE6F1', fill_type='solid') 
    
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal='center', vertical='center') 

    headers = ["序號", "單位/區處", "姓名", "員工編號", "總得分", "交卷時間"]

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    title_cell = ws.cell(row=1, column=1, value=f"測驗名稱：{quiz_title}")
    title_cell.font = title_font
    title_cell.alignment = center_align
    
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.border = thin_border
        cell.fill = title_fill

    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col_num, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = center_align

    for row_idx, row_data in enumerate(data_list, start=3):
        values = [
            row_data.get("序號", ""),
            row_data.get("單位/區處", ""),
            row_data.get("姓名", ""),
            row_data.get("員工編號", ""),
            row_data.get("總得分", ""),
            row_data.get("交卷時間", "")
        ]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.font = base_font
            cell.border = thin_border
            cell.alignment = center_align 

    for col_idx in range(1, len(headers) + 1):
        max_length = 0
        col_letter = get_column_letter(col_idx)
        for row_idx in range(2, ws.max_row + 1):
            cell_value = str(ws.cell(row=row_idx, column=col_idx).value or "")
            cell_len = sum(2 if ord(c) > 255 else 1.2 for c in cell_value)
            if cell_len > max_length:
                max_length = cell_len
        
        ws.column_dimensions[col_letter].width = max(max_length * 1.3, 12)

    excel_data = io.BytesIO()
    wb.save(excel_data)
    return excel_data.getvalue()

# ==========================================
# 3. 檔案處理與 AI 呼叫模組
# ==========================================
# 🌟 修正：只顯示純序號，並放大字體
def get_qr_with_id(link, quiz_id):
    try:
        qr = qrcode.QRCode(box_size=10, border=4)
        qr.add_data(link)
        qr.make(fit=True)
        img_qr = qr.make_image(fill_color="black", back_color="white").convert('RGB')
        
        width, height = img_qr.size
        # 將底部白色空間加高到 60 像素，以容納更大的字體
        new_img = Image.new('RGB', (width, height + 60), 'white')
        new_img.paste(img_qr, (0, 0))
        
        draw = ImageDraw.Draw(new_img)
        # 只顯示序號
        display_text = str(quiz_id)
        
        # 嘗試載入較大的字體 (支援新版 Pillow)
        try:
            font = ImageFont.load_default(size=30)
        except TypeError:
            # 若環境為舊版 Pillow 不支援 size 參數，則使用預設
            font = ImageFont.load_default()
            
        # 計算文字寬度以置中
        try:
            bbox = font.getbbox(display_text)
            text_width = bbox[2] - bbox[0]
        except AttributeError:
            # 相容舊版 Pillow 的計算方式
            text_width = draw.textlength(display_text, font=font) if hasattr(draw, 'textlength') else len(display_text) * 15

        draw.text(((width - text_width) // 2, height + 15), display_text, fill="black", font=font)
        
        buf = io.BytesIO()
        new_img.save(buf, format="PNG")
        return buf.getvalue()
    except Exception as e:
        return None

def extract_text(file):
    text = ""
    try:
        if file.name.endswith('.pdf'):
            pdf_reader = PyPDF2.PdfReader(file)
            for page in pdf_reader.pages:
                if page.extract_text():
                    text += page.extract_text() + "\n"
        elif file.name.endswith('.docx'):
            doc = docx.Document(file)
            for para in doc.paragraphs:
                text += para.text + "\n"
        elif file.name.endswith('.pptx'):
            prs = pptx.Presentation(file)
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text += shape.text + "\n"
        elif file.name.endswith('.txt'):
            text = file.getvalue().decode("utf-8")
    except Exception as e:
        st.error(f"讀取檔案 {file.name} 失敗: {e}")
    return text

def generate_quiz_with_ai(document_text, total_q, single_q, tf_q, multi_q, difficulty):
    # 🌟 完全依賴環境變數讀取金鑰，不留任何預設字串
    api_key = get_secret("GEMINI_API_KEY")
    
    if not api_key:
        st.error("系統未設定 GEMINI_API_KEY！請在部署平台（Streamlit Cloud 的 Secrets 或 Hugging Face Spaces 的 Secrets）中完成設定。")
        return None
    
    client = genai.Client(api_key=api_key)
    
    diff_instruction = ""
    if difficulty == "簡單":
        diff_instruction = "【難易度：簡單】請出最基本的觀念題、大意題，選項要有明顯的對錯，適合初學者快速吸收。"
    elif difficulty == "中等":
        diff_instruction = "【難易度：中等】請包含細節數據、適應症、用法用量等實務上必須記憶的重點知識。"
    else:
        diff_instruction = "【難易度：困難】請出具備情境應用的進階題、刁鑽的數值記憶、容易混淆的比較題或禁忌症細節。"

    prompt = f"""你是一位專業的藥廠教育訓練與市場分析專家。請根據下方的 [參考文本]，設計出具備專業度的測驗題。
    {diff_instruction}
    
    【任務目標與題型要求】
    請產出 {total_q} 題選擇題，配置如下：
    - {single_q} 題單選題 (type: "single")
    - {tf_q} 題是非題 (type: "tf")
    - {multi_q} 題複選題 (type: "multiple")
    
    【嚴格限制條件】
    1. 絕對忠實於文本，嚴禁自行捏造資訊。
    2. 是非題的 options 必須固定為 ["O", "X"]。
    3. 單選與複選題的 options 必須包含完整的文字描述。
    4. answer 陣列內的字串，必須與 options 中的字串完全一致。
    5. explanation 欄位只能包含純粹的事實，嚴禁寫出「根據文本顯示...」等引言。
    6. ⚠️ 確保 JSON 格式正確：所有的字串內容內部【絕對不可以使用真實的換行符號】，如果需要換行，請寫作「\\n」。
    7. ⚠️ 確保【題目絕對不可重複出題】，每一題必須測驗不同的知識點或細節。
    8. ⚠️ 確保【各題之間不可互相洩題】，例如：第一題的題幹或選項，絕對不可直接暗示或透露其他題目的答案。
    
    【強制輸出格式】
    必須直接輸出 JSON Array 格式，不要包含 ```json 標記。選擇題格式範例：
[
  {{"id": 1, "type": "single", "question": "...", "options": ["A", "B"], "answer": ["A"], "explanation": "..."}}
]
【參考文本】
{document_text}
"""
    try:
        response = client.models.generate_content(
            model='gemini-2.5-flash',
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                max_output_tokens=8192, 
                temperature=0.6   # 🌟 這裡改成 0.6，讓 AI 每次出不一樣的題目     
            )
        )
        raw_text = response.text.strip()
        if raw_text.startswith("```json"):
            raw_text = raw_text[7:]
        if raw_text.endswith("```"):
            raw_text = raw_text[:-3]
            
        return json.loads(raw_text.strip())
    except Exception as e:
        st.error(f"AI 生成失敗或格式錯誤：{e}")
        return None

# ==========================================
# 4. 受測者前台介面
# ==========================================
def show_student_frontend(quiz_id):
    all_quizzes = fetch_all_quizzes()
    quiz_row = next((row for row in all_quizzes if str(row.get('Quiz_ID', '')) == quiz_id), None)

    if not quiz_row:
        st.error("找不到此測驗，請確認連結是否正確！")
        return

    try:
        quiz_data = json.loads(quiz_row.get('題目JSON', '[]'))
        if isinstance(quiz_data, dict) and "questions" in quiz_data:
            quiz_questions = quiz_data["questions"]
            score_config = quiz_data["score_config"]
            fill_questions = quiz_data.get("fill_questions", [])
        else:
            quiz_questions = quiz_data
            score_config = None
            fill_questions = []
    except Exception:
        st.error("題目資料格式錯誤。")
        return

    quiz_title = quiz_row.get('測驗名稱', '未命名測驗')
    st.title(f"📝 {quiz_title}")
    
    with st.form("quiz_form"):
        col1, col2, col3 = st.columns(3)
        with col1:
            emp_unit = st.text_input("單位 / 區處", placeholder="例如：北區")
        with col2:
            emp_name = st.text_input("姓名", placeholder="例如：王小明")
        with col3:
            emp_id = st.text_input("員工編號", placeholder="例如：N0123")
        
        st.divider()
        user_answers = {}
        
        st.subheader("一、選擇題")
        for q in quiz_questions:
            if q.get('type') == 'fill':
                continue
            type_label = "單選" if q.get('type') == 'single' else "是非" if q.get('type') == 'tf' else "複選"
            config_key = "multi" if q.get('type') == 'multiple' else q.get('type', 'single')
            q_score_str = f"({score_config.get(config_key, 0)}分)" if score_config else ""
            q_text = q.get('question', '⚠️ 題目讀取異常')
            
            st.markdown(f"**Q{q.get('id', '?')} ({type_label}){q_score_str}: {q_text}**")
            
            if q.get('type') == 'multiple':
                st.markdown("請選擇 (可複選)：")
                user_ans_list = []
                # 使用 enumerate 確保每個勾選框都有獨一無二的 key
                for i, opt in enumerate(q.get('options', [])):
                    if st.checkbox(opt, key=f"q_{q.get('id')}_opt_{i}"):
                        user_ans_list.append(opt)
                user_answers[q.get('id')] = user_ans_list
            else:
                user_answers[q.get('id')] = st.radio("請選擇：", q.get('options', []), key=f"q_{q.get('id')}", index=None, label_visibility="collapsed")
            st.write("") 

        if fill_questions:
            st.divider()
            if score_config:
                st.subheader(f"二、填充題 (原廠商品名 {score_config.get('fill_origin', 0)} 分 / 生達商品名 {score_config.get('fill_standard', 0)} 分)")
            else:
                st.subheader("二、填充題")
                
            st.info("""💡 **作答提示：**
請一律以「英文商品名」作答。
一般劑型 (如 F.C., Tab., Cap.) 不須填寫，但寫出不扣分。
特殊劑型 (如 P.R., XL, OCAS) 必須寫出 (縮寫包含/不包含點皆可)，若特殊劑型遺漏將扣一半分數。
系統會自動忽略大小寫。""")
            
            for idx, fq in enumerate(fill_questions):
                st.markdown(f"**{idx+1}. 成分：{fq.get('成分', '未知成分')}**")
                cc1, cc2 = st.columns(2)
                user_answers[f"fill_{idx}_origin"] = cc1.text_input("原廠商品名", key=f"fo_{idx}", placeholder="輸入原廠品名")
                user_answers[f"fill_{idx}_standard"] = cc2.text_input("生達商品名", key=f"fs_{idx}", placeholder="輸入生達品名")
            
        submitted = st.form_submit_button("送出考卷", type="primary")

    if submitted:
        if not emp_unit or not emp_name or not emp_id:
            st.warning("⚠️ 請填寫完整基本資料！")
        else:
            score = 0
            q_results_db = []
            wrong_details = []

            # 1. 批改選擇題
            for q in quiz_questions:
                if q.get('type') == 'fill': continue
                ans = user_answers.get(q.get('id'))
                ans_list = ans if isinstance(ans, list) else [ans] if ans else []
                is_correct = False
                correct_ans = q.get('answer', [])
                if q.get('type') == 'multiple' and set(ans_list) == set(correct_ans): is_correct = True
                elif q.get('type') in ['single', 'tf'] and ans_list and len(correct_ans) > 0 and ans_list[0] == correct_ans[0]: is_correct = True
                
                if is_correct:
                    config_key = "multi" if q.get('type') == 'multiple' else q.get('type', 'single')
                    score += score_config.get(config_key, 0) if score_config else 0
                    q_results_db.append("⭕") 
                else:
                    # 抓取簡短選項標籤 (如 A, B)
                    short_ans = ", ".join([str(a)[0] if re.match(r'^([A-Z])[\.\s、]', str(a)) else str(a) for a in ans_list]) or "未填"
                    q_results_db.append(f"❌({short_ans})") 
                    wrong_details.append({
                        "type": "choice", "id": str(q.get('id', '?')), "q": q.get('question', ''), 
                        "ua": ", ".join(ans_list) or "未填", "ca": ", ".join(correct_ans), "ex": q.get('explanation', '')
                    })

            # 2. 批改填充題
            def norm_fill(text):
                t = str(text).lower()
                # 🌟 關鍵修正：將點 (.) 替換為「空白」，讓 P.R.TAB 變成 P R TAB，這樣後面的過濾器才抓得到 TAB
                t = t.replace('.', ' ') 
                # 拔除常見的一般劑型單字 (\b 確保只過濾獨立單字)
                t = re.sub(r'\b(fc|f c|tab|tablets|tablet|cap|capsules|capsule)\b', '', t)
                return re.sub(r'\s+', '', t) # 最後再把所有空白壓扁

            for idx, fq in enumerate(fill_questions):
                raw_u_org = user_answers.get(f"fill_{idx}_origin", "").strip()
                raw_u_std = user_answers.get(f"fill_{idx}_standard", "").strip()
                
                # 考生輸入：極致正規化 (例如 Tamlosin P.R. Tab. -> tamlosinpr)
                norm_u_org = norm_fill(raw_u_org)
                norm_u_std = norm_fill(raw_u_std)
                
                # 標準答案清單 (支援逗號隔開的多種寫法)
                c_org_list_raw = [c.strip() for c in str(fq.get('原廠商品名', '')).split(',')]
                c_std_list_raw = [c.strip() for c in str(fq.get('生達商品名', '')).split(',')]
                
                # 1. 完整標準答案極致正規化
                # 就算後台答案設定為 Lonfilis F.C. Tab.，這裡也會自動被濾成 lonfilis
                norm_c_org_list = [norm_fill(c) for c in c_org_list_raw]
                norm_c_std_list = [norm_fill(c) for c in c_std_list_raw]
                
                # 2. 萃取基底詞彙 (Base Name)：只抓空格前第一個字 (例如 Tamlosin P.R. -> tamlosin)
                base_c_org_list = [norm_fill(c.split(' ')[0]) for c in c_org_list_raw]
                base_c_std_list = [norm_fill(c.split(' ')[0]) for c in c_std_list_raw]
                
                # ---- 評估原廠 ----
                score_org = 0
                status_org = "wrong"
                if norm_u_org in norm_c_org_list and norm_u_org != "":
                    score_org = score_config.get('fill_origin', 0) if score_config else 0
                    status_org = "full"
                elif norm_u_org in base_c_org_list and norm_u_org != "":
                    score_org = (score_config.get('fill_origin', 0) / 2) if score_config else 0
                    status_org = "half"

                # ---- 評估生達 ----
                score_std = 0
                status_std = "wrong"
                if norm_u_std in norm_c_std_list and norm_u_std != "":
                    score_std = score_config.get('fill_standard', 0) if score_config else 0
                    status_std = "full"
                elif norm_u_std in base_c_std_list and norm_u_std != "":
                    score_std = (score_config.get('fill_standard', 0) / 2) if score_config else 0
                    status_std = "half"

                # 累加總分
                score += (score_org + score_std)
                
                # 決定 Google Sheets 顯示文字 (保留原始輸入)
                disp_org = raw_u_org if raw_u_org else "未填"
                disp_std = raw_u_std if raw_u_std else "未填"
                
                if status_org == "full" and status_std == "full":
                    q_results_db.append("⭕(填)")
                else:
                    # 在後台清楚標示誰拿到一半分數
                    mark_org = f"{disp_org}" + ("(半對)" if status_org == "half" else "")
                    mark_std = f"{disp_std}" + ("(半對)" if status_std == "half" else "")
                    q_results_db.append(f"❌(原:{mark_org}, 生:{mark_std})")
                    
                    # 組合給考生的解析 (只顯示錯的或半對的)
                    wrong_ua = []
                    wrong_ca = []
                    
                    if status_org != "full":
                        reason = " (特殊劑型未寫，扣一半分數)" if status_org == "half" else ""
                        wrong_ua.append(f"原廠: {disp_org}{reason}")
                        wrong_ca.append(f"原廠: {fq.get('原廠商品名', '')}")
                        
                    if status_std != "full":
                        reason = " (特殊劑型未寫，扣一半分數)" if status_std == "half" else ""
                        wrong_ua.append(f"生達: {disp_std}{reason}")
                        wrong_ca.append(f"生達: {fq.get('生達商品名', '')}")
                    
                    wrong_details.append({
                        "type": "fill", 
                        "id": idx + 1, 
                        "q": f"成分: {fq.get('成分', '')}", 
                        "ua": ", ".join(wrong_ua), 
                        "ca": ", ".join(wrong_ca)
                    })

            # 3. 儲存紀錄
            try:
                sheet = init_gspread()
                ws_rec = sheet.worksheet("Records")
                now = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).strftime("%Y-%m-%d %H:%M:%S")
                ws_rec.append_row([quiz_title, emp_unit, emp_name, emp_id, round(score), now] + q_results_db)
                fetch_all_records.clear()
                st.success(f"交卷成功！總分：**{round(score)}** 分")
                if score >= 100: st.balloons()
            except Exception as e: 
                st.error(f"成績儲存失敗：{e}")

            # 4. 解析顯示
            if wrong_details:
                st.divider()
                st.subheader("💡 錯題解析與複習")
                for w in wrong_details:
                    if w.get('type') == 'fill':
                        title = f"❌ 填充第 {w['id']} 題答錯 (點擊展開)"
                    else:
                        title = f"❌ 第 {w['id']} 題答錯 (點擊展開解析)"
                        
                    with st.expander(title, expanded=True):
                        st.markdown(f"**題目：** {w['q']}")
                        st.markdown(f"- 您的答案： `{w['ua']}`")
                        st.markdown(f"- 正確答案： `{w['ca']}`")
                        if w.get('type') != 'fill':
                            st.markdown(f"📖 **專業解析：** \n{w['ex']}")
            elif score >= 100:
                st.info("🎉 恭喜！您全數答對，沒有任何錯題！")

# ==========================================
# 5. 管理員後台介面
# ==========================================
def show_admin_backend():
    st.title("⚙️ 教育訓練測驗生成系統")
    st.success("✅ 系統已就緒。")
    
    all_quizzes = fetch_all_quizzes()
    all_records = fetch_all_records()
    
    tab1, tab2, tab3, tab4 = st.tabs(["➕ 生成新測驗", "🗂️ 歷史題庫管理", "📊 查看作答紀錄", "📈 測驗數據分析"])
    
    current_url = get_app_url()
            
    with tab1:
        # 🌟 新增：計算今日已經生成的測驗數量
        tz_tw = datetime.timezone(datetime.timedelta(hours=8))
        today_str = datetime.datetime.now(tz_tw).strftime("%Y-%m-%d")
        
        today_count = 0
        for row in all_quizzes:
            # 確保欄位名稱與您寫入 Google Sheets 的一致 (通常是 '建立時間')
            create_time = str(row.get('建立時間', ''))
            if create_time.startswith(today_str):
                today_count += 1
                
        # 🌟 新增：依據生成次數，顯示不同顏色的提醒橫幅
        if today_count >= 20:
            st.error(f"🚨 **額度警示**：今日生成次數已達 **{today_count}** 次，為避免超出免費 API 額度，建議今日暫停生成新測驗！")
        elif today_count >= 15:
            st.warning(f"⚠️ **溫馨提醒**：免費 API 額度有限，每日生成不超過 20 次，**且每次生成請上傳少於 5 個檔案**。(今日已生成：**{today_count}** / 20 次)")
        else:
            st.info(f"💡 **溫馨提醒**：為維護免費 API 額度，每日生成不超過 20 次，**且每次生成請上傳少於 5 個檔案**。(今日已生成：**{today_count}** / 20 次)")

        st.subheader("⚙️ 步驟一：設定測驗難度")
        # 預設為簡單
        difficulty = st.selectbox("選擇難易度", ["簡單", "中等", "困難"], index=0)

        st.write("---")
        st.subheader("⚙️ 步驟二：題型分配與配分")
        col_t1, col_t2, col_t3 = st.columns(3)
        # 預設 6題單選、2題是非、2題複選，皆為 6分
        single_q = col_t1.number_input("單選題 (題數)", min_value=0, max_value=20, value=6)
        single_score = col_t1.number_input("單選題 (每題配分)", min_value=0, value=6)
        
        tf_q = col_t2.number_input("是非題 (題數)", min_value=0, max_value=20, value=2)
        tf_score = col_t2.number_input("是非題 (每題配分)", min_value=0, value=6)
        
        multi_q = col_t3.number_input("複選題 (題數)", min_value=0, max_value=20, value=2)
        multi_score = col_t3.number_input("複選題 (每題配分)", min_value=0, value=6)
        
        total_q = single_q + tf_q + multi_q

        st.write("---")
        st.subheader("⚙️ 步驟三：設定填充題與配分")
        # 🌟 修正：這行絕對不能漏掉！(我們已經用 CSS 縮小了範圍，所以不需要 columns 包裝了)
        need_fill = st.checkbox("啟用固定填充題", value=True, key="chk_need_fill")
        
        if need_fill:
            st.info("💡 提示：答案請一律設定「**英文商品名**」。若有特殊劑型請一併填寫（如Tamlosin P.R.）。")
            
            # 🌟 修正 3：使用 session_state 深層記憶您的編輯資料
            if "fill_table_data" not in st.session_state:
                st.session_state.fill_table_data = [
                    {"成分": "Tamsulosin 0.4mg", "原廠商品名": "Harnalidge OCAS", "生達商品名": "Tamlosin P.R."},
                    {"成分": "Silodosin", "原廠商品名": "Urief", "生達商品名": "Siliflo"},
                    {"成分": "Doxazosin", "原廠商品名": "Doxaben XL", "生達商品名": "Dosabin XL"},
                    {"成分": "Alfuzosin", "原廠商品名": "Xatral XL", "生達商品名": "Azosin S.R."},
                    {"成分": "Tadalafil", "原廠商品名": "Cialis", "生達商品名": "Lonfilis"}
                ]
            
            # 🌟 修正 1：加上明確的 key 防止畫面跳動錯位
            edited_fill_df = st.data_editor(
                st.session_state.fill_table_data, 
                num_rows="dynamic", 
                use_container_width=True,
                key="fill_editor_widget"
            )
            # 將您在畫面上編輯的結果，即時寫回深層記憶體中 (確保切換後不會消失)
            st.session_state.fill_table_data = edited_fill_df
            
            col_f1, col_f2 = st.columns(2)
            
            # 確保分數設定也一併被記憶
            if "score_org_val" not in st.session_state: st.session_state.score_org_val = 4
            if "score_std_val" not in st.session_state: st.session_state.score_std_val = 4
            
            fill_score_origin = col_f1.number_input("原廠商品名 (每格配分)", min_value=0, value=st.session_state.score_org_val, key="score_origin")
            fill_score_standard = col_f2.number_input("生達商品名 (每格配分)", min_value=0, value=st.session_state.score_std_val, key="score_standard")
            
            st.session_state.score_org_val = fill_score_origin
            st.session_state.score_std_val = fill_score_standard
            
            num_fill_items = len([row for row in edited_fill_df if str(row.get("成分","")).strip()])
        else:
            edited_fill_df = []
            fill_score_origin = 0
            fill_score_standard = 0
            num_fill_items = 0

        st.write("---")
        total_score = (single_q * single_score) + (tf_q * tf_score) + (multi_q * multi_score) + (num_fill_items * (fill_score_origin + fill_score_standard))
        
        if total_score == 100:
            st.success(f"💯 目前配分完美！總計：{total_score} 分")
        else:
            st.warning(f"⚠️ 目前總分：{total_score} 分。")

        st.subheader("⚙️ 步驟四：上傳教材並生成 (AI 僅負責非填充題)")
        uploaded_files = st.file_uploader("上傳參考文件 (PDF / Word / PPTX / TXT)", accept_multiple_files=True, type=['pdf', 'docx', 'pptx', 'txt'])
        
        if st.button("🚀 開始生成測驗", type="primary"):
            if not uploaded_files:
                st.warning("請至少上傳一份文件。")
            else:
                sheet = init_gspread()
                if sheet:
                    ws_quizzes = sheet.worksheet("Quizzes")
                    for file in uploaded_files:
                        with st.spinner(f"AI 正在生成 {total_q} 題選擇題..."):
                            document_text = extract_text(file)
                            real_questions_json = generate_quiz_with_ai(document_text, total_q, single_q, tf_q, multi_q, difficulty)
                            
                            if real_questions_json:
                                new_quiz_id = str(uuid.uuid4())[:6]
                                quiz_title = f"{os.path.splitext(file.name)[0]}_{new_quiz_id}"
                                
                                tz_tw = datetime.timezone(datetime.timedelta(hours=8))
                                current_time = datetime.datetime.now(tz_tw).strftime("%Y-%m-%d %H:%M:%S")
                                
                                final_quiz_data = {
                                    "score_config": {
                                        "single": single_score, "tf": tf_score, "multi": multi_score,
                                        "fill_origin": fill_score_origin, "fill_standard": fill_score_standard
                                    },
                                    "questions": real_questions_json,
                                    "fill_questions": edited_fill_df # 這裡會正確抓取您編輯過的資料
                                }
                                
                                ws_quizzes.append_row([
                                    new_quiz_id, quiz_title, json.dumps(final_quiz_data, ensure_ascii=False), current_time, difficulty
                                ])
                                fetch_all_quizzes.clear()
                                
                                current_url = get_app_url()
                                share_link = f"{current_url}?quiz_id={new_quiz_id}"
                                
                                st.success(f"✅ 【{quiz_title}】測驗生成完畢！")
                                st.code(share_link, language="markdown")
                                
                                # 🌟 呼叫新的 ID 函數
                                qr_bytes = get_qr_with_id(share_link, new_quiz_id)
                                if qr_bytes:
                                    st.markdown("### 📱 測驗專屬 QR Code")
                                    col_qr1, col_qr2 = st.columns([1, 3])
                                    with col_qr1:
                                        # 🌟 修正：移除 caption，不再顯示多餘文字
                                        st.image(qr_bytes)
                                    with col_qr2:
                                        st.info("💡 您可以直接「截圖」左方的 QR Code 傳給新人，或是點擊下方按鈕下載圖檔。")
                                        st.download_button(
                                            label="📥 下載 QR Code 圖檔",
                                            data=qr_bytes,
                                            # 下載的檔名也改為序號
                                            file_name=f"Quiz_{new_quiz_id}_QRCode.png",
                                            mime="image/png"
                                        )

    with tab2:
        st.subheader("已生成的題庫列表")
        
        # 🌟 新增：重新整理題庫的按鈕
        if st.button("🔄 重新整理題庫", key="refresh_tab2"):
            fetch_all_quizzes.clear()
            st.rerun() # 強制重新整理頁面，抓取最新資料
            
        if not all_quizzes:
            st.write("目前尚未生成任何題庫。")
        else:
            for row in reversed(all_quizzes):
                quiz_id = str(row.get('Quiz_ID', ''))
                quiz_title = row.get('測驗名稱', '未命名測驗')
                create_time = row.get('建立時間', '未知時間')
                difficulty_record = row.get('難易度', '未紀錄')
                
                with st.expander(f"📁 {quiz_title} | 🎚️ 難度：{difficulty_record} | 🕒 建立於: {create_time}"):
                    # 確保連結正確生成
                    current_url = get_app_url()
                    st.markdown(f"**🔗 專屬連結：** `{current_url}?quiz_id={quiz_id}`")
                    
                    # 🌟 呼叫新的 ID 函數
                    qr_bytes = get_qr_with_id(f"{current_url}?quiz_id={quiz_id}", quiz_id)
                    if qr_bytes:
                        st.download_button(
                            label="📥 下載此測驗的 QR Code",
                            data=qr_bytes,
                            file_name=f"Quiz_{quiz_id}_QRCode.png",
                            mime="image/png",
                            key=f"dl_qr_{quiz_id}"
                        )
                    
                    try:
                        raw_data = json.loads(row.get('題目JSON', '[]'))
                        
                        # 相容性判斷：新格式(dict)還是舊格式(list)
                        if isinstance(raw_data, dict) and "questions" in raw_data:
                            questions = raw_data["questions"]
                            fill_qs = raw_data.get("fill_questions", [])
                        else:
                            questions = raw_data
                            fill_qs = []
                            
                        st.markdown("---")
                        st.markdown("**一、選擇題清單**")
                        for q in questions:
                            st.markdown(f"**Q{q.get('id', '?')}**: {get_q_text(q)} (解: `{', '.join(q.get('answer', []))}`)")
                        
                        if fill_qs:
                            st.markdown("---")
                            st.markdown("**二、填充題清單**")
                            for f_idx, fq in enumerate(fill_qs):
                                st.markdown(f"**{f_idx+1}. {fq.get('成分')}** -> 原廠: `{fq.get('原廠商品名')}`, 生達: `{fq.get('生達商品名')}`")
                                
                    except Exception:
                        st.error("讀取失敗：資料格式不相容")

    with tab3:
        st.subheader("人員作答成績單")
        
        # 🌟 新增：重新整理按鈕與排序選單並排
        col_tab3_1, col_tab3_2 = st.columns([1, 1])
        with col_tab3_1:
            if st.button("🔄 重新整理成績", key="refresh_tab3"):
                fetch_all_records.clear()
                st.rerun() 
        with col_tab3_2:
            sort_order = st.selectbox("排序方式", ["最新到最舊", "最舊到最新"], label_visibility="collapsed")
            
        if not all_records:
            st.write("目前尚未有任何作答紀錄。")
        else:
            display_records = []
            for r in all_records:
                try:
                    raw_score = str(r.get('總得分', '0'))
                    score = float(raw_score) if '.' in raw_score else int(raw_score)
                except ValueError:
                    score = 0
                
                new_r = {}
                new_r["測驗名稱"] = str(r.get("測驗名稱", ""))
                new_r["單位"] = str(r.get("單位", ""))
                new_r["姓名"] = str(r.get("姓名", ""))
                new_r["員工編號"] = str(r.get("員工編號", "")) 
                new_r["總得分"] = score
                new_r["交卷時間"] = str(r.get("交卷時間", ""))
                
                for k, v in r.items():
                    if k.startswith("Q") and k[1:].isdigit():
                        new_r[k] = str(v)
                        
                display_records.append(new_r)
            
            # 🌟 新增：依照交卷時間進行排序
            is_reverse = True if sort_order == "最新到最舊" else False
            display_records = sorted(display_records, key=lambda x: x.get("交卷時間", ""), reverse=is_reverse)
                        
            st.dataframe(display_records, use_container_width=True)
            
    with tab4:
        st.subheader("📈 測驗數據分析")
        if not all_records:
            st.write("目前尚未有作答紀錄，無法分析。")
        else:
            quiz_titles = list(set([str(r.get('測驗名稱', '')) for r in all_records if r.get('測驗名稱')]))
            selected_quiz = st.selectbox("請選擇要分析的測驗：", quiz_titles)
            
            if selected_quiz:
                quiz_records = [r for r in all_records if str(r.get('測驗名稱', '')) == selected_quiz]
                
                # 🌟 新增：手動排除測試紀錄的互動表格
                st.markdown("### 🕵️‍♀️ 步驟一：排除測試/無效成績")
                st.info("💡 若要排除您自己的測試結果，請在下方表格中取消勾選「✅ 採計」。取消勾選的紀錄將不會出現在匯出的 Excel 與下方的分析報表中。")
                
                editor_data = []
                for idx, r in enumerate(quiz_records):
                    editor_data.append({
                        "採計": True,
                        "原始索引": idx, # 隱藏欄位，用來追蹤原始資料
                        "單位": str(r.get("單位", "")),
                        "姓名": str(r.get("姓名", "")),
                        "總得分": str(r.get("總得分", "")),
                        "交卷時間": str(r.get("交卷時間", ""))
                    })
                
                # 顯示可編輯表格
                edited_df = st.data_editor(
                    editor_data,
                    column_config={
                        "採計": st.column_config.CheckboxColumn("✅ 採計", default=True),
                        "原始索引": None # 設定為 None 即可隱藏
                    },
                    disabled=["單位", "姓名", "總得分", "交卷時間"],
                    hide_index=True,
                    use_container_width=True
                )
                
                # 🌟 新增：根據使用者的勾選狀態，篩選出真正要分析的有效紀錄
                valid_indices = [row["原始索引"] for row in edited_df if row.get("採計", True)]
                valid_records = [quiz_records[i] for i in valid_indices]
                
                total_valid = len(valid_records)
                st.metric(label="✅ 實際採計人次", value=f"{total_valid} 人次")
                
                if total_valid > 0:
                    st.markdown("---")
                    st.markdown("### 👨‍💻 步驟二：個人成績明細與匯出")
                    
                    # 接下來的 display_individual = [] 迴圈與 Excel 生成邏輯，完全不用動，維持原樣即可。
                    
                    display_individual = []
                    idx = 1
                    
                    for r in valid_records:
                        try:
                            raw_score = str(r.get('總得分', '0'))
                            score = float(raw_score) if '.' in raw_score else int(raw_score)
                        except ValueError:
                            score = 0
                            
                        display_individual.append({
                            "序號": idx,
                            "單位/區處": str(r.get('單位', '')),
                            # 🌟 修改：這裡已同步修正為 '姓名'
                            "姓名": str(r.get('姓名', '')),
                            "員工編號": str(r.get('員工編號', '')),
                            "總得分": score,
                            "交卷時間": str(r.get('交卷時間', ''))
                        })
                        idx += 1
                        
                    st.dataframe(display_individual, use_container_width=True)
                    
                    if display_individual:
                        excel_bytes = generate_excel_bytes(display_individual, selected_quiz)
                        st.download_button(
                            label="📥 匯出為 Excel 成績單",
                            data=excel_bytes,
                            file_name=f"{selected_quiz}_成績明細.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary"
                        )

                    st.markdown("---")
                    
                    quiz_json_data = []
                    for qz in all_quizzes:
                        if qz.get('測驗名稱') == selected_quiz:
                            raw_data = json.loads(qz.get('題目JSON', '[]'))
                            # 🌟 加入相容性判斷：如果是新格式(字典)，就提取裡面的 "questions"
                            if isinstance(raw_data, dict) and "questions" in raw_data:
                                quiz_json_data = raw_data["questions"]
                            else:
                                quiz_json_data = raw_data
                            break
                    
                    # 這裡就會正確計算選擇題的題數，不會把字典的 key 算進去
                    total_q_in_quiz = len(quiz_json_data) if quiz_json_data else 20
                    
                    # 🌟 修正：確保這裡有宣告 error_rates 空字典
                    error_rates = {}
                    
                    for i in range(1, total_q_in_quiz + 1):
                        qk = f"Q{i}"
                        if qk in valid_records[0]: 
                            wrong_count = sum(1 for r in valid_records if str(r.get(qk, '')).startswith('❌') or str(r.get(qk, '')) == '0')
                            error_rate = round((wrong_count / total_valid) * 100, 1)
                            error_rates[qk] = {"wrong": wrong_count, "rate": error_rate}
                    
                    if error_rates:
                        sorted_errors = sorted(error_rates.items(), key=lambda item: item[1]['rate'], reverse=True)
                        
                        st.markdown("### ⚠️ 答錯率最高 Top 3")
                        rank = 1
                        for q_name, stats in sorted_errors[:3]:
                            if stats['wrong'] > 0:
                                q_id_str = q_name.replace('Q', '')
                                q_text = "找不到題目"
                                correct_ans_list = []
                                correct_ans_text = "找不到正解"
                                q_options = []
                                
                                for q in quiz_json_data:
                                    if str(q.get('id')) == q_id_str:
                                        q_text = get_q_text(q, "找不到題目")
                                        correct_ans_list = q.get('answer', [])
                                        correct_ans_text = ", ".join(correct_ans_list)
                                        q_options = q.get('options', [])
                                        break
                                
                                wrong_answers_list = []
                                for r in valid_records:
                                    val = str(r.get(q_name, ''))
                                    if val.startswith("❌"):
                                        match = re.search(r'❌\((.*?)\)', val)
                                        if match:
                                            # 如果抓到的是簡短代碼 (如 A, B)，嘗試還原成完整選項
                                            short_ans = match.group(1).split(", ")
                                            full_ans_parts = []
                                            for sa in short_ans:
                                                found_full = False
                                                for opt in q_options:
                                                    if str(opt).startswith(sa):
                                                        full_ans_parts.append(str(opt))
                                                        found_full = True
                                                        break
                                                if not found_full:
                                                    full_ans_parts.append(sa) # 找不到就保留原樣
                                            
                                            wrong_answers_list.append(", ".join(full_ans_parts))
                                    elif val == '0':
                                        detail_str = str(r.get('作答明細(摘要)', ''))
                                        match = re.search(rf"{q_name}:❌錯 \(選:(.*?)\)", detail_str)
                                        if match:
                                            wrong_answers_list.append(match.group(1))
                                
                                common_wrong = "無明確紀錄"
           
                                if wrong_answers_list:
                                    most_common = Counter(wrong_answers_list).most_common(1)[0]
                                    common_wrong = f"`{most_common[0]}`"

                                st.error(f"**Top {rank}：{q_name}** ── 答錯人數：**{stats['wrong']} / {total_valid} 人 ({stats['rate']}%)**")
                                st.markdown(f"**題目：** {q_text}")
                                st.markdown(f"✅ **正確答案：** `{correct_ans_text}`")
                                st.markdown(f"❌ **人員最常選錯：** {common_wrong}")
                                st.write("")
                                rank += 1
                                
                        st.markdown("### 📝 各題答錯率總覽")
                        all_q_stats = []
                        for i in range(1, total_q_in_quiz + 1):
                            qk = f"Q{i}"
                            if qk in error_rates:
                                stats = error_rates[qk]
                                
                                # 🌟 新增：抓取完整題目文字
                                q_text_preview = "找不到題目"
                                for q in quiz_json_data:
                                    if str(q.get('id')) == str(i):
                                        q_text_preview = get_q_text(q, "找不到題目")
                                        break
                                        
                                all_q_stats.append({
                                    "題號": qk,
                                    "題目": q_text_preview, # 顯示在表格中
                                    "答錯人數 / 總人數": f"{stats['wrong']} / {total_valid}",
                                    "答錯率 (%)": f"{stats['rate']}%"
                                })
                        
                        st.dataframe(all_q_stats, use_container_width=True)
                        
                    else:
                        st.warning("找不到對應的評分欄位，請確定試算表表頭已建立。")

# ==========================================
# 6. 路由控制器 (相容版寫法，絕對不報錯)
# ==========================================
quiz_id_param = None
try:
    if hasattr(st, "query_params"):
        quiz_id_param = st.query_params.get("quiz_id")
    else:
        q_params = st.experimental_get_query_params()
        if "quiz_id" in q_params:
            quiz_id_param = q_params["quiz_id"][0]
except Exception:
    pass

if quiz_id_param:
    show_student_frontend(quiz_id_param)
else:
    show_admin_backend()
