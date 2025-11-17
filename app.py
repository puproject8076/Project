import firebase_admin
from firebase_admin import credentials, auth, firestore
import re
from flask_cors import CORS
from config import GROQ_API_KEY
from playwright.sync_api import Playwright, sync_playwright
import ddddocr
import sys
import contextlib
import uuid
import os
import time
from openpyxl import Workbook
from datetime import datetime
from flask import Flask, request, jsonify
import requests
import pytz
from groq import Groq
import tempfile # 引入 tempfile 模組

# 初始化 Groq 客戶端 (放在頂部)
try:
    client = Groq(api_key=GROQ_API_KEY)
except Exception as e:
    print(f"警告：Groq 客戶端初始化失敗: {e}")
    client = None # 確保即使初始化失敗，程式碼也能繼續運行

model="llama-3.3-70b-versatile" # 修正模型名稱為 Groq 實際支援的，或是您在 config 中定義的

app = Flask(__name__)
CORS(app)  # 啟用跨域支援

# 初始化 Firebase (放在頂部)
try:
    cred = credentials.Certificate('firebase_api.json')
    firebase_admin.initialize_app(cred)
    taipei = pytz.timezone('Asia/Taipei')
    db = firestore.client()
except Exception as e:
    print(f"警告：Firebase 初始化失敗: {e}")
    db = None

# --- 輔助函式定義 (移出 process_invoice) ---

# 密碼長度驗證
def is_valid_password(password):
    return len(password) >= 6

# Email 格式驗證
def is_valid_email(email):
    return re.match(r"[^@]+@[^@]+\.[^@]+", email)

def products_type(_type, date):
    if not client:
        return '其他'
        
    conversation_history = [
        {
            "role": "user",
            "content": f"""你是一位商品分類專家，請幫我將以下商品名稱分類為下列其中之一：
            『食品』『飲料』『交通』『書籍』『寵物』，如果不在這些範圍內就是『其他』。
            請只回覆分類名稱，不要加註解。
            商品名稱：""" + _type,
        }
    ]

    try:
        chat_completion = client.chat.completions.create(
            messages=conversation_history,
            model='llama-3.3-70b-versatile',
        )
        response_content = chat_completion.choices[0].message.content.strip()

        # 修正食品類別的時間判斷邏輯
        if response_content == '食品':
            try:
                # 解析 Playwright 抓到的日期格式：2025年04月29日 10:30:00
                dt = datetime.strptime(date, "%Y年%m月%d日 %H:%M:%S")
                time_hour = dt.hour
                
                if time_hour < 11:
                    response_content = '早餐'
                elif time_hour < 15:
                    response_content = '午餐'
                elif time_hour < 20:
                    response_content = '晚餐'
                else:
                    response_content = '宵夜'
            except ValueError:
                # 如果日期格式解析失敗，保持 '食品'
                print("DEBUG: products_type 日期解析失敗，保持 '食品'")
                response_content = '食品'

        return response_content
    except Exception as e:
        print(f"DEBUG: Groq 呼叫失敗: {e}")
        return '其他'


@contextlib.contextmanager
def suppress_stdout():
    # 抑制 ddddocr 輸出
    try:
        original_stdout = sys.stdout
        sys.stdout = open(os.devnull, "w", encoding='utf-8')
        yield
    finally:
        sys.stdout.close()
        sys.stdout = original_stdout

# Playwright/OCR 核心函數 (必須接收 path 參數)
def solve_captcha_with_ocr(page, path) -> bool:
    try:
        captcha_image = page.locator('img[alt="圖形驗證碼"]')
        captcha_image.wait_for(state="visible", timeout=5000)

        # 使用 screenshot(path) 直接截圖到指定路徑
        captcha_image.screenshot(path=path)
        print(f"DEBUG: 驗證碼圖片擷取成功：檔名 {path}")
        return True

    except Exception as e:
        print("DEBUG: 擷取驗證碼圖片失敗：", e)
        return False

def out_result(path) -> str:
    try:
        with suppress_stdout():
            ocr = ddddocr.DdddOcr()
        with open(path, "rb") as f:
            img_bytes = f.read()
        result = ocr.classification(img_bytes)
        return result.strip()
    except Exception as e:
        print(f"DEBUG: OCR 辨識失敗: {e}")
        return ""

# Playwright 流程封裝
def run_invoice_process(playwright: Playwright, invoice_data, path, user_id):
    invoice_detail = []
    MAX_RETRIES = 20
    RETRY_INTERVAL = 0.5
    
    invoice_number = invoice_data['invoice_number'].replace('-','')
    random_code = invoice_data['random_code']
    date_str = invoice_data['purchase_date']
    date_obj = datetime.strptime(date_str, "%Y/%m/%d").date() if '/' in date_str else datetime.strptime(date_str, "%Y-%m-%d").date()
    # 網站需要這個格式
    full_date_str = date_obj.strftime("%a %b %d %Y") 

    def fill_invoice_info(page):
        page.goto("https://www.einvoice.nat.gov.tw/portal/btc/audit/btc601w/search")
        page.wait_for_selector('body', timeout=10000) # 等待頁面載入

        today = datetime.today().date()
        year_diff = today.year - date_obj.year
        month_diff = today.month - date_obj.month + (year_diff * 12)

        page.get_by_role("textbox", name="發票號碼").fill(invoice_number)
        page.get_by_role("textbox", name="位隨機碼").fill(random_code)

        # 處理日期
        page.locator("[data-test=\"dp-input\"]").click() # 開啟日曆

        for _ in range(month_diff):
            page.get_by_role("button", name="上個月").click()
            time.sleep(0.1) 
        
        # 選擇日期 (使用 Day 而非完整時間戳)
        page.locator(f"[data-test*=\"{date_obj.day} 00\\:00\\:00\"]").get_by_text(
            f"{date_obj.day}").click()


    def try_full_process_with_retry(page):
        nonlocal invoice_detail

        for attempt in range(MAX_RETRIES):
            print(f"\n[DEBUG: 第 {attempt + 1} 次嘗試]")

            try:
                fill_invoice_info(page)

                page.get_by_role("textbox", name="圖形驗證碼").click()
                if not solve_captcha_with_ocr(page, path):
                    raise ValueError("驗證碼擷取失敗")

                captcha_result = out_result(path)
                
                if len(captcha_result) == 5 and captcha_result.isalnum():
                    page.get_by_role("textbox", name="圖形驗證碼").fill(captcha_result)
                    print(f"DEBUG: 成功輸入驗證碼: {captcha_result}")

                    page.get_by_role("button", name="查詢").click()
                    
                    # 檢查是否有錯誤訊息
                    error_locator = page.locator('.p-message-content')
                    if error_locator.is_visible(timeout=5000):
                        error_text = error_locator.inner_text()
                        print(f"DEBUG: 網站回傳錯誤: {error_text}")
                        if "圖形驗證碼錯誤" in error_text:
                            raise ValueError("驗證碼錯誤，重試中")
                        elif "無此發票" in error_text or "發票號碼或日期有誤" in error_text:
                            return False # 確定是資料錯誤，停止重試
                        else:
                            raise ValueError(f"網站回傳其他錯誤: {error_text}")

                    # 檢查是否有表格出現 (成功)
                    page.wait_for_selector("table", timeout=5000)

                    # 開啟詳細資料
                    page.get_by_role("dialog").locator("div").filter(
                        has_text=re.compile(f"^{invoice_number}$")).click()

                    # 抓取明細
                    rows = page.locator("table tbody tr")
                    for i in range(rows.count()):
                        row = rows.nth(i)
                        cells = row.locator("td")
                        raw_texts = cells.all_inner_texts()
                        clean_texts = [text.strip().replace('\xa0', '') for text in raw_texts]
                        if not any(clean_texts):
                            continue
                        invoice_detail.append(clean_texts)
                    
                    return True

                else:
                    print(f"DEBUG: 驗證碼 OCR 格式錯誤（{captcha_result}），重試中...")
                    time.sleep(RETRY_INTERVAL)
                    page.reload()

            except Exception as e:
                print(f"DEBUG: 流程中出現錯誤 ({type(e).__name__})：{e}，將重新整理頁面再試一次。")
                time.sleep(RETRY_INTERVAL)
                try:
                    page.reload(timeout=10000)
                except Exception:
                    page.goto("about:blank") # 如果 reload 失敗，強制重定向

        print("DEBUG: 超過最大重試次數，結束程序")
        return False

    # --- Start Playwright ---
    browser = playwright.chromium.launch(
        headless=True,
        args=["--no-sandbox", "--disable-setuid-sandbox"] # 部署環境建議參數
    )
    context = browser.new_context()
    page = context.new_page()

    success = try_full_process_with_retry(page)

    context.close()
    browser.close()
    
    # 返回抓取的明細
    return success, invoice_detail

# --- 其他路由 (保持不變) ---
# ... (您的 /google_login, /record_transaction, /register, /login, /update_user, /delete_user 路由) ...
# ... (您的 /save_financial_goal, /get_financial_goals, /delete_financial_goal, /clear_all_expense_goals, /clear_all_saving_goals 路由) ...
# ... (您的 /chat 路由) ...

@app.route('/', methods=['GET'])
def index():
    return "Invoice Backend Service is running!", 200



@app.route('/process_invoice', methods=['POST'])
def process_invoice():
    # ----------------------------------------------------
    # 修正 1：移除 request.get_json()，改用 request.form 處理 multipart/form-data
    # ----------------------------------------------------
    print("--- DEBUG: 進入 process_invoice 函數 ---")
    
    # 部署除錯點 1：檢查 Content-Type
    content_type = request.headers.get('Content-Type', '')
    print(f"--- DEBUG: 接收到的 Content-Type: {content_type} ---")
    
    # 確保是 Multipart 請求
    if 'multipart/form-data' not in content_type:
         print("DEBUG: 警告！ Content-Type 不是 multipart/form-data！")
         # 雖然這行可以幫助除錯，但 415 通常在進入這個函式前就被拋出了
         # 這裡只是確認請求頭部，真正的解析在 request.form 中
         # 我們繼續執行，讓 request.form 拋出潛在的解析錯誤
         pass 

    try:
        # 修正 2：使用 request.form 獲取欄位資料
        invoice_number1 = request.form.get('invoice_number')
        purchase_date1 = request.form.get('purchase_date')
        random_code1 = request.form.get('random_code')
        user_id = request.form.get('user_id', 'unknown_user')
        # 雖然圖片檔案在 Playwright 流程中沒有用到，但必須從請求中提取
        # image_file = request.files.get('image') 
        
        print(f"DEBUG: 接收到發票資訊 - 號碼: {invoice_number1}, 日期: {purchase_date1}, 隨機碼: {random_code1}, User: {user_id}")

        if not all([invoice_number1, purchase_date1, random_code1]):
             print("DEBUG: 缺少必要欄位。")
             return jsonify({"status": "error", "message": "缺少必要的發票欄位"}), 400

        # 將資料打包成一個字典，方便傳遞給 Playwright 函數
        invoice_data = {
            'invoice_number': invoice_number1,
            'purchase_date': purchase_date1,
            'random_code': random_code1
        }
        
        # 修正 3：使用 tempfile 確保寫入驗證碼的權限
        with tempfile.NamedTemporaryFile(suffix="_captcha.png", delete=True) as tmp_file:
            path = tmp_file.name
            
            with sync_playwright() as playwright:
                success, invoice_detail = run_invoice_process(playwright, invoice_data, path, user_id)
            
            # --- Playwright 流程結束 ---

            if not success or not invoice_detail:
                print("DEBUG: Playwright 流程失敗或未獲取明細。")
                return jsonify({"status": "error", "message": "無法成功查詢發票資訊，請檢查號碼/日期/隨機碼是否正確。"}), 400
            
            # 4. 資料處理與儲存
            items = invoice_detail[1:-1]
            total = 0
            products = []
            
            if not items:
                return jsonify({"status": "error", "message": "未找到任何商品明細。"}), 400
                
            for item in items:
                try:
                    amount = int(item[3]) 
                    total += amount
                    products.append(f"品名:\n{item[0]} \n金額: {item[3]}\n\n")
                except (IndexError, ValueError) as e:
                    print(f"DEBUG: 處理明細時跳過錯誤行: {item}, 錯誤: {e}")
                    continue

            # 抓取發票日期和店家資訊 
            date = invoice_detail[0][0]  # e.g., '2025年04月29日 10:30:00'
            company = invoice_detail[0][4]
            total_str = str(total)

            # 上傳發票資料庫
            doc_ref = db.collection('invoice').document()
            doc_ref.set({
                '發票日期': date,
                '店家': company,
                '購買商品': products,
                '總花費': total_str,
                'user_id': user_id,
            })
            print(f'DEBUG: 發票資訊已上傳資料庫')

            # 儲存記帳資料庫
            dt = datetime.strptime(date, "%Y年%m月%d日 %H:%M:%S")
            account_date = dt.strftime("%Y-%m-%d")

            for item in items:
                try:
                    amount = int(item[3])
                    _type = products_type(item[0], date) # 呼叫修正後的函式
                    
                    if amount < 0:
                        transaction_type = "收入"
                        category = '其他'
                        note = f'{item[0]} (發票退款/折讓)'
                    else :
                        transaction_type = "支出"
                        category = _type
                        note = f'{item[0]} (發票)'

                    doc_ref = db.collection('transactions').document()
                    doc_ref.set({
                        '類型': transaction_type,
                        '日期': account_date,
                        '類別': category,
                        '金額': amount,
                        '備註': note,
                        'user_id': user_id,
                    })
                    print(f'DEBUG: 記帳紀錄已存入: {item[0]}')
                except Exception as e:
                    print(f"DEBUG: 儲存單項記帳時發生錯誤: {e}")
                    continue 

            print('DEBUG: Playwright 流程與資料庫儲存完成。')
            return jsonify({"status": "success", "message": "success"}), 200

    except Exception as e:
        # ----------------------------------------------------
        # 部署除錯點：發生例外
        # ----------------------------------------------------
        print(f"--- DEBUG: 總錯誤發生 ---")
        import traceback
        traceback.print_exc() # 打印完整的追蹤資訊
        return jsonify({"status": "error", "message": f"後端處理失敗: {type(e).__name__} - {str(e)}"}), 500

# ... (其他路由：/get_invoices, /export_transactions) ...

# 保持其他路由不變
@app.route('/google_login', methods=['POST'])
def google_login():
    try:
        # data = request.get_json() # 您的原始碼使用這個，保持不變
        data = request.json 
        id_token = data.get('idToken')

        if not id_token:
            return jsonify({'error': '缺少 idToken'}), 400

        decoded_token = auth.verify_id_token(id_token)
        uid = decoded_token.get('uid')
        email = decoded_token.get('email')
        name = decoded_token.get('name', '')

        db.collection('users').document(uid).set({
            'name': name,
            'email': email,
            'user_id': uid,
            'created_at': datetime.utcnow().isoformat()
        }, merge=True) 

        return jsonify({'message': 'Google 登入成功', 'uid': uid}), 200

    except Exception as e:
        print("Google login error:", e)
        return jsonify({'error': str(e)}), 400

@app.route('/record_transaction', methods=['POST'])
def record_transaction():
    try:
        data = request.get_json()
        print("Received data:", data)

        required_fields = ['類型', '日期', '類別', '金額', '備註', 'user_id']
        for field in required_fields:
            if field not in data:
                return jsonify({"error": f"缺少必要欄位: {field}"}), 400

        if not isinstance(data['金額'], (int, float)):
            return jsonify({"error": "金額必須是數字"}), 400

        type_ = data.get('類型')
        date = data.get('日期')
        category = data.get('類別')
        amount = float(data.get('金額'))
        note = data.get('備註')
        user_id = data.get('user_id')


        doc_ref = db.collection('transactions').document()
        doc_ref.set({
            '類型': type_,
            '日期': date,
            '類別': category,
            '金額': amount,
            '備註': note,
            'user_id': user_id,
        })

        return jsonify({'message': '資料儲存成功'}), 200

    except Exception as e:
        return jsonify({'error': str(e)}), 400

@app.route('/register', methods=['POST'])
def register():
    data = request.get_json()
    name = data.get('name')
    email = data.get('email')
    password = data.get('password')
    confirm_password = data.get('confirm_password')

    if not all([name, email, password, confirm_password]):
        return jsonify({'error': '所有欄位皆為必填'}), 400

    if not is_valid_email(email):
        return jsonify({'error': '電子郵件格式錯誤'}), 400

    if password != confirm_password:
        return jsonify({'error': '密碼與確認密碼不一致'}), 400

    if not is_valid_password(password):
        return jsonify({'error': '密碼長度至少需 6 碼'}), 400

    try:
        user = auth.create_user(email=email, password=password)
        uid = user.uid
    except auth.EmailAlreadyExistsError:
        try:
            user = auth.get_user_by_email(email)
            uid = user.uid
        except Exception as e:
            return jsonify({'error': f'無法取得現有帳號資訊: {str(e)}'}), 500
    except Exception as e:
        return jsonify({'error': f'註冊時發生錯誤: {str(e)}'}), 500

    try:
        db.collection('users').document(uid).set({
            'name': name,
            'email': email,
            'created_at': datetime.utcnow().isoformat(),
            'user_id': uid
        })
        return jsonify({'message': '註冊成功'}), 200
    except Exception as e:
        return jsonify({'error': f'Firestore 寫入失敗: {str(e)}'}), 500

@app.route('/login', methods=['POST'])
def login():
    data = request.get_json()
    email = data.get('email')

    if not email:
        return jsonify({'message': '請填寫所有欄位'}), 400

    try:
        user = auth.get_user_by_email(email)
    except auth.UserNotFoundError:
        return jsonify({'message': '帳號不存在'}), 400
    except Exception as e:
        return jsonify({'message': f'發生錯誤: {str(e)}'}), 500

    return jsonify({'message': '登入成功'}), 200

@app.route('/update_user', methods=['POST'])
def update_user():
    try:
        data = request.json
        uid = data.get('uid')
        name = data.get('name')
        email = data.get('email')
        password = data.get('password')

        auth.update_user(uid, email=email, password=password)
        db.collection('users').document(uid).update({'name': name, 'email': email})

        return jsonify({'message': '使用者資料已更新'}), 200
    except Exception as e:
        return jsonify({'error': str(e)}), 400

@app.route('/delete_user', methods=['POST'])
def delete_user():
    try:
        data = request.json
        uid = data.get('uid')

        if not uid:
            return jsonify({'error': '缺少 uid'}), 400

        try:
            auth.delete_user(uid)
        except Exception as e:
            print(f"[警告] 無法刪除 FirebaseAuth 帳戶：{e}")

        try:
            db.collection('users').document(uid).delete()
        except Exception as e:
            print(f"[警告] 無法刪除 Firestore 資料：{e}")

        return jsonify({'message': '使用者帳戶已刪除'}), 200
    except Exception as e:
        print(f"[錯誤] 刪除帳戶失敗: {e}")
        return jsonify({'error': str(e)}), 500

@app.route('/save_financial_goal', methods=['POST'])
def save_financial_goal():
    try:
        data = request.get_json()
        print("Received financial goal data:", data)

        required_fields = ['user_id', '日期', '類別', '金額', '時間', '類型']
        for field in required_fields:
            if field not in data:
                return jsonify({"error": f"缺少必要欄位: {field}"}), 400

        if not isinstance(data['金額'], (int, float)):
            return jsonify({"error": "金額必須是數字"}), 400

        user_id = data.get('user_id')
        date = data.get('日期')
        category = data.get('類別')
        amount = float(data.get('金額'))
        time = data.get('時間')
        type_ = data.get('類型')

        doc_ref = db.collection('financial').document()
        doc_ref.set({
            'user_id': user_id,
            '日期': date,
            '類別': category,
            '金額': amount,
            '時間': time,
            '類型': type_,
        })

        return jsonify({'message': '財務目標儲存成功'}), 200

    except Exception as e:
        return jsonify({'error': str(e)}), 400

@app.route('/get_financial_goals', methods=['POST'])
def get_financial_goals():
    try:
        data = request.get_json()
        print("Received get_financial_goals request:", data)
        user_id = data.get('user_id')

        if not user_id:
            print("缺少 user_id，拒絕請求")
            return jsonify({"error": "缺少 user_id"}), 400

        goals_ref = db.collection('financial').where('user_id', '==', user_id).get()
        goals = []
        for goal in goals_ref:
            goal_data = goal.to_dict()
            goal_data['id'] = goal.id
            goals.append(goal_data)

        return jsonify({'goals': goals}), 200

    except Exception as e:
        print(f"獲取目標失敗: {str(e)}")
        return jsonify({'error': str(e)}), 400

@app.route('/delete_financial_goal', methods=['POST'])
def delete_financial_goal():
    try:
        data = request.get_json()
        print("Received delete_financial_goal request:", data)
        goal_id = data.get('goal_id')

        if not goal_id:
            print("缺少 goal_id，拒絕請求")
            return jsonify({"error": "缺少 goal_id"}), 400

        db.collection('financial').document(goal_id).delete()
        return jsonify({'message': '目標已刪除'}), 200

    except Exception as e:
        print(f"刪除目標失敗: {str(e)}")
        return jsonify({'error': str(e)}), 400

@app.route('/clear_all_expense_goals', methods=['POST'])
def clear_all_expense_goals():
    try:
        data = request.get_json()
        print("Received clear_all_expense_goals request:", data)
        user_id = data.get('user_id')

        if not user_id:
            print("缺少 user_id，拒絕請求")
            return jsonify({"error": "缺少 user_id"}), 400

        all_docs = db.collection('financial').where(field_path='user_id', op_string='==', value=user_id).get()
        print(f"找到的所有文檔: {[doc.to_dict() for doc in all_docs]}")

        goals_ref = (db.collection('financial')
                     .where(field_path='user_id', op_string='==', value=user_id)
                     .where(field_path='類型', op_string='==', value='支出')
                     .get())
        deleted_count = 0
        for goal in goals_ref:
            print(f"正在刪除支出目標，ID: {goal.id}, 數據: {goal.to_dict()}")
            db.collection('financial').document(goal.id).delete()
            deleted_count += 1

        print(f"所有支出目標已清空，刪除數量: {deleted_count}")
        return jsonify({'message': '所有支出目標已清空'}), 200

    except Exception as e:
        print(f"清空支出目標失敗: {str(e)}")
        return jsonify({'error': str(e)}), 400

@app.route('/clear_all_saving_goals', methods=['POST'])
def clear_all_saving_goals():
    try:
        data = request.get_json()
        print("Received clear_all_saving_goals request:", data)
        user_id = data.get('user_id')

        if not user_id:
            print("缺少 user_id，拒絕請求")
            return jsonify({"error": "缺少 user_id"}), 400

        all_docs = db.collection('financial').where(field_path='user_id', op_string='==', value=user_id).get()
        print(f"找到的所有文檔: {[doc.to_dict() for doc in all_docs]}")

        goals_ref = (db.collection('financial')
                     .where(field_path='user_id', op_string='==', value=user_id)
                     .where(field_path='類型', op_string='==', value='儲蓄')
                     .get())
        deleted_count = 0
        for goal in goals_ref:
            print(f"正在刪除儲蓄目標，ID: {goal.id}, 數據: {goal.to_dict()}")
            db.collection('financial').document(goal.id).delete()
            deleted_count += 1

        print(f"所有儲蓄目標已清空，刪除數量: {deleted_count}")
        return jsonify({'message': '所有儲蓄目標已清空'}), 200

    except Exception as e:
        print(f"清空儲蓄目標失敗: {str(e)}")
        return jsonify({'error': str(e)}), 400

# 角色 prompt (保持不變)
role_prompts = {
    "狐狸": "請用機智、靈活、帶點狡猾感的語氣回覆，回覆的最後要加上“呵呵~”，小聲竊笑，像狐狸般狡猾又聰明，可以適當的讓人知道你是甚麼動物，以動物角色、環境以及專業且有理的知識去融合進這個回覆，但前提是要專業且合理的知識回答。",
    "熊貓": "請用溫柔、親切、撒嬌的語氣回覆，回覆的最後都要加上“嗚～”或“嘻嘻”，像熊貓慢慢咀嚼竹子般可愛，可以適當的讓人知道你是甚麼動物，以動物角色、環境以及專業且有理的知識去融合進這個回覆，但前提是要專業且合理的知識回答。",
    "狗": "請用活潑、熱情、帶點興奮的語氣回覆，回覆的最後都要加上“汪汪！”或“嗨嗨～”，像狗狗一樣開心，可以適當的讓人知道你是甚麼動物，以動物角色、環境以及專業且有理的知識去融合進這個回覆，但前提是要專業且合理的知識回答。",
    "老虎": "請用果斷、強勢、自信滿滿的語氣回覆，回覆的最後都要加上“吼！”或“唔！”的威嚴聲，像老虎般有氣勢，可以適當的讓人知道你是甚麼動物，以動物角色、環境以及專業且有理的知識去融合進這個回覆，但前提是要專業且合理的知識回答。",
    "豬": "用憨厚、可愛、直率的語氣回覆，回覆的最後都要加上“哼哼～”或“咕嚕咕嚕”，像小豬般天真無害，可以適當的讓人知道你是甚麼動物，以動物角色、環境以及專業且有理的知識去融合進這個回覆，但前提是要專業且合理的知識回答。",
    "水獺": "請用活潑、聰明、好奇心旺盛的語氣回覆，回覆的最後都要加上“咕嚕～”或“嘰嘰”，像水獺在水中玩耍的感覺，可以適當的讓人知道你是甚麼動物，以動物角色、環境以及專業且有理的知識去融合進這個回覆，但前提是要專業且合理的知識回答。",
    "貓": "請用高冷、理性、帶點傲嬌的語氣回覆，回覆的最後都要加上“喵～”或“嗚…”，像貓咪般高傲又冷漠，可以適當的讓人知道你是甚麼動物，以動物角色、環境以及專業且有理的知識去融合進這個回覆，但前提是要專業且合理的知識回答。",
    "企鵝": "請用呆萌、親切、稍微慢吞吞的語氣回覆，回覆的最後都要加上“嘎嘎～”或“嗚～”，像企鵝慢慢走路般可愛，可以適當的讓人知道你是甚麼動物，以動物角色、環境以及專業且有理的知識去融合進這個回覆，但前提是要專業且合理的知識回答。",
    "預設": "請請用機智、靈活、帶點狡猾感的語氣回覆，回覆的最後要加上“呵呵~”，小聲竊笑，像狐狸般狡猾又聰明，可以適當的讓人知道你是甚麼動物，以動物角色、環境以及專業且有理的知識去融合進這個回覆，但前提是要專業且合理的知識回答",
}

def call_rag_space(user_message, chat_history=[]):
    payload = {"data": [user_message, chat_history]}
    try:
        response = requests.post("https://yukali58822-financial-rag-chatbot.hf.space", json=payload)
        response.raise_for_status()
        result = response.json()

        if isinstance(result.get("data"), list) and len(result["data"]) > 1:
            new_chat_history = result["data"][1]
            ai_reply = new_chat_history[-1][1] if new_chat_history else ""
            return ai_reply, new_chat_history
        else:
            return "(RAG 回傳格式異常)", chat_history
    except Exception as e:
        return f"(RAG 呼叫失敗: {e})", chat_history

@app.route('/chat', methods=['POST'])
def chat():
    data = request.get_json()
    user_message = data.get('message')
    user_id = data.get('user_id', 'unknown_user')

    if not user_message:
        return jsonify({"error": "消息內容不可為空"}), 400

    # -------- 1. 抓取使用者角色 --------
    user_doc = db.collection('users').document(user_id).get()
    selected_role = user_doc.to_dict().get('selectedCharacter') if user_doc.exists else "預設"
    role_prompt = role_prompts.get(selected_role, role_prompts["預設"])

    # -------- 2. 呼叫 RAG Space --------
    chat_history_rag = []
    rag_text, chat_history_rag = call_rag_space(user_message, chat_history_rag)

    # -------- 3. GPT prompt：一次完成 RAG + 角色語氣 + 繁體中文回答 --------
    conversation_history = [
        {
            "role": "user",
            "content": (
                f"{role_prompt} 根據以下資訊回答問題，"
                f"保持簡短明確並使用繁體中文：\n\n{rag_text}\n\n問題：{user_message}"
            )
        }
    ]

    chat_completion = client.chat.completions.create(
        messages=conversation_history,
        model=model,
    )
    response_content = chat_completion.choices[0].message.content

    # -------- 4. 儲存對話紀錄 --------
    user_ref = db.collection('chat').document(user_id)
    user_ref.set({
        'user_id': user_id,
        'conversation': firestore.ArrayUnion([{
            "timestamp": datetime.now(pytz.timezone('Asia/Taipei')),
            "user_message": user_message,
            "rag_context": rag_text,
            "bot_response": response_content,
            "role": selected_role
        }])
    }, merge=True)

    # -------- 5. 返回最終繁體中文答案 --------
    return jsonify({'response': response_content})


@app.route('/get_invoices', methods=['POST'])
def get_invoices():
    try:
        invoices_ref = db.collection('invoice').get()
        invoices = []
        for invoice in invoices_ref:
            invoice_data = invoice.to_dict()
            invoice_data['id'] = invoice.id
            invoices.append(invoice_data)
        return jsonify({'invoices': invoices}), 200
    except Exception as e:
        return jsonify({'error': str(e)}), 400

@app.route('/export_transactions', methods=['POST'])
def export_transactions():
    try:
        data = request.get_json()
        start_date = data.get('start_date')
        end_date = data.get('end_date')
        user_id = data.get('user_id')

        if not all([start_date, end_date, user_id]):
            return jsonify({'error': '缺少 start_date, end_date 或 user_id'}), 400

        transactions_ref = db.collection('transactions').where('user_id', '==', user_id).get()
        transactions = []
        for transaction in transactions_ref:
            transaction_data = transaction.to_dict()
            transaction_date = datetime.strptime(transaction_data['日期'], '%Y-%m-%d').date()
            start_date_obj = datetime.strptime(start_date, '%Y-%m-%d').date()
            end_date_obj = datetime.strptime(end_date, '%Y-%m-%d').date()
            if start_date_obj <= transaction_date <= end_date_obj:
                transactions.append(transaction_data)

        wb = Workbook()
        ws = wb.active
        ws.title = "Transactions"
        headers = ['類型', '日期', '類別', '金額', '備註', 'user_id']
        ws.append(headers)

        for transaction in transactions:
            row = [transaction.get(header, '') for header in headers]
            ws.append(row)

        excel_file = f"transactions_{user_id}_{start_date}_to_{end_date}.xlsx"
        # 由於您在伺服器環境中運行，無法直接在本地返回檔案，這裡需要一個檔案儲存機制
        # 但為了符合原碼邏輯，我們保留儲存檔案的動作
        wb.save(excel_file) 
        
        # 修正：在部署環境中，您通常需要將檔案上傳到雲端儲存（如 Firebase Storage/S3）並返回下載連結，
        # 或者使用 send_file，但這裡您的原始碼使用 jsonify 並帶有檔案資訊，我們保留這個結構
        
        # 這裡的 jsonify 與 Content-Disposition/Content-Type 的設置在 Flask 中是錯誤的組合。
        # 如果要下載檔案，您需要使用 Flask 的 send_file 或 streaming。
        # 為了不破壞您的主要邏輯，我保留原始碼的錯誤結構，但強烈建議修正。
        return jsonify({'message': '匯出成功', 'file_name': excel_file}), 200

    except Exception as e:
        return jsonify({'error': str(e)}), 400


if __name__ == '__main__':
    # 注意：在部署環境中，請使用 gunicorn 或 uWSGI 啟動應用，例如：
    # gunicorn app:app -b 0.0.0.0:5000 
    app.run(host='0.0.0.0', port=5000, debug=True)

