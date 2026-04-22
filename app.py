import streamlit as st
import pandas as pd
import csv
import re
from datetime import datetime, timedelta

# --- ページ設定は一番最初に書く必要があります ---
st.set_page_config(page_title="3PL出荷データ変換ツール", layout="wide")

# ==========================================
# ★追加：パスワード保護（ログイン画面）
# ==========================================
if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False

if not st.session_state["authenticated"]:
    st.title("🔒 3PL出荷データ変換ツール")
    st.info("システムを利用するにはパスワードを入力してください。")
    
    # type="password" にすることで入力文字が黒丸(●)で隠れます
    password = st.text_input("パスワード", type="password")
    
    if st.button("ログイン", type="primary"):
        if password == "RimanJP2026!":
            st.session_state["authenticated"] = True
            st.rerun()  # 画面をリロードしてメイン画面へ進む
        else:
            st.error("パスワードが間違っています。")
            
    # 認証されていない場合はここで処理を完全にストップし、下のプログラムを隠す
    st.stop()

# ==========================================
# 1. 都道府県マッピングの生成（キャッシュ）
# ==========================================
@st.cache_data
def build_pref_map():
    prefs_kanji = [
        "北海道", "青森県", "岩手県", "宮城県", "秋田県", "山形県", "福島県",
        "茨城県", "栃木県", "群馬県", "埼玉県", "千葉県", "東京都", "神奈川県",
        "新潟県", "富山県", "石川県", "福井県", "山梨県", "長野県", "岐阜県",
        "静岡県", "愛知県", "三重県", "滋賀県", "京都府", "大阪府", "兵庫県",
        "奈良県", "和歌山県", "鳥取県", "島根県", "岡山県", "広島県", "山口県",
        "徳島県", "香川県", "愛媛県", "高知県", "福岡県", "佐賀県", "長崎県",
        "熊本県", "大分県", "宮崎県", "鹿児島県", "沖縄県"
    ]
    prefs_romaji = [
        "hokkaido", "aomori", "iwate", "miyagi", "akita", "yamagata", "fukushima",
        "ibaraki", "tochigi", "gunma", "saitama", "chiba", "tokyo", "kanagawa",
        "niigata", "toyama", "ishikawa", "fukui", "yamanashi", "nagano", "gifu",
        "shizuoka", "aichi", "mie", "shiga", "kyoto", "osaka", "hyogo",
        "nara", "wakayama", "tottori", "shimane", "okayama", "hiroshima", "yamaguchi",
        "tokushima", "kagawa", "ehime", "kochi", "fukuoka", "saga", "nagasaki",
        "kumamoto", "oita", "miyazaki", "kagoshima", "okinawa"
    ]
    pref_dict = {k: str(i+1).zfill(2) for i, k in enumerate(prefs_kanji)}
    for i, r in enumerate(prefs_romaji):
        code = str(i+1).zfill(2)
        pref_dict[r] = code
        short = prefs_kanji[i].replace("都","").replace("府","").replace("県","")
        if prefs_kanji[i] != "北海道": pref_dict[short] = code
    return pref_dict

PREF_MAP = build_pref_map()

# ==========================================
# 2. 3PL指定 出力カラム定義（21項目）
# ==========================================
OUTPUT_COLUMNS = [
    'Shipping Instruction Number', 'Shipping Instruction Line Number',
    'Shipment Date', 'Delivery Date', 'Requested Delivery Time Slot',
    'Recipient Code', 'Recipient Phone Number', 'Recipient Postal Code',
    'Recipient Prefecture Code', 'Recipient Address Line 1', 'Recipient Name',
    'Billing Type (Prepaid / Collect)', 'COD Amount', 'Tax Amount',
    'Payment Method Type', 'Product Number (SKU)', 'Quantity',
    'Remarks / Notes', 'Classification 1', 'Classification 2', 'Classification 3'
]

# ==========================================
# 3. クレンジング関数
# ==========================================
def clean_phone(val):
    val = re.sub(r'\D', '', str(val))
    return '0' + val if val and not val.startswith('0') else val

def clean_postal(val):
    val = re.sub(r'\D', '', str(val)).zfill(7)
    return f"{val[:3]}-{val[3:]}"

def convert_pref_code(val):
    v = str(val).strip().lower()
    return PREF_MAP.get(v, val)

# ==========================================
# 4. Streamlit UI (メイン画面)
# ==========================================
st.title("📦 3PL出荷データ 変換ツール")

# --- サイドバー：設定エリア ---
st.sidebar.header("⚙️ システム設定")
start_no = st.sidebar.number_input("出荷番号 開始番号", min_value=1, value=1000)
id_prefix = st.sidebar.text_input("出荷番号 プレフィックス", value="ORD-")

today = datetime.now().date()
st.sidebar.subheader("📅 日付設定")
ship_date = st.sidebar.date_input("発送予定日", value=today)
deliv_date = st.sidebar.date_input("配送希望日", value=today + timedelta(days=1))

st.sidebar.markdown("---")
st.sidebar.header("🏷️ 商品マスタ設定")
master_file = st.sidebar.file_uploader("1. 商品マスタをアップロード", type=["csv", "xlsx"])

selected_sku = ""

if master_file:
    try:
        if master_file.name.endswith('.csv'):
            try: df_m = pd.read_csv(master_file, dtype=str, encoding='utf-8')
            except: df_m = pd.read_csv(master_file, dtype=str, encoding='cp932')
        else: df_m = pd.read_excel(master_file, dtype=str)
        
        df_m.columns = df_m.columns.str.strip()
        
        auto_sku_col = next((c for c in df_m.columns if 'sku' in c.lower()), df_m.columns[0])
        auto_name_col = next((c for c in df_m.columns if 'name' in c.lower() or '商品名' in c), None)
        
        sku_series = df_m[auto_sku_col].iloc[:,0] if isinstance(df_m[auto_sku_col], pd.DataFrame) else df_m[auto_sku_col]
        if auto_name_col:
            name_series = df_m[auto_name_col].iloc[:,0] if isinstance(df_m[auto_name_col], pd.DataFrame) else df_m[auto_name_col]
            options = (sku_series.astype(str) + " [" + name_series.astype(str) + "]").tolist()
        else:
            options = sku_series.astype(str).tolist()
            
        selected_item = st.sidebar.selectbox("▼ 発送する商品を選択", options)
        selected_sku = selected_item.split(" [")[0] if " [" in selected_item else selected_item
        
    except Exception as e:
        st.sidebar.error(f"マスタ読み込みエラー: {e}")
else:
    st.sidebar.info("商品マスタをアップロードするとリストが表示されます。")

selected_qty = st.sidebar.number_input("2. 個数 (Quantity)", min_value=1, value=1)

# --- メインエリア：出荷データ処理 ---
st.subheader("📝 出荷先データの変換")
uploaded_file = st.file_uploader("出荷先Excelをアップロードしてください", type=["xlsx"])

if uploaded_file:
    df_raw = pd.read_excel(uploaded_file, dtype=str).fillna('')
    df_raw.columns = df_raw.columns.str.strip()
    
    group_col = st.selectbox("同一出荷としてまとめる基準列", ["(なし：1行1出荷として処理)"] + list(df_raw.columns))

    if st.button("変換を実行", type="primary"):
        if not selected_sku:
            st.warning("SKUが選択されていません。商品マスタをアップロードしてください。")
        else:
            try:
                df = df_raw.copy()

                # A. クレンジング適用
                if 'Recipient Phone Number' in df.columns: df['Recipient Phone Number'] = df['Recipient Phone Number'].apply(clean_phone)
                if 'Recipient Postal Code' in df.columns: df['Recipient Postal Code'] = df['Recipient Postal Code'].apply(clean_postal)
                if 'Recipient Prefecture Code' in df.columns: df['Recipient Prefecture Code'] = df['Recipient Prefecture Code'].apply(convert_pref_code)
                
                # B. 日付の一括代入 (YYYYMMDD形式)
                df['Shipment Date'] = ship_date.strftime('%Y%m%d')
                df['Delivery Date'] = deliv_date.strftime('%Y%m%d')

                # C. 固定値（決め打ち）の代入
                df['Requested Delivery Time Slot'] = "00"
                df['Billing Type (Prepaid / Collect)'] = "1"
                df['COD Amount'] = "0"
                df['Tax Amount'] = "0"
                df['Payment Method Type'] = "0"
                df['Classification 2'] = "A"
                
                # D. 商品情報
                df['Product Number (SKU)'] = selected_sku
                df['Quantity'] = str(selected_qty)
                
                # E. 採番ロジック
                if group_col == "(なし：1行1出荷として処理)":
                    df['Shipping Instruction Number'] = [f"{id_prefix}{int(start_no) + i}-1" for i in range(len(df))]
                    df['Shipping Instruction Line Number'] = "1"
                else:
                    g_ids, _ = pd.factorize(df[group_col])
                    df['Shipping Instruction Number'] = [f"{id_prefix}{int(start_no) + gid}-1" for gid in g_ids]
                    df['Shipping Instruction Line Number'] = (df.groupby(group_col).cumcount() + 1).astype(str)
                
                # F. 3PLレイアウトへの完全固定化
                for col in OUTPUT_COLUMNS:
                    if col not in df.columns:
                        df[col] = ""
                
                df = df[OUTPUT_COLUMNS]
                
                st.success("変換完了！プレビューを確認してダウンロードしてください。")
                st.dataframe(df, width='stretch') # 以前対応した警告対策も維持しています

                # G. CSV出力準備
                csv_data = df.to_csv(index=False, quoting=csv.QUOTE_ALL, lineterminator='\r\n').encode('utf-8-sig')
                download_date = ship_date.strftime('%Y%m%d')
                st.download_button(
                    label="📥 CSVをダウンロード",
                    data=csv_data,
                    file_name=f"shipping_data_{download_date}.csv",
                    mime="text/csv",
                    type="primary"
                )

            except Exception as e:
                st.error(f"エラーが発生しました: {e}")