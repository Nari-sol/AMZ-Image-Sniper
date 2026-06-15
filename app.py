import streamlit as st
import pandas as pd
import openpyxl
import requests
import time
import io
import zipfile
import os
from urllib.parse import urlparse

# ページ設定
st.set_page_config(
    page_title="AMZ Image Sniper",
    page_icon="🎯",
    layout="centered",
    initial_sidebar_state="expanded"
)

# カスタムCSSの適用（プレミアムなデザイン）
st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;600;800&family=Noto+Sans+JP:wght@300;400;700&display=swap');
    
    /* フォント適用 */
    html, body, [class*="css"], .stMarkdown {
        font-family: 'Outfit', 'Noto Sans JP', sans-serif;
    }
    
    /* グラデーションタイトル */
    .title-text {
        background: linear-gradient(135deg, #FF6B6B 0%, #FF8E53 50%, #FF416C 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        font-weight: 800;
        font-size: 3rem;
        margin-bottom: 0.2rem;
        text-align: center;
        letter-spacing: -1px;
    }
    
    .subtitle-text {
        color: #888888;
        font-size: 1rem;
        text-align: center;
        margin-bottom: 2rem;
    }
    
    /* サイドバーカスタム */
    [data-testid="stSidebar"] {
        background-color: #0E1117;
        border-right: 1px solid #1E293B;
    }
    
    /* コンテナ風のカード */
    .status-card {
        background-color: #1A1F2C;
        border-radius: 12px;
        padding: 1.5rem;
        border: 1px solid #2D3748;
        margin-bottom: 1rem;
    }
    
    /* 成功・エラーバッジ */
    .badge-success {
        background-color: #10B981;
        color: white;
        padding: 0.2rem 0.6rem;
        border-radius: 6px;
        font-size: 0.8rem;
        font-weight: 600;
    }
    
    .badge-error {
        background-color: #EF4444;
        color: white;
        padding: 0.2rem 0.6rem;
        border-radius: 6px;
        font-size: 0.8rem;
        font-weight: 600;
    }
    
    /* ダウンロードボタンの強調 */
    div.stDownloadButton > button {
        background: linear-gradient(135deg, #10B981 0%, #059669 100%) !important;
        color: white !important;
        border: none !important;
        padding: 0.6rem 2rem !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
        font-size: 1.1rem !important;
        box-shadow: 0 4px 15px rgba(16, 185, 129, 0.3) !important;
        transition: all 0.3s ease !important;
        width: 100%;
    }
    
    div.stDownloadButton > button:hover {
        transform: translateY(-2px) !important;
        box-shadow: 0 6px 20px rgba(16, 185, 129, 0.4) !important;
    }
    </style>
""", unsafe_allow_html=True)

# ヘッダー表示
st.markdown('<div class="title-text">🎯 AMZ Image Sniper</div>', unsafe_allow_html=True)
st.markdown('<div class="subtitle-text">Excelから画像URLを高速抽出＆一括ダウンロード</div>', unsafe_allow_html=True)

# サイドバー設定
st.sidebar.markdown("### ⚙️ ダウンロード設定")
delay = st.sidebar.slider(
    "ダウンロード間隔 (秒)",
    min_value=0.1,
    max_value=3.0,
    value=0.5,
    step=0.1,
    help="Amazonなどのサーバーへの負荷を軽減するため、リクエスト間に挟むウェイト時間です。"
)

# セッション状態の初期化
if "zip_data" not in st.session_state:
    st.session_state.zip_data = None
if "zip_name" not in st.session_state:
    st.session_state.zip_name = None
if "processed_stats" not in st.session_state:
    st.session_state.processed_stats = None

# ファイルアップローダー
uploaded_file = st.file_uploader(
    "Excelファイルをアップロードしてください (.xlsx, .xlsm)",
    type=["xlsx", "xlsm"],
    help="「テンプレート」シートの「C列（SKU）」と「AA列（画像URL）」からデータを読み込みます。"
)

if uploaded_file is not None:
    st.info("📂 ファイルを読み込んでいます...")
    
    try:
        # Excelファイルのロード (openpyxl read-onlyモードで軽量読み込み)
        wb = openpyxl.load_workbook(uploaded_file, read_only=True, data_only=True)
        
        if "テンプレート" not in wb.sheetnames:
            st.error("❌ エラー: アップロードされたExcelファイルに「テンプレート」シートが見つかりません。")
        else:
            sheet = wb["テンプレート"]
            processed_data = []
            seen_urls = set()
            skipped_duplicate_count = 0
            
            # シートの全データをメモリに読み込み（動的探索のため）
            rows = list(sheet.iter_rows(values_only=True))
            
            # 1. 「メイン画像のURL」列の動的検索
            header_row_idx = None
            url_col_idx = None
            
            for r_idx, row in enumerate(rows):
                if row is None:
                    continue
                for c_idx, val in enumerate(row):
                    if isinstance(val, str) and val.strip() == "メイン画像のURL":
                        header_row_idx = r_idx
                        url_col_idx = c_idx
                        break
                if header_row_idx is not None:
                    break
            
            if header_row_idx is None:
                st.error("❌ エラー: シート内に「メイン画像のURL」という値を持つヘッダーセルが見つかりません。")
            else:
                # 2. SKU (C列: インデックス2) と特定されたURL列からデータを抽出
                # ヘッダー行より下から処理を開始
                for r_idx in range(header_row_idx + 1, len(rows)):
                    row = rows[r_idx]
                    if row is None:
                        continue
                    
                    sku_val = row[2] if len(row) > 2 else None
                    url_val = row[url_col_idx] if len(row) > url_col_idx else None
                    
                    if isinstance(url_val, str):
                        url_clean = url_val.strip()
                        # 有効な画像URLであるか判定 (https://m.media-amazon.com/images/ から始まるもの)
                        if url_clean.startswith("https://m.media-amazon.com/images/"):
                            # 画像URLの重複排除処理
                            if url_clean in seen_urls:
                                skipped_duplicate_count += 1
                                continue
                            
                            seen_urls.add(url_clean)
                            
                            # SKUの処理
                            sku_str = str(sku_val).strip() if sku_val is not None else ""
                            # ハイフンが含まれている場合は、ハイフンより前の部分だけを抽出
                            if "-" in sku_str:
                                sku_clean = sku_str.split("-")[0].strip()
                            else:
                                sku_clean = sku_str
                            
                            # 空欄などのフォールバック
                            if not sku_clean:
                                sku_clean = "empty_sku"
                                
                            processed_data.append({
                                "sku": sku_clean,
                                "url": url_clean,
                                "row_num": r_idx + 1  # 1-based 表示用
                            })
                
                total_items = len(processed_data)
                
                if total_items == 0:
                    st.warning("⚠️ 「メイン画像のURL」列に有効な画像URL（https://m.media-amazon.com/images/ で始まるURL）が見つかりませんでした。")
                else:
                    st.success(f"🎯 有効な画像URLを **{total_items}件** 検出しました！ (重複スキップ: {skipped_duplicate_count}件)")
                
                # ダウンロード開始ボタン
                if st.button("🚀 画像ダウンロードを開始", type="primary", use_container_width=True):
                    # 各種ステータス初期化
                    progress_bar = st.progress(0)
                    status_text = st.empty()
                    detail_log = st.expander("詳細ダウンロードログ", expanded=True)
                    
                    # メモリ内ZIPの準備
                    zip_buffer = io.BytesIO()
                    download_success_count = 0
                    download_fail_count = 0
                    failed_urls = []
                    
                    headers = {
                        "User-Agent": (
                            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                            "AppleWebKit/537.36 (KHTML, like Gecko) "
                            "Chrome/120.0.0.0 Safari/537.36"
                        )
                    }
                    
                    existing_filenames = set()
                    
                    # ダウンロードループ
                    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                        for idx, item in enumerate(processed_data, start=1):
                            sku = item["sku"]
                            url = item["url"]
                            
                            # プログレスバー・ステータスの更新
                            progress_val = idx / total_items
                            progress_bar.progress(progress_val)
                            status_text.markdown(
                                f"⏳ ダウンロード中: **{idx} / {total_items}** 件目 (成功: {download_success_count} / 失敗: {download_fail_count})"
                            )
                            
                            # 拡張子の特定
                            parsed_url = urlparse(url)
                            original_filename = os.path.basename(parsed_url.path)
                            _, ext = os.path.splitext(original_filename)
                            if len(ext) > 5 or not ext:
                                ext = ".jpg"  # デフォルト拡張子
                                
                            # ファイル名決定（重複回避ロジック）
                            filename = f"{sku}{ext}"
                            counter = 1
                            while filename in existing_filenames:
                                filename = f"{sku}_{counter}{ext}"
                                counter += 1
                                
                            existing_filenames.add(filename)
                            
                            # HTTPリクエスト
                            try:
                                response = requests.get(url, headers=headers, timeout=15)
                                # ステータスコードチェック (404などのエラーは例外を発生させる)
                                response.raise_for_status()
                                
                                # 画像データをZIPに追加
                                zip_file.writestr(filename, response.content)
                                download_success_count += 1
                                detail_log.write(f"✅ 【成功】 {filename} <- {url}")
                                
                            except Exception as e:
                                download_fail_count += 1
                                failed_urls.append((url, str(e)))
                                detail_log.write(f"❌ 【失敗】 {url} (原因: {e})")
                                
                            # サーバー負荷軽減用のウェイト
                            time.sleep(delay)
                    
                    # 終了処理
                    progress_bar.progress(1.0)
                    status_text.markdown(
                        f"✨ 処理が完了しました！ (成功: {download_success_count} / 失敗: {download_fail_count})"
                    )
                    
                    # セッション状態への保存
                    zip_buffer.seek(0)
                    st.session_state.zip_data = zip_buffer.getvalue()
                    
                    # 元のExcelファイル名からZIPのデフォルト名を生成
                    excel_base_name = os.path.splitext(uploaded_file.name)[0]
                    st.session_state.zip_name = f"{excel_base_name}_images.zip"
                    
                    st.session_state.processed_stats = {
                        "success": download_success_count,
                        "fail": download_fail_count,
                        "failed_list": failed_urls
                    }
                    
    except Exception as e:
        st.error(f"⚠️ ファイル処理中にエラーが発生しました: {e}")

# 結果表示とダウンロードボタン
if st.session_state.zip_data is not None:
    st.markdown("---")
    st.markdown("### 🎁 ダウンロード準備完了")
    
    # 統計情報の表示
    stats = st.session_state.processed_stats
    col1, col2 = st.columns(2)
    with col1:
        st.metric("ダウンロード成功", f"{stats['success']} 件")
    with col2:
        st.metric("ダウンロード失敗/スキップ", f"{stats['fail']} 件")
        
    # 失敗したURLリストの表示
    if stats['fail'] > 0:
        with st.expander("⚠️ ダウンロード失敗したURLの一覧", expanded=False):
            for f_url, f_err in stats['failed_list']:
                st.markdown(f"- **URL:** `{f_url}`\n  - **エラー内容:** `{f_err}`")
                
    # ZIPダウンロードボタン
    st.download_button(
        label="📥 ZIPファイルをダウンロードする",
        data=st.session_state.zip_data,
        file_name=st.session_state.zip_name,
        mime="application/zip",
        use_container_width=True
    )
