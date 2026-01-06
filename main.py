from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import JSONResponse, FileResponse
from fastapi.staticfiles import StaticFiles
import fitz  # PyMuPDF
import pandas as pd
from io import BytesIO
import os
import re

app = FastAPI()

# -------------------------------
# Static Files 設定
# -------------------------------
app.mount("/static", StaticFiles(directory="static"), name="static")


@app.get("/")
def read_root():
    index_path = os.path.join("static", "index.html")
    if os.path.exists(index_path):
        return FileResponse(index_path)
    return {"message": "static/index.html が存在しません"}


# -------------------------------
# 共通ユーティリティ
# -------------------------------
def normalize_text(s: str | None) -> str:
    """PDF と Excel テキスト比較用の正規化（空白・改行を全部つぶす）"""
    if s is None:
        return ""
    s = str(s)
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = s.replace("\u3000", " ")
    s = re.sub(r"\s+", "", s)
    return s


def extract_pdf_pages_text(pdf_bytes: bytes) -> list[dict]:
    """PDF 各ページのテキストを取得"""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    pages: list[dict] = []
    for page in doc:
        text = page.get_text() or ""
        pages.append({"page": page.number + 1, "text": text})
    doc.close()
    return pages


# -------------------------------
# 商品マスタ用ユーティリティ
# -------------------------------
def find_column(df: pd.DataFrame, logical_name: str, keywords: list[str]) -> str:
    """
    列名候補を keywords（小文字・スペース無視）でゆるく検出。
    例: ["item", "name"] → "Item name", "item_name" など
    """
    for col in df.columns:
        norm = col.lower().replace(" ", "")
        if all(k in norm for k in keywords):
            return col
    raise HTTPException(
        status_code=500,
        detail=f"列 '{logical_name}' に相当するヘッダーが見つかりません。実際の列名: {list(df.columns)}",
    )


def load_master_from_upload(master_file: UploadFile) -> dict[str, dict]:
    """
    商品マスタ Excel の JP【WEB】 シートから、
    CD / JAN / item name / color / price+tax / Quantity を読み込んで辞書化。
    """
    content = master_file.file.read()
    master_file.file.seek(0)

    with BytesIO(content) as bio:
        df = pd.read_excel(bio, sheet_name="JP【WEB】")

    # item / color 列は名前が多少揺れてもよいように自動検出
    item_col = find_column(df, "Item name", ["item", "name"])
    color_col = find_column(df, "color / material", ["color", "material"])

    # 必要な列だけ残す
    df = df[["CD", "JAN", item_col, color_col, "price+tax", "Quantity"]].copy()

    # 商品番号を文字列に統一
    df["CD"] = df["CD"].astype(str).str.strip()

    # 価格を整数文字列に正規化（3960.0000005 → "3960"）
    def normalize_price(v):
        if pd.isna(v):
            return None
        try:
            return str(int(round(float(v))))
        except Exception:
            return str(v).strip()

    df["price+tax"] = df["price+tax"].apply(normalize_price)
    df["Quantity"] = df["Quantity"].astype(str).str.strip()

    master_map: dict[str, dict] = {}
    for _, row in df.iterrows():
        code = row["CD"]
        if not code or code == "nan":
            continue

        master_map[code] = {
            "code": code,
            "name": str(row[item_col]).strip() if not pd.isna(row[item_col]) else None,
            "color": str(row[color_col]).strip() if not pd.isna(row[color_col]) else None,
            "jan": str(row["JAN"]).replace(" ", "").strip()
            if not pd.isna(row["JAN"])
            else None,
            "price": row["price+tax"],
            "qty": row["Quantity"],
        }

    return master_map


# -------------------------------
# text シート用ユーティリティ（説明文）
# -------------------------------
def load_text_master_from_upload(text_file: UploadFile, lang: str = "jp") -> list[dict]:
    """
    text_2025AW_catalog_web.xlsx の text シートを読み込む。

    想定フォーマット:
      - シート名: "text"
      - A列: シリーズ
      - B列: 日本語説明文 (JP_FINAL)
      - C列: 英語説明文 (JP_FINAL to B web など、実際の列名は不問・列位置で扱う)

    lang:
      - "jp" → B列を使用
      - "en" → C列を使用
    """
    content = text_file.file.read()
    text_file.file.seek(0)

    with BytesIO(content) as bio:
        df = pd.read_excel(bio, sheet_name="text")

    if "シリーズ" not in df.columns:
        raise HTTPException(
            status_code=400,
            detail=f"text シートに 'シリーズ' 列がありません。列名: {list(df.columns)}",
        )

    # 列位置で B/C を選択（列名が何であっても OK）
    # df.columns[0] → A列, [1] → B列, [2] → C列
    if lang == "jp":
        if len(df.columns) < 2:
            raise HTTPException(
                status_code=400,
                detail=f"text シートに B列(JP用テキスト列) がありません。列数: {len(df.columns)}",
            )
        text_series = df.iloc[:, 1]  # B列
    elif lang == "en":
        if len(df.columns) < 3:
            raise HTTPException(
                status_code=400,
                detail=f"text シートに C列(EN用テキスト列) がありません。列数: {len(df.columns)}",
            )
        text_series = df.iloc[:, 2]  # C列
    else:
        raise HTTPException(
            status_code=400,
            detail=f"lang は 'jp' か 'en' のみ対応しています。指定値: {lang}",
        )

    df = df.assign(_TEXT_COL=text_series)
    df = df.dropna(subset=["_TEXT_COL"])  # テキストが空は除外

    records: list[dict] = []
    for _, row in df.iterrows():
        series_val = row["シリーズ"]
        text_raw = str(row["_TEXT_COL"])
        records.append(
            {
                "id": str(series_val).strip() if not pd.isna(series_val) else None,
                "text": text_raw.strip(),
            }
        )

    return records


# -------------------------------
# 素材/原産国 シート用ユーティリティ
# -------------------------------
def load_material_master_from_upload(text_file: UploadFile, lang: str = "jp") -> list[dict]:
    """
    text_2025AW_catalog_web.xlsx の「素材/原産国」系シートを読み込む。

    シート名の例:
      - "素材/原産国"
      - "素材原産国"
      - "素材／原産国"
      - いずれにせよ「素材」と「原産」が名前に含まれていれば対象とみなす。

    想定フォーマット:
      パターンA: すでにヘッダー行が設定されている
        列名 = 'シリーズ', 'JP', 'EN', ...
      パターンB: 1行目がヘッダーで、pandas的には 0,1,2,... の列名になっている
    """
    content = text_file.file.read()
    text_file.file.seek(0)

    with BytesIO(content) as bio:
        # 全シート読み込み（sheet_name=None で dict になる）
        sheets = pd.read_excel(bio, sheet_name=None)

    # シート名に「素材」と「原産」が両方含まれているシートを探す
    target_name = None
    target_df_raw = None
    for name, df_raw in sheets.items():
        name_str = str(name)
        if ("素材" in name_str) and ("原産" in name_str):
            target_name = name_str
            target_df_raw = df_raw
            break

    if target_df_raw is None:
        raise HTTPException(
            status_code=400,
            detail=f"素材/原産国に相当するシートが見つかりません。シート名一覧: {list(sheets.keys())}",
        )

    df_raw = target_df_raw

    # パターンA: すでに 'シリーズ', 'JP', 'EN' などの列名が入っている
    if "シリーズ" in df_raw.columns and ("JP" in df_raw.columns or "EN" in df_raw.columns):
        df = df_raw.copy()
    else:
        # パターンB: 1行目をヘッダーとして扱い直す
        header_row = df_raw.iloc[0]
        df = df_raw.iloc[1:].copy()
        df.columns = header_row

    if "シリーズ" not in df.columns:
        raise HTTPException(
            status_code=400,
            detail=f"素材/原産国 シートに 'シリーズ' 列がありません。シート名: {target_name}, 列名: {list(df.columns)}",
        )

    text_col = "JP" if lang == "jp" else "EN"
    if text_col not in df.columns:
        raise HTTPException(
            status_code=400,
            detail=f"素材/原産国 シートに '{text_col}' 列がありません。シート名: {target_name}, 列名: {list(df.columns)}",
        )

    # テキストが空の行は除外
    df = df.dropna(subset=[text_col])

    records: list[dict] = []
    for _, row in df.iterrows():
        series_val = row["シリーズ"]
        text_raw = str(row[text_col])
        records.append(
            {
                "id": str(series_val).strip() if not pd.isna(series_val) else None,
                "text": text_raw.strip(),
            }
        )

    return records



# -------------------------------
# PDF → 商品抽出（ダミー）
# -------------------------------
def extract_products_from_pdf(pdf_bytes: bytes) -> dict[str, dict]:
    """
    カタログ PDF から商品情報を抜き出して
    { code: {name, color, jan, price, qty, ...}, ... } を返す関数。

    ★ ここは、これまで使っていた PDF 解析ロジックをそのまま移植してください。
    ★ 今はダミーで空 dict を返しています。
    """
    products: dict[str, dict] = {}
    return products


# -------------------------------
# API: 商品マスタとの比較
# -------------------------------
@app.post("/compare_catalog_with_master")
async def compare_catalog_with_master(
    catalog_pdf: UploadFile = File(...),
    master_file: UploadFile = File(...),
):
    """
    商品番号ごとに、
      name / color / jan / price / qty
    がカタログと商品マスタで一致しているかチェックする。
    """
    pdf_bytes = await catalog_pdf.read()
    catalog_map = extract_products_from_pdf(pdf_bytes)

    master_map = load_master_from_upload(master_file)

    catalog_codes = set(catalog_map.keys())
    master_codes = set(master_map.keys())

    # カタログにだけ載っている商品
    only_in_catalog = sorted(catalog_codes - master_codes)

    # マスタにだけ載っている商品（今は結果として返すだけ。必要なければ削ってもOK）
    only_in_master = sorted(master_codes - catalog_codes)

    # 両方にあるが内容がずれている商品
    mismatched = []
    for code in sorted(catalog_codes & master_codes):
        cat = catalog_map[code]
        mas = master_map[code]

        field_diffs = {}
        for field in ["name", "color", "jan", "price", "qty"]:
            c_val = (cat.get(field) or "").strip()
            m_val = (mas.get(field) or "").strip()

            if field == "jan":
                c_val = c_val.replace(" ", "")
                m_val = m_val.replace(" ", "")

            if c_val != m_val:
                field_diffs[field] = {"catalog": c_val or None, "master": m_val or None}

        if field_diffs:
            mismatched.append(
                {
                    "code": code,
                    "catalog": {
                        "name": cat.get("name"),
                        "color": cat.get("color"),
                        "jan": cat.get("jan"),
                        "price": cat.get("price"),
                        "qty": cat.get("qty"),
                    },
                    "master": {
                        "name": mas.get("name"),
                        "color": mas.get("color"),
                        "jan": mas.get("jan"),
                        "price": mas.get("price"),
                        "qty": mas.get("qty"),
                    },
                    "diffs": field_diffs,
                }
            )

    result = {
        "summary": {
            "catalog_product_count": len(catalog_map),
            "master_product_count": len(master_map),
            "only_in_catalog_count": len(only_in_catalog),
            "only_in_master_count": len(only_in_master),
            "mismatched_count": len(mismatched),
        },
        "only_in_catalog": only_in_catalog,
        "only_in_master": only_in_master,
        "mismatched_products": mismatched,
    }
    return JSONResponse(result)


# -------------------------------
# API: text シート + 素材原産国 シートとのテキスト比較
# -------------------------------
@app.post("/compare_catalog_text_with_master")
async def compare_catalog_text_with_master(
    catalog_pdf: UploadFile = File(...),
    text_master: UploadFile = File(...),
    lang: str = "jp",  # "jp" or "en"
):
    """
    カタログ PDF 内の文章が、text シートと素材原産国シートのマスタ文章と一致しているかチェック。

    - text シート
      ・説明テキスト (JP / EN)
    - 素材原産国 シート
      ・素材 / 原産国テキスト (JP / EN)
    """
    pdf_bytes = await catalog_pdf.read()
    pages = extract_pdf_pages_text(pdf_bytes)

    norm_pages = [
        {"page": p["page"], "norm_text": normalize_text(p["text"])} for p in pages
    ]

    # ---- text シート（説明テキスト） ----
    text_records = load_text_master_from_upload(text_master, lang=lang)
    text_results: list[dict] = []
    for rec in text_records:
        original_text = rec["text"]
        target_norm = normalize_text(original_text)

        found_page: int | None = None
        if target_norm:
            for p in norm_pages:
                if target_norm in p["norm_text"]:
                    found_page = p["page"]
                    break

        text_results.append(
            {
                "id": rec["id"],  # シリーズ名
                "text": original_text,
                "found": found_page is not None,
                "page": found_page,
            }
        )

    text_summary = {
        "total": len(text_results),
        "found_count": sum(1 for r in text_results if r["found"]),
        "not_found_count": sum(1 for r in text_results if not r["found"]),
    }

    # ---- 素材原産国 シート ----
    material_records = load_material_master_from_upload(text_master, lang=lang)
    material_results: list[dict] = []

    for rec in material_records:
        original_text = rec["text"]
        target_norm = normalize_text(original_text)

        # シリーズ名から「1 行目だけ」を取り出して検索キーにする
        raw_id = rec.get("id") or ""
        # 例: "TRAIL BOTTLE\nトレイルボトル\n[ KINTO LOOP ]" → "TRAIL BOTTLE"
        first_line = raw_id.split("\n")[0]
        series_key_norm = normalize_text(first_line)

        found_page: int | None = None
        if target_norm:
            for p in norm_pages:
                page_text = p["norm_text"]

                # 素材テキスト + シリーズ名の両方が同じページにあることを条件にする
                if target_norm in page_text:
                    if series_key_norm and series_key_norm not in page_text:
                        # 素材だけあって、シリーズ名が無いページはスキップ
                        continue
                    found_page = p["page"]
                    break

        material_results.append(
            {
                "id": rec["id"],  # シリーズ名（複数行そのまま）
                "text": original_text,
                "found": found_page is not None,
                "page": found_page,
            }
        )

    material_summary = {
        "total": len(material_results),
        "found_count": sum(1 for r in material_results if r["found"]),
        "not_found_count": sum(1 for r in material_results if not r["found"]),
    }


    return JSONResponse(
        {
            "text": {
                "summary": text_summary,
                "records": text_results,
            },
            "material": {
                "summary": material_summary,
                "records": material_results,
            },
        }
    )
