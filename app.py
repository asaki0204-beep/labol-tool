"""
ラボル仕訳ツール - Streamlit版
請求書払いサービス.xlsx の「ラボル」「AMEX」シートから
弥生会計取込用TXTを生成する。
"""
import io
import json
import csv
import unicodedata
import pandas as pd
import streamlit as st
from pathlib import Path
from datetime import datetime
import openpyxl

MAPPING_FILE = Path(__file__).parent / "mapping.json"


# ── ロジック ──────────────────────────────────────────────────────────────────

def load_default_mapping():
    if MAPPING_FILE.exists():
        with open(MAPPING_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {"シート": {}, "用途": {}, "振込先例外": {}}


def resolve_field(template, furikomi_saki):
    return template.replace("{{振込先}}", furikomi_saki)


def get_honTai_mapping(furikomi_saki, youto, mapping):
    exceptions = mapping.get("振込先例外", {})
    if furikomi_saki in exceptions:
        ex = exceptions[furikomi_saki]
        return (
            resolve_field(ex["科目"], furikomi_saki),
            resolve_field(ex["補助科目"], furikomi_saki),
            ex["税区分"],
        )
    youto_map = mapping.get("用途", {})
    if youto in youto_map:
        m = youto_map[youto]
        return (
            resolve_field(m["科目"], furikomi_saki),
            resolve_field(m["補助科目"], furikomi_saki),
            m["税区分"],
        )
    return (youto, furikomi_saki, "課対仕入込10%")


def load_transactions(excel_bytes, year_from, month_from, year_to, month_to, mapping):
    wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True)
    from_dt = datetime(year_from, month_from, 1)
    to_dt = (
        datetime(year_to + 1, 1, 1) if month_to == 12
        else datetime(year_to, month_to + 1, 1)
    )

    all_transactions = []
    sheet_configs = mapping.get("シート", {})

    for sheet_name, cfg in sheet_configs.items():
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        cols = cfg.get("列", {})
        start_row = cfg.get("データ開始行", 3)
        col_date = cols.get("日付", 1)
        col_furikomi = cols.get("振込先", 2)
        col_kingaku = cols.get("金額", 3)
        col_tesuryo = cols.get("手数料", 5)
        col_youto = cols.get("用途", 6)

        for r in range(start_row, ws.max_row + 1):
            date_val = ws.cell(r, col_date).value
            if date_val is None:
                continue
            if not isinstance(date_val, datetime):
                try:
                    date_val = datetime.strptime(str(date_val)[:10], "%Y-%m-%d")
                except Exception:
                    continue
            if not (from_dt <= date_val < to_dt):
                continue

            furikomi_saki = str(ws.cell(r, col_furikomi).value or "").strip()
            if not furikomi_saki:
                continue

            kingaku_val = ws.cell(r, col_kingaku).value
            if kingaku_val is None:
                continue
            try:
                kingaku = int(float(str(kingaku_val)))
            except (ValueError, TypeError):
                continue

            tesuryo_val = ws.cell(r, col_tesuryo).value
            try:
                tesuryo = int(float(str(tesuryo_val))) if tesuryo_val else 0
            except (ValueError, TypeError):
                tesuryo = 0

            youto = str(ws.cell(r, col_youto).value or "").strip()
            all_transactions.append({
                "sheet": sheet_name,
                "date": date_val,
                "furikomi_saki": furikomi_saki,
                "kingaku": kingaku,
                "tesuryo": tesuryo,
                "youto": youto,
            })

    all_transactions.sort(
        key=lambda t: (t["date"], list(sheet_configs.keys()).index(t["sheet"]))
    )
    return all_transactions


def make_yayoi_row(date_str, dr_kamoku, dr_hojo, dr_zei, dr_kingaku,
                   cr_kamoku, cr_hojo, cr_zei, cr_kingaku, tekiyo):
    return [
        "2000", "", "", date_str,
        dr_kamoku, dr_hojo, "", dr_zei, dr_kingaku, "",
        cr_kamoku, cr_hojo, "", cr_zei, cr_kingaku, "",
        tekiyo, "", "", 0, "", "", "", "", "",
    ]


def build_yayoi_rows(transactions, mapping):
    rows = []
    sheet_configs = mapping.get("シート", {})
    for t in transactions:
        date_str = t["date"].strftime("%Y/%m/%d")
        furikomi = t["furikomi_saki"]
        youto = t["youto"]
        sheet_name = t["sheet"]
        cfg = sheet_configs.get(sheet_name, {})
        cr = cfg.get("貸方", {})
        te = cfg.get("手数料", {})
        cr_kamoku = cr.get("科目", "未払費用")
        cr_hojo = cr.get("補助科目", "")
        cr_zei = cr.get("税区分", "対象外")
        te_kamoku = te.get("科目", "支払手数料")
        te_hojo = te.get("補助科目", "")
        te_zei = te.get("税区分", "課対仕入込10%")
        te_tekiyo = te.get("摘要", "サービス利用手数料")
        dr_kamoku, dr_hojo, dr_zei = get_honTai_mapping(furikomi, youto, mapping)
        rows.append(make_yayoi_row(
            date_str, dr_kamoku, dr_hojo, dr_zei, t["kingaku"],
            cr_kamoku, cr_hojo, cr_zei, t["kingaku"], furikomi,
        ))
        if t["tesuryo"] > 0:
            rows.append(make_yayoi_row(
                date_str, te_kamoku, te_hojo, te_zei, t["tesuryo"],
                cr_kamoku, cr_hojo, cr_zei, t["tesuryo"], te_tekiyo,
            ))
    return rows


# NFKC正規化で変換できないCJK互換漢字（Unicode分解マッピングなし）の変換テーブル
# CP932のIBM拡張文字（0xFA40-0xFC4B）は弥生会計が受け付けないため標準JIS文字に変換する
# 新たな文字でエラーが出た場合はここに追加する
_IBM_EXT_TABLE = str.maketrans({
    '﨑': '崎',  # 﨑→崎（尾﨑・宮﨑など）
})


def rows_to_txt(rows):
    buf = io.StringIO()
    writer = csv.writer(buf, quoting=csv.QUOTE_NONNUMERIC, lineterminator="\r\n")
    for row in rows:
        safe = [
            unicodedata.normalize("NFKC", col).translate(_IBM_EXT_TABLE)
            .encode("cp932", errors="replace").decode("cp932")
            if isinstance(col, str) else col
            for col in row
        ]
        writer.writerow(safe)
    return buf.getvalue().encode("cp932", errors="replace")


# ── マッピング変換 ─────────────────────────────────────────────────────────────

def mapping_to_df(mapping_dict, key_label):
    rows = [
        {
            key_label: k,
            "借方科目": v.get("科目", ""),
            "補助科目": v.get("補助科目", ""),
            "税区分": v.get("税区分", ""),
        }
        for k, v in mapping_dict.items()
    ]
    return pd.DataFrame(rows, columns=[key_label, "借方科目", "補助科目", "税区分"])


def df_to_mapping(df, key_label):
    result = {}
    for _, row in df.iterrows():
        k = str(row[key_label]).strip()
        if k and k != "nan":
            result[k] = {
                "科目": str(row["借方科目"]).strip() if pd.notna(row["借方科目"]) else "",
                "補助科目": str(row["補助科目"]).strip() if pd.notna(row["補助科目"]) else "",
                "税区分": str(row["税区分"]).strip() if pd.notna(row["税区分"]) else "",
            }
    return result


# ── Streamlit UI ──────────────────────────────────────────────────────────────

st.set_page_config(page_title="ラボル仕訳ツール", layout="centered")
st.title("ラボル仕訳ツール")

# セッション初期化
if "mapping" not in st.session_state:
    st.session_state.mapping = load_default_mapping()
if "transactions" not in st.session_state:
    st.session_state.transactions = []
if "file_id" not in st.session_state:
    st.session_state.file_id = None
if "mapping_ver" not in st.session_state:
    st.session_state.mapping_ver = 0

# ── ファイルアップロード ──
uploaded = st.file_uploader(
    "請求書払いサービス.xlsx をアップロード",
    type=["xlsx", "xls"],
)

file_id = (uploaded.name, uploaded.size) if uploaded else None
if st.session_state.file_id != file_id:
    st.session_state.file_id = file_id
    st.session_state.transactions = []

# ── 期間選択 ──
now = datetime.now()
c_from, c_to = st.columns(2)
with c_from:
    st.markdown("**開始**")
    cf1, cf2 = st.columns([3, 2])
    with cf1:
        y_from = st.number_input("年 ", min_value=2020, max_value=2099,
                                 value=now.year, step=1, key="y_from")
    with cf2:
        m_from = st.number_input("月 ", min_value=1, max_value=12,
                                 value=now.month, step=1, key="m_from")
with c_to:
    st.markdown("**終了**")
    ct1, ct2 = st.columns([3, 2])
    with ct1:
        y_to = st.number_input("年", min_value=2020, max_value=2099,
                               value=now.year, step=1, key="y_to")
    with ct2:
        m_to = st.number_input("月", min_value=1, max_value=12,
                               value=now.month, step=1, key="m_to")

# ── 読み込みボタン ──
if st.button("▶ 読み込み", type="primary", use_container_width=True, disabled=uploaded is None):
    try:
        uploaded.seek(0)
        excel_bytes = uploaded.read()
        transactions = load_transactions(
            excel_bytes, int(y_from), int(m_from), int(y_to), int(m_to),
            st.session_state.mapping,
        )
        st.session_state.transactions = transactions
        if not transactions:
            st.warning("指定期間に該当する取引がありません。")
    except Exception as e:
        st.error(f"読み込みエラー: {e}")
        st.session_state.transactions = []

# ── プレビュー + ダウンロード ──
if st.session_state.transactions:
    transactions = st.session_state.transactions
    mapping = st.session_state.mapping

    preview_rows = []
    for t in transactions:
        dr_kamoku, _, dr_zei = get_honTai_mapping(t["furikomi_saki"], t["youto"], mapping)
        preview_rows.append({
            "シート": t["sheet"],
            "日付": t["date"].strftime("%Y/%m/%d"),
            "振込先": t["furikomi_saki"],
            "金額": t["kingaku"],
            "手数料": t["tesuryo"],
            "用途": t["youto"],
            "借方科目(本体)": dr_kamoku,
            "税区分(本体)": dr_zei,
        })

    st.dataframe(pd.DataFrame(preview_rows), hide_index=True, use_container_width=True)

    counts = {}
    for t in transactions:
        counts[t["sheet"]] = counts.get(t["sheet"], 0) + 1
    total = len(transactions)
    tesuryo_count = sum(1 for t in transactions if t["tesuryo"] > 0)
    detail = " / ".join(f"{sn}: {n}件" for sn, n in counts.items())
    st.info(f"合計 {total}件（{detail}）  →  出力行数: {total + tesuryo_count}行")

    yf, mf, yt, mt = int(y_from), int(m_from), int(y_to), int(m_to)
    if yf == yt and mf == mt:
        fname = f"labol_仕訳_{yf}年{mf:02d}月.txt"
    else:
        fname = f"labol_仕訳_{yf}年{mf:02d}月-{yt}年{mt:02d}月.txt"

    yayoi_rows = build_yayoi_rows(transactions, mapping)
    txt_bytes = rows_to_txt(yayoi_rows)

    st.download_button(
        label=f"⬇ {fname} をダウンロード",
        data=txt_bytes,
        file_name=fname,
        mime="application/octet-stream",
        use_container_width=True,
    )

# ── マッピング設定 ──
with st.expander("⚙️ マッピング設定", expanded=False):
    tab1, tab2, tab3 = st.tabs(["用途デフォルト", "振込先例外", "シート設定"])

    with tab1:
        st.caption("用途キーワードに対応する借方科目を設定します。")
        youto_df = mapping_to_df(st.session_state.mapping.get("用途", {}), "用途")
        edited_youto = st.data_editor(
            youto_df, num_rows="dynamic", use_container_width=True,
            key=f"youto_ed_{st.session_state.mapping_ver}",
        )
        if st.button("用途設定を適用", key="apply_youto"):
            st.session_state.mapping["用途"] = df_to_mapping(edited_youto, "用途")
            st.session_state.mapping_ver += 1
            st.success("用途設定を更新しました")

    with tab2:
        st.caption("振込先名で個別に借方科目を上書き設定します。")
        ex_df = mapping_to_df(st.session_state.mapping.get("振込先例外", {}), "振込先")
        edited_ex = st.data_editor(
            ex_df, num_rows="dynamic", use_container_width=True,
            key=f"ex_ed_{st.session_state.mapping_ver}",
        )
        if st.button("振込先例外設定を適用", key="apply_ex"):
            st.session_state.mapping["振込先例外"] = df_to_mapping(edited_ex, "振込先")
            st.session_state.mapping_ver += 1
            st.success("振込先例外設定を更新しました")

    with tab3:
        st.caption("シートごとの貸方科目・手数料科目を設定します。")
        sheet_configs = st.session_state.mapping.get("シート", {})
        new_sheet_configs = {}

        for sheet_name, cfg in sheet_configs.items():
            st.markdown(f"**{sheet_name}**")
            cr = cfg.get("貸方", {})
            te = cfg.get("手数料", {})

            c1, c2, c3 = st.columns(3)
            with c1:
                cr_kamoku = st.text_input("貸方科目", value=cr.get("科目", ""),
                                          key=f"{sheet_name}_cr_kamoku")
            with c2:
                cr_hojo = st.text_input("貸方補助科目", value=cr.get("補助科目", ""),
                                        key=f"{sheet_name}_cr_hojo")
            with c3:
                cr_zei = st.text_input("貸方税区分", value=cr.get("税区分", ""),
                                       key=f"{sheet_name}_cr_zei")

            c4, c5, c6, c7 = st.columns(4)
            with c4:
                te_kamoku = st.text_input("手数料科目", value=te.get("科目", ""),
                                          key=f"{sheet_name}_te_kamoku")
            with c5:
                te_hojo = st.text_input("手数料補助科目", value=te.get("補助科目", ""),
                                        key=f"{sheet_name}_te_hojo")
            with c6:
                te_zei = st.text_input("手数料税区分", value=te.get("税区分", ""),
                                       key=f"{sheet_name}_te_zei")
            with c7:
                te_tekiyo = st.text_input("手数料摘要", value=te.get("摘要", ""),
                                          key=f"{sheet_name}_te_tekiyo")

            new_sheet_configs[sheet_name] = {
                **cfg,
                "貸方": {"科目": cr_kamoku, "補助科目": cr_hojo, "税区分": cr_zei},
                "手数料": {"科目": te_kamoku, "補助科目": te_hojo, "税区分": te_zei, "摘要": te_tekiyo},
            }
            st.divider()

        if st.button("シート設定を適用", key="apply_sheet"):
            st.session_state.mapping["シート"] = new_sheet_configs
            st.session_state.mapping_ver += 1
            st.success("シート設定を更新しました")

    st.divider()
    col1, col2 = st.columns(2)
    with col1:
        mapping_json = json.dumps(st.session_state.mapping, ensure_ascii=False, indent=2)
        st.download_button(
            "⬇ mapping.json をダウンロード",
            data=mapping_json.encode("utf-8"),
            file_name="mapping.json",
            mime="application/json",
            use_container_width=True,
        )
    with col2:
        up_mapping = st.file_uploader(
            "mapping.json をアップロード", type=["json"], key="mapping_upload"
        )
        if up_mapping:
            try:
                new_mapping = json.load(up_mapping)
                st.session_state.mapping = new_mapping
                st.session_state.mapping_ver += 1
                st.session_state.transactions = []
                st.success("マッピングを更新しました。再度「読み込み」を実行してください。")
            except Exception as e:
                st.error(f"マッピング読み込みエラー: {e}")
