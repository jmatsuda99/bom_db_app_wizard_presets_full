import streamlit as st
import pandas as pd
import numpy as np
import sqlite3, json
from io import BytesIO
from datetime import date, datetime

st.set_page_config(page_title="BOM Builder — 完全版（Excel出力対応）", layout="wide")
st.title("BOM Builder — ウィザード（プリセット＋CSV/Excel出力）")

DB_PATH = st.secrets.get("DB_PATH", "bom_master.db")

@st.cache_resource
def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)

# ---- Helpers (settings, presets, history, fx) ----
def get_setting(key: str, default=None):
    con = get_conn()
    row = con.execute("SELECT value FROM app_settings WHERE key=?;", (key,)).fetchone()
    if row is None: return default
    try: return json.loads(row[0])
    except Exception: return row[0]

def set_setting(key: str, value):
    con = get_conn()
    con.execute("INSERT OR REPLACE INTO app_settings(key,value) VALUES (?,?);", (key, json.dumps(value, ensure_ascii=False)))
    con.commit()

def list_presets(kind: str):
    con = get_conn()
    return pd.read_sql_query("SELECT id, name, kind, payload, created_at FROM presets WHERE kind=? ORDER BY id DESC;", con, params=(kind,))

def save_preset(name: str, kind: str, payload: dict):
    con = get_conn()
    con.execute("INSERT INTO presets(name,kind,payload,created_at) VALUES (?,?,?,?);",
                (name, kind, json.dumps(payload, ensure_ascii=False), datetime.utcnow().isoformat()))
    con.commit()

def update_preset(pid: int, name: str, payload: dict):
    con = get_conn()
    con.execute("UPDATE presets SET name=?, payload=?, created_at=? WHERE id=?;",
                (name, json.dumps(payload, ensure_ascii=False), datetime.utcnow().isoformat(), pid))
    con.commit()

def delete_preset(pid: int):
    con = get_conn()
    con.execute("DELETE FROM presets WHERE id=?;", (pid,))
    con.commit()

def import_presets_from_csv(df_csv: pd.DataFrame, overwrite_by_name: bool):
    required = {"name","kind","payload"}
    if not required.issubset(set([c.lower() for c in df_csv.columns])):
        raise ValueError("CSVに name, kind, payload 列が必要です（payloadはJSON文字列）。")
    cols = {c: c.lower() for c in df_csv.columns}
    df = df_csv.rename(columns=cols)
    con = get_conn(); cur = con.cursor()
    for _, row in df.iterrows():
        name = str(row["name"]); kind = str(row["kind"]); payload = row["payload"]
        json.loads(payload)  # validate
        if overwrite_by_name:
            cur.execute("SELECT id FROM presets WHERE name=? AND kind=?;", (name, kind))
            r = cur.fetchone()
            if r:
                cur.execute("UPDATE presets SET payload=?, created_at=? WHERE id=?;", (payload, datetime.utcnow().isoformat(), r[0]))
            else:
                cur.execute("INSERT INTO presets(name,kind,payload,created_at) VALUES (?,?,?,?);", (name, kind, payload, datetime.utcnow().isoformat()))
        else:
            cur.execute("INSERT INTO presets(name,kind,payload,created_at) VALUES (?,?,?,?);", (name, kind, payload, datetime.utcnow().isoformat()))
    con.commit()

def export_presets_to_csv(kind: str) -> bytes:
    df = list_presets(kind)
    return df.to_csv(index=False).encode("utf-8-sig")

def log_history(action: str, details: dict):
    con = get_conn()
    con.execute("INSERT INTO history_log(action, at, details) VALUES (?,?,?);",
                (action, datetime.utcnow().isoformat(), json.dumps(details, ensure_ascii=False)))
    con.commit()

def fetch_master(include_id=False):
    con = get_conn()
    cols = "id, part_id, name, category1, category2, unit, unit_price, base_qty, per_year, per_kwh, currency, source_row" if include_id else "part_id, name, category1, category2, unit, unit_price, base_qty, per_year, per_kwh, currency, source_row"
    df = pd.read_sql_query(f"SELECT {cols} FROM parts", con)
    if include_id:
        df = df.rename(columns={
            "id":"ID","part_id":"Part ID","name":"Name","category1":"Category1","category2":"Category2",
            "unit":"Unit","unit_price":"Unit Price","base_qty":"Base Qty","per_year":"Per Year","per_kwh":"Per kWh",
            "currency":"Currency","source_row":"Source Row"
        })
    else:
        df = df.rename(columns={
            "part_id":"Part ID","name":"Name","category1":"Category1","category2":"Category2",
            "unit":"Unit","unit_price":"Unit Price","base_qty":"Base Qty","per_year":"Per Year","per_kwh":"Per kWh",
            "currency":"Currency","source_row":"Source Row"
        })
    return df

def get_fx_rate(rate_date: str):
    con = get_conn()
    row = con.execute("SELECT rate FROM fx_rates WHERE rate_date=?;", (rate_date,)).fetchone()
    if row: return row[0]
    row = con.execute("SELECT rate FROM fx_rates ORDER BY rate_date DESC LIMIT 1;").fetchone()
    return row[0] if row else 0.0

# --- Sidebar: operator + FX + rounding defaults ---
with st.sidebar:
    st.header("共通設定")
    operator = st.text_input("お名前 / イニシャル（履歴用）", value="")
    fx_date = st.date_input("FXレート日付 (USD→JPY)", value=date.today())
    rate = get_fx_rate(fx_date.isoformat())
    st.metric("適用レート (USDJPY)", f"{rate:,.3f}")
    st.markdown("---")
    st.subheader("端数処理の既定値")
    def_round = get_setting("rounding_method", "なし")
    def_prec = int(get_setting("rounding_precision", 0))
    new_round = st.selectbox("既定：端数処理", options=["なし","四捨五入","切り上げ","切り捨て"], index=["なし","四捨五入","切り上げ","切り捨て"].index(def_round))
    new_prec = st.number_input("既定：小数位（四捨五入時）", min_value=0, value=def_prec, step=1)
    if st.button("既定値を保存"):
        set_setting("rounding_method", new_round)
        set_setting("rounding_precision", int(new_prec))
        st.success("端数処理の既定値を保存しました。")

# --- Session state ---
if "step" not in st.session_state: st.session_state.step = 1
if "selected_cols" not in st.session_state:
    st.session_state.selected_cols = ["Part ID","Name","Category1","Category2","Unit","Currency","Unit Price","Quantity","Line Total USD","Line Total JPY"]
if "selected_rows" not in st.session_state: st.session_state.selected_rows = None
if "final_df" not in st.session_state: st.session_state.final_df = None
if "col_order" not in st.session_state: st.session_state.col_order = list(st.session_state.selected_cols)
if "header_map" not in st.session_state: st.session_state.header_map = {}
if "rounding" not in st.session_state: st.session_state.rounding = get_setting("rounding_method", "なし")
if "precision" not in st.session_state: st.session_state.precision = int(get_setting("rounding_precision", 0))

def go(step): st.session_state.step = step

st.markdown(f"### ステップ {st.session_state.step} / 4")
master = fetch_master()

# ---- STEP 1 ----
if st.session_state.step == 1:
    st.subheader("1) 出力したい項目を選択")
    with st.expander("列の選択（出力に含める列）", expanded=True):
        all_cols = ["Part ID","Name","Category1","Category2","Unit","Currency","Unit Price","Base Qty","Per Year","Per kWh","Quantity","Line Total USD","Line Total JPY"]
        st.session_state.selected_cols = st.multiselect("出力列（ドラッグで順序変更可）", options=all_cols, default=st.session_state.selected_cols)
        st.session_state.col_order = list(st.session_state.selected_cols)
        st.caption("※ Quantity / Line Total は後段で計算・確定されます。")

    st.markdown("#### 行の選択（フィルタ→チェック）")
    colf1, colf2, colf3 = st.columns([1,1,2])
    with colf1:
        cat1_sel = st.multiselect("Category1", sorted(x for x in master["Category1"].dropna().unique() if str(x)!=""))
    with colf2:
        cat2_sel = st.multiselect("Category2", sorted(x for x in master["Category2"].dropna().unique() if str(x)!=""))
    with colf3:
        kw = st.text_input("名称キーワード", value="")

    filtered = master.copy()
    if cat1_sel: filtered = filtered[filtered["Category1"].isin(cat1_sel)]
    if cat2_sel: filtered = filtered[filtered["Category2"].isin(cat2_sel)]
    if kw.strip(): filtered = filtered[filtered["Name"].astype(str).str.lower().str.contains(kw.strip().lower())]

    filtered = filtered.copy()
    filtered["Selected"] = True
    st.caption("必要に応じてチェックを外して、出力対象を絞り込みます。")
    edited = st.data_editor(
        filtered[["Selected","Part ID","Name","Category1","Category2","Unit","Currency","Unit Price","Base Qty","Per Year","Per kWh"]],
        num_rows="dynamic",
        use_container_width=True,
        column_config={"Selected": st.column_config.CheckboxColumn("選択")},
        hide_index=True
    )
    if st.button("次へ ▶（選択を仮確定）", type="primary"):
        sel = edited[edited["Selected"] == True].copy()
        if sel.empty:
            st.warning("少なくとも1件選択してください。")
        else:
            st.session_state.selected_rows = sel.reset_index(drop=True)
            go(2)

# ---- STEP 2 ----
elif st.session_state.step == 2:
    st.subheader("2) 選択項目の確認と入力（年数・kWh・数量）＋ 端数処理")
    sel = st.session_state.selected_rows.copy()

    colA, colB, colC, colD = st.columns(4)
    with colA:
        years = st.number_input("年数 (years)", min_value=0.0, value=1.0, step=1.0)
    with colB:
        capacity = st.number_input("容量 (kWh)", min_value=0.0, value=0.0, step=10.0)
    with colC:
        st.session_state.rounding = st.selectbox("端数処理", options=["なし","四捨五入","切り上げ","切り捨て"], index=["なし","四捨五入","切り上げ","切り捨て"].index(st.session_state.rounding))
    with colD:
        st.session_state.precision = st.number_input("小数位（四捨五入時）", min_value=0, value=int(st.session_state.precision), step=1)

    rounding = st.session_state.rounding
    precision = int(st.session_state.precision)

    qty = (sel["Base Qty"] + sel["Per Year"]*years + sel["Per kWh"]*capacity)

    if rounding == "四捨五入":
        qty = qty.round(precision)
    elif rounding == "切り上げ":
        factor = 10 ** precision
        qty = np.ceil(qty * factor) / factor
    elif rounding == "切り捨て":
        factor = 10 ** precision
        qty = np.floor(qty * factor) / factor
    sel["Quantity"] = qty

    sel["Line Total USD"] = (sel["Unit Price"] * sel["Quantity"]).round(0)
    sel["Line Total JPY"] = (sel["Line Total USD"] * rate).round(0)

    editable = st.data_editor(
        sel[["Part ID","Name","Category1","Category2","Unit","Currency","Unit Price","Base Qty","Per Year","Per kWh","Quantity","Line Total USD","Line Total JPY"]],
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "Quantity": st.column_config.NumberColumn("数量", step=0.1, format="%.3f"),
            "Unit Price": st.column_config.NumberColumn("単価(USD)", step=1, format="%.0f"),
        },
        hide_index=True
    )
    editable["Line Total USD"] = (editable["Unit Price"] * editable["Quantity"]).round(0)
    editable["Line Total JPY"] = (editable["Line Total USD"] * rate).round(0)

    c1, c2, c3 = st.columns(3)
    c1.metric("件数", f"{len(editable):,}")
    c2.metric("小計 USD", f"USD {int(editable['Line Total USD'].sum()):,}")
    c3.metric("小計 JPY", f"JPY {int(editable['Line Total JPY'].sum()):,}")

    col_btn1, col_btn2 = st.columns(2)
    with col_btn1:
        if st.button("◀ 戻る（選択やり直し）"):
            go(1)
    with col_btn2:
        if st.button("次へ ▶（入力を仮確定）", type="primary"):
            st.session_state.final_df = editable.copy().reset_index(drop=True)
            go(3)

# ---- STEP 3 ----
elif st.session_state.step == 3:
    st.subheader("3) 確定プレビュー ＋ 列順・ヘッダー名の最終調整 ＋ プリセット管理")
    final_df = st.session_state.final_df.copy()

    st.markdown("#### 列の順序（ドラッグで変更可能）")
    available_cols = [c for c in st.session_state.selected_cols if c in final_df.columns]
    st.session_state.col_order = st.multiselect("エクスポート列の順序", options=available_cols, default=st.session_state.col_order)

    st.markdown("#### ヘッダー名の変更（任意）")
    map_df = pd.DataFrame({
        "Original": st.session_state.col_order,
        "Header (export)": [st.session_state.header_map.get(c, c) for c in st.session_state.col_order]
    })
    map_edit = st.data_editor(map_df, num_rows="dynamic", use_container_width=True, column_config={"Original": st.column_config.TextColumn(disabled=True)})
    for _, r in map_edit.iterrows():
        st.session_state.header_map[str(r["Original"])] = str(r["Header (export)"])

    st.markdown("---")
    st.subheader("プリセット（列順＋ヘッダー）")
    colps1, colps2, colps3 = st.columns([2,1,1])
    with colps1:
        preset_name = st.text_input("新規プリセット名")
        if st.button("新規保存"):
            payload = {"col_order": st.session_state.col_order, "header_map": st.session_state.header_map}
            save_preset(preset_name or f"preset-{datetime.utcnow().isoformat()}", "export_columns", payload)
            st.success("プリセットを保存しました。")
    with colps2:
        presets = list_presets("export_columns")
        if not presets.empty:
            sel_label = st.selectbox("プリセット選択（読込/上書き/削除）", options=[f"{row['id']}: {row['name']}" for _, row in presets.iterrows()])
            pid = int(sel_label.split(":")[0])
            new_name = st.text_input("プリセット名（上書き時に変更可）", value=sel_label.split(": ",1)[1])
            c1, c2, c3 = st.columns(3)
            with c1:
                if st.button("読込"):
                    row = presets[presets["id"] == pid].iloc[0]
                    payload = json.loads(row["payload"])
                    st.session_state.col_order = payload.get("col_order", st.session_state.col_order)
                    st.session_state.header_map = payload.get("header_map", st.session_state.header_map)
                    st.success("プリセットを読み込みました。")
            with c2:
                if st.button("上書き保存"):
                    payload = {"col_order": st.session_state.col_order, "header_map": st.session_state.header_map}
                    update_preset(pid, new_name or sel_label, payload)
                    st.success("プリセットを上書き保存しました。")
            with c3:
                if st.button("削除"):
                    delete_preset(pid)
                    st.success("プリセットを削除しました。")
    with colps3:
        st.markdown("**CSV入出力**")
        exp = st.download_button("プリセットCSVエクスポート", data=export_presets_to_csv("export_columns"), file_name="presets_export.csv", mime="text/csv")
        up = st.file_uploader("CSVインポート", type=["csv"])
        overwrite = st.checkbox("同名(kind含む)が存在する場合は上書き", value=True)
        if st.button("CSVインポート実行"):
            if up is None:
                st.warning("CSVファイルを選択してください。")
            else:
                df_csv = pd.read_csv(up)
                try:
                    import_presets_from_csv(df_csv, overwrite_by_name=overwrite)
                    st.success("CSVからプリセットをインポートしました。")
                except Exception as e:
                    st.error(f"インポート失敗: {e}")

    # Apply and preview
    preview_cols = [c for c in st.session_state.col_order if c in final_df.columns]
    renamed_cols = [st.session_state.header_map.get(c, c) for c in preview_cols]
    preview_df = final_df[preview_cols].copy()
    preview_df.columns = renamed_cols

    st.markdown("#### プレビュー（編集不可）")
    st.dataframe(preview_df, use_container_width=True)

    c1, c2 = st.columns(2)
    c1.metric("件数", f"{len(final_df):,}")
    total_jpy = int(final_df.get("Line Total JPY", pd.Series([0])).sum())
    c2.metric("合計 JPY", f"JPY {total_jpy:,}")

    col_btn1, col_btn2 = st.columns(2)
    with col_btn1:
        if st.button("◀ 戻る（数量など修正）"):
            go(2)
    with col_btn2:
        if st.button("次へ ▶（エクスポートへ）", type="primary"):
            go(4)

# ---- STEP 4 ----
elif st.session_state.step == 4:
    st.subheader("4) エクスポート or 修正")
    final_df = st.session_state.final_df.copy()
    export_cols = [c for c in st.session_state.col_order if c in final_df.columns]
    header_map = st.session_state.header_map
    out_cols = [header_map.get(c, c) for c in export_cols]
    export_df = final_df[export_cols].copy()
    export_df.columns = out_cols

    # 選択式：CSV or Excel
    fmt = st.radio("出力形式を選択", options=["CSV","Excel (.xlsx)"], index=1, horizontal=True)

    def to_excel_bytes(df_out: pd.DataFrame) -> bytes:
        out = BytesIO()
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            df_out.to_excel(writer, index=False, sheet_name="BOM")
            usd_sub = int(final_df.get("Line Total USD", pd.Series([0])).sum())
            jpy_sub = int(final_df.get("Line Total JPY", pd.Series([0])).sum())
            summary = pd.DataFrame({
                "項目":["件数","USD小計","JPY小計","適用レート(USDJPY)","出力者"],
                "値":[len(final_df), usd_sub, jpy_sub, rate, st.session_state.get("operator","")]
            })
            summary.to_excel(writer, index=False, sheet_name="Summary")
        return out.getvalue()

    colx1, colx2, colx3 = st.columns(3)
    with colx1:
        if st.button("◀ 戻る（列順・ヘッダー調整）"):
            go(3)
    with colx2:
        if fmt == "CSV":
            fname_csv = "bom_selected.csv"
            csv_bytes = export_df.to_csv(index=False).encode("utf-8-sig")
            if st.download_button("CSVでダウンロード", data=csv_bytes, file_name=fname_csv, mime="text/csv"):
                log_history("export_bom", {"rows": int(len(final_df)), "file": fname_csv, "by": st.session_state.get("operator","")})
        else:
            st.write("　")  # spacing
    with colx3:
        if fmt == "Excel (.xlsx)":
            fname_xlsx = "bom_selected.xlsx"
            xlsx_bytes = to_excel_bytes(export_df)
            if st.download_button("Excelでダウンロード", data=xlsx_bytes, file_name=fname_xlsx, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"):
                log_history("export_bom", {"rows": int(len(final_df)), "file": fname_xlsx, "by": st.session_state.get("operator","")})
        else:
            st.write("　")

st.markdown("---")
with st.expander("現在の設定", expanded=False):
    st.write("端数処理既定:", get_setting("rounding_method","なし"), "/ 小数位:", get_setting("rounding_precision",0))
    st.write("現在の順序:", st.session_state.get("col_order"))
    st.write("ヘッダーマップ:", st.session_state.get("header_map"))