# app_streamlit.py
# 需求: pip install streamlit pandas openpyxl requests
import streamlit as st
import pandas as pd
import requests
import io, re, difflib
from datetime import datetime

st.set_page_config(page_title="營運維修經驗回饋查詢系統（Web）", layout="wide")

def _normalize_col(s):
    s = "" if pd.isna(s) else str(s)
    s = s.replace("\ufeff", "").replace("　", " ")
    s = s.replace("\n", " ").replace("\r", " ").replace("\t", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s

def normalize_df_columns(df: pd.DataFrame) -> pd.DataFrame:
    if isinstance(df.columns, pd.MultiIndex):
        df.columns = [
            _normalize_col(" ".join("" if (x is None or (isinstance(x,float) and pd.isna(x))) else str(x) for x in tup))
            for tup in df.columns
        ]
    else:
        df.columns = [_normalize_col(c) for c in df.columns]
    return df

def pick_column(df: pd.DataFrame, candidates: list[str]):
    cols = list(df.columns)
    if not cols: return None
    def norm(s): return _normalize_col(s).lower().replace(" ", "")
    norm_map = {norm(c): c for c in cols}
    for t in [norm(x) for x in candidates]:
        if t in norm_map: return norm_map[t]
        for k, v in norm_map.items():
            if t in k or k in t: return v
    for t in [norm(x) for x in candidates]:
        m = difflib.get_close_matches(t, list(norm_map.keys()), n=1, cutoff=0.6)
        if m: return norm_map[m[0]]
    return None

SESSION = requests.Session()

def fetch_bytes_via_url(file_url: str, auth_type: str="none",
                        username: str="", password: str="",
                        login_url: str="", user_field: str="username", pass_field: str="password") -> bytes:
    if not file_url: raise ValueError("請輸入檔案網址")
    if auth_type == "none":
        r = SESSION.get(file_url, timeout=30); r.raise_for_status(); return r.content
    elif auth_type == "basic":
        r = SESSION.get(file_url, auth=(username, password), timeout=30); r.raise_for_status(); return r.content
    elif auth_type == "form":
        if not login_url: raise ValueError("表單登入需要登入網址")
        payload = {user_field or "username": username, pass_field or "password": password}
        lr = SESSION.post(login_url, data=payload, timeout=30)
        if lr.status_code >= 400: raise RuntimeError(f"登入失敗（HTTP {lr.status_code}）")
        r = SESSION.get(file_url, timeout=30); r.raise_for_status(); return r.content
    else:
        raise ValueError("未知的驗證方式")

def load_df_from_bytes(data: bytes, source_name: str="") -> pd.DataFrame:
    lower = (source_name or "").lower()
    try:
        if lower.endswith(".csv"):
            df = pd.read_csv(io.BytesIO(data), encoding="utf-8-sig")
        elif lower.endswith(".xls") or lower.endswith(".xlsx"):
            df = pd.read_excel(io.BytesIO(data))
        else:
            try:
                df = pd.read_excel(io.BytesIO(data))
            except Exception:
                df = pd.read_csv(io.BytesIO(data), encoding="utf-8-sig")
    except Exception as e:
        raise RuntimeError(f"讀檔失敗：{e}")
    return normalize_df_columns(df).dropna(axis=0, how="all").dropna(axis=1, how="all")

def compute_mapping(df: pd.DataFrame):
    return (
        pick_column(df, ["系統別", "系統類別", "系統"]),
        pick_column(df, ["子系統", "子 系統", "子-系統"]),
        pick_column(df, ["設備名稱", "設備", "設備項目", "機電設備"]),
    )

def fulltext_mask(df_in: pd.DataFrame, keywords: list[str], use_regex: bool, case_sensitive: bool, op_and: bool=True) -> pd.Series:
    if not keywords: return pd.Series([True]*len(df_in), index=df_in.index)
    text_df = df_in.astype(str)
    mask = pd.Series([True]*len(text_df), index=text_df.index) if op_and else pd.Series([False]*len(text_df), index=text_df.index)
    for kw in keywords:
        if not kw: continue
        hit_any = text_df.apply(lambda col: col.str.contains(kw, regex=use_regex, case=case_sensitive, na=False), axis=0).any(axis=1)
        mask = (mask & hit_any) if op_and else (mask | hit_any)
    return mask

st.sidebar.header("資料來源（線上 / 上傳）")
tab1, tab2 = st.sidebar.tabs(["🔗 網址載入", "📤 檔案上傳"])

with tab1:
    file_url = st.text_input("檔案網址", placeholder="https://.../file.xlsx 或 .csv")
    auth_type = st.selectbox("驗證方式", ["none", "basic", "form"])
    c1, c2 = st.columns(2)
    with c1: username = st.text_input("帳號", value="")
    with c2: password = st.text_input("密碼", value="", type="password")
    if auth_type == "form":
        login_url = st.text_input("登入網址（表單）", placeholder="https://.../login")
        cc1, cc2 = st.columns(2)
        with cc1: user_field = st.text_input("帳號欄位名", value="username")
        with cc2: pass_field = st.text_input("密碼欄位名", value="password")
    else:
        login_url, user_field, pass_field = "", "username", "password"
    btn_load_url = st.button("從網址載入", type="primary", use_container_width=True)

with tab2:
    uploaded = st.file_uploader("上傳 Excel 或 CSV", type=["xlsx", "xls", "csv"])

if "df" not in st.session_state:
    st.session_state.df = pd.DataFrame()
    st.session_state.COL_SYS = st.session_state.COL_SUBSYS = st.session_state.COL_EQUIP = None

def apply_df(df_new: pd.DataFrame):
    st.session_state.df = df_new.copy()
    st.session_state.COL_SYS, st.session_state.COL_SUBSYS, st.session_state.COL_EQUIP = compute_mapping(df_new)

if btn_load_url and file_url:
    try:
        raw = fetch_bytes_via_url(file_url, auth_type, username, password, login_url, user_field, pass_field)
        apply_df(load_df_from_bytes(raw, file_url))
        st.sidebar.success("從網址載入成功！")
    except Exception as e:
        st.sidebar.error(str(e))

if uploaded is not None:
    try:
        if uploaded.name.lower().endswith(".csv"):
            df_new = pd.read_csv(uploaded, encoding="utf-8-sig")
        else:
            df_new = pd.read_excel(uploaded)
        apply_df(normalize_df_columns(df_new).dropna(axis=0, how="all").dropna(axis=1, how="all"))
        st.sidebar.success("上傳成功！")
    except Exception as e:
        st.sidebar.error(str(e))

df = st.session_state.df
st.title("營運維修經驗回饋查詢系統（Web）")
if df.empty:
    st.info("請先在左側載入資料（網址或上傳）。支援 .xlsx / .xls / .csv。")
    st.stop()

COL_SYS, COL_SUBSYS, COL_EQUIP = st.session_state.COL_SYS, st.session_state.COL_SUBSYS, st.session_state.COL_EQUIP

with st.expander("🔎 篩選與搜尋", expanded=True):
    colA, colB, colC, colD = st.columns([1.2, 1.2, 1.2, 2.4])
    with colA:
        sel_sys = st.selectbox(f"系統別{'（欄位不存在）' if not COL_SYS else ''}",
                               ["（全部）"] + (sorted(df[COL_SYS].dropna().astype(str).unique()) if COL_SYS else []))
    df_sys = df if (not COL_SYS or sel_sys == "（全部）") else df[df[COL_SYS].astype(str) == sel_sys]
    with colB:
        sub_opts = sorted(df_sys[COL_SUBSYS].dropna().astype(str).unique()) if COL_SUBSYS else []
        sel_sub = st.selectbox(f"子系統{'（欄位不存在）' if not COL_SUBSYS else ''}",
                               ["（全部）"] + sub_opts)
    df_sys_sub = df_sys if (not COL_SUBSYS or sel_sub == "（全部）") else df_sys[df_sys[COL_SUBSYS].astype(str) == sel_sub]
    with colC:
        equip_opts = sorted(df_sys_sub[COL_EQUIP].dropna().astype(str).unique()) if COL_EQUIP else []
        sel_equip = st.selectbox(f"設備名稱{'（欄位不存在）' if not COL_EQUIP else ''}",
                                 ["（全部）"] + equip_opts)
    with colD:
        kw = st.text_input("關鍵字（全欄位；空白分隔多詞）", placeholder="例：雷擊 UPS 外罩")
        c1, c2, c3 = st.columns(3)
        with c1: mode = st.radio("多詞邏輯", ["AND", "OR"], horizontal=True)
        with c2: use_regex = st.checkbox("Regex", value=False)
        with c3: case_sensitive = st.checkbox("區分大小寫", value=False)

filtered = df.copy()
if COL_SYS and sel_sys != "（全部）":   filtered = filtered[filtered[COL_SYS].astype(str) == sel_sys]
if COL_SUBSYS and sel_sub != "（全部）": filtered = filtered[filtered[COL_SUBSYS].astype(str) == sel_sub]
if COL_EQUIP and sel_equip != "（全部）": filtered = filtered[filtered[COL_EQUIP].astype(str) == sel_equip]
if kw.strip():
    words = [w for w in re.split(r"\s+", kw.strip()) if w]
    mask = fulltext_mask(filtered, words, use_regex, case_sensitive, op_and=(mode=="AND"))
    filtered = filtered[mask]

st.caption(f"目前共 **{len(filtered)}** 筆（原始 {len(df)} 筆）")
st.dataframe(filtered, use_container_width=True, hide_index=True)

csv_bytes = filtered.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")
excel_buf = io.BytesIO()
with pd.ExcelWriter(excel_buf, engine="openpyxl") as w:
    filtered.to_excel(w, index=False, sheet_name="查詢結果")
excel_bytes = excel_buf.getvalue()

c_dl1, c_dl2 = st.columns(2)
with c_dl1:
    st.download_button("下載 CSV", data=csv_bytes,
        file_name=f"查詢結果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
        mime="text/csv", use_container_width=True)
with c_dl2:
    st.download_button("下載 Excel", data=excel_bytes,
        file_name=f"查詢結果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True)

with st.expander("🧭 欄位偵測結果（除錯用）"):
    st.write({
        "系統別": COL_SYS,
        "子系統": COL_SUBSYS,
        "設備名稱": COL_EQUIP,
    })
    st.write("所有欄位：", list(df.columns))
