import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="엑셀/CSV 변환기", layout="wide")
st.title("엑셀/CSV 변환기")
st.caption("4행부터 값이 없는 열을 자동으로 삭제하고 CSV로 저장합니다.")

uploaded_file = st.file_uploader("파일을 업로드하세요", type=["xlsx", "xls", "csv"])

if uploaded_file:
    is_csv = uploaded_file.name.lower().endswith(".csv")
    df_raw = None

    if is_csv:
        # CSV 인코딩 자동 감지
        raw_bytes = uploaded_file.read()
        last_error = None
        for enc in ("utf-16", "utf-16-le", "utf-16-be", "utf-8-sig", "utf-8", "cp949", "euc-kr", "latin-1"):
            try:
                df_raw = pd.read_csv(
                    io.BytesIO(raw_bytes),
                    header=None,
                    encoding=enc,
                    sep=None,
                    engine="python",
                    on_bad_lines="skip",
                )
                break
            except Exception as e:
                last_error = e
                continue
        if df_raw is None:
            st.error(f"CSV 파일을 읽을 수 없습니다.\n\n오류: {last_error}")
            st.stop()
    else:
        # 시트 선택
        xl = pd.ExcelFile(uploaded_file)
        sheet_names = xl.sheet_names
        sheet = st.selectbox("시트 선택", sheet_names) if len(sheet_names) > 1 else sheet_names[0]

        # 원본 데이터 읽기 (헤더 없이 읽어서 행 번호 기준으로 처리)
        df_raw = pd.read_excel(uploaded_file, sheet_name=sheet, header=None)

    # ── 0) FV 열(엑셀 열 알파벳) 이후의 열 삭제 (최우선) ───────────
    def excel_col_to_idx(col_str):
        result = 0
        for ch in col_str.upper():
            result = result * 26 + (ord(ch) - ord("A") + 1)
        return result - 1  # 0-based

    fv_idx = excel_col_to_idx("FV")  # 177 (0-based)
    if len(df_raw.columns) > fv_idx + 1:
        df_raw = df_raw.iloc[:, : fv_idx + 1]

    # ── 1) 원본 1행(index 0) 삭제 ──────────────────────────────────
    df = df_raw.drop(index=0).reset_index(drop=True)
    # 이제 index 0 = 원본 2행(열명), index 1 = 원본 3행, index 2+ = 원본 4행~

    # 열명 행(index 0) 참조용
    col_name_row = df.iloc[0]

    # ── 2) Sample ID = 0 인 행 삭제 ────────────────────────────────
    si_col = next(
        (col for col, name in zip(df.columns, col_name_row) if str(name).strip() == "Sample ID"),
        None,
    )
    if si_col is not None:
        header = df.iloc[:1]
        data = df.iloc[1:]
        data = data[data[si_col].astype(str).str.strip() != "0"]
        df = pd.concat([header, data], ignore_index=True)

    # ── 3) "Sample Mode", "Test Panel" 열 삭제 ──────────────────────
    col_name_row = df.iloc[0]
    ALWAYS_DROP = {"Sample Mode", "Test Panel"}
    drop_cols = [col for col, name in zip(df.columns, col_name_row) if str(name).strip() in ALWAYS_DROP]
    df = df.drop(columns=drop_cols)

    # ── 4) PMN% 값이 있는 행은 PMN%~마지막 열 데이터를 오른쪽으로 2열 이동 ──
    df = df.astype(object)
    col_name_row = df.iloc[0]
    pmn_col = next(
        (col for col, name in zip(df.columns, col_name_row) if str(name).strip() == "PMN%"),
        None,
    )
    if pmn_col is not None:
        pmn_pos = df.columns.get_loc(pmn_col)
        new_col1 = len(df.columns)
        new_col2 = len(df.columns) + 1
        df[new_col1] = None
        df[new_col2] = None
        shift_cols = list(df.columns[pmn_pos: -2])
        for idx in df.index[1:]:
            val = df.at[idx, pmn_col]
            if pd.notna(val) and str(val).strip() not in ("", "None", "nan"):
                row_vals = df.loc[idx, shift_cols].tolist()
                target_cols = list(df.columns[pmn_pos + 2: pmn_pos + 2 + len(shift_cols)])
                for tc, v in zip(target_cols, row_vals):
                    df.at[idx, tc] = v
                df.at[idx, df.columns[pmn_pos]] = None
                df.at[idx, df.columns[pmn_pos + 1]] = None
        df.columns = range(len(df.columns))

    # ── 5) 열명 제외 값이 없거나 모두 ****인 열 삭제 ───────────────
    data_rows = df.iloc[1:]
    cols_to_keep = data_rows.apply(
        lambda col: col.map(lambda v: pd.notna(v) and str(v).strip() != "****").any()
    )
    df = df.loc[:, cols_to_keep]

    # ── 6) NRBC#, NRBC% 중복 열 비교 후 오른쪽 열 삭제 ────────────
    col_name_row = df.iloc[0].astype(str)
    drop_extra = []
    for target_name in ("NRBC#", "NRBC%"):
        matched = [col for col, name in zip(df.columns, col_name_row) if str(name).strip() == target_name]
        if len(matched) >= 2:
            left, right = matched[0], matched[1]
            data = df.iloc[1:]
            if data[left].astype(str).reset_index(drop=True).equals(data[right].astype(str).reset_index(drop=True)):
                drop_extra.append(right)
    if drop_extra:
        df = df.drop(columns=drop_extra)

    # ── 7) 4열 이후 모든 값이 0 또는 ****인 행 삭제 ────────────────
    df_result = df.reset_index(drop=True)
    df_result.columns = range(len(df_result.columns))
    if len(df_result.columns) > 3:
        header = df_result.iloc[:1]
        data = df_result.iloc[1:]
        target_cols = df_result.columns[3:]
        def is_zero_or_star(v):
            if pd.isna(v):
                return True
            s = str(v).strip()
            if s in ("", "None", "nan", "****"):
                return True
            try:
                return float(s) == 0
            except Exception:
                return False
        all_zero_star = data[target_cols].apply(lambda col: col.map(is_zero_or_star)).all(axis=1)
        data = data[~all_zero_star]
        df_result = pd.concat([header, data], ignore_index=True)

    # ── 8) 맨 왼쪽에 "No" 열 추가 ──────────────────────────────────
    no_values = ["No"] + list(range(1, len(df_result)))
    df_result.insert(0, "No", no_values)

    # ── 9) "Time of analysis" 열 → YYYY-MM-DD 형식으로 변환 ─────────
    col_name_row = df_result.iloc[0]
    toa_col = next(
        (col for col, name in zip(df_result.columns, col_name_row) if str(name).strip() == "Time of analysis"),
        None,
    )
    if toa_col is not None:
        def to_date(val):
            s = str(val).strip()
            s = s.replace("오전", "AM").replace("오후", "PM")
            for fmt in ("%Y-%m-%d %p %I:%M:%S", "%Y-%m-%d %p %I:%M", "%Y-%m-%d"):
                try:
                    return pd.to_datetime(s, format=fmt).strftime("%Y-%m-%d")
                except Exception:
                    pass
            try:
                return pd.to_datetime(s, errors="coerce").strftime("%Y-%m-%d")
            except Exception:
                return val
        data_idx = df_result.index[1:]
        df_result.loc[data_idx, toa_col] = df_result.loc[data_idx, toa_col].apply(to_date)

    st.subheader("미리보기")

    # Sample ID 중복 행 강조
    col_name_row = df_result.iloc[0]
    si_disp_col = next(
        (col for col, name in zip(df_result.columns, col_name_row) if str(name).strip() == "Sample ID"),
        None,
    )
    if si_disp_col is not None:
        data_part = df_result.iloc[1:]
        dup_indices = set(data_part[data_part[si_disp_col].duplicated(keep=False)].index)

        def highlight_dup(row):
            if row.name in dup_indices:
                return ["background-color: #FFD580"] * len(row)
            return [""] * len(row)

        total_cells = df_result.shape[0] * df_result.shape[1]
        pd.set_option("styler.render.max_elements", total_cells + 1)
        st.dataframe(df_result.style.apply(highlight_dup, axis=1), use_container_width=True)
    else:
        st.dataframe(df_result, use_container_width=True)

    st.caption(f"{len(df_result)}행 × {len(df_result.columns)}열")

    # CSV 다운로드
    csv_buffer = io.StringIO()
    df_result.to_csv(csv_buffer, index=False, header=False, encoding="utf-8-sig")
    csv_bytes = csv_buffer.getvalue().encode("utf-8-sig")

    # 파일명: 마지막 행의 Time of analysis - No 값
    last_row = df_result.iloc[-1]
    col_name_row = df_result.iloc[0]
    toa_col2 = next((col for col, name in zip(df_result.columns, col_name_row) if str(name).strip() == "Time of analysis"), None)
    last_toa = str(last_row[toa_col2]).strip() if toa_col2 is not None else ""
    last_no = str(last_row["No"]).strip() if "No" in df_result.columns else ""
    csv_filename = f"{last_toa}({last_no}).csv"

    st.download_button(
        label="CSV 파일 다운로드",
        data=csv_bytes,
        file_name=csv_filename,
        mime="text/csv",
    )
