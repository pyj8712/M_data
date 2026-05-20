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

    # ── 1) 원본 1행(index 0) 삭제 ──────────────────────────────────
    df = df_raw.drop(index=0).reset_index(drop=True)
    # 이제 index 0 = 원본 2행(열명), index 1 = 원본 3행, index 2+ = 원본 4행~

    # 열명 행(index 0) 참조용
    col_name_row = df.iloc[0]

    # ── 2) Sample ID = 0 인 행 삭제 (열명 행 제외한 데이터 행 대상) ──
    si_col = next(
        (col for col, name in zip(df.columns, col_name_row) if str(name).strip() == "Sample ID"),
        None,
    )
    if si_col is not None:
        header = df.iloc[:1]
        data = df.iloc[1:]
        data = data[data[si_col].astype(str).str.strip() != "0"]
        df = pd.concat([header, data], ignore_index=True)

    # ── 3) 열명 제외 나머지 행에서 값이 없거나 모두 ****인 열 삭제 ──
    data_rows = df.iloc[1:]
    cols_to_keep = data_rows.apply(
        lambda col: col.map(lambda v: pd.notna(v) and str(v).strip() != "****").any()
    )
    df = df.loc[:, cols_to_keep]

    # ── 4) "Sample Mode", "Test Panel" 열 삭제 ──────────────────────
    col_name_row = df.iloc[0]
    ALWAYS_DROP = {"Sample Mode", "Test Panel"}
    drop_cols = [col for col, name in zip(df.columns, col_name_row) if str(name).strip() in ALWAYS_DROP]
    df_result = df.drop(columns=drop_cols)

    # ── 5) 맨 왼쪽에 "No" 열 추가 (열명 행: "No", 데이터 행: 1부터 순번) ──
    no_values = ["No"] + list(range(1, len(df_result)))
    df_result.insert(0, "No", no_values)

    # ── 7) Flag 열 중 "System Error" 값이 있는 행 삭제 ─────────────
    col_name_row = df_result.iloc[0]
    flag_cols = [col for col, name in zip(df_result.columns, col_name_row) if "Flag" in str(name)]
    if flag_cols:
        header = df_result.iloc[:1]
        data = df_result.iloc[1:]
        mask = data[flag_cols].apply(lambda col: col.astype(str).str.contains("System Error", na=False)).any(axis=1)
        data = data[~mask]
        df_result = pd.concat([header, data], ignore_index=True)

    # ── 9) "Flag" 포함 열을 맨 오른쪽으로 이동 ──────────────────────
    col_name_row = df_result.iloc[0]
    flag_cols = [col for col, name in zip(df_result.columns, col_name_row) if "Flag" in str(name)]
    other_cols = [col for col in df_result.columns if col not in flag_cols]
    df_result = df_result[other_cols + flag_cols]

    # ── 10) "Time of analysis" 열 → YYYY-MM-DD 형식으로 변환 ────────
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
    st.dataframe(df_result, use_container_width=True)
    st.caption(f"{len(df_result)}행 × {len(df_result.columns)}열")

    # CSV 다운로드
    csv_buffer = io.StringIO()
    df_result.to_csv(csv_buffer, index=False, header=False, encoding="utf-8-sig")
    csv_bytes = csv_buffer.getvalue().encode("utf-8-sig")

    original_name = uploaded_file.name.rsplit(".", 1)[0]
    csv_filename = f"{original_name}.csv"

    st.download_button(
        label="CSV 파일 다운로드",
        data=csv_bytes,
        file_name=csv_filename,
        mime="text/csv",
    )
