import pandas as pd
import sys
import os
from pathlib import Path


TEST_ITEMS = [
    "WBC", "RBC", "HGB", "HCT", "MCV", "MCH", "MCHC", "PLT", "PCT", "PDW",
    "P-LCC", "Lym#", "Mon#", "Eos#", "Bas#", "Neu%", "Lym%", "Mon%",
    "RDW-CV", "RDW-SD", "MPV", "Eos%", "Bas%", "NRBC#", "NRBC%",
    "PLT-I", "PLT-H", "WBC-D", "TNC-D", "WBC-N", "TNC-N",
    "HFC#", "HFC%", "IME#", "H-NR%", "L-NR%", "NLR", "PLR",
    "InR#", "InR%", "Micro#", "Micro%", "Macro#", "Macro%", "PDW-SD",
    "Neu-X", "Neu-Y", "Neu-Z", "Lym-X", "Lym-Y", "Lym-Z",
    "Mon-X", "Mon-Y", "Mon-Z", "SRBC", "LRBC",
    "HF-MCV", "HF-LYM%", "HF-LYM#", "UHF-LYM%", "UHF-LYM#",
    "SMCV", "LMCV", "IPF-D", "RET#-D", "RET%-D", "IRF-D", "LFR-D", "MFR-D", "HFR-D"
]


def convert(input_path: str, output_path: str | None = None):
    ext = Path(input_path).suffix.lower()

    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(input_path, dtype=str)
    elif ext == ".csv":
        # try UTF-8-SIG first (Excel CSV with BOM), fall back to cp949
        try:
            df = pd.read_csv(input_path, dtype=str, encoding="utf-8-sig")
        except UnicodeDecodeError:
            df = pd.read_csv(input_path, dtype=str, encoding="cp949")
    else:
        raise ValueError(f"지원하지 않는 파일 형식입니다: {ext}")

    df.columns = df.columns.str.strip()

    # locate required columns (flexible name matching)
    col_map = {}
    for col in df.columns:
        c = col.strip()
        if c == "순번":
            col_map["순번"] = col
        elif c == "검체번호":
            col_map["검체번호"] = col
        elif c == "결과일시" and "결과일시" not in col_map:
            col_map["결과일시"] = col
        elif c == "검사항목":
            col_map["검사항목"] = col
        elif c == "결과":
            col_map["결과"] = col

    required = ["순번", "검체번호", "결과일시", "검사항목", "결과"]
    missing = [r for r in required if r not in col_map]
    if missing:
        raise KeyError(f"필수 열을 찾을 수 없습니다: {missing}\n실제 열 목록: {list(df.columns)}")

    df_work = df[[col_map[k] for k in required]].copy()
    df_work.columns = required

    df_work["순번"] = df_work["순번"].str.strip()
    df_work["검체번호"] = df_work["검체번호"].str.strip()
    df_work["결과일시"] = df_work["결과일시"].str.strip()
    df_work["검사항목"] = df_work["검사항목"].str.strip()
    df_work["결과"] = df_work["결과"].str.strip()

    # deduplicate: keep first occurrence per (검체번호, 검사항목)
    df_work = df_work.drop_duplicates(subset=["검체번호", "검사항목"], keep="first")

    pivot = df_work.pivot_table(
        index=["순번", "검체번호", "결과일시"],
        columns="검사항목",
        values="결과",
        aggfunc="first",
    )
    pivot.reset_index(inplace=True)
    pivot.columns.name = None

    # sort columns: fixed first, then test items in order, then any extras
    fixed = ["순번", "검체번호", "결과일시"]
    ordered_items = [t for t in TEST_ITEMS if t in pivot.columns]
    extra = [c for c in pivot.columns if c not in fixed and c not in ordered_items]
    pivot = pivot[fixed + ordered_items + extra]

    # sort rows by 순번 (numeric)
    try:
        pivot["_sort"] = pd.to_numeric(pivot["순번"])
        pivot = pivot.sort_values("_sort").drop(columns="_sort")
    except Exception:
        pass

    if output_path is None:
        p = Path(input_path)
        output_path = str(p.parent / (p.stem + "_변환" + p.suffix if ext != ".csv" else p.stem + "_변환.xlsx"))

    pivot.to_excel(output_path, index=False)
    print(f"완료: {output_path}")
    print(f"  행 수: {len(pivot)}, 열 수: {len(pivot.columns)}")
    return output_path


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("사용법: python convert_lab_data.py <입력파일> [출력파일]")
        print("예시:  python convert_lab_data.py data.xlsx")
        print("       python convert_lab_data.py data.csv result.xlsx")
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) >= 3 else None
    convert(input_file, output_file)
