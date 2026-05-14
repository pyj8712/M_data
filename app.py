import io
import uuid
import os
from pathlib import Path
from flask import Flask, request, jsonify, send_file, render_template_string
import pandas as pd

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50MB

# in-memory store: session_id -> bytes of converted xlsx
_store: dict[str, bytes] = {}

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


FLAG_COLS = ["N", "D", "C", "P"]


def convert_df(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = df.columns.str.strip()

    col_map = {}
    flag_col_map = {}  # 원본 열명 → N/D/C/P
    for col in df.columns:
        c = col.strip()
        if c == "순번" and "순번" not in col_map:
            col_map["순번"] = col
        elif c == "검체번호" and "검체번호" not in col_map:
            col_map["검체번호"] = col
        elif c == "결과일시" and "결과일시" not in col_map:
            col_map["결과일시"] = col
        elif c in ("검사항목", "검사항목명") and "검사항목" not in col_map:
            col_map["검사항목"] = col
        elif c == "결과" and "결과" not in col_map:
            col_map["결과"] = col
        elif c in FLAG_COLS and c not in flag_col_map:
            flag_col_map[c] = col

    required = ["순번", "검체번호", "결과일시", "검사항목", "결과"]
    missing = [r for r in required if r not in col_map]
    if missing:
        raise KeyError(f"필수 열을 찾을 수 없습니다: {missing}  |  실제 열: {list(df.columns)}")

    # 비고: 검체번호별 "검사항목-플래그열-값" 수집 (중복 제외, 원래 순서 유지)
    bigo_df = None
    if flag_col_map:
        specimen_col = col_map["검체번호"]
        item_col     = col_map["검사항목"]
        flag_actual  = list(flag_col_map.values())
        df_flag = df[[specimen_col, item_col] + flag_actual].copy()
        df_flag.columns = ["검체번호", "검사항목"] + list(flag_col_map.keys())
        df_flag["검체번호"] = df_flag["검체번호"].astype(str).str.strip()
        df_flag["검사항목"] = df_flag["검사항목"].astype(str).str.strip()

        def _make_bigo(group):
            seen, entries = set(), []
            for _, row in group.iterrows():
                item = row["검사항목"]
                for fc in flag_col_map.keys():
                    val = str(row[fc]).strip()
                    if val and val.lower() not in ("nan", "none", ""):
                        key = f"{item}-{fc}-{val}"
                        if key not in seen:
                            seen.add(key)
                            entries.append(key)
            return ", ".join(entries)

        bigo_df = (
            df_flag.groupby("검체번호", sort=False)
            .apply(_make_bigo, include_groups=False)
            .reset_index()
        )
        bigo_df.columns = ["검체번호", "비고"]

    df_work = df[[col_map[k] for k in required]].copy()
    df_work.columns = required
    for c in df_work.columns:
        df_work[c] = df_work[c].astype(str).str.strip()

    # 같은 (검체번호, 검사항목)에서 실값 우선, 실값이 여러 개면 마지막 값 선택
    df_work["_idx"]  = range(len(df_work))          # 원본 순서 보존
    df_work["_star"] = (df_work["결과"] == "****").astype(int)
    # ****행 먼저(_star 내림차순), 같은 _star 안에서는 원본 순서(_idx 오름차순)
    # → keep="last" 시 실값 중 마지막 것, 실값 없으면 **** 중 마지막 것을 선택
    df_work = df_work.sort_values(
        ["검체번호", "검사항목", "_star", "_idx"],
        ascending=[True, True, False, True]
    )
    df_work = df_work.drop_duplicates(subset=["검체번호", "검사항목"], keep="last")
    df_work = df_work.drop(columns=["_idx", "_star"])

    # 결과일시 → YYYY-MM-DD
    df_work["결과일시"] = pd.to_datetime(df_work["결과일시"], errors="coerce").dt.strftime("%Y-%m-%d").fillna(df_work["결과일시"])

    pivot = df_work.pivot_table(
        index=["순번", "검체번호", "결과일시"],
        columns="검사항목",
        values="결과",
        aggfunc="first",
    )
    pivot.reset_index(inplace=True)
    pivot.columns.name = None

    if bigo_df is not None:
        pivot = pivot.merge(bigo_df, on="검체번호", how="left")

    fixed   = ["순번", "검체번호", "결과일시"]
    ordered = [t for t in TEST_ITEMS if t in pivot.columns]
    extra   = [c for c in pivot.columns if c not in fixed and c not in ordered and c != "비고"]
    tail    = ["비고"] if bigo_df is not None else []
    pivot   = pivot[fixed + ordered + extra + tail]

    # 검사항목 결과가 모두 "****"인 행 제거
    # - 같은 검체번호에 실값 행이 있으면 ****행만 제거
    # - 단독 ****행도 제거
    item_cols = [c for c in pivot.columns if c not in ["순번", "검체번호", "결과일시", "비고"]]
    stars_deleted = 0
    if item_cols:
        def _all_stars(row):
            vals = [v for v in row if pd.notna(v) and str(v).strip() not in ("", "nan")]
            return len(vals) > 0 and all(str(v).strip() == "****" for v in vals)
        stars_mask = pivot[item_cols].apply(_all_stars, axis=1)
        # 실값이 있는 검체번호 목록
        real_specimens = set(pivot.loc[~stars_mask, "검체번호"])
        # ****행 중 같은 검체번호에 실값 행이 있는 경우만 먼저 제거
        dup_remove = stars_mask & pivot["검체번호"].isin(real_specimens)
        pivot = pivot[~dup_remove]
        # 나머지 단독 ****행도 제거
        stars_mask2 = pivot[item_cols].apply(_all_stars, axis=1)
        stars_deleted = int(dup_remove.sum()) + int(stars_mask2.sum())
        pivot = pivot[~stars_mask2]

    try:
        pivot["_s"] = pd.to_numeric(pivot["순번"])
        pivot = pivot.sort_values(["결과일시", "_s"]).drop(columns="_s")
    except Exception:
        pass

    pivot["순번"] = range(1, len(pivot) + 1)

    pivot = pivot.reset_index(drop=True)
    return pivot, stars_deleted


def read_upload(file) -> pd.DataFrame:
    filename = file.filename or ""
    ext = Path(filename).suffix.lower()
    data = file.read()
    if ext in (".xlsx", ".xls"):
        return pd.read_excel(io.BytesIO(data), dtype=str)
    if ext == ".csv":
        for enc in ("utf-8-sig", "cp949", "utf-8"):
            try:
                return pd.read_csv(io.BytesIO(data), dtype=str, encoding=enc)
            except (UnicodeDecodeError, Exception):
                continue
        raise ValueError("CSV 인코딩을 인식할 수 없습니다.")
    raise ValueError(f"지원하지 않는 파일 형식: {ext}  (xlsx / xls / csv 만 가능)")


HTML = r"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>검사 결과 변환기</title>
<style>
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Segoe UI', sans-serif; background: #f0f4f8; color: #1a202c; min-height: 100vh; }

  header {
    background: linear-gradient(135deg, #1e40af 0%, #3b82f6 100%);
    color: #fff;
    padding: 24px 32px;
    box-shadow: 0 2px 8px rgba(0,0,0,.15);
  }
  header h1 { font-size: 1.5rem; font-weight: 700; letter-spacing: -.5px; }
  header p  { font-size: .85rem; opacity: .85; margin-top: 4px; }

  main { max-width: 1400px; margin: 32px auto; padding: 0 24px; }

  /* upload card */
  .card {
    background: #fff;
    border-radius: 12px;
    box-shadow: 0 1px 4px rgba(0,0,0,.08);
    padding: 32px;
    margin-bottom: 24px;
  }

  .drop-zone {
    border: 2px dashed #93c5fd;
    border-radius: 10px;
    padding: 48px 24px;
    text-align: center;
    cursor: pointer;
    transition: background .2s, border-color .2s;
    position: relative;
  }
  .drop-zone:hover, .drop-zone.drag-over { background: #eff6ff; border-color: #3b82f6; }
  .drop-zone input[type=file] {
    position: absolute; inset: 0; opacity: 0; cursor: pointer; width: 100%; height: 100%;
  }
  .drop-icon { font-size: 2.5rem; margin-bottom: 12px; }
  .drop-zone p { color: #6b7280; font-size: .9rem; }
  .drop-zone strong { color: #1e40af; }
  .file-name { margin-top: 12px; font-weight: 600; color: #1e40af; font-size: .9rem; }

  .btn {
    display: inline-flex; align-items: center; gap: 8px;
    padding: 10px 24px; border-radius: 8px; font-size: .9rem;
    font-weight: 600; border: none; cursor: pointer; transition: opacity .15s, transform .1s;
  }
  .btn:active { transform: scale(.97); }
  .btn:disabled { opacity: .45; cursor: not-allowed; }
  .btn-primary { background: #1e40af; color: #fff; }
  .btn-primary:hover:not(:disabled) { background: #1d4ed8; }
  .btn-success { background: #059669; color: #fff; }
  .btn-success:hover:not(:disabled) { background: #047857; }

  .btn-row { display: flex; gap: 12px; margin-top: 20px; flex-wrap: wrap; align-items: center; }

  /* spinner */
  .spinner {
    display: none; width: 20px; height: 20px;
    border: 3px solid #bfdbfe; border-top-color: #1e40af;
    border-radius: 50%; animation: spin .7s linear infinite;
  }
  @keyframes spin { to { transform: rotate(360deg); } }

  /* alert */
  .alert { padding: 12px 16px; border-radius: 8px; font-size: .875rem; margin-top: 16px; display: none; }
  .alert-error  { background: #fee2e2; color: #991b1b; border-left: 4px solid #ef4444; }
  .alert-info   { background: #dbeafe; color: #1e3a8a; border-left: 4px solid #3b82f6; }

  /* stats bar */
  .stats {
    display: flex; gap: 24px; flex-wrap: wrap; margin-bottom: 16px;
    font-size: .85rem; color: #374151;
  }
  .stats span { background: #e0f2fe; padding: 4px 12px; border-radius: 20px; }
  .stats strong { color: #0369a1; }

  /* table wrapper */
  .table-wrap {
    overflow-x: auto;
    border-radius: 8px;
    border: 1px solid #e5e7eb;
    max-height: 520px;
    overflow-y: auto;
  }
  table { border-collapse: collapse; width: max-content; min-width: 100%; font-size: .8rem; }
  thead th {
    position: sticky; top: 0; z-index: 2;
    background: #1e40af; color: #fff;
    padding: 9px 14px; white-space: nowrap;
    font-weight: 600; letter-spacing: .3px;
    border-right: 1px solid #2d56c0;
  }
  thead th:first-child, thead th:nth-child(2), thead th:nth-child(3) {
    background: #1e3a8a; position: sticky; z-index: 3;
  }
  thead th:first-child  { left: 0; }
  thead th:nth-child(2) { left: 60px; }
  thead th:nth-child(3) { left: 160px; }

  tbody tr:nth-child(even) { background: #f8fafc; }
  tbody tr:hover { background: #eff6ff; }
  tbody tr[style*="fefce8"]:hover { background: #fef08a; }
  tbody td {
    padding: 7px 14px; white-space: nowrap; border-right: 1px solid #e5e7eb;
    border-bottom: 1px solid #f1f5f9;
  }
  tbody td:first-child, tbody td:nth-child(2), tbody td:nth-child(3) {
    position: sticky; background: inherit; z-index: 1;
    font-weight: 600; color: #1e40af;
  }
  tbody td:first-child  { left: 0; min-width: 60px; }
  tbody td:nth-child(2) { left: 60px; min-width: 100px; }
  tbody td:nth-child(3) { left: 160px; min-width: 160px; color: #374151; font-weight: 400; }

  td.empty { color: #d1d5db; }

  /* pagination */
  .pager {
    display: flex; gap: 6px; align-items: center; margin-top: 14px; flex-wrap: wrap;
    font-size: .85rem;
  }
  .pager button {
    padding: 5px 12px; border-radius: 6px; border: 1px solid #d1d5db;
    background: #fff; cursor: pointer; font-size: .82rem;
    transition: background .15s;
  }
  .pager button:hover:not(:disabled) { background: #eff6ff; border-color: #93c5fd; }
  .pager button.active { background: #1e40af; color: #fff; border-color: #1e40af; }
  .pager button:disabled { opacity: .4; cursor: default; }
  .pager .info { color: #6b7280; margin: 0 6px; }

  #preview-section { display: none; }
</style>
</head>
<body>

<header>
  <h1>검사 결과 변환기</h1>
  <p>BC-6800 검사 원본 파일을 검체번호 기준 1행 형태로 변환합니다</p>
</header>

<main>
  <!-- Upload -->
  <div class="card">
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:16px;">
      <!-- 새 원본 파일 -->
      <div>
        <p style="font-size:.8rem;font-weight:700;color:#1e3a8a;margin-bottom:8px;">새 원본 파일 <span style="color:#ef4444;">*</span></p>
        <div class="drop-zone" id="dropZone">
          <input type="file" id="fileInput" accept=".xlsx,.xls,.csv">
          <div class="drop-icon">📂</div>
          <p><strong>클릭</strong>하거나 드래그</p>
          <p style="margin-top:4px;font-size:.78rem;">xlsx / xls / csv · 최대 50MB</p>
          <div class="file-name" id="fileName"></div>
        </div>
      </div>

      <!-- 이전 변환 CSV (선택) -->
      <div>
        <p style="font-size:.8rem;font-weight:700;color:#1e3a8a;margin-bottom:8px;">
          이전 변환 CSV <span style="color:#9ca3af;font-weight:400;">(선택 — 붙이려는 경우)</span>
          <button id="prevClearBtn" onclick="clearPrev()" style="display:none;margin-left:8px;padding:1px 8px;font-size:.75rem;border:1px solid #d1d5db;border-radius:4px;background:#fff;cursor:pointer;color:#6b7280;">✕ 제거</button>
        </p>
        <div class="drop-zone" id="prevDropZone" style="border-color:#d1d5db;opacity:.8;">
          <input type="file" id="prevFileInput" accept=".csv">
          <div class="drop-icon" style="font-size:2rem;">📎</div>
          <p><strong>클릭</strong>하거나 드래그</p>
          <p style="margin-top:4px;font-size:.78rem;">이전에 다운로드한 CSV만 가능</p>
          <div class="file-name" id="prevFileName"></div>
        </div>
      </div>
    </div>

    <div class="btn-row">
      <button class="btn btn-primary" id="convertBtn" disabled>
        <span>변환 시작</span>
        <div class="spinner" id="spinner"></div>
      </button>
    </div>

    <div class="alert alert-error" id="errMsg"></div>
    <div class="alert alert-info"  id="infoMsg"></div>
  </div>

  <!-- Preview -->
  <div class="card" id="preview-section">
    <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;margin-bottom:16px;">
      <h2 style="font-size:1.05rem;font-weight:700;color:#1e3a8a;">미리보기</h2>
      <button class="btn btn-success" id="downloadBtn">
        ⬇ CSV 다운로드
      </button>
    </div>

    <div class="stats" id="statsBar"></div>

    <div class="table-wrap">
      <table id="previewTable">
        <thead id="thead"></thead>
        <tbody id="tbody"></tbody>
      </table>
    </div>

    <div class="pager" id="pager"></div>
  </div>
</main>

<script>
const PAGE_SIZE = 50;
let allRows = [], allCols = [], currentPage = 1, sessionId = null;

const dropZone    = document.getElementById('dropZone');
const fileInput   = document.getElementById('fileInput');
const prevDropZone= document.getElementById('prevDropZone');
const prevFileInput= document.getElementById('prevFileInput');
const convertBtn  = document.getElementById('convertBtn');
const spinner     = document.getElementById('spinner');
const fileName    = document.getElementById('fileName');
const prevFileName= document.getElementById('prevFileName');
const prevClearBtn= document.getElementById('prevClearBtn');
const errMsg      = document.getElementById('errMsg');
const infoMsg     = document.getElementById('infoMsg');
const previewSec  = document.getElementById('preview-section');
const downloadBtn = document.getElementById('downloadBtn');
const statsBar    = document.getElementById('statsBar');

/* 새 원본 파일 drag & drop */
dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('drag-over'); });
dropZone.addEventListener('dragleave', ()  => dropZone.classList.remove('drag-over'));
dropZone.addEventListener('drop', e => {
  e.preventDefault(); dropZone.classList.remove('drag-over');
  const f = e.dataTransfer.files[0];
  if (f) { fileInput.files = e.dataTransfer.files; onFileChange(); }
});
fileInput.addEventListener('change', onFileChange);

/* 이전 CSV drag & drop */
prevDropZone.addEventListener('dragover', e => { e.preventDefault(); prevDropZone.classList.add('drag-over'); });
prevDropZone.addEventListener('dragleave', ()  => prevDropZone.classList.remove('drag-over'));
prevDropZone.addEventListener('drop', e => {
  e.preventDefault(); prevDropZone.classList.remove('drag-over');
  const f = e.dataTransfer.files[0];
  if (f) { prevFileInput.files = e.dataTransfer.files; onPrevFileChange(); }
});
prevFileInput.addEventListener('change', onPrevFileChange);

function onFileChange() {
  const f = fileInput.files[0];
  if (!f) return;
  fileName.textContent = f.name;
  convertBtn.disabled = false;
  previewSec.style.display = 'none';
  hide(errMsg); hide(infoMsg);
}

function onPrevFileChange() {
  const f = prevFileInput.files[0];
  if (!f) return;
  prevFileName.textContent = f.name;
  prevClearBtn.style.display = 'inline';
  prevDropZone.style.borderColor = '#6ee7b7';
  prevDropZone.style.opacity = '1';
}

function clearPrev() {
  prevFileInput.value = '';
  prevFileName.textContent = '';
  prevClearBtn.style.display = 'none';
  prevDropZone.style.borderColor = '#d1d5db';
  prevDropZone.style.opacity = '.8';
}

convertBtn.addEventListener('click', async () => {
  const f = fileInput.files[0];
  if (!f) return;

  setLoading(true);
  hide(errMsg); hide(infoMsg);

  const form = new FormData();
  form.append('file', f);
  const pf = prevFileInput.files[0];
  if (pf) form.append('prev_file', pf);

  try {
    const res = await fetch('/convert', { method: 'POST', body: form });
    const json = await res.json();
    if (!res.ok || json.error) throw new Error(json.error || '변환 실패');

    sessionId = json.session_id;
    allCols   = json.columns;
    allRows   = json.rows;
    currentPage = 1;

    // 검체번호 중복 집계
    const specimenCount = {};
    allRows.forEach(r => {
      const v = r['검체번호'] ?? '';
      specimenCount[v] = (specimenCount[v] || 0) + 1;
    });
    window._dupSpecimens = new Set(Object.keys(specimenCount).filter(k => specimenCount[k] > 1));

    renderStats(json);
    renderTable();
    previewSec.style.display = 'block';
    previewSec.scrollIntoView({ behavior: 'smooth', block: 'start' });
    const mergeNote = json.prev_rows > 0 ? ` (이전 ${json.prev_rows}행 + 새 ${json.new_rows}행 병합)` : '';
    const starsNote = json.stars_deleted > 0 ? ` · ****전체행 ${json.stars_deleted}건 삭제` : '';
    show(infoMsg, `변환 완료 — ${json.total_rows}행 · ${json.total_cols}열${mergeNote}${starsNote}`);
  } catch (e) {
    show(errMsg, e.message);
  } finally {
    setLoading(false);
  }
});

downloadBtn.addEventListener('click', async () => {
  if (!sessionId) return;
  const a = document.createElement('a');
  a.href = '/download/' + sessionId;
  a.download = '';
  a.click();
});

function renderStats(json) {
  statsBar.innerHTML =
    `<span>전체 행: <strong>${json.total_rows}</strong></span>` +
    `<span>전체 열: <strong>${json.total_cols}</strong></span>` +
    `<span>검사항목 수: <strong>${json.item_cols}</strong></span>`;
}

function renderTable() {
  const thead = document.getElementById('thead');
  const tbody  = document.getElementById('tbody');

  // header
  thead.innerHTML = '<tr>' + allCols.map(c => `<th title="${c}">${c}</th>`).join('') + '</tr>';

  // page slice
  const start = (currentPage - 1) * PAGE_SIZE;
  const page  = allRows.slice(start, start + PAGE_SIZE);

  const dups = window._dupSpecimens || new Set();
  tbody.innerHTML = page.map(row => {
    const isDup = dups.has(row['검체번호'] ?? '');
    const rowStyle = isDup ? ' style="background:#fefce8;"' : '';
    return '<tr' + rowStyle + '>' + allCols.map(c => {
      const v = row[c] ?? '';
      const empty = (v === '' || v === 'nan' || v === 'None') ? ' class="empty"' : '';
      const disp  = (v === '' || v === 'nan' || v === 'None') ? '—' : v;
      return `<td${empty}>${disp}</td>`;
    }).join('') + '</tr>';
  }).join('');

  renderPager();
}

function renderPager() {
  const total = Math.ceil(allRows.length / PAGE_SIZE);
  const pager = document.getElementById('pager');
  if (total <= 1) { pager.innerHTML = ''; return; }

  let html = `<button ${currentPage===1?'disabled':''} onclick="goPage(${currentPage-1})">◀ 이전</button>`;

  // show window of pages
  const win = 3;
  for (let p = 1; p <= total; p++) {
    if (p === 1 || p === total || Math.abs(p - currentPage) <= win) {
      html += `<button class="${p===currentPage?'active':''}" onclick="goPage(${p})">${p}</button>`;
    } else if (Math.abs(p - currentPage) === win + 1) {
      html += `<span class="info">…</span>`;
    }
  }

  html += `<button ${currentPage===total?'disabled':''} onclick="goPage(${currentPage+1})">다음 ▶</button>`;
  html += `<span class="info">${currentPage} / ${total} 페이지 (${allRows.length}행)</span>`;
  pager.innerHTML = html;
}

function goPage(p) {
  currentPage = p;
  renderTable();
  document.getElementById('previewTable').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

function setLoading(on) {
  convertBtn.disabled = on;
  spinner.style.display = on ? 'block' : 'none';
}
function show(el, msg) { el.textContent = msg; el.style.display = 'block'; }
function hide(el) { el.style.display = 'none'; }
</script>
</body>
</html>
"""


@app.route("/")
def index():
    return render_template_string(HTML)


@app.route("/convert", methods=["POST"])
def convert():
    if "file" not in request.files:
        return jsonify({"error": "파일이 없습니다."}), 400
    file = request.files["file"]
    try:
        df_raw = read_upload(file)
        df_new, stars_deleted = convert_df(df_raw)
    except Exception as e:
        return jsonify({"error": str(e)}), 400

    prev_rows = 0
    new_rows = len(df_new)

    # 이전 CSV가 있으면 병합
    prev_file = request.files.get("prev_file")
    if prev_file and prev_file.filename:
        try:
            data = prev_file.read()
            for enc in ("utf-8-sig", "cp949", "utf-8"):
                try:
                    df_prev = pd.read_csv(io.BytesIO(data), dtype=str, encoding=enc)
                    break
                except (UnicodeDecodeError, Exception):
                    continue
            else:
                raise ValueError("이전 CSV 인코딩을 인식할 수 없습니다.")

            prev_rows = len(df_prev)
            df_out = pd.concat([df_prev, df_new], ignore_index=True)

            # 결과일시 → 원본 순번 기준 재정렬
            try:
                df_out["_s"] = pd.to_numeric(df_out["순번"], errors="coerce")
                df_out = df_out.sort_values(["결과일시", "_s"]).drop(columns="_s")
            except Exception:
                pass

            df_out["순번"] = range(1, len(df_out) + 1)
            df_out = df_out.reset_index(drop=True)
        except Exception as e:
            return jsonify({"error": f"이전 CSV 읽기 실패: {e}"}), 400
    else:
        df_out = df_new

    # save csv to memory (UTF-8-SIG for Excel compatibility)
    buf = io.BytesIO()
    df_out.to_csv(buf, index=False, encoding="utf-8-sig")
    buf.seek(0)
    sid = str(uuid.uuid4())
    _store[sid] = buf.read()

    fixed = ["순번", "검체번호", "결과일시"]
    item_cols = len([c for c in df_out.columns if c not in fixed])

    df_out = df_out.fillna("")
    rows = df_out.to_dict(orient="records")

    return jsonify({
        "session_id": sid,
        "columns": list(df_out.columns),
        "rows": rows,
        "total_rows": len(df_out),
        "total_cols": len(df_out.columns),
        "stars_deleted": stars_deleted,
        "item_cols": item_cols,
        "prev_rows": prev_rows,
        "new_rows": new_rows,
    })


@app.route("/download/<sid>")
def download(sid):
    data = _store.get(sid)
    if data is None:
        return "파일을 찾을 수 없습니다. 다시 변환해 주세요.", 404
    return send_file(
        io.BytesIO(data),
        mimetype="text/csv; charset=utf-8-sig",
        as_attachment=True,
        download_name="검사결과_변환.csv",
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)
