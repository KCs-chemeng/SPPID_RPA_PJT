#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
SPPID Line SoT One-Click (v4.2)
- All Attributes 우선, HOLD 회피, 안전 보강(groupby-first)
- size는 Diameter/Pipe Diameter를 1순위로 매칭
- 위험 동의어 제거( 'to', 'from' 등 단일 토큰 제거 ) → InsulThickTotal 오매칭 방지
- '#...#' 표현식/플레이스홀더, 'nan'/'none'/'nat' 문자열 정리
- 조건값 원문/정규(*_raw, *_norm) 동시 보존
- Diagnostics_Line_Mapping.xlsx에 채움률 리포트 저장

필요:
    pip install pandas openpyxl
"""

import argparse, sys, re
from pathlib import Path
from typing import List, Dict, Optional, Tuple
import pandas as pd
from openpyxl import load_workbook

# ========= 유틸 =========
def canon(text: str) -> str:
    s = re.sub(r'[^a-z0-9]+', ' ', str(text).strip().lower())
    return re.sub(r'\s+', ' ', s).strip()

def as_str(x):
    """모든 값 문자열화 + 소거 규칙(#...#, nan/none/nat 등)"""
    if x is None:
        return ""
    try:
        if pd.isna(x):  # pandas NaN
            return ""
    except Exception:
        pass
    s = str(x).strip()
    if not s:
        return ""
    sl = s.lower()
    if sl in {"nan","none","nat"}:
        return ""
    # '# ... #' 형태는 표현식/플레이스홀더 → 제거
    if s.startswith("#") and s.endswith("#"):
        return ""
    # 340012.0 → 340012
    if s.endswith(".0"):
        try:
            if float(s).is_integer():
                return str(int(float(s)))
        except Exception:
            pass
    return s

def log_info(msg: str):  print(f"[INFO] {msg}")
def log_warn(msg: str):  print(f"[WARN] {msg}")
def log_error(msg: str): print(f"[ERROR] {msg}")

# ========= 파일 찾기 =========
def discover_first_by_keywords(base_dir: Path, patterns: List[str], exts=(".xlsx",".xlsm",".xls")) -> Optional[Path]:
    cps = [canon(p) for p in patterns]
    cands: List[Path] = []
    for ext in exts:
        for p in base_dir.glob(f"*{ext}"):
            if all(pt in canon(p.name) for pt in cps):
                cands.append(p)
    return max(cands, key=lambda p: p.stat().st_size) if cands else None

# ========= 컬럼 동의어(확장/정제) =========
CANON_FIELDS: Dict[str, List[str]] = {
    "plant": ["plant","site","plant code","site code"],
    "area": ["area","unit","unit name","plant area","process area","unit code","area code","location area","train"],
    "pid_no": ["p&id no","pid no","pid number","p&id number","p&id","drawing no","drawing number","drawing name","p&id sheet","pid sheet"],
    "rev": ["rev","revision","doc rev","drawing rev","rev no","revision no"],

    "line_tag": [
        "line tag","pipeline tag","line number","line no","line id","pipeline no","pipeline id",
        "line name","pipeline name","tag","tag no","tag number","item tag"
    ],

    # ← Diameter/ Pipe Diameter 우선 추가
    "size": ["diameter","pipe diameter","nominal diameter","size","line size","nominal size",
             "nps","npd","dn","nominaldiameter","size(in)","size(inch)","size (in)","size mm","size (mm)","nominal pipe size"],

    # 'piping material class' 포함 (Class는 Spec으로 간주)
    "spec": ["spec","spec code","specification","class","class code","piping class",
             "piping material spec","material class","piping material class"],

    "rating": ["rating","pressure class","flange rating","class rating","design class","pressure rating"],
    "service": ["service","fluid","fluid code","medium","commodity","contents","process fluid","fluid system"],

    "op_press": ["operating pressure","op pressure","press operating","oper press","p op"],
    "op_temp":  ["operating temperature","op temperature","temp operating","t op"],  # <- 'to' 삭제
    "des_press": ["design pressure","des pressure","p design"],
    "des_temp":  ["design temperature","des temperature","t design"],

    # 단일 'from'/'to' 토큰 제거 (부분문자열 충돌 방지)
    "from_equip": ["from equip","from equipment","start equipment"],
    "from_nozzle": ["from nozzle","start nozzle","from connection","from conn"],
    "to_equip": ["to equip","to equipment","end equipment"],
    "to_nozzle": ["to nozzle","end nozzle","to connection","to conn"],
}

HEADER_HINTS = set(sum(CANON_FIELDS.values(), [])) | {
    "line","tag","size","diameter","spec","rating","service","pid","p&id","rev","from","to","area","unit","class"
}

# ========= 엑셀 읽기 & 헤더 감지 =========
def detect_header_row(df_raw: pd.DataFrame, scan_rows: int = 50) -> Tuple[int, List[str], int]:
    best_idx, best_score, best_headers = -1, -1, []
    max_scan = min(scan_rows, len(df_raw))
    for r in range(max_scan):
        row = df_raw.iloc[r].tolist()
        non_empty = sum(str(x).strip() != "" and str(x).lower() != "nan" for x in row)
        hits = 0
        for x in row:
            cx = canon(x)
            if cx and any(h in cx for h in [canon(hh) for hh in HEADER_HINTS]):
                hits += 1
        score = hits * 2 + non_empty
        if score > best_score:
            best_idx, best_score, best_headers = r, score, [str(x) if x is not None else "" for x in row]
    return best_idx, best_headers, best_score

def read_sheet_flexible(xls_path: Path, sheet_like: str = "", headerrow: int = 0) -> Tuple[pd.DataFrame, str, int]:
    xl = pd.ExcelFile(xls_path, engine="openpyxl")
    sheets = xl.sheet_names
    if sheet_like:
        sheets = [s for s in sheets if sheet_like.lower() in s.lower()] or xl.sheet_names

    best_df, best_sheet, best_score = None, "", -1
    for s in sheets:
        try:
            if headerrow > 0:
                df = xl.parse(s, header=headerrow-1)
                df = df.dropna(how="all").reset_index(drop=True)
                score = len(df.columns)
            else:
                raw = xl.parse(s, header=None)
                hr, hdrs, sc = detect_header_row(raw, scan_rows=50)
                df = raw.iloc[hr+1:].reset_index(drop=True)
                df.columns = pd.Index([str(x).strip() for x in hdrs])
                df = df.dropna(how="all")
                df = df.loc[:, [c for c in df.columns if str(c).strip()!="" and not str(c).startswith("Unnamed:")]]
                score = sc + len(df.columns)
            if score > best_score:
                best_df, best_sheet, best_score = df, s, score
        except Exception:
            continue

    if best_df is None:
        raise RuntimeError(f"{xls_path.name}: 적합한 시트를 찾지 못했습니다.")
    return best_df, best_sheet, best_score

# ========= 컬럼 선택(항상 HOLD 회피) =========
def choose_best_col(df: pd.DataFrame, candidates: List[str]) -> str:
    cols = list(df.columns)
    norms = [canon(c) for c in cols]
    cand = [canon(c) for c in candidates]
    def is_hold(i): return norms[i].startswith("hold ")
    # 1) exact & not HOLD
    for i, n in enumerate(norms):
        if n in cand and not is_hold(i): return cols[i]
    # 2) exact
    for i, n in enumerate(norms):
        if n in cand: return cols[i]
    # 3) partial & not HOLD (단, 후보 길이>=3만 허용)
    for i, n in enumerate(norms):
        if any(len(cc)>=3 and cc in n for cc in cand) and not is_hold(i): return cols[i]
    # 4) partial
    for i, n in enumerate(norms):
        if any(len(cc)>=3 and cc in n for cc in cand): return cols[i]
    return ""

# ========= 파생/보정 =========
def derive_size_from_tag(tag: str) -> str:
    s = as_str(tag)
    m = re.search(r'(\d+)\s*(?:\"|in\b)', s, flags=re.I)
    if m: return f'{m.group(1)}"'
    m = re.search(r'\bDN\s*([0-9]+)\b', s, flags=re.I)
    if m: return f'DN{m.group(1)}'
    return ""

def looks_like_spec_code(val: str) -> bool:
    s = as_str(val)
    return bool(re.match(r'^[A-Za-z].*\d', s)) and not s.isdigit()

def extract_rating_from_spec(spec: str) -> str:
    s = as_str(spec)
    m = re.search(r'\b(150|300|600|900|1500|2500)\b', s)
    return m.group(1) if m else ""

def parse_pressure_to_kpa(val: str) -> str:
    s = as_str(val).replace(",", ".").strip().lower()
    if not s: return ""
    m = re.search(r'([0-9]*\.?[0-9]+)\s*(mpa|bar|barg|kpa|psi)\b', s)
    if not m: return ""
    v, u = float(m.group(1)), m.group(2)
    if u=="mpa":  kpa = v*1000
    elif u in ("bar","barg"): kpa = v*100
    elif u=="kpa": kpa = v
    elif u=="psi": kpa = v*6.89476
    else: return ""
    return str(round(kpa, 3))

def parse_temp_to_c(val: str) -> str:
    s = as_str(val).replace(",", ".").strip().lower()
    if not s: return ""
    m = re.search(r'([0-9]*\.?[0-9]+)\s*(c|k|f)\b', s)
    if not m: return ""
    v, u = float(m.group(1)), m.group(2)
    if u=="c": c = v
    elif u=="k": c = v-273.15
    elif u=="f": c = (v-32)*5/9
    else: return ""
    return str(round(c, 3))

def first_nonempty(series) -> str:
    for x in series:
        sx = as_str(x).strip()
        if sx != "":
            return as_str(x)
    return ""

# ========= SoT 생성 =========
def build_line_sot(base_dir: Path, line_path: Optional[Path], pipe_path: Optional[Path],
                   sheet_like: str="", headerrow: int=0) -> pd.DataFrame:
    # 1) All Attributes 우선
    if not line_path:
        line_path = (
            discover_first_by_keywords(base_dir, ["line","list","all","attributes"]) or
            discover_first_by_keywords(base_dir, ["pipe","run","line","list","all","attributes"]) or
            discover_first_by_keywords(base_dir, ["line","list","summary"]) or
            discover_first_by_keywords(base_dir, ["line","list","row"]) or
            discover_first_by_keywords(base_dir, ["line","list"])
        )
        if not line_path:
            raise RuntimeError("라인리스트를 찾지 못했습니다. --line 인자 또는 파일명 확인")

    log_info(f"Line List 파일: {line_path.name}")
    base_df, used_sheet, score = read_sheet_flexible(line_path, sheet_like=sheet_like, headerrow=headerrow)
    log_info(f"라인리스트 시트: {used_sheet} (score={score}, rows={len(base_df)}, cols={len(base_df.columns)})")
    log_info(f"감지된 헤더(상위 12): {list(base_df.columns)[:12]}")

    # 2) Pipe Run(All Attributes) 보강
    if not pipe_path:
        pipe_path = (
            discover_first_by_keywords(base_dir, ["pipe","run","line","list","all","attributes"]) or
            discover_first_by_keywords(base_dir, ["ppipe","run","all","attributes"]) or
            discover_first_by_keywords(base_dir, ["pipe","run"])
        )
    pr_df = None
    if pipe_path:
        log_info(f"Pipe Run 파일: {pipe_path.name}")
        pr_df, pr_sheet, pr_score = read_sheet_flexible(pipe_path, sheet_like="", headerrow=0)
        log_info(f"파이프런 시트: {pr_sheet} (rows={len(pr_df)}, cols={len(pr_df.columns)})")

    # 3) Drawing(All Attributes) 보강(옵션)
    drawing = discover_first_by_keywords(base_dir, ["drawing","all","attributes"])
    dr_df = None
    if drawing:
        try:
            dr_df, dr_sheet, _ = read_sheet_flexible(drawing, sheet_like="", headerrow=0)
            log_info(f"Drawing 파일: {drawing.name} / 시트: {dr_sheet}")
        except Exception:
            dr_df = None

    # 4) 매핑
    def map_cols(df, key): return choose_best_col(df, CANON_FIELDS[key]) if df is not None else ""

    base_map = {k: map_cols(base_df, k) for k in CANON_FIELDS.keys()}
    for k in ["line_tag","size","spec","rating","service","pid_no","area"]:
        log_info(f"Base 매핑 {k:10s} ← {base_map.get(k,'')}")

    out = pd.DataFrame({k: base_df[base_map[k]] if base_map[k] else "" for k in CANON_FIELDS.keys()})
    for k in out.columns:
        out[k] = out[k].map(as_str)

    # 5) 파생/보정
    if "size" in out.columns:
        derived_sz = out["line_tag"].map(derive_size_from_tag)
        out["size"] = out["size"].where(out["size"].str.strip()!="", derived_sz)

    if "rating" in out.columns and "spec" in out.columns:
        cond = out["rating"].map(looks_like_spec_code)
        out.loc[cond & (out["spec"].str.strip()==""), "spec"] = out.loc[cond, "rating"]
        out.loc[cond, "rating"] = ""
        need_rating = out["rating"].str.strip()==""
        out.loc[need_rating, "rating"] = out.loc[need_rating, "spec"].map(extract_rating_from_spec)

    for fld, norm_fn in [("op_press", parse_pressure_to_kpa), ("des_press", parse_pressure_to_kpa),
                         ("op_temp",  parse_temp_to_c),       ("des_temp",  parse_temp_to_c)]:
        if fld in out.columns:
            out[fld+"_raw"]  = out[fld]
            out[fld+"_norm"] = out[fld].map(norm_fn)

    # 6) Pipe Run 보강 (groupby 후 첫 비어있지 않은 값으로 lookup)
    if pr_df is not None:
        pr_map = {k: map_cols(pr_df, k) for k in CANON_FIELDS.keys()}
        key_line = pr_map.get("line_tag","")
        if key_line:
            gb = pr_df.groupby(pr_df[key_line].astype(str))
            for k in ["size","spec","rating","service","pid_no","area","from_equip","from_nozzle","to_equip","to_nozzle"]:
                src = pr_map.get(k,"")
                if not src:
                    continue
                lookup = gb[src].apply(first_nonempty).to_dict()
                out[k] = [lookup.get(t, v) if as_str(v).strip()=="" else v
                          for t, v in zip(out["line_tag"].astype(str), out[k])]

    # 7) 정리
    out = out[~(out.astype(str).apply(lambda r: "".join(r.values), axis=1).str.strip()=="")]
    if "line_tag" in out.columns:
        out["line_tag"] = out["line_tag"].map(as_str)
        out = out[out["line_tag"].str.strip()!=""]
        out = out.drop_duplicates(subset=["line_tag"]).reset_index(drop=True)

    if len(out)==0:
        raise RuntimeError("감지 결과 데이터가 0건입니다. --sheet-like / --headerrow 옵션을 확인하세요.")

    return out

# ========= 템플릿 채우기 =========
def detect_template_headers(ws, scan_rows: int = 50) -> List[str]:
    best_row, best_count = None, -1
    mc = ws.max_column or 1
    for r in range(1, scan_rows+1):
        vals = [ws.cell(r, c).value for c in range(1, mc+1)]
        cnt = sum(v is not None and str(v).strip()!="" for v in vals)
        if cnt>best_count:
            best_count, best_row = cnt, [str(v) if v is not None else "" for v in vals]
    if not best_row or all(h=="" for h in best_row):
        return ["Line Tag","Size","Spec","Rating","Service","P&ID No","Rev","From Equip","To Equip","Op P","Op T","Des P","Des T","Area"]
    return best_row

def map_headers_to_canon(headers: List[str]) -> Dict[str, str]:
    m: Dict[str,str] = {}
    for h in headers:
        c = canon(h); best = ""
        for k, cand in CANON_FIELDS.items():
            if c in [canon(x) for x in cand] or any(cc in c for cc in [canon(x) for x in cand]):
                best = k; break
        if not best and ("line" in c and "tag" in c): best="line_tag"
        if not best and ("p&id" in c or "pid" in c or "drawing" in c): best="pid_no"
        if not best and "rev" in c: best="rev"
        if not best and c.startswith("from"): best="from_equip"
        if not best and c.startswith("to"):   best="to_equip"
        m[h]=best
    return m

def fill_template(line_sot: pd.DataFrame, tpl_path: Optional[Path], out_path: Optional[Path]) -> Optional[Path]:
    if not tpl_path or not tpl_path.exists():
        return None
    wb = load_workbook(tpl_path)
    ws0 = wb[wb.sheetnames[0]]
    headers = detect_template_headers(ws0)
    tmap = map_headers_to_canon(headers)
    if "AUTO_FILLED" in wb.sheetnames: wb.remove(wb["AUTO_FILLED"])
    ws = wb.create_sheet("AUTO_FILLED")
    for i, h in enumerate(headers, start=1): ws.cell(1, i, h)
    for r_idx, (_, row) in enumerate(line_sot.iterrows(), start=2):
        for c_idx, h in enumerate(headers, start=1):
            ck = tmap.get(h, "")
            ws.cell(r_idx, c_idx, row.get(ck, "") if ck in line_sot.columns else "")
    if not out_path: out_path = tpl_path.with_name(tpl_path.stem + "_FILLED.xlsx")
    wb.save(out_path)
    log_info(f"템플릿 자동 채움 완료 → {out_path.name}")
    return out_path

# ========= 진단 =========
def save_diagnostics(out_dir: Path, line_sot: pd.DataFrame):
    miss = {col: int(line_sot[col].astype(str).str.strip().eq("").sum()) for col in line_sot.columns}
    fill_rate = pd.DataFrame([
        {"Field": k, "NonEmpty": len(line_sot)-miss[k], "Empty": miss[k],
         "FillRate(%)": round(100*(len(line_sot)-miss[k])/max(len(line_sot),1),1)}
        for k in line_sot.columns
    ])
    with pd.ExcelWriter(out_dir/"Diagnostics_Line_Mapping.xlsx", engine="openpyxl") as w:
        fill_rate.to_excel(w, index=False, sheet_name="FillRates")
        line_sot.head(200).to_excel(w, index=False, sheet_name="SoT_Sample")

# ========= 메인 =========
def main():
    ap = argparse.ArgumentParser(description="SPPID Line SoT One-Click (v4.2)")
    ap.add_argument("--basedir",   default="", help="기본 폴더(기본: 스크립트 폴더)")
    ap.add_argument("--line",      default="", help="라인리스트 파일 경로")
    ap.add_argument("--pipe",      default="", help="파이프런 파일 경로(선택)")
    ap.add_argument("--tpl",       default="", help="라인 리스트 템플릿(.xlsx)")
    ap.add_argument("--sheet-like",default="", help="라인리스트 시트명 힌트(예: 'line list')")
    ap.add_argument("--headerrow", type=int, default=0, help="헤더행(1-base). 0이면 자동감지")
    ap.add_argument("--outdir",    default="", help="출력 폴더(기본: basedir)")
    args = ap.parse_args()

    default_base = Path(__file__).resolve().parent
    base_dir = Path(args.basedir).resolve() if args.basedir else default_base
    out_dir  = Path(args.outdir).resolve()  if args.outdir  else base_dir
    out_dir.mkdir(parents=True, exist_ok=True)

    log_info(f"기준 폴더(base_dir): {base_dir}")
    log_info(f"출력 폴더(out_dir):  {out_dir}")

    line_path = Path(args.line).resolve() if args.line else None
    pipe_path = Path(args.pipe).resolve() if args.pipe else None
    tpl_path  = Path(args.tpl).resolve()  if args.tpl  else None
    if not tpl_path:
        auto_tpl = discover_first_by_keywords(base_dir, ["line","list","format"], [".xlsx"])
        if auto_tpl:
            tpl_path = auto_tpl
            log_info(f"템플릿 파일(자동탐색): {tpl_path.name}")

    try:
        # SoT
        line_sot = build_line_sot(base_dir, line_path, pipe_path, sheet_like=args.sheet_like, headerrow=args.headerrow)
        # 저장
        sot_csv, sot_json = out_dir/"SoT_Line_DB.csv", out_dir/"SoT_Line_DB.json"
        line_sot.to_csv(sot_csv, index=False, encoding="utf-8-sig")
        line_sot.to_json(sot_json, orient="records", force_ascii=False, indent=2)
        log_info(f"SoT 저장: {sot_csv.name}, {sot_json.name}")
        log_info(f"행 수: {len(line_sot)}")
        for k in ["line_tag","size","spec","rating","service","pid_no","area"]:
            miss = int(line_sot[k].astype(str).str.strip().eq("").sum()) if k in line_sot.columns else None
            log_info(f"중요 '{k}' 누락: {miss}")
        # 템플릿
        fill_template(line_sot, tpl_path, out_dir / (tpl_path.stem + "_FILLED.xlsx") if tpl_path else None)
        # 진단
        save_diagnostics(out_dir, line_sot)
        log_info("완료.")
    except Exception as e:
        log_error(str(e)); sys.exit(1)

if __name__ == "__main__":
    main()
