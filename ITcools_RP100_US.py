# -*- coding: utf-8 -*-
"""
프로그램명: ROE Pulse 100 (US) - Weight Edition
파일명: ITcools_RP100_US.py
설명:
- S&P500 구성/비중(Weight) 데이터를 기반으로 Top N을 구성합니다(차단 적고 안정적).
- ROE/PER/PBR은 선택 기능입니다. (FMP API 키 제공 시만 채움)
- 키가 없으면 ROE/PER/PBR은 공란으로 출력/저장되며, 프로그램은 정상 동작합니다.

Copyright (c) 2026 ITcools.
All rights reserved.

제작자: ITcools
이메일: itcools@naver.com
네이버 인플루언서: https://in.naver.com/itcools
네이버 블로그: https://blog.naver.com/itcools
X(트위터): https://x.com/ITcools
유튜브: https://www.youtube.com/@ITcools

사용 조건(요약):
- 개인 학습 및 개인적 사용은 허용합니다.
- 무단 복제, 재배포, 판매, 상업적 이용, 2차 저작물 배포는 금지합니다.
- 본 프로그램 및 산출물을 공유해야 한다면, 제작자 표기와 출처 링크를 유지해야 합니다.
"""

import os
import re
import time
import argparse
import datetime as dt
import warnings
from io import StringIO
from typing import Dict, List, Optional, Tuple

import pandas as pd

warnings.filterwarnings("ignore", message=r"urllib3 v2 only supports OpenSSL.*LibreSSL.*")

APP_NAME = "ROE Pulse 100 (US) - Weight Edition"
APP_FILE = "ITcools_RP100_US.py"
APP_VERSION = "3.0.0"

AUTHOR_NAME = "ITcools"
AUTHOR_EMAIL = "itcools@naver.com"
AUTHOR_LINKS = {
    "Naver Influencer": "https://in.naver.com/itcools",
    "Naver Blog": "https://blog.naver.com/itcools",
    "X": "https://x.com/ITcools",
    "YouTube": "https://www.youtube.com/@ITcools",
}

LICENSE_SUMMARY = "개인 사용 허용 | 재배포/판매/상업적 이용 금지 | 출처 표기 유지"

SLICK_SP500_URL = "https://www.slickcharts.com/sp500"


def clear_screen():
    os.system("cls" if os.name == "nt" else "clear")


def ua_headers():
    return {
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                      "AppleWebKit/537.36 (KHTML, like Gecko) "
                      "Chrome/120.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Connection": "keep-alive",
    }


def fmt_int(x):
    if pd.isna(x) or x is None:
        return ""
    try:
        return f"{int(float(x)):,}"
    except Exception:
        return ""


def fmt_float2(x):
    if pd.isna(x) or x is None:
        return ""
    try:
        return f"{float(x):,.2f}"
    except Exception:
        return ""


def build_meta(asof: str, topn: int, candidates: int, source_name: str, fmp_used: bool):
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return [
        ("프로그램명", APP_NAME),
        ("파일명", APP_FILE),
        ("버전", APP_VERSION),
        ("제작자", AUTHOR_NAME),
        ("이메일", AUTHOR_EMAIL),
        ("생성시각", now),
        ("기준시각(미국)", asof),
        ("TopN", str(topn)),
        ("후보수", str(candidates)),
        ("티커/비중 소스", source_name),
        ("ROE/PER/PBR 채움", "예(FMP)" if fmp_used else "아니오(빈칸)"),
        ("사용조건(요약)", LICENSE_SUMMARY),
        ("Naver Influencer", AUTHOR_LINKS["Naver Influencer"]),
        ("Naver Blog", AUTHOR_LINKS["Naver Blog"]),
        ("X", AUTHOR_LINKS["X"]),
        ("YouTube", AUTHOR_LINKS["YouTube"]),
    ]


def save_csv_with_meta(csv_path: str, meta_kv, df: pd.DataFrame):
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        for k, v in meta_kv:
            f.write(f"# {k}: {v}\n")
        f.write("# ---\n")
        df.to_csv(f, index=False)


def save_xlsx_with_meta(xlsx_path: str, meta_kv, df: pd.DataFrame):
    meta_df = pd.DataFrame(meta_kv, columns=["항목", "값"])
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as w:
        meta_df.to_excel(w, sheet_name="META", index=False)
        df.to_excel(w, sheet_name="US_Top", index=False)


def normalize_ticker(t: str) -> Optional[str]:
    if not t:
        return None
    t = str(t).strip().upper()
    t = t.replace(".", "-")  # BRK.B -> BRK-B (일반 표기 통일)
    if not re.fullmatch(r"[A-Z0-9\-]{1,15}", t):
        return None
    return t


def fetch_sp500_from_slickcharts(debug: bool) -> Tuple[str, pd.DataFrame]:
    import requests

    if debug:
        print(f"[DEBUG] Fetch slickcharts: {SLICK_SP500_URL}", flush=True)

    r = requests.get(SLICK_SP500_URL, headers=ua_headers(), timeout=(5, 30))
    r.raise_for_status()

    tables = pd.read_html(StringIO(r.text))
    if not tables:
        raise RuntimeError("Slickcharts 테이블 파싱 실패")

    tb = tables[0].copy()

    # 보통 컬럼: #, Company, Symbol, Weight, Price, Chg, % Chg
    colmap = {str(c).strip().lower(): c for c in tb.columns}

    def pick_col(*names):
        for n in names:
            if n in colmap:
                return colmap[n]
        return None

    c_company = pick_col("company")
    c_symbol = pick_col("symbol")
    c_weight = pick_col("weight")
    c_price = pick_col("price")

    if not (c_company and c_symbol and c_weight):
        raise RuntimeError(f"Slickcharts 컬럼 구성이 예상과 다릅니다: {list(tb.columns)}")

    out = pd.DataFrame({
        "종목명": tb[c_company].astype(str),
        "티커": tb[c_symbol].astype(str),
        "비중(Weight)%": tb[c_weight],
        "종가(참고)": tb[c_price] if c_price else None,
    })

    out["티커"] = out["티커"].map(normalize_ticker)
    out = out.dropna(subset=["티커"]).copy()

    # Weight는 문자열(%)일 수 있음
    out["비중(Weight)%"] = (
        out["비중(Weight)%"].astype(str).str.replace("%", "", regex=False).str.replace(",", "", regex=False)
    )
    out["비중(Weight)%"] = pd.to_numeric(out["비중(Weight)%"], errors="coerce")

    if "종가(참고)" in out.columns:
        out["종가(참고)"] = pd.to_numeric(out["종가(참고)"], errors="coerce")

    # 비중 내림차순 정렬
    out = out.sort_values(["비중(Weight)%", "티커"], ascending=[False, True]).reset_index(drop=True)
    return "S&P500 Constituents (Slickcharts Weight)", out


def fetch_ratios_fmp(
    tickers: List[str],
    api_key: str,
    pause: float,
    debug: bool,
) -> Dict[str, Dict[str, float]]:
    """
    FMP가 있으면 ROE/PER/PBR을 채웁니다.
    키가 없으면 호출하지 않습니다.
    """
    import requests

    base = "https://financialmodelingprep.com/api/v3"
    session = requests.Session()

    def get_json(url: str) -> object:
        r = session.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=(5, 30))
        r.raise_for_status()
        return r.json()

    out: Dict[str, Dict[str, float]] = {}

    for i, tk in enumerate(tickers, 1):
        # ratio ttm에 포함될 가능성이 가장 큼
        url = f"{base}/ratios-ttm/{tk}?apikey={api_key}"
        if debug and (i == 1 or i % 10 == 0):
            print(f"[DEBUG] FMP ratios-ttm {i}/{len(tickers)} {tk}", flush=True)

        try:
            j = get_json(url)
            time.sleep(pause)

            if isinstance(j, list) and len(j) >= 1 and isinstance(j[0], dict):
                d = j[0]
            elif isinstance(j, dict):
                d = j
            else:
                continue

            # 다양한 키를 흡수
            roe = None
            per = None
            pbr = None

            for k in ["returnOnEquityTTM", "roeTTM", "returnOnEquity"]:
                if k in d and d[k] is not None:
                    roe = float(d[k]) * (100.0 if float(d[k]) <= 2.0 else 1.0)  # 0.12 형태 대비
                    break

            for k in ["priceEarningsRatioTTM", "peRatioTTM", "priceEarningsRatio"]:
                if k in d and d[k] is not None:
                    per = float(d[k])
                    break

            for k in ["priceToBookRatioTTM", "pbRatioTTM", "priceToBookRatio"]:
                if k in d and d[k] is not None:
                    pbr = float(d[k])
                    break

            v = {}
            if roe is not None:
                v["ROE(%)"] = roe
            if per is not None:
                v["PER"] = per
            if pbr is not None:
                v["PBR"] = pbr

            if v:
                out[tk] = v
        except Exception:
            # 키/레이트리밋/일부종목 결측은 무시하고 진행
            time.sleep(pause)
            continue

    return out


def print_rich(title: str, df: pd.DataFrame, preview_rows: int):
    try:
        from rich.console import Console
        from rich.table import Table
        from rich import box
        from rich.text import Text
    except Exception:
        print(title)
        print(df.head(preview_rows).to_string(index=False))
        return

    console = Console()
    console.print(f"{title} | 프로그램: {APP_NAME} ({APP_FILE}) v{APP_VERSION} | 제작자: {AUTHOR_NAME}")

    view = df.head(preview_rows).copy()

    highlight_styles = {
        "ROE(%)": "bold hot_pink",
        "PER": "bold blue",
        "PBR": "bold white",
    }
    right_cols = set(view.columns)

    t = Table(box=box.SIMPLE, show_lines=False, pad_edge=False)
    for c in view.columns:
        t.add_column(
            Text(str(c), style=highlight_styles.get(c, "bold")),
            justify="right" if c in right_cols else "left",
            no_wrap=True,
        )

    def cell(c, v):
        if c == "순위":
            s = "" if pd.isna(v) else str(int(v))
        elif c in ["비중(Weight)%", "종가(참고)", "ROE(%)", "PER", "PBR"]:
            s = fmt_float2(v)
        else:
            s = "" if pd.isna(v) else str(v)
        style = highlight_styles.get(c)
        return Text(s, style=style) if style else s

    for _, r in view.iterrows():
        t.add_row(*[cell(c, r[c]) for c in view.columns])

    console.print(t)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--top", type=int, default=100, help="상위 N개(기본 100)")
    ap.add_argument("--preview", type=int, default=25, help="터미널 미리보기 행 수(기본 25)")
    ap.add_argument("--candidates", type=int, default=200, help="후보 티커 수(기본 200)")
    ap.add_argument("--fmp-key", type=str, default=None, help="FMP API 키(있으면 ROE/PER/PBR 채움)")
    ap.add_argument("--fmp-pause", type=float, default=0.4, help="FMP 호출 간 대기(초)")
    ap.add_argument("--debug", action="store_true", help="진행 로그 출력")
    args = ap.parse_args()

    if args.debug:
        print("[DEBUG] Load S&P500 list", flush=True)

    source_name, base = fetch_sp500_from_slickcharts(debug=args.debug)
    base = base.head(args.candidates).copy()

    # 기본 프레임 구성
    df = base.copy()
    df.insert(0, "순위", range(1, len(df) + 1))
    df["시장"] = "USA"

    # 중요도 순서: ROE -> PER -> PBR
    df.insert(4, "ROE(%)", pd.NA)
    df.insert(5, "PER", pd.NA)
    df.insert(6, "PBR", pd.NA)

    # FMP가 있으면 채우기
    fmp_used = False
    if args.fmp_key:
        fmp_used = True
        tickers = df["티커"].tolist()
        if args.debug:
            print("[DEBUG] Fill ROE/PER/PBR via FMP", flush=True)
        ratios = fetch_ratios_fmp(tickers, api_key=args.fmp_key.strip(), pause=args.fmp_pause, debug=args.debug)
        for i, tk in enumerate(tickers):
            r = ratios.get(tk)
            if not r:
                continue
            if "ROE(%)" in r:
                df.at[i, "ROE(%)"] = r["ROE(%)"]
            if "PER" in r:
                df.at[i, "PER"] = r["PER"]
            if "PBR" in r:
                df.at[i, "PBR"] = r["PBR"]

    # 저장/출력 컬럼 확정
    cols = [
        "순위", "종목명", "티커", "시장",
        "ROE(%)", "PER", "PBR",
        "비중(Weight)%", "종가(참고)",
    ]
    df = df[cols].copy()

    asof = dt.datetime.now().strftime("%Y%m%d %H:%M:%S")
    meta_kv = build_meta(asof, args.top, args.candidates, source_name, fmp_used=fmp_used)

    day = dt.datetime.now().strftime("%Y%m%d")
    csv_out = f"US_Top{args.top}_{day}.csv"
    xlsx_out = f"US_Top{args.top}_{day}.xlsx"

    save_csv_with_meta(csv_out, meta_kv, df.head(args.top))
    save_xlsx_with_meta(xlsx_out, meta_kv, df.head(args.top))

    if not args.debug:
        clear_screen()

    print_rich(
        f"미국 Top{args.top} (S&P500 Weight 기반) 기준 {asof} 미리보기 {args.preview}개 | 제작자: ITcools",
        df.head(args.top),
        min(args.preview, args.top),
    )

    print(f"저장 완료: {csv_out}")
    print(f"저장 완료: {xlsx_out}")
    print(f"사용조건(요약): {LICENSE_SUMMARY}")
    print(f"제작자: {AUTHOR_NAME} <{AUTHOR_EMAIL}>")
    print(f"Naver Influencer: {AUTHOR_LINKS['Naver Influencer']}")
    print(f"Naver Blog: {AUTHOR_LINKS['Naver Blog']}")
    print(f"X: {AUTHOR_LINKS['X']}")
    print(f"YouTube: {AUTHOR_LINKS['YouTube']}")


if __name__ == "__main__":
    main()
