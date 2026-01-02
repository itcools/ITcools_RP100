# -*- coding: utf-8 -*-
"""
프로그램명: ROE Pulse 100
파일명: ITcools_RP100.py
설명: 우리나라(코스피+코스닥) 시가총액 Top N 종목의 ROE(근사), PER, PBR을 우선 표시하고
      터미널 표 출력 + CSV/XLSX 저장까지 한 번에 수행합니다.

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
import argparse
import datetime as dt
import warnings

import pandas as pd
from pykrx import stock

# LibreSSL 환경에서 뜨는 urlli# -*��고 숨김(출력 전 단계에서 차단)
warnings.filterwarnings("ignore", message=r"urllib3 v2 only supports OpenSSL.*LibreSSL.*")


APP_NAME = "ROE Pulse 100"
APP_FILE = "ITcools_RP100.py"
APP_VERSION = "1.0.0"

AUTHOR_NAME = "ITcools"
AUTHOR_EMAIL = "itcools@naver.com"
AUTHOR_LINKS = {
    "Naver Influencer": "https://in.naver.com/itcools",
    "Naver Blog": "https://blog.naver.com/itcools",
    "X": "https://x.com/ITcools",
    "YouTube": "https://www.youtube.com/@ITcools",
}

LICENSE_SUMMARY = (
    "개인 사용 허용 | 재배포/판매/상업적 이용 금지 | 출처 표기 유지"
)


def clear_screen():
    os.system("cls" if os.name == "nt" else "clear")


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


def nearest_prev_business_day_kr(yyyymmdd: str) -> str:
    return stock.get_nearest_business_day_in_a_week(yyyymmdd, prev=True)


def build_meta(asof: str, topn: int):
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return [
        ("프로그램명", APP_NAME),
        ("파일명", APP_FILE),
        ("버전", APP_VERSION),
        ("제작자", AUTHOR_NAME),
        ("이메일", AUTHOR_EMAIL),
        ("생성시각", now),
        ("기준일", asof),
        ("TopN", str(topn)),
        ("사용조건(요약)", LICENSE_SUMMARY),
        ("Naver Influencer", AUTHOR_LINKS["Naver Influencer"]),
        ("Naver Blog", AUTHOR_LINKS["Naver Blog"]),
        ("X", AUTHOR_LINKS["X"]),
        ("YouTube", AUTHOR_LINKS["YouTube"]),
    ]


def save_csv_with_meta(csv_path: str, meta_kv, df: pd.DataFrame):
    # CSV 맨 위에 메타 정보를 주석 라인으로 남깁니다.
    # 데이터만 깔끔하게 쓰고 싶으면, 아래 메타 블록을 제거하고 df.to_csv만 쓰시면 됩니다.
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        for k, v in meta_kv:
            f.write(f"# {k}: {v}\n")
        f.write("# ---\n")
        df.to_csv(f, index=False)


def save_xlsx_with_meta(xlsx_path: str, meta_kv, df: pd.DataFrame):
    meta_df = pd.DataFrame(meta_kv, columns=["항목", "값"])
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as w:
        meta_df.to_excel(w, sheet_name="META", index=False)
        df.to_excel(w, sheet_name="KR_Top", index=False)


def get_kr_top(asof: str, topn: int):
    asof = nearest_prev_business_day_kr(asof)

    cap_kospi = stock.get_market_cap_by_ticker(asof, market="KOSPI").copy()
    cap_kosdaq = stock.get_market_cap_by_ticker(asof, market="KOSDAQ").copy()
    cap_kospi["시장"] = "KOSPI"
    cap_kosdaq["시장"] = "KOSDAQ"

    cap = pd.concat([cap_kospi, cap_kosdaq], axis=0)
    cap.index.name = "티커"
    cap = cap.reset_index()

    fun_kospi = stock.get_market_fundamental_by_ticker(asof, market="KOSPI").copy()
    fun_kosdaq = stock.get_market_fundamental_by_ticker(asof, market="KOSDAQ").copy()
    fun = pd.concat([fun_kospi, fun_kosdaq], axis=0)
    fun.index.name = "티커"
    fun = fun.reset_index()

    df = cap.merge(fun, on="티커", how="left")

    name_map = {t: stock.get_market_ticker_name(t) for t in df["티커"].tolist()}
    df["종목명"] = df["티커"].map(name_map)

    for c in ["시가총액", "종가", "EPS", "PER", "PBR", "BPS", "DPS", "DIV"]:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce")

    df = df.sort_values(["시가총액", "종목명", "티커"], ascending=[False, True, True]).head(topn).copy()
    df.insert(0, "순위", range(1, len(df) + 1))

    df["ROE(근사)%"] = (df["EPS"] / df["BPS"]) * 100

    # ROE -> PER -> PBR 우선 배치
    cols = [
        "순위", "종목명", "티커", "시장",
        "ROE(근사)%", "PER", "PBR",
        "시가총액", "종가",
        "EPS", "BPS",
        "DPS", "DIV",
    ]
    return asof, df[cols]


def print_rich(title: str, df: pd.DataFrame, preview_rows: int):
    from rich.console import Console
    from rich.table import Table
    from rich import box
    from rich.text import Text

    console = Console()
    console.print(f"{title} | 프로그램: {APP_NAME} ({APP_FILE}) v{APP_VERSION} | 제작자: {AUTHOR_NAME}")

    view = df.head(preview_rows).copy()

    # 컬러: ROE 핑크, PER 블루, PBR 화이트
    highlight_styles = {
        "ROE(근사)%": "bold hot_pink",
        "PER": "bold blue",
        "PBR": "bold white",
    }

    right_cols = {
        "순위", "시가총액", "종가", "EPS", "BPS", "DPS", "DIV",
        "ROE(근사)%", "PER", "PBR",
    }

    t = Table(box=box.SIMPLE, show_lines=False, pad_edge=False)

    for c in view.columns:
        header = Text(str(c), style=highlight_styles.get(c, "bold"))
        t.add_column(header, justify=("right" if c in right_cols else "left"), no_wrap=True)

    def cell(c, v):
        if c == "순위":
            s = "" if pd.isna(v) else str(int(v))
        elif c in ["시가총액", "종가", "EPS", "BPS", "DPS"]:
            s = fmt_int(v)
        elif c in ["ROE(근사)%", "PER", "PBR", "DIV"]:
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
    ap.add_argument("--date", type=str, default=None, help="기준일 YYYYMMDD, 미지정 시 오늘")
    ap.add_argument("--top", type=int, default=100, help="상위 N개(기본 100)")
    ap.add_argument("--preview", type=int, default=25, help="터미널 출력 행 수(기본 25)")
    args = ap.parse_args()

    start = args.date if args.date else dt.date.today().strftime("%Y%m%d")
    asof, df = get_kr_top(start, args.top)

    meta_kv = build_meta(asof, args.top)

    csv_out = f"KR_Top{args.top}_{asof}.csv"
    xlsx_out = f"KR_Top{args.top}_{asof}.xlsx"

    save_csv_with_meta(csv_out, meta_kv, df)
    save_xlsx_with_meta(xlsx_out, meta_kv, df)

    clear_screen()

    print_rich(
        f"우리나라 시총 Top{args.top} (코스피+코스닥) 기준일 {asof} 미리보기 {args.preview}개",
        df,
        args.preview,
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
