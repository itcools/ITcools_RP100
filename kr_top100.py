# roe_top100.py
# 실행: python3 stocks/roe_top100.py
# 옵션: python3 stocks/roe_top100.py --date 20251231 --top 100 --preview 100

import os
import argparse
import datetime as dt
import warnings

import pandas as pd
from pykrx import stock

# 1) LibreSSL 경고 숨김(출력되기 전에 경고 자체를 막습니다)
warnings.filterwarnings("ignore", message=r"urllib3 v2 only supports OpenSSL.*LibreSSL.*")


def clear_screen():
    # macOS/Linux: clear, Windows: cls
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

    # ROE -> PER -> PBR 순으로 앞쪽 배치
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
    console.print(title)

    view = df.head(preview_rows).copy()

    # 컬러 지정: ROE 핑크, PER 블루, PBR 화이트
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
    ap.add_argument("--top", type=int, default=100, help="상위 N개")
    ap.add_argument("--preview", type=int, default=25, help="터미널 미리보기 행 수")
    args = ap.parse_args()

    start = args.date if args.date else dt.date.today().strftime("%Y%m%d")
    asof, df = get_kr_top(start, args.top)

    csv_out = f"KR_Top{args.top}_{asof}.csv"
    xlsx_out = f"KR_Top{args.top}_{asof}.xlsx"

    df.to_csv(csv_out, encoding="utf-8-sig", index=False)
    with pd.ExcelWriter(xlsx_out, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="KR_Top", index=False)

    # 2) 출력 직전에 화면 정리
    clear_screen()

    print_rich(
        f"우리나라 시총 Top{args.top} (코스피+코스닥) 기준일 {asof} 미리보기 {args.preview}개",
        df,
        args.preview,
    )
    print(f"저장 완료: {csv_out}")
    print(f"저장 완료: {xlsx_out}")


if __name__ == "__main__":
    main()
