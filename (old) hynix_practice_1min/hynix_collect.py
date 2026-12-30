# -*- coding: utf-8 -*-
"""
SK하이닉스(000660) 1분봉 전체 수집기  (키움 OpenAPI+ / pykiwoom)

실행 환경
  - 32비트 Python (예: C:\\Python310-32\\python.exe)
  - pip install pykiwoom pandas PyQt5
  - 키움 OpenAPI+ 설치 완료, 실행 시 뜨는 로그인 창에서 로그인

실행
  C:\\Python310-32\\python.exe hynix_collect.py

결과
  ./data/000660_1min.csv   (datetime,open,high,low,close,volume — 오래된 순)
  기존 파일이 있으면 새로 받은 데이터와 합쳐서(중복 제거) 저장합니다.
  중간에 오류가 나도 지금까지 받은 분량은 저장됩니다.
"""
import sys
import time
from pathlib import Path

import pandas as pd
from pykiwoom.kiwoom import Kiwoom

CODE = "000660"            # SK하이닉스
TR_INTERVAL = 3.8          # 키움 조회 제한(초당 제한)을 피하기 위한 대기(초)
MAX_PAGES = 2000           # 안전장치 (1페이지 ≈ 900봉)
OUT_DIR = Path(__file__).resolve().parent / "data"
OUT_FILE = OUT_DIR / f"{CODE}_1min.csv"


def to_num(series: pd.Series) -> pd.Series:
    """'+185000', '-185000', '1,234' 같은 문자열을 양수 숫자로 변환"""
    cleaned = series.astype(str).str.replace(r"[+\-,\s]", "", regex=True)
    return pd.to_numeric(cleaned, errors="coerce")


def normalize(df: pd.DataFrame) -> pd.DataFrame:
    out = pd.DataFrame()
    out["datetime"] = pd.to_datetime(
        df["체결시간"].astype(str).str.strip(), format="%Y%m%d%H%M%S", errors="coerce"
    ).dt.strftime("%Y-%m-%d %H:%M")
    out["open"] = to_num(df["시가"])
    out["high"] = to_num(df["고가"])
    out["low"] = to_num(df["저가"])
    out["close"] = to_num(df["현재가"])
    out["volume"] = to_num(df["거래량"])
    return out.dropna()


def save(pages: list) -> None:
    if not pages:
        print("저장할 새 데이터가 없습니다.")
        return
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    frames = list(pages)
    if OUT_FILE.exists():
        try:
            frames.append(pd.read_csv(OUT_FILE, dtype={"datetime": str}))
        except Exception as e:  # 깨진 기존 파일은 무시
            print(f"기존 파일을 읽지 못했습니다(무시): {e}")
    merged = pd.concat(frames, ignore_index=True)
    merged = (
        merged.drop_duplicates(subset="datetime", keep="first")
        .sort_values("datetime")
        .reset_index(drop=True)
    )
    for col in ("open", "high", "low", "close", "volume"):
        merged[col] = merged[col].astype("int64")
    merged.to_csv(OUT_FILE, index=False, encoding="utf-8")
    days = merged["datetime"].str[:10].nunique()
    print(
        f"저장 완료: {OUT_FILE}\n"
        f"  {len(merged):,}봉 · {days:,}거래일 · {merged['datetime'].iloc[0]} ~ {merged['datetime'].iloc[-1]}"
    )


def main() -> None:
    kiwoom = Kiwoom()
    kiwoom.CommConnect(block=True)
    print("키움 로그인 완료. 1분봉 수집을 시작합니다 (최신 → 과거 순).")

    pages = []
    next_flag = 0
    try:
        for n in range(1, MAX_PAGES + 1):
            df = kiwoom.block_request(
                "opt10080",
                종목코드=CODE,
                틱범위="1",
                수정주가구분=1,
                output="주식분봉차트조회",
                next=next_flag,
            )
            if df is None or len(df) == 0:
                print("더 이상 받을 데이터가 없습니다.")
                break

            page = normalize(df)
            if page.empty:
                print("빈 페이지를 받아 중단합니다.")
                break
            pages.append(page)

            total = sum(len(p) for p in pages)
            print(f"[{n:>4}] 누적 {total:>9,}봉 · 가장 오래된 봉 {page['datetime'].min()}")

            if not kiwoom.tr_remained:
                print("서버가 제공하는 가장 오래된 데이터까지 받았습니다.")
                break

            next_flag = 2
            time.sleep(TR_INTERVAL)
    except KeyboardInterrupt:
        print("\n사용자 중단 — 지금까지 받은 데이터를 저장합니다.")
    finally:
        save(pages)


if __name__ == "__main__":
    main()
    sys.exit(0)
