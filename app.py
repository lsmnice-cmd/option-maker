# -*- coding: utf-8 -*-
"""
신화 업무 도구 통합 앱  v3.0

[도구]
 1. 거래처원장 비교
    - 신화 표준 원장 / 거래처 ERP 원장 서식 자동 인식, 상품명 무시하고 중량·단가·금액으로 행 짝짓기
    - 분할 기재 합산 대조, 일자별 대조, 결과 xlsx 다운로드
 2. 상품 중량 및 옵션가 자동 생성기
    - 메인 상품 파일 + 추가상품(supplementProduct) 파일을 함께 올려 같은 기준가로 계산
    - 기준가는 파일 전 행에서 '중량×단가−옵션가' 역산으로 자동 감지, 파일 간 불일치 경고
    - 기준가 변경 시 전체 자동 재계산(품절 행 정리 옵션), 어긋난 행 표 + 한 번에 고치기
    - 품목별 kg단가 표에서 일괄 수정(본 상품 1kg 품목은 새 기준가 자동 제안)
    - 품목 선택 → 단가·옵션명 수정·새 중량 추가 / 품절(재고 0) 정리(전부 품절이면 자리표시 행 유지)
    - 목록에 없는 품목 새로 만들기, 되돌리기, 파일별 다운로드(xls)
 3. 배송 달력 배너 생성기 (HTML 내장)
    - 표시 모드: 연휴 전 마지막 발송일(13시 주문까지) / 택배 발송 X / 발송 재개
    - 다음 달까지 이어서 표시(월말에 찍으면 자동), 한 주 안에 12/31 → 1/1 연속 표기
    - 하단 안내 문구 날짜순 자동 생성, 주 선택, 테마 4종, PNG/JPG 3배 해상도 저장

[v3.0 변경사항]
 · 배송 달력: 작업 내용 자동 저장(브라우저) — 다시 열어도 마지막 작업이 그대로 복원.
 · PNG/JPG 저장 때마다 '최근 작업' 기록(썸네일·제목·시각) — [불러오기]로 되돌려 수정 후 재저장.
 · 작업 파일(JSON) 내려받기/불러오기(다른 PC로 옮길 때), [새로 시작] 버튼.

[v2.9 변경사항]
 · 배송 달력: 「연휴 구간 한 번에 넣기」 — 연휴 종류(크리스마스·신정·연말연시·설·추석·여름휴가·임시휴무·직접 입력)
   선택 + 시작일/종료일로 구간 전체에 택배 발송 X를 찍고, 달력 위 띠지(🎄 크리스마스 연휴)와
   배너 아래 안내 카드(인사말)를 자동 생성. 하단 문구에도 구간 이름 포함.
 · 택배 발송 X 모드에서 Shift+클릭으로 범위 한 번에 찍기.

[v2.8 변경사항]
 · 코드 상단 버전 이력을 현재 기능 요약으로 정리.

[실행 시 정리]
 - 같은 폴더의 구버전 신화업무도구_v*.py 는 '구파일' 폴더로 자동 이동 (현재 버전 파일은 제외)
"""
import io
import re
from collections import defaultdict
from datetime import datetime

import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
import xlwt
import os
import shutil
import sys

APP_VERSION = "v3.0"


def _archive_old_versions():
    """같은 폴더의 구버전 신화업무도구_v*.py 를 '구파일' 폴더로 옮긴다. (설정·데이터 파일은 건드리지 않음)"""
    try:
        me_path = os.path.abspath(__file__)
        here, me = os.path.dirname(me_path), os.path.basename(me_path)
        old_dir = os.path.join(here, "구파일")
        for fn in os.listdir(here):
            m = re.match(r"신화업무도구_v(\d+(?:\.\d+)*)\.py$", fn)
            if not m or fn == me:
                continue
            if "v" + m.group(1) == APP_VERSION:      # 현재 버전과 같은 파일은 절대 건드리지 않음
                continue
            os.makedirs(old_dir, exist_ok=True)
            shutil.move(os.path.join(here, fn), os.path.join(old_dir, fn))
    except Exception:
        pass


_archive_old_versions()

st.set_page_config(page_title="신화 업무 도구", layout="wide")

# ─────────────────────────────────────────────────────────────
# 도구 선택
# ─────────────────────────────────────────────────────────────
if "tool" not in st.session_state:
    st.session_state.tool = None

TOOLS = {
    "ledger": "📑 거래처원장 비교",
    "option": "⚖️ 상품 중량 및 옵션가 자동 생성기",
    "banner": "🗓️ 배송 달력 배너 생성기",
}


def go_home():
    st.session_state.tool = None


if st.session_state.tool is None:
    st.title(f"신화 업무 도구 {APP_VERSION}")
    st.caption("사용할 도구를 선택하세요")
    st.markdown("---")

    c1, c2, c3 = st.columns(3)
    with c1:
        st.subheader("📑 거래처원장 비교")
        st.write(
            "서식이 서로 다른 원장 두 개를 대조합니다.  \n"
            "상품명·상품코드는 무시하고 **일자별 중량·금액**이 맞는지 확인합니다."
        )
        if st.button("거래처원장 비교 열기", type="primary", use_container_width=True):
            st.session_state.tool = "ledger"
            st.rerun()

    with c2:
        st.subheader("⚖️ 상품 중량 및 옵션가 자동 생성기")
        st.write(
            "메인 상품 + 추가상품 파일을 함께 올려 **같은 기준가**로 계산합니다.  \n"
            "기준가를 바꾸면 두 파일 전체 옵션가가 한 번에 다시 계산됩니다."
        )
        if st.button("옵션가 생성기 열기", type="primary", use_container_width=True):
            st.session_state.tool = "option"
            st.rerun()

    with c3:
        st.subheader("🗓️ 배송 달력 배너 생성기")
        st.write(
            "날짜를 클릭해 휴무·재개·마감일을 표시하고  \n"
            "스마트스토어용 **배송 안내 달력 배너**를 PNG/JPG로 저장합니다."
        )
        if st.button("배너 생성기 열기", type="primary", use_container_width=True):
            st.session_state.tool = "banner"
            st.rerun()

    st.stop()

with st.sidebar:
    st.markdown("### 도구")
    pick = st.radio("이동", list(TOOLS.keys()),
                    format_func=lambda k: TOOLS[k],
                    index=list(TOOLS.keys()).index(st.session_state.tool),
                    label_visibility="collapsed")
    if pick != st.session_state.tool:
        st.session_state.tool = pick
        st.rerun()
    st.markdown("---")
    st.button("🏠 메인 화면으로", on_click=go_home, use_container_width=True)
    st.caption(APP_VERSION)


# ═════════════════════════════════════════════════════════════
# 도구 1 — 거래처원장 비교 (서식 자동 인식)
# ═════════════════════════════════════════════════════════════
SHINHWA_COLS = ["월일", "상품명", "원산지", "Box", "Kg",
                "매입단가", "매입공급가", "매입부가세", "매입합계",
                "매출단가", "매출공급가", "매출부가세", "매출합계",
                "지급액", "수금액", "미수금액", "X1", "X2", "X3"]

FORMAT_LABEL = {
    "shinhwa": "신화 표준 원장 (월/일 · 상품명 · 매입/매출)",
    "partner": "거래처 ERP 원장 (일자 · 적요 · 중량(kg) · 매출금액)",
}


def _cell(v):
    return "" if pd.isna(v) else str(v).strip()


def detect_format(raw):
    """헤더 행을 위에서부터 훑어 서식을 판별한다. → (서식코드, 헤더행index)"""
    for i in range(min(25, len(raw))):
        vals = [_cell(v) for v in raw.iloc[i].tolist()]
        joined = " ".join(vals)
        if "월/일" in joined and "상품명" in joined:
            return "shinhwa", i
        if "일자" in vals and any("중량" in v for v in vals):
            return "partner", i
    return None, None


def load_shinhwa(raw, hr):
    """신화 표준 원장 → 표준 컬럼(날짜·상품명·중량·단가·금액·수금·미수)"""
    ncol = min(raw.shape[1], len(SHINHWA_COLS))
    df = raw.iloc[hr + 1:, :ncol].reset_index(drop=True).copy()
    df.columns = SHINHWA_COLS[:ncol]
    df["엑셀행"] = df.index + hr + 2
    for c in SHINHWA_COLS:
        if c not in df.columns:
            df[c] = np.nan

    df["월일"] = df["월일"].astype(str).str.strip()
    df = df[df["월일"].str.match(r"\d{4}[/.\-]\d{1,2}[/.\-]\d{1,2}")].reset_index(drop=True)
    for c in ["Kg", "매입단가", "매입합계", "매출단가", "매출합계",
              "미수금액", "수금액", "지급액"]:
        df[c] = pd.to_numeric(df.get(c), errors="coerce")

    out = pd.DataFrame({
        "날짜": pd.to_datetime(df["월일"], errors="coerce").dt.strftime("%Y-%m-%d"),
        "상품명": df["상품명"].fillna("").astype(str).str.strip(),
        "중량": df["Kg"].fillna(0.0),
        "단가": df["매입단가"].fillna(df["매출단가"]).fillna(0.0),
        "금액": df["매입합계"].fillna(df["매출합계"]).fillna(0.0),
        "수금": df["수금액"].fillna(0.0) + df["지급액"].fillna(0.0),
        "미수": df["미수금액"],
        "엑셀행": df["엑셀행"],
    })
    return out.dropna(subset=["날짜"]).reset_index(drop=True)


def load_partner(raw, hr):
    """거래처 ERP 원장(일자·적요·중량(kg)·단가·매출금액·수금액·매입금액·출금액·잔액)"""
    hdr = [_cell(v) for v in raw.iloc[hr].tolist()]

    def find(*keys):
        for i, h in enumerate(hdr):          # 1) 완전 일치 우선
            if h in keys:
                return i
        for i, h in enumerate(hdr):          # 2) 부분 일치
            if any(k in h for k in keys):
                return i
        return None

    i_date, i_note = find("일자"), find("적요")
    i_w, i_p = find("중량(kg)", "중량"), find("단가")
    i_sale, i_buy = find("매출금액"), find("매입금액")
    i_in, i_out = find("수금액"), find("출금액")
    i_bal = find("잔액")

    df = raw.iloc[hr + 1:].reset_index(drop=True).copy()
    df["엑셀행"] = df.index + hr + 2

    d = pd.to_numeric(df[i_date], errors="coerce")
    keep = d.notna() & d.fillna(0).astype("int64").astype(str).str.match(r"\d{8}$")
    df, d = df[keep].copy(), d[keep].astype("int64").astype(str)

    def num(idx):
        if idx is None:
            return pd.Series(0.0, index=df.index)
        return pd.to_numeric(df[idx], errors="coerce").fillna(0.0)

    sale, buy, w = num(i_sale), num(i_buy), num(i_w)
    is_buy = (buy != 0) & (sale == 0)          # 반품/입고 → 부호 반전

    out = pd.DataFrame({
        "날짜": pd.to_datetime(d, format="%Y%m%d", errors="coerce")
                 .dt.strftime("%Y-%m-%d").values,
        "상품명": (df[i_note].fillna("").astype(str).str.strip().values
                if i_note is not None else ""),
        "중량": np.where(is_buy, -w, w),
        "단가": num(i_p).values,
        "금액": (sale - buy).values,
        "수금": (num(i_in) - num(i_out)).values,
        "미수": (pd.to_numeric(df[i_bal], errors="coerce").values
                if i_bal is not None else np.nan),
        "엑셀행": df["엑셀행"].values,
    })
    return out.dropna(subset=["날짜"]).reset_index(drop=True)


def ledger_load(file):
    """업로드된 원장 파일 → (서식코드, 표준화된 DataFrame)"""
    raw = pd.read_excel(file, sheet_name=0, header=None)
    fmt, hr = detect_format(raw)
    if fmt == "shinhwa":
        return fmt, load_shinhwa(raw, hr)
    if fmt == "partner":
        return fmt, load_partner(raw, hr)
    raise ValueError("원장 서식을 인식하지 못했습니다. "
                     "'월/일 + 상품명' 또는 '일자 + 중량' 헤더가 있어야 합니다.")


# ── 일자별 집계 대조 ─────────────────────────────────────────
def daily_frame(df):
    g = df.groupby("날짜").agg(중량=("중량", "sum"), 금액=("금액", "sum"),
                              수금=("수금", "sum"))
    live = df[(df["중량"] != 0) | (df["금액"] != 0)]
    g = g.join(live.groupby("날짜").size().rename("건수"), how="left")
    g["건수"] = g["건수"].fillna(0)
    return g


def compare_daily(a, b, tol_w, tol_amt, use_cash):
    da, db = daily_frame(a), daily_frame(b)
    sa, sb = set(da.index), set(db.index)
    m = da.join(db, how="outer", lsuffix="_A", rsuffix="_B").fillna(0.0)
    m["중량차"] = (m["중량_A"] - m["중량_B"]).round(3)
    m["금액차"] = (m["금액_A"] - m["금액_B"]).round(0)
    m["수금차"] = (m["수금_A"] - m["수금_B"]).round(0)
    m["건수차"] = m["건수_A"] - m["건수_B"]

    def verdict(row):
        d = row.name
        if d not in sb:
            return "B파일 없음"
        if d not in sa:
            return "A파일 없음"
        bad = []
        if abs(row["중량차"]) > tol_w:
            bad.append("중량")
        if abs(row["금액차"]) > tol_amt:
            bad.append("금액")
        if use_cash and abs(row["수금차"]) > tol_amt:
            bad.append("수금")
        return "일치" if not bad else " · ".join(bad) + " 차이"

    m["판정"] = m.apply(verdict, axis=1)
    m = m.reset_index().rename(columns={"index": "날짜"})
    return m[["날짜", "중량_A", "중량_B", "중량차", "금액_A", "금액_B", "금액차",
              "수금_A", "수금_B", "수금차", "건수_A", "건수_B", "건수차", "판정"]]


# ── 품목 짝짓기 (상품명 무시 · 숫자로 매칭 · 분할 기재 합산) ──
PAIR_ORDER = {"A파일 없음": 0, "B파일 없음": 1, "중량·금액 다름": 2,
              "금액 다름": 3, "중량 다름": 4, "분할 일치": 8, "일치": 9}

MATCHED = ("일치", "분할 일치")


def _agg(rows):
    """여러 행을 한 덩어리로 합쳐 표시용 dict를 만든다."""
    names = [str(r["상품명"]) for r in rows]
    if len(names) > 3:
        label = " + ".join(names[:3]) + f" 외 {len(names) - 3}건"
    else:
        label = " + ".join(names)
    prices = {round(float(r["단가"])) for r in rows}
    return {
        "행": ", ".join(str(int(r["엑셀행"])) for r in rows),
        "상품명": label,
        "중량": round(sum(float(r["중량"]) for r in rows), 3),
        "단가": prices.pop() if len(prices) == 1 else np.nan,
        "금액": round(sum(float(r["금액"]) for r in rows)),
        "건수": len(rows),
    }


def _verdict(dw, damt, tol_w, tol_amt, n_a, n_b):
    bad = []
    if abs(dw) > tol_w:
        bad.append("중량")
    if abs(damt) > tol_amt:
        bad.append("금액")
    if not bad:
        return "분할 일치" if (n_a > 1 or n_b > 1) else "일치"
    return "·".join(bad) + " 다름"


def match_day(la, lb, tol_w, tol_amt):
    """같은 날짜의 A행·B행을 숫자만 보고 짝짓는다. 1:N(분할 기재)도 묶어서 처리."""
    usedA, usedB, pairs = set(), set(), []

    # 1) 1:1 완전 일치 (중량·금액 모두 허용오차 안)
    for i, r in enumerate(la):
        best, bs = None, None
        for j, s in enumerate(lb):
            if j in usedB:
                continue
            dw = abs(r["중량"] - s["중량"])
            da = abs(r["금액"] - s["금액"])
            if dw <= tol_w and da <= tol_amt:
                v = dw + da / 1e6
                if bs is None or v < bs:
                    best, bs = j, v
        if best is not None:
            usedA.add(i)
            usedB.add(best)
            pairs.append((_agg([r]), _agg([lb[best]]), "일치"))

    # 2) 남은 행을 '같은 단가'끼리 묶어 합계로 대조 (한 건을 여러 줄로 나눠 적은 경우)
    def group(rows, used):
        g = defaultdict(list)
        for i, r in enumerate(rows):
            if i in used or pd.isna(r["단가"]):
                continue
            g[round(float(r["단가"]))].append(i)
        return g

    ga, gb = group(la, usedA), group(lb, usedB)
    for p in sorted(set(ga) & set(gb)):
        ra = [la[i] for i in ga[p]]
        rb = [lb[j] for j in gb[p]]
        A, B = _agg(ra), _agg(rb)
        label = _verdict(A["중량"] - B["중량"], A["금액"] - B["금액"],
                         tol_w, tol_amt, len(ra), len(rb))
        usedA.update(ga[p])
        usedB.update(gb[p])
        pairs.append((A, B, label))

    # 3) 단가가 서로 다른 경우 — 중량 또는 금액 한쪽만 같은 행끼리 1:1
    def one_to_one(cond, score, label):
        for i, r in enumerate(la):
            if i in usedA:
                continue
            best, bs = None, None
            for j, s in enumerate(lb):
                if j in usedB or not cond(r, s):
                    continue
                v = score(r, s)
                if bs is None or v < bs:
                    best, bs = j, v
            if best is not None:
                usedA.add(i)
                usedB.add(best)
                pairs.append((_agg([r]), _agg([lb[best]]), label))

    one_to_one(lambda r, s: abs(r["금액"] - s["금액"]) <= tol_amt,
               lambda r, s: abs(r["중량"] - s["중량"]), "중량 다름")
    one_to_one(lambda r, s: abs(r["중량"] - s["중량"]) <= tol_w,
               lambda r, s: abs(r["금액"] - s["금액"]), "금액 다름")

    # 4) 끝내 짝이 없는 행
    for i, r in enumerate(la):
        if i not in usedA:
            pairs.append((_agg([r]), None, "B파일 없음"))
    for j, s in enumerate(lb):
        if j not in usedB:
            pairs.append((None, _agg([s]), "A파일 없음"))
    return pairs


def build_pairs(a, b, tol_w, tol_amt, overlap_only):
    """전체 기간을 날짜별로 짝지어 비교 표를 만든다."""
    item_a = a[(a["중량"] != 0) | (a["금액"] != 0)]
    item_b = b[(b["중량"] != 0) | (b["금액"] != 0)]
    dates = sorted(set(item_a["날짜"]) & set(item_b["날짜"])) if overlap_only \
        else sorted(set(item_a["날짜"]) | set(item_b["날짜"]))

    rows = []
    for d in dates:
        la = item_a[item_a["날짜"] == d].to_dict("records")
        lb = item_b[item_b["날짜"] == d].to_dict("records")
        for x, y, label in match_day(la, lb, tol_w, tol_amt):
            rows.append({
                "날짜": d, "구분": label,
                "A행": x["행"] if x else "",
                "A상품명": x["상품명"] if x else "── 없음 ──",
                "A중량": x["중량"] if x else None,
                "A단가": x["단가"] if x else None,
                "A금액": x["금액"] if x else None,
                "B행": y["행"] if y else "",
                "B상품명": y["상품명"] if y else "── 없음 ──",
                "B중량": y["중량"] if y else None,
                "B단가": y["단가"] if y else None,
                "B금액": y["금액"] if y else None,
                "중량차": round((x["중량"] if x else 0) - (y["중량"] if y else 0), 2),
                "금액차": round((x["금액"] if x else 0) - (y["금액"] if y else 0)),
                "묶음": (f"A {x['건수']}건 ↔ B {y['건수']}건"
                       if x and y and (x["건수"] > 1 or y["건수"] > 1) else ""),
            })
    df = pd.DataFrame(rows)
    if not df.empty:
        df["_o"] = df["구분"].map(PAIR_ORDER)
        df = df.sort_values(["날짜", "_o"]).drop(columns="_o").reset_index(drop=True)
    return df


# ── 표시 서식 ───────────────────────────────────────────────
DAILY_FMT = {
    "중량_A": "{:,.2f}", "중량_B": "{:,.2f}", "중량차": "{:,.2f}",
    "금액_A": "{:,.0f}", "금액_B": "{:,.0f}", "금액차": "{:,.0f}",
    "수금_A": "{:,.0f}", "수금_B": "{:,.0f}", "수금차": "{:,.0f}",
    "건수_A": "{:.0f}", "건수_B": "{:.0f}", "건수차": "{:.0f}",
}

PAIR_FMT = {
    "A중량": "{:,.2f}", "A단가": "{:,.0f}", "A금액": "{:,.0f}",
    "B중량": "{:,.2f}", "B단가": "{:,.0f}", "B금액": "{:,.0f}",
    "중량차": "{:,.2f}", "금액차": "{:,.0f}",
}

PAIR_COLOR = {
    "A파일 없음": "#ffd6d6", "B파일 없음": "#ffd6d6",
    "중량·금액 다름": "#ffe2c2", "금액 다름": "#fff3c4",
    "중량 다름": "#e8f0fe", "분할 일치": "#e6f4ea", "일치": "#f2f7f3",
}

LINE_FMT = {"중량": "{:,.2f}", "단가": "{:,.0f}", "금액": "{:,.0f}",
            "수금": "{:,.0f}", "엑셀행": "{:.0f}"}


def color_daily(row):
    v = str(row.get("판정", ""))
    if "없음" in v:
        c = "background-color:#ffd6d6"
    elif "차이" in v:
        c = "background-color:#fff3c4"
    else:
        c = "background-color:#e9f7ec"
    return [c] * len(row)


def color_pair(row):
    c = PAIR_COLOR.get(str(row.get("구분", "")), "")
    return [f"background-color:{c}" if c else ""] * len(row)


def run_ledger():
    st.title("📑 거래처원장 비교")
    st.caption("서식이 달라도 됩니다 · 상품명은 무시하고 **중량·단가·금액**만 보고 "
               "행끼리 짝지어, 어느 건이 어떻게 다른지 나란히 보여줍니다.")

    c1, c2 = st.columns(2)
    with c1:
        fa = st.file_uploader("A 파일 (예: 신화미트 원장)", type=["xlsx", "xls"], key="lg_a")
    with c2:
        fb = st.file_uploader("B 파일 (예: 거래처가 보내준 원장)", type=["xlsx", "xls"], key="lg_b")

    if not (fa and fb):
        st.info("👆 비교할 원장 파일 2개를 업로드하세요. "
                "신화 표준 원장과 거래처 ERP 원장 서식을 자동으로 구분합니다.")
        return

    try:
        fmt_a, a = ledger_load(fa)
        fmt_b, b = ledger_load(fb)
    except Exception as e:
        st.error(f"파일을 읽는 중 오류가 발생했습니다: {e}")
        return

    if a.empty or b.empty:
        st.error("데이터 행을 찾지 못했습니다. 원장 양식인지 확인하세요.")
        return

    i1, i2 = st.columns(2)
    i1.success(f"**A 서식 인식:** {FORMAT_LABEL[fmt_a]}  \n"
               f"{len(a):,}행 · {a['날짜'].min()} ~ {a['날짜'].max()}")
    i2.success(f"**B 서식 인식:** {FORMAT_LABEL[fmt_b]}  \n"
               f"{len(b):,}행 · {b['날짜'].min()} ~ {b['날짜'].max()}")

    overlap = sorted(set(a["날짜"]) & set(b["날짜"]))
    if not overlap:
        st.warning("⚠️ 두 파일에 **겹치는 날짜가 하나도 없습니다.** "
                   "출력 기간이 서로 다른 원장인지 확인하세요.")

    st.markdown("---")
    o1, o2, o3 = st.columns([1, 1, 2])
    tol_w = o1.number_input("중량 허용오차 (kg)", min_value=0.0, value=0.01,
                            step=0.01, format="%.2f")
    tol_amt = o2.number_input("금액 허용오차 (원)", min_value=0, value=10, step=10)
    with o3:
        overlap_only = st.checkbox("겹치는 날짜만 대조", value=True)
        sort_amt = st.checkbox("금액차 큰 순으로 정렬", value=False)
        show_split = st.checkbox("나눠 적어서 맞은 건도 같이 보기", value=False)

    pairs = build_pairs(a, b, tol_w, tol_amt, overlap_only)
    if pairs.empty:
        diff = split_ok = pairs
    else:
        diff = pairs[~pairs["구분"].isin(MATCHED)]
        split_ok = pairs[pairs["구분"] == "분할 일치"]
    daily = compare_daily(a, b, tol_w, tol_amt, False)
    bad_days = daily[daily["판정"] != "일치"]

    st.markdown("---")
    m = st.columns(4)
    m[0].metric("대조한 건수", f"{len(pairs):,}건", f"차이 {len(diff):,}건")
    m[1].metric("나눠 적어 맞은 건", f"{len(split_ok):,}건",
                f"차이 나는 날짜 {len(set(diff['날짜'])) if not diff.empty else 0}일")
    m[2].metric("중량 차이 합", f"{diff['중량차'].sum() if not diff.empty else 0:,.2f} kg")
    m[3].metric("금액 차이 합", f"{diff['금액차'].sum() if not diff.empty else 0:,.0f} 원")

    t1, t2, t3, t4 = st.tabs(["🎯 차이 품목 대조", "📅 일자별 대조",
                              "🔍 날짜별 전체 보기", "📊 요약"])

    with t1:
        base = pairs[pairs["구분"] != "일치"] if show_split else diff
        if pairs.empty:
            st.info("대조할 데이터가 없습니다. (겹치는 날짜가 없을 수 있습니다)")
        elif base.empty:
            st.success("✅ 모든 건이 허용오차 안에서 맞습니다.")
        else:
            f1, f2 = st.columns([1, 3])
            day_opt = ["전체"] + sorted(set(base["날짜"]))
            pick_day = f1.selectbox("날짜", day_opt)
            kinds = sorted(set(base["구분"]), key=lambda k: PAIR_ORDER.get(k, 9))
            pick_kind = f2.multiselect("보고 싶은 유형", kinds, default=kinds)

            view = base.copy()
            if pick_day != "전체":
                view = view[view["날짜"] == pick_day]
            if pick_kind:
                view = view[view["구분"].isin(pick_kind)]
            if sort_amt:
                view = view.reindex(view["금액차"].abs()
                                    .sort_values(ascending=False).index)

            st.dataframe(view.style.apply(color_pair, axis=1)
                         .format(PAIR_FMT, na_rep=""),
                         use_container_width=True, height=560, hide_index=True)
            st.caption(
                "한쪽이 한 건을 여러 줄로 나눠 적은 경우, **같은 단가끼리 묶어서** "
                "합계로 대조합니다. `묶음` 열에 몇 건 대 몇 건인지 표시되고 "
                "`A행 / B행`에 해당 엑셀 행번호가 모두 들어갑니다.  \n"
                "🟥 **A/B파일 없음** 한쪽에만 있는 건 · "
                "🟧 **중량·금액 다름** 단가는 같은데 물량이 안 맞음 · "
                "🟨 **금액 다름** 중량은 같은데 금액이 다름 · "
                "🟦 **중량 다름** 금액은 같은데 중량이 다름 · "
                "🟩 **분할 일치** 나눠 적었지만 합계는 맞음  \n"
                "상품명은 매칭에 쓰지 않고 참고 표시만 합니다. "
                "수금·입금만 있는 행은 이 표에서 제외됩니다."
            )

    with t2:
        if bad_days.empty:
            st.success("✅ 날짜별 중량·금액 합계가 모두 일치합니다.")
        else:
            st.dataframe(bad_days.style.apply(color_daily, axis=1)
                         .format(DAILY_FMT, na_rep=""),
                         use_container_width=True, height=520, hide_index=True)
            st.caption("🟥 한쪽 파일에 날짜 자체가 없음 · 🟨 중량/금액 합계가 다름")

    with t3:
        cand = overlap if overlap else sorted(set(a["날짜"]) | set(b["날짜"]))
        if not cand:
            st.info("표시할 날짜가 없습니다.")
        else:
            sel = st.selectbox("확인할 날짜", cand, key="detail_day")
            ra = a[a["날짜"] == sel][["엑셀행", "상품명", "중량", "단가", "금액", "수금"]]
            rb = b[b["날짜"] == sel][["엑셀행", "상품명", "중량", "단가", "금액", "수금"]]
            d1, d2 = st.columns(2)
            with d1:
                st.markdown(f"**A파일 — {len(ra)}건 · "
                            f"{ra['중량'].sum():,.2f}kg · {ra['금액'].sum():,.0f}원**")
                st.dataframe(ra.style.format(LINE_FMT, na_rep=""),
                             use_container_width=True, height=430, hide_index=True)
            with d2:
                st.markdown(f"**B파일 — {len(rb)}건 · "
                            f"{rb['중량'].sum():,.2f}kg · {rb['금액'].sum():,.0f}원**")
                st.dataframe(rb.style.format(LINE_FMT, na_rep=""),
                             use_container_width=True, height=430, hide_index=True)
            st.caption(f"차이 → 중량 {ra['중량'].sum() - rb['중량'].sum():,.2f}kg · "
                       f"금액 {ra['금액'].sum() - rb['금액'].sum():,.0f}원")

    with t4:
        def lastv(df):
            s = df["미수"].dropna()
            return float(s.iloc[-1]) if len(s) else 0.0

        kind_cnt = (diff["구분"].value_counts().to_dict() if not diff.empty else {})
        summary = pd.DataFrame([
            {"항목": "서식", "A파일": FORMAT_LABEL[fmt_a],
             "B파일": FORMAT_LABEL[fmt_b], "차이": ""},
            {"항목": "행 수", "A파일": f"{len(a):,}", "B파일": f"{len(b):,}",
             "차이": f"{len(a) - len(b):,}"},
            {"항목": "기간", "A파일": f"{a['날짜'].min()} ~ {a['날짜'].max()}",
             "B파일": f"{b['날짜'].min()} ~ {b['날짜'].max()}",
             "차이": f"겹치는 날짜 {len(overlap)}일"},
            {"항목": "중량 합계", "A파일": f"{a['중량'].sum():,.2f}",
             "B파일": f"{b['중량'].sum():,.2f}",
             "차이": f"{a['중량'].sum() - b['중량'].sum():,.2f}"},
            {"항목": "금액 합계", "A파일": f"{a['금액'].sum():,.0f}",
             "B파일": f"{b['금액'].sum():,.0f}",
             "차이": f"{a['금액'].sum() - b['금액'].sum():,.0f}"},
            {"항목": "수금 합계", "A파일": f"{a['수금'].sum():,.0f}",
             "B파일": f"{b['수금'].sum():,.0f}",
             "차이": f"{a['수금'].sum() - b['수금'].sum():,.0f}"},
            {"항목": "최종 잔액(미수)", "A파일": f"{lastv(a):,.0f}",
             "B파일": f"{lastv(b):,.0f}", "차이": f"{lastv(a) - lastv(b):,.0f}"},
        ] + [{"항목": f"[{k}]", "A파일": f"{v}건", "B파일": "", "차이": ""}
             for k, v in sorted(kind_cnt.items(),
                                key=lambda kv: PAIR_ORDER.get(kv[0], 9))])
        st.dataframe(summary, use_container_width=True, hide_index=True)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        (diff if not diff.empty else pd.DataFrame({"결과": ["차이 없음"]})) \
            .to_excel(w, sheet_name="차이 품목", index=False)
        if not pairs.empty:
            pairs.to_excel(w, sheet_name="전체 대조", index=False)
        daily.to_excel(w, sheet_name="일자별 대조", index=False)
        a.to_excel(w, sheet_name="A파일 정규화", index=False)
        b.to_excel(w, sheet_name="B파일 정규화", index=False)
    st.download_button("💾 비교결과 다운로드 (xlsx)", buf.getvalue(),
                       f"원장비교_{datetime.now():%Y%m%d_%H%M%S}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ═════════════════════════════════════════════════════════════
# 도구 2 — 상품 중량 및 옵션가 자동 생성기  (v1.7: 메인 상품 + 추가상품 동시 처리)
# ═════════════════════════════════════════════════════════════
def naver_to_internal(df_naver):
    rows = []
    for _, r in df_naver.iterrows():
        rows.append({
            '품목': str(r['추가상품명']),
            '중량': str(r['추가상품값']),
            '옵션가': r.get('추가상품가', 0),
            '재고수량': r.get('재고수량', 0),
            '관리코드': r.get('관리코드', ''),
            '사용여부': r.get('사용여부', 'Y'),
        })
    return pd.DataFrame(rows)


def internal_to_naver(df_internal, col_item_name, col_weight_name):
    return pd.DataFrame({
        '추가상품명': df_internal[col_item_name],
        '추가상품값': df_internal[col_weight_name],
        '추가상품가': df_internal['옵션가'],
        '재고수량': df_internal['재고수량'],
        '사용여부': df_internal.get('사용여부', 'Y'),
        '관리코드': df_internal.get('관리코드', ''),
    })


# ── 공통 계산 유틸 ───────────────────────────────────────────
def extract_num(text):
    """문자열에서 첫 번째 숫자를 실수로 뽑아낸다. (예: '원육2.99kg' → 2.99)"""
    m = re.search(r'(\d+\.?\d*)', str(text))
    return float(m.group(1)) if m else 0.0


def extract_unit_price(item_name, file_format):
    """
    품목명에 적힌 kg당 단가를 읽어낸다.
      · 네이버 서식 : '...kg39500' 형태
      · 표준 서식   : '...48000원' / '48,000원' 형태
    → (단가, 품목명에서 매칭된 문자열).  못 찾으면 (None, "")
    """
    name = str(item_name)
    naver_m = re.search(r'kg\s*(\d{3,})', name)
    std_m = re.search(r'(\d{1,3}(?:,\d{3})*|\d+)원', name)
    if file_format == 'naver' and naver_m:
        return int(naver_m.group(1)), naver_m.group(0)
    if std_m:
        return int(std_m.group(1).replace(',', '')), std_m.group(0)
    if naver_m:
        return int(naver_m.group(1)), naver_m.group(0)
    return None, ""


def calc_option_price(weight, unit_price, base_price):
    """옵션가 = (중량 × 단가 − 기준가) 를 10원 단위로 절삭"""
    return int((weight * unit_price - base_price) / 10) * 10


def resolve_name_and_price(edited_name, origin_price, popover_price, file_format):
    """
    고친 옵션명과 단가 입력창 값을 종합해 '최종 옵션명 / 적용 단가'를 정한다.
      1) 옵션명 안의 단가 표기를 직접 고친 경우 → 그 값을 단가로 채택 (옵션명 우선)
      2) 그 외에는 단가 입력창 값을 채택하고, 옵션명의 단가 표기를 새 값으로 자동 치환
    """
    edited_name = str(edited_name).strip()
    name_price, name_str = extract_unit_price(edited_name, file_format)
    if name_price is not None and origin_price is not None and name_price != origin_price:
        return edited_name, name_price, "옵션명에 적으신 단가"
    if name_price is not None and name_str:
        new_str = (f"kg{popover_price}" if name_str.lower().startswith("kg")
                   else f"{popover_price}원")
        return edited_name.replace(name_str, new_str), popover_price, "단가 입력창"
    return edited_name, popover_price, "단가 입력창 (옵션명에는 단가 표기가 없음)"


def recalc_all_options(df, col_item, col_weight, base_price, file_format):
    """파일 안의 모든 행을 현재 기준가로 다시 계산. 단가를 못 읽은 행은 그대로 둔다."""
    out = df.copy()
    if '옵션가' not in out.columns:
        out['옵션가'] = 0
    old = pd.to_numeric(out['옵션가'], errors='coerce')
    new_vals, skipped = [], []
    for idx, row in out.iterrows():
        unit, _ = extract_unit_price(row[col_item], file_format)
        if unit is None:
            new_vals.append(old.loc[idx] if pd.notna(old.loc[idx]) else 0)
            nm = str(row[col_item])
            if nm not in skipped:
                skipped.append(nm)
            continue
        new_vals.append(calc_option_price(extract_num(row[col_weight]), unit, base_price))
    out['옵션가'] = new_vals
    changed = int((old.fillna(-10 ** 9).astype(float)
                   != pd.Series(new_vals, index=out.index).astype(float)).sum())
    return out, changed, skipped


def list_mismatch(df, col_item, col_weight, base_price, file_format):
    """기준가와 어긋난 행을 표로 돌려준다. (품목·중량·현재 옵션가·맞는 옵션가·차이)"""
    rows = []
    if df is None or df.empty:
        return pd.DataFrame(rows)
    old = pd.to_numeric(df.get('옵션가'), errors='coerce')
    for idx, row in df.iterrows():
        unit, _ = extract_unit_price(row[col_item], file_format)
        if unit is None:
            continue
        want = calc_option_price(extract_num(row[col_weight]), unit, base_price)
        cur = old.loc[idx]
        if pd.isna(cur) or int(cur) != want:
            cur_v = 0 if pd.isna(cur) else int(cur)
            rows.append({'품목': str(row[col_item]), '중량': str(row[col_weight]).replace('\n', ' '),
                         'kg단가': unit, '현재 옵션가': cur_v, '맞는 옵션가': want,
                         '차이': want - cur_v})
    return pd.DataFrame(rows)


def item_unit_table(df, col_item, col_weight, file_format, base_price, old_base):
    """품목별 kg단가 표 (일괄 수정용). 기준가 역할을 하는 1kg 품목은 새 기준가를 제안한다."""
    rows = []
    for name in df[col_item].dropna().unique():
        unit, _ = extract_unit_price(name, file_format)
        sub = df[df[col_item] == name]
        n = len(sub)
        is_base_item = False
        if unit is not None:
            # 중량 1kg 행이 있고 단가가 (이전) 기준가와 같으면 '본 상품' 행으로 본다
            ws_ = sub[col_weight].apply(extract_num)
            if (abs(ws_ - 1.0) < 1e-6).any() and old_base and unit == old_base:
                is_base_item = True
        suggest = base_price if (is_base_item and base_price != unit) else (unit or 0)
        rows.append({'품목': str(name), '행수': n, '현재 kg단가': unit or 0,
                     '새 kg단가': int(suggest), '비고': ('본 상품(기준가와 같아야 함)' if is_base_item else '')})
    return pd.DataFrame(rows)


def apply_unit_prices(ws, edit_df, base_price):
    """단가 표에서 바뀐 품목들의 kg단가를 한 번에 적용 (옵션명 단가 표기 치환 + 옵션가 재계산)."""
    df = ws['processed_data'].copy()
    col_item, col_weight = ws['col_item'], ws['col_weight']
    fmt = ws['file_format']
    changed = []
    for _, r in edit_df.iterrows():
        name, new_unit = str(r['품목']), int(r['새 kg단가'])
        cur_unit, cur_str = extract_unit_price(name, fmt)
        if new_unit <= 0 or cur_unit == new_unit:
            continue
        if cur_str:
            new_str = f"kg{new_unit}" if cur_str.lower().startswith('kg') else f"{new_unit}원"
            new_name = name.replace(cur_str, new_str)
        else:
            new_name = name
        mask = df[col_item] == name
        df.loc[mask, '옵션가'] = [calc_option_price(extract_num(w), new_unit, base_price)
                                for w in df.loc[mask, col_weight]]
        df.loc[mask, col_item] = new_name
        changed.append((name, cur_unit, new_unit, int(mask.sum())))
    if changed:
        ws['history'].append(ws['processed_data'].copy())
        ws['processed_data'] = df
        ws['applied_base_price'] = base_price
        ws['reset_counter'] += 1
    return changed


def count_mismatch(df, col_item, col_weight, base_price, file_format):
    """현재 기준가로 계산했을 때 옵션가가 어긋나는 행 수."""
    if df is None or df.empty:
        return 0
    bad = 0
    old = pd.to_numeric(df.get('옵션가'), errors='coerce')
    for idx, row in df.iterrows():
        unit, _ = extract_unit_price(row[col_item], file_format)
        if unit is None:
            continue
        want = calc_option_price(extract_num(row[col_weight]), unit, base_price)
        cur = old.loc[idx]
        if pd.isna(cur) or int(cur) != want:
            bad += 1
    return bad


def count_soldout(df):
    """재고수량 0 이하(품절) 행 수"""
    if df is None or df.empty or '재고수량' not in df.columns:
        return 0
    return int((pd.to_numeric(df['재고수량'], errors='coerce').fillna(0) <= 0).sum())


def drop_soldout(df, col_item=None):
    """
    품절(재고수량 0 이하) 행을 제거한다.
    단, 어떤 품목의 행이 **전부** 품절이면 그 품목은 첫 행 1개를 자리표시(재고 0)로 남겨
    품목명이 목록에서 사라지지 않게 한다.
    → (df, 제거 건수, 자리표시로 남긴 품목명 목록)
    """
    if df is None or df.empty or '재고수량' not in df.columns:
        return df, 0, []
    stock = pd.to_numeric(df['재고수량'], errors='coerce').fillna(0)
    keep = stock > 0
    kept_items = []
    if col_item and col_item in df.columns:
        for name, idx in df.groupby(col_item).groups.items():
            idx = list(idx)
            if not keep.loc[idx].any():          # 이 품목은 전부 품절
                keep.loc[idx[0]] = True          # 첫 행만 남김
                kept_items.append(str(name))
    out = df[keep].reset_index(drop=True)
    return out, int((~keep).sum()), kept_items


def flash(ws, kind, msg):
    """rerun 뒤에도 보이도록 메시지를 작업 공간에 잠시 보관"""
    ws.setdefault('flash', []).append((kind, msg))


def show_flash(ws):
    for kind, msg in ws.pop('flash', []):
        getattr(st, kind)(msg)


def detect_base_price(df, col_item, col_weight, file_format):
    """
    파일의 모든 행에서 기준가를 역산한다.
      옵션가 = 중량 × 단가 − 기준가  →  기준가 = 중량 × 단가 − 옵션가  (10원 절삭 오차 ±10원)
    행마다 역산한 값을 100원 단위로 반올림해 가장 많이 나온 값을 채택한다.
    옵션가 0인 행(메인 1kg 등)이 있으면 그 행이 근거 설명에 우선 표시된다.
    → dict(base, n_ok, n_total, why, spread)  /  못 찾으면 None
       · n_ok   : 채택값과 일치한 행 수,  n_total : 단가를 읽을 수 있었던 행 수
       · spread : 다른 값으로 역산된 {기준가: 행수}  (옛 기준가로 계산된 행이 섞여 있으면 여기 나타남)
    """
    if df is None or df.empty or '옵션가' not in df.columns:
        return None
    cand, zero_row = {}, {}
    for _, row in df.iterrows():
        opt = pd.to_numeric(row['옵션가'], errors='coerce')
        unit, _ = extract_unit_price(row[col_item], file_format)
        w = extract_num(row[col_weight])
        if pd.isna(opt) or unit is None or w <= 0:
            continue
        raw = w * unit - float(opt)
        bp = int(round(raw / 100.0) * 100)
        if bp <= 0:
            continue
        cand[bp] = cand.get(bp, 0) + 1
        if int(opt) == 0 and bp not in zero_row:
            zero_row[bp] = str(row[col_item])
    if not cand:
        return None
    base = max(cand, key=lambda k: cand[k])
    n_total = sum(cand.values())
    if base in zero_row:
        why = f"'{zero_row[base]}' 행의 옵션가가 0 → 중량×단가 = {base:,}원"
    else:
        why = f"중량×단가−옵션가 역산, {n_total}행 중 {cand[base]}행이 {base:,}원으로 일치"
    spread = {k: v for k, v in cand.items() if k != base}
    return dict(base=base, n_ok=cand[base], n_total=n_total, why=why, spread=spread)


def detect_base_from_workspaces(ws_map):
    """올라온 모든 파일에서 기준가를 감지해 합친다. → (기준가 or None, 안내문, 경고문 목록)"""
    results = {}
    for slot, ws in ws_map.items():
        if ws['processed_data'] is None:
            continue
        r = detect_base_price(ws['processed_data'], ws['col_item'], ws['col_weight'],
                              ws['file_format'])
        if r:
            results[slot] = r
    if not results:
        return None, "", []
    # 메인 파일 우선, 없으면 일치 행이 많은 쪽
    pick = 'main' if 'main' in results else max(results, key=lambda k: results[k]['n_ok'])
    base = results[pick]['base']
    note = f"{SLOT_META[pick]['title']}에서 자동 감지 — {results[pick]['why']}"
    warns = []
    for slot, r in results.items():
        if r['base'] != base:
            warns.append(f"{SLOT_META[slot]['title']}은 기준가 **{r['base']:,}원**으로 계산되어 있습니다 "
                         f"(채택한 {base:,}원과 다름 — 예전 기준가로 만든 파일일 수 있으니 재계산 후 올리세요).")
        elif r['spread']:
            others = ", ".join(f"{k:,}원 {v}행" for k, v in sorted(r['spread'].items(), key=lambda kv: -kv[1])[:3])
            warns.append(f"{SLOT_META[slot]['title']}에 다른 기준가로 계산된 행이 섞여 있습니다: {others}. "
                         "재계산하면 전부 맞춰집니다.")
    return base, note, warns


# ── 작업 공간(파일 슬롯) ─────────────────────────────────────
SLOT_META = {
    'main': {'title': '메인 상품 파일', 'icon': '🥩',
             'hint': '살치살 등 본 상품 옵션 파일 (품목·중량·옵션가 / 네이버 서식 모두 가능)'},
    'supp': {'title': '추가상품 파일', 'icon': '➕',
             'hint': '네이버 추가상품(supplementProduct) 파일 — 메인 상품 1개 구매를 전제로 한 옵션'},
}


def new_workspace():
    return dict(processed_data=None, last_file_id=None, col_item=None, col_weight=None,
                history=[], last_selected_item=None, reset_counter=0, file_format=None,
                applied_base_price=None, src_name='', flash=[], loaded_base=None)


def load_option_file(uploaded_file):
    """업로드 파일 → (df, 품목열, 중량열, 서식코드).  실패 시 ValueError."""
    if uploaded_file.name.endswith('.csv'):
        file_bytes = uploaded_file.read()
        df = None
        for enc in ['utf-8', 'cp949', 'euc-kr', 'utf-8-sig']:
            try:
                df = pd.read_csv(io.BytesIO(file_bytes), encoding=enc)
                df.columns = df.columns.str.strip()
                if ('품목 및 등급' in df.columns or '품목' in df.columns
                        or '추가상품명' in df.columns):
                    break
            except Exception:
                continue
    else:
        engine = 'xlrd' if uploaded_file.name.endswith('.xls') else 'openpyxl'
        df = pd.read_excel(uploaded_file, engine=engine)
        df.columns = df.columns.str.strip()
    if df is None:
        raise ValueError("파일을 제대로 읽지 못했습니다.")

    if '추가상품명' in df.columns and '추가상품값' in df.columns:
        fmt = 'naver'
        df = naver_to_internal(df)
        col_name, col_weight = '품목', '중량'
    else:
        fmt = 'standard'
        if '품목 및 등급' in df.columns:
            col_name = '품목 및 등급'
        elif '품목' in df.columns:
            col_name = '품목'
        else:
            raise ValueError("'품목 및 등급', '품목', 또는 '추가상품명' 열(A열)을 찾을 수 없습니다.")
        if '중량' in df.columns:
            col_weight = '중량'
        elif '포장&중량' in df.columns:
            col_weight = '포장&중량'
        else:
            raise ValueError("'중량' 또는 '포장&중량' 열(B열)을 찾을 수 없습니다.")
    if '옵션가' not in df.columns:
        df['옵션가'] = 0
    if '재고수량' not in df.columns:
        df['재고수량'] = 1
    df['__sort_1'] = range(len(df))
    df['__sort_2'] = 0.0
    return df, col_name, col_weight, fmt


def handle_upload(slot, uploaded_file):
    """슬롯별 업로더 처리. 새 파일이면 작업 공간을 초기화해 로드한다. → 새 파일 여부"""
    ws = st.session_state.opt_ws[slot]
    if uploaded_file is None:
        return False
    fid = getattr(uploaded_file, 'file_id', uploaded_file.name + str(uploaded_file.size))
    if ws['last_file_id'] == fid:
        return False
    df, col_name, col_weight, fmt = load_option_file(uploaded_file)
    det = detect_base_price(df, col_name, col_weight, fmt)
    ws['loaded_base'] = det['base'] if det else None
    ws.update(processed_data=df, col_item=col_name, col_weight=col_weight, file_format=fmt,
              last_file_id=fid, history=[], last_selected_item=None,
              applied_base_price=None, src_name=uploaded_file.name)
    ws['reset_counter'] += 1
    return True


def _split_pattern(sample, default_suffix="kg"):
    """'원육2.99kg\\n(추가옵션필수구매)' → ('원육', 'kg\\n(추가옵션필수구매)')"""
    s = str(sample)
    m = re.search(r'(\d+\.?\d*)', s)
    if m:
        return s[:m.start()], s[m.end():]
    return "", default_suffix


def apply_item_change(ws, selected_item, new_item_name, new_price, base_price, weight_input,
                      add_weights):
    """선택 품목에 단가/옵션명 적용 + (선택) 새 중량 행 추가. ws['processed_data']를 갱신."""
    df = ws['processed_data']
    col_item, col_weight = ws['col_item'], ws['col_weight']
    ws['history'].append(df.copy())

    item_rows = df[df[col_item] == selected_item].copy()
    sample_b = item_rows[col_weight].iloc[0] if len(item_rows) else "0kg"
    prefix, suffix = _split_pattern(sample_b)
    sample_e = (item_rows['관리코드'].iloc[0]
                if len(item_rows) and '관리코드' in item_rows.columns else "0kg")
    prefix_e, suffix_e = _split_pattern(sample_e)
    base_sort_1 = item_rows['__sort_1'].min() if not item_rows.empty else df['__sort_1'].max() + 1

    item_rows['재고수량'] = pd.to_numeric(item_rows['재고수량'], errors='coerce').fillna(0)
    live_rows = item_rows[item_rows['재고수량'] > 0]
    has_new = add_weights and any(re.search(r'\d', x) for x in str(weight_input).split())
    if live_rows.empty and not item_rows.empty and not has_new:
        item_rows = item_rows.iloc[[0]].copy()     # 전부 품절 → 자리표시 행 1개 (재고 0) 유지
        item_rows['재고수량'] = 0.0
    else:
        item_rows = live_rows

    if not item_rows.empty:
        item_rows['numeric_weight'] = item_rows[col_weight].apply(extract_num)
        item_rows['옵션가'] = item_rows['numeric_weight'].apply(
            lambda w: calc_option_price(w, new_price, base_price))
        item_rows[col_item] = new_item_name
        item_rows['__sort_1'] = base_sort_1
        item_rows['__sort_2'] = item_rows['numeric_weight']

    new_rows = []
    if add_weights:
        for w_str in str(weight_input).replace(',', '\n').split('\n'):
            w_str = w_str.strip()
            m = re.search(r'(\d+\.?\d*)', w_str)
            if not w_str or not m:
                continue
            w_txt, w_num = m.group(1), float(m.group(1))
            new_rows.append({
                col_item: new_item_name,
                col_weight: f"{prefix}{w_txt}{suffix}",
                "옵션가": calc_option_price(w_num, new_price, base_price),
                "재고수량": 1.0,
                "관리코드": f"{prefix_e}{w_txt}{suffix_e}",
                "사용여부": "Y",
                "numeric_weight": w_num,
                "__sort_1": base_sort_1,
                "__sort_2": w_num,
            })
    new_df = pd.DataFrame(new_rows)
    combined = pd.concat([item_rows, new_df], ignore_index=True) if not new_df.empty else item_rows
    combined = combined.drop(columns=['numeric_weight'], errors='ignore')

    final = pd.concat([df[df[col_item] != selected_item], combined], ignore_index=True)
    final['재고수량'] = pd.to_numeric(final['재고수량'], errors='coerce').fillna(0)
    group_cols = [col_item, col_weight, '옵션가']
    agg = {'재고수량': 'sum'}
    for c in final.columns:
        if c not in group_cols and c != '재고수량':
            agg[c] = 'first'
    final = final.groupby(group_cols, as_index=False).agg(agg)
    final = final.sort_values(by=['__sort_1', '__sort_2']).reset_index(drop=True)
    ws['processed_data'] = final
    ws['reset_counter'] += 1
    return len(new_rows)


def create_new_item(ws, new_name, template_item, unit_price, base_price, weight_input):
    """목록에 없는 품목을 새로 만든다. 중량/관리코드 표기 양식은 template_item 행을 따라 한다."""
    df = ws['processed_data']
    col_item, col_weight = ws['col_item'], ws['col_weight']
    tpl = df[df[col_item] == template_item]
    sample_b = tpl[col_weight].iloc[0] if len(tpl) else "0kg"
    prefix, suffix = _split_pattern(sample_b)
    sample_e = tpl['관리코드'].iloc[0] if len(tpl) and '관리코드' in tpl.columns else "0kg"
    prefix_e, suffix_e = _split_pattern(sample_e)
    sort_1 = df['__sort_1'].max() + 1 if not df.empty else 0

    rows = []
    for w_str in str(weight_input).replace(',', '\n').split('\n'):
        m = re.search(r'(\d+\.?\d*)', w_str.strip())
        if not m:
            continue
        w_txt, w_num = m.group(1), float(m.group(1))
        rows.append({col_item: new_name, col_weight: f"{prefix}{w_txt}{suffix}",
                     "옵션가": calc_option_price(w_num, unit_price, base_price),
                     "재고수량": 1.0, "관리코드": f"{prefix_e}{w_txt}{suffix_e}",
                     "사용여부": "Y", "__sort_1": sort_1, "__sort_2": w_num})
    if not rows:
        return 0
    ws['history'].append(df.copy())
    new_df = pd.concat([df, pd.DataFrame(rows)], ignore_index=True)
    ws['processed_data'] = new_df.sort_values(by=['__sort_1', '__sort_2']).reset_index(drop=True)
    ws['reset_counter'] += 1
    return len(rows)


def render_recalc(slot, ws, base_price, auto, drop_soldout_on_recalc):
    """기준가 변경 시 슬롯 전체 재계산 (자동/수동) + 품절 행 정리."""
    meta = SLOT_META[slot]
    n_sold = count_soldout(ws['processed_data'])
    trigger = auto and ws['applied_base_price'] != base_price
    b1, b2 = st.columns(2)
    manual = b1.button(f"🔁 {meta['title']} 전체 다시 계산", key=f"recalc_{slot}",
                       use_container_width=True)
    clean = b2.button(f"🧹 품절(재고 0) 행 삭제 — {n_sold}건", key=f"clean_{slot}",
                      disabled=(n_sold == 0), use_container_width=True)
    show_flash(ws)
    if clean:
        ws['history'].append(ws['processed_data'].copy())
        ws['processed_data'], removed, kept = drop_soldout(ws['processed_data'], ws['col_item'])
        ws['reset_counter'] += 1
        flash(ws, 'success', f"🧹 {meta['title']}: 품절(재고 0) 행 **{removed}건**을 삭제했습니다."
              + (f"  \n전부 품절인 품목 {len(kept)}개는 품목명이 사라지지 않도록 자리표시 행 1개를 남겼습니다: "
                 + " / ".join(kept[:4]) if kept else ""))
        st.rerun()
    if manual or trigger:
        ws['history'].append(ws['processed_data'].copy())
        new_df, changed, skipped = recalc_all_options(
            ws['processed_data'], ws['col_item'], ws['col_weight'], base_price, ws['file_format'])
        removed = 0
        if drop_soldout_on_recalc:
            new_df, removed, kept = drop_soldout(new_df, ws['col_item'])
        ws['processed_data'] = new_df
        ws['applied_base_price'] = base_price
        st.success(f"✅ {meta['icon']} {meta['title']}: 기준가 **{base_price:,}원** 기준으로 "
                   f"{len(new_df):,}행 재계산 (값이 바뀐 행 **{changed:,}건**"
                   + (f" · 품절 행 **{removed}건 삭제**" if removed else "") + ")")
        real_skipped = [n for n in skipped if '추가상품' not in n]
        if real_skipped:
            head = " / ".join(real_skipped[:4])
            more = f" 외 {len(real_skipped) - 4}개" if len(real_skipped) > 4 else ""
            st.warning(f"⚠️ 품목명에서 kg단가를 읽지 못해 건드리지 않은 품목: {head}{more}")


def render_unit_bulk(slot, ws, base_price):
    """품목별 kg단가 한눈에 보고 한 번에 수정."""
    meta = SLOT_META[slot]
    df = ws['processed_data']
    old_base = ws.get('loaded_base') or ws.get('applied_base_price')
    table = item_unit_table(df, ws['col_item'], ws['col_weight'], ws['file_format'],
                            base_price, old_base)
    n_sugg = int((table['새 kg단가'] != table['현재 kg단가']).sum())
    label = f"🧾 {meta['title']} — 품목별 kg단가 한 번에 수정"
    if n_sugg:
        label += f"  ⚠️ 기준가에 맞춰 바꿔야 할 품목 {n_sugg}개"
    with st.expander(label, expanded=bool(n_sugg)):
        st.caption("'새 kg단가' 칸을 고친 뒤 아래 버튼을 누르면 해당 품목의 옵션명 단가 표기와 "
                   "옵션가가 한 번에 바뀝니다. 본 상품(1kg, 옵션가 0) 행은 기준가와 같아야 하므로 "
                   "기준가를 바꾸면 자동으로 새 값이 제안됩니다.")
        edited = st.data_editor(
            table, hide_index=True, use_container_width=True,
            key=f"{slot}_unit_editor_{ws['reset_counter']}",
            column_config={
                '품목': st.column_config.TextColumn(disabled=True),
                '행수': st.column_config.NumberColumn(disabled=True),
                '현재 kg단가': st.column_config.NumberColumn(disabled=True, format="%d"),
                '새 kg단가': st.column_config.NumberColumn(min_value=0, step=100, format="%d"),
                '비고': st.column_config.TextColumn(disabled=True),
            })
        if st.button(f"💾 {meta['title']} 단가 일괄 적용", key=f"{slot}_unit_apply",
                     type="primary" if n_sugg else "secondary", use_container_width=True):
            changed = apply_unit_prices(ws, edited, base_price)
            if not changed:
                st.info("바뀐 단가가 없습니다.")
            else:
                lines = [f"· {n} : {a:,} → {b:,}원 ({c}행)" for n, a, b, c in changed]
                flash(ws, 'success', f"💾 {meta['title']} 단가 {len(changed)}개 품목 일괄 적용  \n"
                      + "  \n".join(lines))
                st.rerun()


def render_item_editor(slot, ws, base_price):
    """품목 선택 → 단가 → 옵션명 → 중량 추가 → 적용 (슬롯별 독립 동작)."""
    meta = SLOT_META[slot]
    df = ws['processed_data']
    col_item, col_weight = ws['col_item'], ws['col_weight']
    k = lambda name: f"{slot}_{name}_{ws['reset_counter']}"   # 위젯 키

    head, undo = st.columns([3, 1])
    with head:
        fmt_label = "네이버 추가상품" if ws['file_format'] == 'naver' else "기존 표준"
        st.markdown(f"#### {meta['icon']} {meta['title']} — 품목별 작업  "
                    f"<span style='font-size:0.8em;color:#888'>({fmt_label} 서식 · "
                    f"{ws['src_name']})</span>", unsafe_allow_html=True)
    with undo:
        if st.button("⏪ 되돌리기", key=f"undo_{slot}", disabled=not ws['history'],
                     use_container_width=True):
            ws['processed_data'] = ws['history'].pop()
            ws['applied_base_price'] = None
            ws['reset_counter'] += 1
            st.rerun()

    show_flash(ws)
    unique_items = list(df[col_item].dropna().unique())
    sel_key = f"{slot}_sel"
    if ws.get('force_select') in unique_items:
        st.session_state[sel_key] = ws.pop('force_select')
    elif st.session_state.get(sel_key) not in unique_items:
        st.session_state.pop(sel_key, None)
    selected_item = st.selectbox("수정할 품목", unique_items, key=sel_key)
    if ws['last_selected_item'] != selected_item:
        ws['reset_counter'] += 1
        ws['last_selected_item'] = selected_item

    with st.expander("➕ 목록에 없는 품목 새로 만들기 (전부 품절돼 사라진 품목·신규 품목)"):
        c1, c2 = st.columns([3, 2])
        new_name = c1.text_input("새 품목명 (kg단가 포함 — 예: 냉장)프라임갈비본살kg39500)",
                                 key=f"{slot}_newname_{ws['reset_counter']}")
        tpl_item = c2.selectbox("중량·관리코드 표기 양식을 따라할 품목", unique_items,
                                key=f"{slot}_tpl_{ws['reset_counter']}")
        c3, c4 = st.columns([1, 3])
        det_price, _ = extract_unit_price(new_name, ws['file_format'])
        new_unit = c3.number_input("kg단가(원) — 0이면 품목명의 단가 사용", min_value=0, value=0,
                                   step=100, key=f"{slot}_newunit_{ws['reset_counter']}")
        if det_price:
            c3.caption(f"품목명에서 읽은 단가: {det_price:,}원")
        new_w = c4.text_area("중량 (줄바꿈 또는 쉼표)", height=80, placeholder="2.85\n3.1",
                             key=f"{slot}_neww_{ws['reset_counter']}")
        if st.button("➕ 새 품목 만들기", key=f"{slot}_newbtn", use_container_width=True):
            nm = new_name.strip()
            if not nm:
                st.error("새 품목명을 입력해 주세요.")
            elif nm in unique_items:
                st.error("이미 있는 품목명입니다. 위에서 선택해 작업해 주세요.")
            elif (new_unit or det_price or 0) <= 0:
                st.error("kg단가를 입력해 주세요. (품목명에 kg39500 처럼 적으면 자동으로 읽습니다)")
            else:
                use_unit = new_unit if new_unit > 0 else int(det_price)
                n = create_new_item(ws, nm, tpl_item, use_unit, base_price, new_w)
                if n == 0:
                    st.error("추가할 중량을 한 개 이상 입력해 주세요.")
                else:
                    ws['force_select'] = nm
                    flash(ws, 'success', f"➕ 새 품목 '{nm}' 을 중량 {n}개로 만들었습니다.")
                    st.rerun()

    current_price, _ = extract_unit_price(selected_item, ws['file_format'])
    if current_price is None:
        current_price = 0
        st.warning("⚠️ 품목명에서 kg단가를 찾을 수 없습니다. 아래에 단가를 직접 입력해 주세요.")

    p1, p2 = st.columns([1, 3])
    with p1:
        new_price = st.number_input("kg단가(원)", min_value=0, value=int(current_price),
                                    step=100, key=k('unit'))
    with p2:
        st.markdown("<br>", unsafe_allow_html=True)
        st.info(f"**계산:** (중량 × 단가 **{new_price:,}**) − 기준가 **{base_price:,}**  →  "
                f"1kg **{calc_option_price(1.0, new_price, base_price):,}원** · "
                f"3kg **{calc_option_price(3.0, new_price, base_price):,}원** · "
                f"5kg **{calc_option_price(5.0, new_price, base_price):,}원**")

    n1, n2 = st.columns([3, 1])
    with n1:
        edited_name = st.text_input("옵션명(품목명) — 고쳐 쓰면 적용 시 반영", value=str(selected_item),
                                    key=k('name'))
    with n2:
        st.markdown("<br>", unsafe_allow_html=True)
        btn_rename = st.button("✏️ 옵션명만 바꾸기", key=f"rename_{slot}", use_container_width=True)

    final_name, apply_price, src = resolve_name_and_price(
        edited_name, current_price, new_price, ws['file_format'])
    if final_name != str(selected_item) or apply_price != current_price:
        st.caption(f"적용될 옵션명 → **{final_name}** · 적용 단가 → **{apply_price:,}원** ({src})")

    if btn_rename:
        if final_name and final_name != str(selected_item):
            ws['history'].append(df.copy())
            new_df = df.copy()
            mask = new_df[col_item] == selected_item
            new_df.loc[mask, col_item] = final_name
            ws['processed_data'] = new_df
            ws['last_selected_item'] = final_name
            ws['reset_counter'] += 1
            st.rerun()
        else:
            st.warning("옵션명이 그대로입니다.")

    rows = df[df[col_item] == selected_item].copy()
    rows['재고수량'] = pd.to_numeric(rows['재고수량'], errors='coerce').fillna(0)
    existing = rows[rows['재고수량'] > 0][col_weight].astype(str).str.replace('\n', ' ').tolist()

    w1, w2 = st.columns(2)
    with w1:
        n_sold_sel = count_soldout(rows)
        if existing:
            st.markdown(f"**기존 {col_weight} ({len(existing)}개 판매 중"
                        + (f" · 품절 {n_sold_sel}개는 적용 시 삭제됨" if n_sold_sel else "") + ")**")
        else:
            st.markdown(f"**기존 {col_weight} — 전부 품절({n_sold_sel}개)**  \n"
                        "오른쪽에 새 중량을 넣고 적용하면 품절 행은 지워지고 새 행으로 채워집니다. "
                        "새 중량 없이 적용하면 품목명이 사라지지 않도록 자리표시 행 1개(재고 0)만 남습니다.")
        st.text_area("참고용", value="\n".join(existing), height=160, disabled=True, key=k('ex'))
    with w2:
        st.markdown("**새로 추가할 중량**")
        weight_input = st.text_area("숫자만 줄바꿈 또는 쉼표로 (예: 2.85 / 3.1 / 3.42)",
                                    height=160, key=k('win'),
                                    placeholder="2.85\n3.1\n3.42")

    b1, b2 = st.columns(2)
    only_price = b1.button("👉 중량 추가 없이 [단가/옵션명만 적용]", key=f"only_{slot}",
                           use_container_width=True)
    add_w = b2.button("👉 새 중량 추가하고 [단가/옵션명 적용]", key=f"add_{slot}",
                      type="primary", use_container_width=True)
    if only_price or add_w:
        if add_w and not weight_input.strip():
            st.error("추가할 중량을 입력해 주세요.")
        else:
            n_before = len(df[df[col_item] == selected_item])
            n_sold_item = count_soldout(df[df[col_item] == selected_item])
            n = apply_item_change(ws, selected_item, final_name or str(selected_item),
                                  apply_price, base_price, weight_input, add_w)
            ws['applied_base_price'] = base_price
            flash(ws, 'success',
                  f"✅ '{final_name}' 적용 완료 — 기존 {n_before}행 중 품절(재고 0) **{n_sold_item}행 삭제**"
                  + (f" · 새 중량 **{n}개 추가**" if add_w else ""))
            st.rerun()


def build_xls_bytes(export_df):
    wb = xlwt.Workbook(encoding='utf-8')
    ws = wb.add_sheet('Sheet1')
    for ci, cname in enumerate(export_df.columns.tolist()):
        ws.write(0, ci, str(cname))
    for ri, row in enumerate(export_df.values):
        for ci, val in enumerate(row):
            if pd.isna(val):
                val = ""
            elif not isinstance(val, (int, float)):
                val = str(val)
            ws.write(ri + 1, ci, val)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def render_result(slot, ws, base_price):
    """검산 + 미리보기 + 다운로드 (슬롯별)."""
    meta = SLOT_META[slot]
    show_flash(ws)
    mismatch = count_mismatch(ws['processed_data'], ws['col_item'], ws['col_weight'],
                              base_price, ws['file_format'])
    if mismatch:
        st.warning(f"⚠️ {meta['title']}: 기준가({base_price:,}원)와 어긋난 행 **{mismatch:,}건**")
        bad = list_mismatch(ws['processed_data'], ws['col_item'], ws['col_weight'],
                            base_price, ws['file_format'])
        st.dataframe(bad.style.format({'kg단가': '{:,}', '현재 옵션가': '{:,}',
                                       '맞는 옵션가': '{:,}', '차이': '{:+,}'}),
                     hide_index=True, use_container_width=True,
                     height=min(400, 40 + 35 * len(bad)))
        if st.button(f"✅ {meta['title']} 어긋난 {mismatch}행을 기준가에 맞춰 고치기",
                     key=f"fix_{slot}", type="primary", use_container_width=True):
            ws['history'].append(ws['processed_data'].copy())
            new_df, changed, _ = recalc_all_options(ws['processed_data'], ws['col_item'],
                                                    ws['col_weight'], base_price, ws['file_format'])
            ws['processed_data'] = new_df
            ws['applied_base_price'] = base_price
            flash(ws, 'success', f"✅ {meta['title']}: {changed}행을 기준가 {base_price:,}원에 맞춰 고쳤습니다.")
            st.rerun()
    else:
        st.success(f"✅ {meta['title']}: 모든 행이 기준가({base_price:,}원) 기준으로 정확합니다.")

    n_sold = count_soldout(ws['processed_data'])
    if n_sold:
        st.info(f"ℹ️ {meta['title']}: 재고 0 행이 **{n_sold}건** 있습니다. "
                "(전부 품절인 품목의 자리표시 행은 품목명 유지를 위해 남겨 둡니다 — "
                "네이버에서는 품절로 표시됩니다)")
    display_df = ws['processed_data'].drop(columns=['__sort_1', '__sort_2'], errors='ignore')
    if ws['file_format'] == 'naver':
        export_df = internal_to_naver(display_df, ws['col_item'], ws['col_weight'])
    else:
        export_df = display_df
    st.dataframe(export_df, use_container_width=True, height=320)

    try:
        data = build_xls_bytes(export_df)
        stamp = f"{datetime.now():%Y%m%d_%H%M%S}"
        if ws['file_format'] == 'naver':
            fname = f"supplementProduct_{stamp}.xls"
        else:
            head = re.sub(r'[\\/*?:"<>|]', "", str(export_df[ws['col_item']].iloc[0])) \
                if not export_df.empty else "옵션조합"
            fname = f"{head}_{stamp}.xls"
        st.download_button(f"💾 {meta['icon']} {meta['title']} 다운로드 ({fname})", data, fname,
                           "application/octet-stream", key=f"dl_{slot}",
                           use_container_width=True)
    except Exception as e:
        st.error(f"엑셀 저장 중 오류: {e}")


def run_option():
    ss = st.session_state
    ss.setdefault('opt_ws', {'main': new_workspace(), 'supp': new_workspace()})
    ss.setdefault('global_base_price', 0)
    ss.setdefault('auto_recalc', True)
    ss.setdefault('drop_soldout', True)
    ss.setdefault('bp_detect_note', '')
    ss.setdefault('bp_detect_warns', [])

    st.title("⚖️ 상품 중량 및 옵션가 자동 생성기")
    st.caption("메인 상품 파일과 추가상품 파일을 함께 올리면 **같은 기준가**로 두 파일을 한 번에 "
               "계산·검산합니다. 한 파일만 올려도 됩니다.")

    u1, u2 = st.columns(2)
    with u1:
        f_main = st.file_uploader(f"🥩 메인 상품 파일 — {SLOT_META['main']['hint']}",
                                  type=['xls', 'xlsx', 'csv'], key="opt_file_main")
    with u2:
        f_supp = st.file_uploader(f"➕ 추가상품 파일 — {SLOT_META['supp']['hint']}",
                                  type=['xls', 'xlsx', 'csv'], key="opt_file_supp")

    try:
        new_main = handle_upload('main', f_main)
        new_supp = handle_upload('supp', f_supp)
    except Exception as e:
        st.error(f"파일을 읽는 중 오류가 발생했습니다: {e}")
        st.stop()

    wsm, wss = ss.opt_ws['main'], ss.opt_ws['supp']
    if f_main is None and wsm['processed_data'] is not None:
        ss.opt_ws['main'] = wsm = new_workspace()
    if f_supp is None and wss['processed_data'] is not None:
        ss.opt_ws['supp'] = wss = new_workspace()

    # 메인 파일을 새로 올리면 기준가 자동 감지 (옵션가 0인 행에서 역산)
    redetect = st.session_state.pop('bp_redetect', False)
    if new_main or new_supp or redetect:
        bp, note, warns = detect_base_from_workspaces(ss.opt_ws)
        if 'global_base_price_input' in ss:
            del ss['global_base_price_input']
        ss.global_base_price = bp or 0
        ss.bp_detect_note = note
        ss.bp_detect_warns = warns
        st.rerun()

    active = [s for s in ('main', 'supp') if ss.opt_ws[s]['processed_data'] is not None]
    if not active:
        st.info("👆 파일을 업로드하면 작업을 시작할 수 있습니다. 살치살처럼 추가상품을 함께 파는 "
                "상품은 **두 파일을 모두** 올리세요.")
        return

    # ── 기준가 (두 파일 공통) ──────────────────────────────
    st.markdown("---")
    st.subheader("⚡ 기준가 (메인 상품 1개 가격 · 두 파일 공통)")
    c1, c2 = st.columns([2, 3])
    with c1:
        base_price = st.number_input("기준가(원) — 파일에서 자동으로 읽어 채워집니다. 바꾸고 싶을 때만 수정",
                                     min_value=0, value=ss.global_base_price,
                                     step=500, key="global_base_price_input")
        if st.button("🔍 파일에서 기준가 다시 읽기", use_container_width=True):
            ss.bp_redetect = True
            st.rerun()
    ss.global_base_price = base_price
    with c2:
        if base_price > 0:
            st.success(f"✅ 기준가 **{base_price:,}원** — 메인·추가상품 모두 "
                       "`중량 × kg단가 − 기준가` 로 계산합니다.")
            if ss.bp_detect_note:
                st.caption("📌 " + ss.bp_detect_note)
        else:
            st.warning("⚠️ 파일에서 기준가를 읽지 못했습니다 (품목명에 kg단가 표기가 없는 경우). "
                       "기준가를 직접 입력해 주세요. (예: 살치살 1kg 48,000원이면 48000)")
        for w in ss.bp_detect_warns:
            st.warning("⚠️ " + w)
        ss.auto_recalc = st.checkbox("기준가를 바꾸면 올라온 파일 **전체**를 자동으로 다시 계산",
                                     value=ss.auto_recalc)
        ss.drop_soldout = st.checkbox("전체 다시 계산할 때 **품절(재고 0) 행도 함께 삭제**",
                                      value=ss.drop_soldout)
    if base_price == 0:
        return

    rc = st.columns(len(active))
    for col, slot in zip(rc, active):
        with col:
            render_recalc(slot, ss.opt_ws[slot], base_price, ss.auto_recalc, ss.drop_soldout)

    # ── 파일별 작업 탭 ─────────────────────────────────────
    st.markdown("---")
    tab_labels = [f"{SLOT_META[s]['icon']} {SLOT_META[s]['title']}" for s in active]
    for tab, slot in zip(st.tabs(tab_labels), active):
        with tab:
            render_unit_bulk(slot, ss.opt_ws[slot], base_price)
            st.markdown("---")
            render_item_editor(slot, ss.opt_ws[slot], base_price)

    # ── 결과 / 다운로드 ────────────────────────────────────
    st.markdown("---")
    st.subheader("📦 최종 결과 확인 및 다운로드")
    total_bad = sum(count_mismatch(ss.opt_ws[s]['processed_data'], ss.opt_ws[s]['col_item'],
                                   ss.opt_ws[s]['col_weight'], base_price,
                                   ss.opt_ws[s]['file_format']) for s in active)
    if len(active) == 2:
        if total_bad == 0:
            st.success("✅ 메인 상품과 추가상품이 **같은 기준가**로 모두 맞게 계산되어 있습니다. "
                       "두 파일을 받아 네이버에 올리시면 됩니다.")
        else:
            st.error(f"🚨 두 파일 합쳐 기준가와 어긋난 행이 {total_bad:,}건 있습니다. "
                     "이 상태로 올리면 추가상품 차액이 틀립니다.")
    for slot in active:
        with st.expander(f"{SLOT_META[slot]['icon']} {SLOT_META[slot]['title']} 결과", expanded=True):
            render_result(slot, ss.opt_ws[slot], base_price)


# ═════════════════════════════════════════════════════════════
# 도구 3 — 배송 달력 배너 생성기 (HTML 내장)
# ═════════════════════════════════════════════════════════════
BANNER_HTML = r"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>배송 달력 배너 생성기</title>
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/pretendard/1.3.9/static/pretendard.min.css">
<script src="https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js"></script>
<style>
:root{
  --ink:#1c1c1e; --paper:#f5f4f0; --panel:#ffffff; --line:#e4e2db;
  --accent:#0e3b2e;
  --off:#c0392b; --off-soft:#fdecea;          /* 택배 발송 X */
  --resume:#1f5fbf; --resume-soft:#e8f0fc;    /* 배송 재개 */
  --allcut:#7c2d12; --allcut-soft:#fbe7dc;    /* 연휴 전 마지막 발송일 */
}
*{box-sizing:border-box; margin:0; padding:0;}
body{
  font-family:'Pretendard Variable',Pretendard,-apple-system,'Noto Sans KR',sans-serif;
  background:var(--paper); color:var(--ink); min-height:100vh;
}
.app{max-width:1180px; margin:0 auto; padding:28px 20px 60px;}
.app-head{margin-bottom:22px;}
.app-head h1{font-size:22px; font-weight:800; letter-spacing:-0.02em;}
.app-head p{font-size:13px; color:#777; margin-top:4px;}
.layout{display:grid; grid-template-columns:340px 1fr; gap:26px; align-items:start;}
@media (max-width:920px){ .layout{grid-template-columns:1fr;} }

/* ---------- 컨트롤 패널 ---------- */
.panel{background:var(--panel); border:1px solid var(--line); border-radius:14px; padding:20px;}
.panel + .panel{margin-top:16px;}
.panel h2{font-size:13px; font-weight:700; color:#999; letter-spacing:0.08em; margin-bottom:12px;}
.row{display:flex; gap:8px; margin-bottom:10px;}
.row:last-child{margin-bottom:0;}
label.field{display:block; font-size:12px; font-weight:600; color:#555; margin-bottom:5px;}
input[type=text], select{
  width:100%; padding:9px 11px; border:1px solid var(--line); border-radius:8px;
  font-size:14px; font-family:inherit; background:#fff;
}
input[type=text]:focus, select:focus{outline:2px solid var(--accent); outline-offset:-1px;}
.field-group{margin-bottom:14px;}
.field-group:last-child{margin-bottom:0;}

.mode-btns{display:grid; grid-template-columns:1fr 1fr; gap:6px;}
.mode-btn{
  padding:11px 6px; border-radius:9px; border:1.5px solid var(--line); background:#fff;
  font-size:13px; font-weight:700; cursor:pointer; font-family:inherit; transition:all .12s;
  line-height:1.25;
}
.mode-btn.off.active{border-color:var(--off); background:var(--off-soft); color:var(--off);}
.mode-btn.resume.active{border-color:var(--resume); background:var(--resume-soft); color:var(--resume);}
.mode-btn.allcut.active{border-color:var(--allcut); background:var(--allcut-soft); color:var(--allcut);}
.mode-btn.erase.active{border-color:#555; background:#f0f0f0; color:#333;}
.mode-btn small{display:block; font-size:10.5px; font-weight:600; opacity:.8; margin-top:2px;}
.hint{font-size:12px; color:#999; margin-top:10px; line-height:1.5;}

.week-list{display:flex; flex-direction:column; gap:6px;}
.week-item{
  display:flex; align-items:center; gap:10px; padding:9px 12px;
  border:1.5px solid var(--line); border-radius:9px; cursor:pointer;
  font-size:13px; font-weight:600; color:#666; background:#fff; transition:all .12s;
  user-select:none;
}
.week-item.on{border-color:var(--accent); background:#eef4f0; color:var(--accent);}
.week-item input{accent-color:var(--accent); width:15px; height:15px; cursor:pointer;}

.theme-btns{display:grid; grid-template-columns:repeat(4,1fr); gap:8px;}
.theme-btn{
  height:44px; border-radius:9px; cursor:pointer; border:2px solid transparent;
  display:flex; align-items:center; justify-content:center; font-size:11px; font-weight:700; color:#fff;
  font-family:inherit;
}
.theme-btn.active{border-color:var(--ink); box-shadow:0 0 0 2px #fff inset;}

.export-btns{display:grid; grid-template-columns:1fr 1fr; gap:8px;}
.export-btn{
  padding:13px; border-radius:10px; border:none; cursor:pointer;
  font-size:14px; font-weight:800; font-family:inherit; transition:opacity .12s;
}
.export-btn:hover{opacity:.88;}
.export-btn.png{background:var(--ink); color:#fff;}
.export-btn.jpg{background:#fff; color:var(--ink); border:1.5px solid var(--ink);}
.size-note{font-size:12px; color:#999; margin-top:8px; text-align:center;}
.result-wrap{margin-top:12px; display:none;}
.result-wrap img{width:100%; border:1px solid var(--line); border-radius:8px;}
.result-wrap p{font-size:12px; color:#777; margin-top:6px; line-height:1.5;}

/* ---------- 배너 미리보기 ---------- */
.preview-wrap{overflow-x:auto;}
.banner{
  width:720px; margin:0 auto; background:var(--b-paper,#faf9f5);
  border:1px solid var(--line);
  --b-accent:#0e3b2e; --b-accent-text:#faf9f5; --b-paper:#faf9f5; --b-ink:#22221f;
}

.b-head{
  background:var(--b-accent); color:var(--b-accent-text);
  padding:38px 44px 32px; position:relative;
}
.b-head .en{
  font-size:12px; letter-spacing:0.34em; font-weight:600; opacity:.75; text-transform:uppercase;
}
.b-head .month-line{display:flex; align-items:flex-end; gap:16px; margin-top:8px;}
.b-head .month-num{font-size:76px; font-weight:800; line-height:0.9; letter-spacing:-0.03em;}
.b-head .month-unit{font-size:26px; font-weight:700; padding-bottom:6px;}
.b-head .title{
  font-size:21px; font-weight:600; margin-top:16px; letter-spacing:-0.01em;
  white-space:pre-wrap;
}
.b-head .stamp{
  position:absolute; right:44px; top:40px; width:86px; height:86px; border-radius:50%;
  border:1.5px solid currentColor; opacity:.85;
  display:flex; flex-direction:column; align-items:center; justify-content:center; gap:2px;
  font-size:12px; font-weight:700; letter-spacing:0.12em; text-align:center; line-height:1.3;
}
.stamp .s-small{font-size:10px; letter-spacing:0.2em; opacity:.8;}

.b-legend{
  display:flex; flex-wrap:wrap; gap:12px 20px; padding:18px 44px; border-bottom:1px solid var(--line);
  font-size:13px; font-weight:600; color:var(--b-ink); background:var(--b-paper);
}
.b-legend .item{display:flex; align-items:center; gap:7px;}
.dot{width:11px; height:11px; border-radius:50%; flex-shrink:0;}
.dot.off{background:transparent; width:13px; height:13px; position:relative; border-radius:0;}
.dot.off::before,.dot.off::after{content:''; position:absolute; left:50%; top:50%; width:15px; height:3px; background:var(--off); border-radius:2px;}
.dot.off::before{transform:translate(-50%,-50%) rotate(45deg);}
.dot.off::after{transform:translate(-50%,-50%) rotate(-45deg);}
.dot.resume{background:transparent; border:2.5px solid var(--resume); width:8px; height:8px;}
.dot.allcut{background:var(--allcut);}

.b-cal{padding:26px 44px 8px; background:var(--b-paper);}
.cal-grid{width:100%; border-collapse:collapse; table-layout:fixed;}
.cal-grid th{
  font-size:13px; font-weight:700; color:#8a8a82; padding-bottom:12px;
  letter-spacing:0.06em;
}
.cal-grid th.sun{color:var(--off);}
.cal-grid td{
  height:104px; vertical-align:top; text-align:center; cursor:pointer; position:relative;
  border-top:1px solid var(--line);
}
.cal-grid td:hover .num{outline:2px dashed #bbb; outline-offset:2px;}
.cal-grid td.empty{cursor:default;}
.cal-grid td.empty:hover .num{outline:none;}
.num{
  display:inline-flex; align-items:center; justify-content:center;
  width:38px; height:38px; border-radius:50%; margin-top:10px;
  font-size:16px; font-weight:600; color:var(--b-ink);
}
td.sun .num{color:var(--off);}
td.in-range .num{margin-top:30px;}
.range-pill{
  position:absolute; top:7px; left:3px; height:19px; z-index:3;
  width:calc(var(--n) * 100% - 6px);
  display:flex; align-items:center; justify-content:center; gap:4px;
  background:var(--off); color:#fff; border-radius:10px;
  font-size:10.5px; font-weight:800; letter-spacing:-0.01em; white-space:nowrap; overflow:hidden;
}
.range-pill.cont{border-top-left-radius:3px; border-bottom-left-radius:3px;}

/* 연휴 안내 카드 */
.b-holidays{padding:6px 44px 4px; background:var(--b-paper); display:flex; flex-direction:column; gap:10px;}
.h-card{
  display:grid; grid-template-columns:44px 1fr; gap:0 14px; align-items:center;
  padding:12px 16px; border:1px solid var(--line); border-radius:12px; background:#fff;
}
.h-card .h-emoji{font-size:26px; text-align:center; line-height:1;}
.h-card .h-title{font-size:14px; font-weight:800; color:var(--b-ink); letter-spacing:-0.01em;}
.h-card .h-title .h-date{font-weight:600; color:var(--off); margin-left:8px; font-size:13px;}
.h-card .h-greet{font-size:12.5px; color:#6b6b63; margin-top:3px; line-height:1.5;}

/* 구간 입력 패널 */
.range-form .row2{display:grid; grid-template-columns:1fr 1fr; gap:8px; margin-bottom:10px;}
.range-form input[type=date]{
  width:100%; padding:8px 10px; border:1px solid var(--line); border-radius:8px; font-size:13px; font-family:inherit;
}
.range-list{display:flex; flex-direction:column; gap:6px; margin-top:10px;}
.range-item{
  display:flex; align-items:center; gap:8px; padding:8px 10px; border:1px solid var(--line); border-radius:9px;
  font-size:12.5px; background:#fff;
}
.range-item .ri-name{font-weight:700; flex:1;}
.range-item .ri-del{border:none; background:#f3f3f0; border-radius:6px; padding:4px 8px; cursor:pointer; font-size:12px; font-family:inherit;}
.hist-list{display:flex; flex-direction:column; gap:8px; margin-top:10px;}
.hist-item{
  display:grid; grid-template-columns:64px 1fr auto; gap:10px; align-items:center;
  padding:8px; border:1px solid var(--line); border-radius:10px; background:#fff;
}
.hist-item img{width:64px; height:auto; border-radius:6px; border:1px solid var(--line); background:#eee;}
.hist-item .hi-title{font-size:13px; font-weight:700;}
.hist-item .hi-date{font-size:11px; color:#999; margin-top:2px;}
.hist-item .hi-btns{display:flex; flex-direction:column; gap:4px;}
.hist-item .hi-btns button{border:none; border-radius:6px; padding:5px 9px; cursor:pointer; font-size:12px; font-family:inherit; background:#f0f0ed;}
.hist-item .hi-btns button.load{background:var(--accent); color:#fff;}
.small-btns{display:grid; grid-template-columns:1fr 1fr; gap:6px; margin-top:8px;}
.small-btns button, .small-btns label{
  padding:8px 6px; border-radius:8px; border:1.5px solid var(--line); background:#fff; text-align:center;
  font-size:12px; font-weight:700; cursor:pointer; font-family:inherit;
}
.restored{font-size:12px; color:var(--accent); background:#e7efe9; border-radius:8px; padding:8px 10px; margin-bottom:10px; display:none;}
.btn-add{
  width:100%; padding:11px; border-radius:9px; border:none; background:var(--off); color:#fff;
  font-size:13px; font-weight:800; cursor:pointer; font-family:inherit;
}
td.st-off .num{color:#fff; font-weight:800; position:relative; z-index:0; text-shadow:0 0 3px var(--off),0 0 3px var(--off),0 0 3px var(--off);}
td.st-off .num::before,td.st-off .num::after{
  content:''; position:absolute; left:50%; top:50%; width:48px; height:4.5px;
  background:var(--off); border-radius:3px; opacity:1; z-index:-1;
}
td.st-off .num::before{transform:translate(-50%,-50%) rotate(45deg);}
td.st-off .num::after{transform:translate(-50%,-50%) rotate(-45deg);}
td.st-resume .num{border:2.5px solid var(--resume); color:var(--resume); font-weight:700;}
td.st-allcut .num{background:var(--allcut); color:#fff; font-weight:700;}
.tag{
  display:block; font-size:10.5px; font-weight:800; margin-top:4px; letter-spacing:-0.01em;
  line-height:1.2;
}
.tag.off{color:var(--off);}
.tag.resume{color:var(--resume);}
.tag.allcut{color:var(--allcut);}
.tag .sub{display:block; font-size:8.5px; font-weight:700; letter-spacing:-0.03em; margin-top:1px; opacity:.9;}

.num.nm{width:auto; min-width:38px; padding:0 9px; border-radius:19px; font-size:15px; letter-spacing:-0.02em;}
td.next-month .num{color:var(--b-accent);}
td.sun.next-month .num{color:var(--off);}
td.st-off .num.nm::before, td.st-off .num.nm::after{width:56px;}
.span-btns{display:grid; grid-template-columns:1fr 1fr; gap:6px;}
.span-btn{
  padding:11px 6px; border-radius:9px; border:1.5px solid var(--line); background:#fff;
  font-size:13px; font-weight:700; cursor:pointer; font-family:inherit; transition:all .12s;
}
.span-btn.active{border-color:var(--accent); background:#e7efe9; color:var(--accent);}
.b-foot{
  padding:20px 44px 30px; background:var(--b-paper);
  font-size:13.5px; line-height:1.65; color:#55554e; white-space:pre-wrap;
}
.b-foot .bar{width:26px; height:3px; background:var(--b-accent); margin-bottom:12px;}
</style>
</head>
<body>
<div class="app">
  <div class="app-head">
    <h1>배송 달력 배너 생성기</h1>
    <p>날짜를 클릭해 마지막 발송일·발송 X·재개일을 표시하고, 보여줄 주만 골라 PNG/JPG로 내보내세요.</p>
  </div>

  <div class="layout">
    <div>
      <div class="panel">
        <h2>기본 설정</h2>
        <div class="field-group">
          <div class="row">
            <div style="flex:1">
              <label class="field">연도</label>
              <select id="selYear"></select>
            </div>
            <div style="flex:1">
              <label class="field">월</label>
              <select id="selMonth"></select>
            </div>
          </div>
        </div>
        <div class="field-group">
          <label class="field">제목</label>
          <input type="text" id="inpTitle" value="">
        </div>
        <div class="field-group">
          <label class="field">하단 안내 문구</label>
          <label style="display:flex;align-items:center;gap:6px;font-size:12px;color:#555;margin-bottom:6px;cursor:pointer">
            <input type="checkbox" id="chkAutoNotice" checked> 달력 표시로 문구 자동 생성 (끄면 직접 수정 가능)
          </label>
          <input type="text" id="inpNotice" value="연휴 기간 주문 건은 발송 재개일부터 순차 발송됩니다. 신선식품 특성상 발송 일정을 꼭 확인해 주세요.">
        </div>
      </div>

      <div class="panel">
        <h2>날짜 표시 모드</h2>
        <div class="mode-btns">
          <button class="mode-btn off active" data-mode="off">택배 발송 X</button>
          <button class="mode-btn resume" data-mode="resume">발송 재개</button>
          <button class="mode-btn allcut" data-mode="allcut">연휴 전 마지막 발송일<small>(13시 주문까지)</small></button>
          <button class="mode-btn erase" data-mode="erase">지우기</button>
        </div>
        <p class="hint">모드를 선택한 뒤 오른쪽 달력에서 날짜를 클릭하면 표시됩니다. 같은 날짜를 다시 클릭하면 해제됩니다.<br>
        <b>택배 발송 X</b> 모드에서 <b>Shift+클릭</b>하면 직전에 찍은 날부터 그 날까지 한 번에 X가 찍힙니다.</p>
      </div>

      <div class="panel range-form">
        <h2>연휴 구간 한 번에 넣기</h2>
        <div class="field-group">
          <label class="field">연휴 종류</label>
          <select id="selPreset"></select>
        </div>
        <div class="row2">
          <div><label class="field">시작일</label><input type="date" id="rngStart"></div>
          <div><label class="field">종료일</label><input type="date" id="rngEnd"></div>
        </div>
        <div class="field-group">
          <label class="field">구간 이름 (배너 띠지에 표시)</label>
          <input type="text" id="rngName" placeholder="예: 크리스마스 연휴">
        </div>
        <div class="field-group">
          <label class="field">인사말 (배너 아래 안내 카드)</label>
          <input type="text" id="rngGreet" placeholder="예: 따뜻하고 행복한 성탄절 보내세요">
        </div>
        <button class="btn-add" id="btnAddRange">이 구간 택배 발송 X + 문구 넣기</button>
        <div class="range-list" id="rangeList"></div>
        <p class="hint">구간을 넣으면 해당 날짜에 X가 찍히고, 달력 위에 띠지와 아래 안내 카드가 생깁니다. 띠지 이름과 인사말은 자유롭게 고쳐 쓰세요.</p>
      </div>

      <div class="panel">
        <h2>표시 기간</h2>
        <div class="span-btns">
          <button class="span-btn active" id="btnSpan1">이번 달만</button>
          <button class="span-btn" id="btnSpan2">다음 달까지 이어서</button>
        </div>
        <p class="hint" id="spanHint">연말·설처럼 연휴가 달을 넘어가면 <b>다음 달까지 이어서</b>를 누르세요. 12월 27일 다음 칸에 1/1, 1/2 … 로 자연스럽게 이어집니다.</p>
      </div>

      <div class="panel">
        <h2>표시할 주 선택</h2>
        <div class="week-list" id="weekList"></div>
        <p class="hint">체크한 주만 배너에 표시됩니다. 필요한 주만 남기면 배너가 더 간결해집니다.</p>
      </div>

      <div class="panel">
        <h2>색상 테마</h2>
        <div class="theme-btns" id="themeBtns"></div>
      </div>

      <div class="panel">
        <h2>내보내기</h2>
        <div class="export-btns">
          <button class="export-btn png" id="btnPng">PNG 저장</button>
          <button class="export-btn jpg" id="btnJpg">JPG 저장</button>
        </div>
        <p class="size-note">2160px 폭 고해상도로 저장됩니다.</p>
        <div class="result-wrap" id="resultWrap">
          <img id="resultImg" alt="생성된 배너">
          <p>자동 다운로드가 막힌 환경이라면 위 이미지를 <b>우클릭 → 이미지를 다른 이름으로 저장</b>(모바일은 길게 누르기) 하세요.</p>
        </div>
      </div>

      <div class="panel">
        <h2>최근 작업 (자동 저장)</h2>
        <div class="restored" id="restoredNote">이전에 작업하던 내용을 복원했습니다.</div>
        <p class="hint" style="margin-top:0">작업 내용은 이 브라우저에 자동 저장되어 다시 열어도 그대로입니다. PNG/JPG로 저장할 때마다 아래에 기록이 남고, <b>불러오기</b>로 되돌려 수정할 수 있습니다.</p>
        <div class="hist-list" id="histList"></div>
        <div class="small-btns">
          <button id="btnExportJson">작업 파일(JSON) 내려받기</button>
          <label for="fileImportJson">작업 파일 불러오기</label>
          <input type="file" id="fileImportJson" accept="application/json" style="display:none">
          <button id="btnNewWork">새로 시작 (현재 작업 지우기)</button>
        </div>
      </div>
    </div>

    <div class="preview-wrap">
      <div class="banner" id="banner">
        <div class="b-head">
          <div class="en" id="bEn"></div>
          <div class="month-line">
            <span class="month-num" id="bMonthNum"></span>
            <span class="month-unit" id="bMonthUnit">월</span>
          </div>
          <div class="title" id="bTitle"></div>
          <div class="stamp"><span class="s-small">NOTICE</span><span>배송<br>안내</span></div>
        </div>
        <div class="b-legend" id="bLegend"></div>
        <div class="b-cal">
          <table class="cal-grid">
            <thead>
              <tr>
                <th class="sun">일</th><th>월</th><th>화</th><th>수</th><th>목</th><th>금</th><th>토</th>
              </tr>
            </thead>
            <tbody id="calBody"></tbody>
          </table>
        </div>
        <div class="b-holidays" id="bHolidays"></div>
        <div class="b-foot">
          <div class="bar"></div>
          <span id="bNotice"></span>
        </div>
      </div>
    </div>
  </div>
</div>

<script>
const MONTH_EN = ['JANUARY','FEBRUARY','MARCH','APRIL','MAY','JUNE','JULY','AUGUST','SEPTEMBER','OCTOBER','NOVEMBER','DECEMBER'];
const THEMES = [
  {name:'딥그린',  accent:'#0e3b2e', paper:'#faf9f5', text:'#faf9f5'},
  {name:'네이비',  accent:'#152847', paper:'#f8f9fb', text:'#f8f9fb'},
  {name:'버건디',  accent:'#5e1f26', paper:'#fbf8f6', text:'#fbf6f2'},
  {name:'차콜',    accent:'#26262a', paper:'#f7f7f5', text:'#f5f5f2'},
];
const MARK_DEF = {
  off:    {label:'택배 발송 X',                      tag:'택배발송 X'},
  resume: {label:'발송 재개',                        tag:'발송 재개', sub:'이후 주문 순차 발송'},
  allcut: {label:'연휴 전 마지막 발송일 (13시 주문까지)', tag:'마지막 발송', sub:'13시 주문까지'},
};
const DOW_KO = ['일','월','화','수','목','금','토'];
const PRESETS = [
  {key:'xmas',   emoji:'🎄', name:'크리스마스 연휴', greet:'따뜻하고 행복한 성탄절 보내세요'},
  {key:'newyear',emoji:'🎍', name:'신정 연휴',       greet:'새해 복 많이 받으세요. 올해도 신화미트가 함께하겠습니다'},
  {key:'yearend',emoji:'✨', name:'연말연시 휴무',   greet:'한 해 동안 보내주신 성원에 감사드립니다. 새해 복 많이 받으세요'},
  {key:'seol',   emoji:'🧧', name:'설 연휴',         greet:'풍성하고 행복한 설 명절 보내세요'},
  {key:'chuseok',emoji:'🌕', name:'추석 연휴',       greet:'넉넉하고 풍요로운 한가위 되세요'},
  {key:'summer', emoji:'🌊', name:'여름휴가',        greet:'시원하고 즐거운 여름휴가 보내세요'},
  {key:'temp',   emoji:'📦', name:'임시 휴무',       greet:'휴무 기간 주문 건은 발송 재개일부터 순차 발송됩니다'},
  {key:'custom', emoji:'🗓️', name:'',               greet:''},
];

const state = {
  year: new Date().getFullYear(),
  month: new Date().getMonth(), // 0-based, 시작 월
  span: 1,                      // 표시할 달 수 (1 또는 2)
  mode: 'allcut',
  theme: 0,
  marks: {},        // "YYYY-M-D" -> off|resume|allcut
  ranges: [],       // {id, s:Date, e:Date, name, emoji, greet} 연휴 구간
  lastClick: null,  // Shift+클릭 범위용
  weeksOn: {},      // "YYYY-M" -> [true,...] 주별 표시 여부
};

/* 표시 범위의 (년,월) 목록 */
function monthsInRange(){
  const out = [];
  for(let i = 0; i < state.span; i++){
    const dt = new Date(state.year, state.month + i, 1);
    out.push({y: dt.getFullYear(), m: dt.getMonth()});
  }
  return out;
}
function keyOf(y, m, d){ return y + '-' + m + '-' + d; }
function mKey(y, m){ return y + '-' + m; }

/* --- 셀렉트 초기화 --- */
const selYear = document.getElementById('selYear');
const selMonth = document.getElementById('selMonth');
const thisYear = new Date().getFullYear();
for(let y = thisYear - 1; y <= thisYear + 2; y++){
  const o = document.createElement('option');
  o.value = y; o.textContent = y + '년';
  selYear.appendChild(o);
}
for(let m = 0; m < 12; m++){
  const o = document.createElement('option');
  o.value = m; o.textContent = (m+1) + '월';
  selMonth.appendChild(o);
}
selYear.value = state.year;
selMonth.value = state.month;

function defaultTitle(){
  const ms = monthsInRange();
  return ms.length === 1 ? (ms[0].m+1) + '월 배송 일정 안내'
                         : (ms[0].m+1) + '월~' + (ms[1].m+1) + '월 배송 일정 안내';
}
function refreshTitle(){
  const t = document.getElementById('inpTitle');
  if(/^\d+월(~\d+월)? 배송 일정 안내$/.test(t.value) || !t.value) t.value = defaultTitle();
}
selYear.addEventListener('change', () => { state.year = +selYear.value; refreshTitle(); render(); });
selMonth.addEventListener('change', () => { state.month = +selMonth.value; refreshTitle(); render(); });
function setSpan(n, auto){
  state.span = n;
  document.getElementById('btnSpan1').classList.toggle('active', n === 1);
  document.getElementById('btnSpan2').classList.toggle('active', n === 2);
  const hint = document.getElementById('spanHint');
  if(auto && n === 2){
    hint.innerHTML = '월말에 표시를 찍어서 <b>다음 달을 자동으로 이어 붙였습니다.</b> 필요 없으면 <b>이번 달만</b>을 누르세요.';
  }
  refreshTitle(); render();
}
document.getElementById('btnSpan1').addEventListener('click', () => setSpan(1));
document.getElementById('btnSpan2').addEventListener('click', () => setSpan(2));

document.getElementById('inpTitle').addEventListener('input', render);
document.getElementById('inpNotice').addEventListener('input', render);
document.getElementById('chkAutoNotice').addEventListener('change', () => {
  document.getElementById('inpNotice').disabled = document.getElementById('chkAutoNotice').checked;
  render();
});
document.getElementById('inpNotice').disabled = true;

/* --- 안내 문구 자동 생성 (표시 범위 전체, 날짜순) --- */
function fmtDate(y, m, d){ return (m+1) + '/' + d + '(' + DOW_KO[new Date(y, m, d).getDay()] + ')'; }
function allEvents(){
  const inRange = new Set(monthsInRange().map(x => mKey(x.y, x.m)));
  return Object.entries(state.marks)
    .map(([k, v]) => { const [y, m, d] = k.split('-').map(Number); return {y, m, d, v, t: new Date(y, m, d).getTime()}; })
    .filter(e => inRange.has(mKey(e.y, e.m)))
    .sort((a, b) => a.t - b.t);
}
function autoNotice(){
  const ev = allEvents();
  if(!ev.length) return '연휴 기간 주문 건은 발송 재개일부터 순차 발송됩니다. 신선식품 특성상 발송 일정을 꼭 확인해 주세요.';
  const seg = [];
  let i = 0;
  while(i < ev.length){
    const e = ev[i];
    if(e.v === 'allcut'){ seg.push(fmtDate(e.y, e.m, e.d) + ' 13시까지 주문 → 당일 발송'); i++; continue; }
    if(e.v === 'resume'){ seg.push(fmtDate(e.y, e.m, e.d) + '부터 발송 재개'); i++; continue; }
    // off: 연속 구간 묶기
    let j = i;
    while(j + 1 < ev.length && ev[j+1].v === 'off' && ev[j+1].t - ev[j].t === 86400000) j++;
    const a = ev[i], b = ev[j];
    const r = rangeOf(a.y, a.m, a.d);
    const nm = (r && rangeOf(b.y, b.m, b.d) === r) ? ' ' + r.name : '';
    seg.push((i === j ? fmtDate(a.y, a.m, a.d) : fmtDate(a.y, a.m, a.d) + '~' + fmtDate(b.y, b.m, b.d)) + nm + ' 택배 발송 없음');
    i = j + 1;
  }
  return seg.join(' · ') + '.';
}

/* --- 연휴 구간 --- */
const selPreset = document.getElementById('selPreset');
PRESETS.forEach((p, i) => {
  const o = document.createElement('option');
  o.value = i; o.textContent = p.key === 'custom' ? '직접 입력' : (p.emoji + ' ' + p.name);
  selPreset.appendChild(o);
});
function applyPreset(){
  const p = PRESETS[+selPreset.value];
  document.getElementById('rngName').value = p.name;
  document.getElementById('rngGreet').value = p.greet;
}
selPreset.addEventListener('change', applyPreset);
applyPreset();

function toKey(dt){ return keyOf(dt.getFullYear(), dt.getMonth(), dt.getDate()); }
function parseDateInput(v){ if(!v) return null; const [y, m, d] = v.split('-').map(Number); return new Date(y, m - 1, d); }
function eachDay(s, e, fn){ for(let t = new Date(s); t <= e; t.setDate(t.getDate() + 1)) fn(new Date(t)); }

document.getElementById('btnAddRange').addEventListener('click', () => {
  const s = parseDateInput(document.getElementById('rngStart').value);
  const e = parseDateInput(document.getElementById('rngEnd').value);
  if(!s || !e){ alert('시작일과 종료일을 선택해 주세요.'); return; }
  if(e < s){ alert('종료일이 시작일보다 빠릅니다.'); return; }
  const p = PRESETS[+selPreset.value];
  const name = document.getElementById('rngName').value.trim() || p.name || '휴무';
  const greet = document.getElementById('rngGreet').value.trim();
  state.ranges.push({id: Date.now(), s, e, name, emoji: p.emoji, greet});
  eachDay(s, e, dt => { state.marks[toKey(dt)] = 'off'; });
  // 범위 밖이면 표시 기간 자동 확장
  const ms = monthsInRange();
  const lastM = ms[ms.length-1];
  if(state.span === 1 && (e > new Date(lastM.y, lastM.m + 1, 0))) setSpan(2, true);
  else render();
});
function removeRange(id){
  const r = state.ranges.find(x => x.id === id);
  if(!r) return;
  eachDay(r.s, r.e, dt => { if(state.marks[toKey(dt)] === 'off') delete state.marks[toKey(dt)]; });
  state.ranges = state.ranges.filter(x => x.id !== id);
  render();
}
function rangeOf(y, m, d){
  const t = new Date(y, m, d).getTime();
  return state.ranges.find(r => t >= r.s.getTime() && t <= r.e.getTime()) || null;
}
function renderRangeList(){
  const wrap = document.getElementById('rangeList');
  wrap.innerHTML = '';
  state.ranges.forEach(r => {
    const div = document.createElement('div');
    div.className = 'range-item';
    div.innerHTML = '<span>' + r.emoji + '</span><span class="ri-name">' + r.name + '</span>'
      + '<span>' + fmtDate(r.s.getFullYear(), r.s.getMonth(), r.s.getDate()) + '~' + fmtDate(r.e.getFullYear(), r.e.getMonth(), r.e.getDate()) + '</span>';
    const del = document.createElement('button');
    del.className = 'ri-del'; del.textContent = '삭제';
    del.addEventListener('click', () => removeRange(r.id));
    div.appendChild(del);
    wrap.appendChild(div);
  });
}
function renderHolidayCards(){
  const wrap = document.getElementById('bHolidays');
  wrap.innerHTML = '';
  const inRange = new Set(monthsInRange().map(x => mKey(x.y, x.m)));
  state.ranges
    .filter(r => inRange.has(mKey(r.s.getFullYear(), r.s.getMonth())) || inRange.has(mKey(r.e.getFullYear(), r.e.getMonth())))
    .sort((a, b) => a.s - b.s)
    .forEach(r => {
      const card = document.createElement('div');
      card.className = 'h-card';
      const dates = fmtDate(r.s.getFullYear(), r.s.getMonth(), r.s.getDate())
        + (r.s.getTime() === r.e.getTime() ? '' : ' ~ ' + fmtDate(r.e.getFullYear(), r.e.getMonth(), r.e.getDate()));
      card.innerHTML = '<div class="h-emoji">' + r.emoji + '</div><div>'
        + '<div class="h-title">' + r.name + '<span class="h-date">' + dates + ' 택배 발송 없음</span></div>'
        + (r.greet ? '<div class="h-greet">' + r.greet + '</div>' : '') + '</div>';
      wrap.appendChild(card);
    });
  wrap.style.display = wrap.children.length ? 'flex' : 'none';
}

/* --- 자동 저장 · 최근 작업 기록 --- */
const LS_DRAFT = 'shinhwa_banner_draft_v1';
const LS_HIST  = 'shinhwa_banner_history_v1';
function serialize(){
  return {
    year: state.year, month: state.month, span: state.span, theme: state.theme,
    marks: state.marks, weeksOn: state.weeksOn,
    ranges: state.ranges.map(r => ({id: r.id, s: r.s.toISOString(), e: r.e.toISOString(), name: r.name, emoji: r.emoji, greet: r.greet})),
    title: document.getElementById('inpTitle').value,
    notice: document.getElementById('inpNotice').value,
    autoNotice: document.getElementById('chkAutoNotice').checked,
    savedAt: Date.now(),
  };
}
function restore(o){
  if(!o) return false;
  try{
    state.year = o.year; state.month = o.month; state.span = o.span || 1; state.theme = o.theme || 0;
    state.marks = o.marks || {}; state.weeksOn = o.weeksOn || {};
    state.ranges = (o.ranges || []).map(r => ({id: r.id, s: new Date(r.s), e: new Date(r.e), name: r.name, emoji: r.emoji, greet: r.greet}));
    selYear.value = state.year; selMonth.value = state.month;
    document.getElementById('btnSpan1').classList.toggle('active', state.span === 1);
    document.getElementById('btnSpan2').classList.toggle('active', state.span === 2);
    themeWrap.querySelectorAll('.theme-btn').forEach((x, j) => x.classList.toggle('active', j === state.theme));
    document.getElementById('inpTitle').value = o.title || defaultTitle();
    document.getElementById('chkAutoNotice').checked = o.autoNotice !== false;
    document.getElementById('inpNotice').disabled = document.getElementById('chkAutoNotice').checked;
    if(!document.getElementById('chkAutoNotice').checked) document.getElementById('inpNotice').value = o.notice || '';
    return true;
  }catch(e){ console.warn('restore failed', e); return false; }
}
let saveTimer = null;
function autosave(){
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => { try{ localStorage.setItem(LS_DRAFT, JSON.stringify(serialize())); }catch(e){} }, 300);
}
function loadHistory(){ try{ return JSON.parse(localStorage.getItem(LS_HIST) || '[]'); }catch(e){ return []; } }
function saveHistory(list){ try{ localStorage.setItem(LS_HIST, JSON.stringify(list.slice(0, 12))); }catch(e){} }
function addHistory(thumb){
  const list = loadHistory();
  const snap = serialize();
  list.unshift({id: Date.now(), title: snap.title, savedAt: snap.savedAt, thumb, data: snap});
  saveHistory(list);
  renderHistory();
}
function fmtStamp(t){
  const d = new Date(t);
  return d.getFullYear() + '.' + (d.getMonth()+1) + '.' + d.getDate() + ' ' + String(d.getHours()).padStart(2,'0') + ':' + String(d.getMinutes()).padStart(2,'0');
}
function renderHistory(){
  const wrap = document.getElementById('histList');
  const list = loadHistory();
  wrap.innerHTML = '';
  if(!list.length){ wrap.innerHTML = '<p class="hint" style="margin:0">아직 저장한 배너가 없습니다.</p>'; return; }
  list.forEach(h => {
    const div = document.createElement('div');
    div.className = 'hist-item';
    div.innerHTML = '<img src="' + (h.thumb || '') + '" alt=""><div><div class="hi-title">' + (h.title || '배송 달력') + '</div>'
      + '<div class="hi-date">' + fmtStamp(h.savedAt) + ' 저장</div></div>';
    const btns = document.createElement('div'); btns.className = 'hi-btns';
    const bl = document.createElement('button'); bl.className = 'load'; bl.textContent = '불러오기';
    bl.addEventListener('click', () => { if(restore(h.data)){ refreshTitle(); render(); } });
    const bd = document.createElement('button'); bd.textContent = '삭제';
    bd.addEventListener('click', () => { saveHistory(loadHistory().filter(x => x.id !== h.id)); renderHistory(); });
    btns.appendChild(bl); btns.appendChild(bd); div.appendChild(btns);
    wrap.appendChild(div);
  });
}
document.getElementById('btnExportJson').addEventListener('click', () => {
  const blob = new Blob([JSON.stringify(serialize(), null, 2)], {type: 'application/json'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = (document.getElementById('inpTitle').value || '배송달력') + '_작업.json';
  document.body.appendChild(a); a.click(); a.remove();
});
document.getElementById('fileImportJson').addEventListener('change', (e) => {
  const f = e.target.files[0]; if(!f) return;
  const rd = new FileReader();
  rd.onload = () => { try{ if(restore(JSON.parse(rd.result))){ refreshTitle(); render(); } }catch(err){ alert('작업 파일을 읽지 못했습니다.'); } };
  rd.readAsText(f); e.target.value = '';
});
document.getElementById('btnNewWork').addEventListener('click', () => {
  if(!confirm('현재 작업 내용을 지우고 새로 시작할까요? (저장 기록은 남습니다)')) return;
  state.marks = {}; state.ranges = []; state.weeksOn = {}; state.span = 1;
  document.getElementById('btnSpan1').classList.add('active'); document.getElementById('btnSpan2').classList.remove('active');
  document.getElementById('chkAutoNotice').checked = true; document.getElementById('inpNotice').disabled = true;
  document.getElementById('inpTitle').value = ''; refreshTitle();
  try{ localStorage.removeItem(LS_DRAFT); }catch(e){}
  render();
});

/* --- 모드 버튼 --- */
document.querySelectorAll('.mode-btn').forEach(btn => {
  btn.addEventListener('click', () => {
    state.mode = btn.dataset.mode;
    document.querySelectorAll('.mode-btn').forEach(b => b.classList.toggle('active', b === btn));
  });
});

/* --- 테마 버튼 --- */
const themeWrap = document.getElementById('themeBtns');
THEMES.forEach((t, i) => {
  const b = document.createElement('button');
  b.className = 'theme-btn' + (i === 0 ? ' active' : '');
  b.style.background = t.accent;
  b.textContent = t.name;
  b.addEventListener('click', () => {
    state.theme = i;
    themeWrap.querySelectorAll('.theme-btn').forEach((x, j) => x.classList.toggle('active', j === i));
    render();
  });
  themeWrap.appendChild(b);
});

/* 한 달의 주 배열: [[날짜 or 0(빈칸) × 7], ...] */
function buildWeeks(y, m){
  const first = new Date(y, m, 1).getDay();
  const days = new Date(y, m + 1, 0).getDate();
  const weeks = [];
  let week = new Array(first).fill(0);
  for(let d = 1; d <= days; d++){
    week.push(d);
    if(week.length === 7){ weeks.push(week); week = []; }
  }
  if(week.length){ while(week.length < 7) week.push(0); weeks.push(week); }
  return weeks;
}
/* 범위 전체(시작 달 1일 ~ 마지막 달 말일)를 일~토 연속 주로 자른다. 셀 = {y,m,d} 또는 null */
function buildRangeWeeks(){
  const ms = monthsInRange();
  const a = ms[0], b = ms[ms.length-1];
  const start = new Date(a.y, a.m, 1);
  const end = new Date(b.y, b.m + 1, 0);
  const weeks = [];
  let week = new Array(start.getDay()).fill(null);
  for(let t = new Date(start); t <= end; t.setDate(t.getDate() + 1)){
    week.push({y: t.getFullYear(), m: t.getMonth(), d: t.getDate()});
    if(week.length === 7){ weeks.push(week); week = []; }
  }
  if(week.length){ while(week.length < 7) week.push(null); weeks.push(week); }
  return weeks;
}
function rangeKey(){ return state.year + '-' + state.month + '-' + state.span; }
function getRangeWeeksOn(weekCount){
  const k = rangeKey();
  if(!state.weeksOn[k] || state.weeksOn[k].length !== weekCount){
    state.weeksOn[k] = new Array(weekCount).fill(true);
  }
  return state.weeksOn[k];
}
function getWeeksOn(y, m, weekCount){
  const k = mKey(y, m);
  if(!state.weeksOn[k] || state.weeksOn[k].length !== weekCount){
    state.weeksOn[k] = new Array(weekCount).fill(true);
  }
  return state.weeksOn[k];
}
function onDayClick(y, m, d, ev){
  const k = keyOf(y, m, d);
  if(ev && ev.shiftKey && state.lastClick && state.mode === 'off'){
    const a = new Date(state.lastClick.y, state.lastClick.m, state.lastClick.d), b = new Date(y, m, d);
    eachDay(a < b ? a : b, a < b ? b : a, dt => { state.marks[toKey(dt)] = 'off'; });
    state.lastClick = {y, m, d};
    render(); return;
  }
  state.lastClick = {y, m, d};
  if(state.mode === 'erase'){ delete state.marks[k]; }
  else if(state.marks[k] === state.mode){ delete state.marks[k]; }
  else { state.marks[k] = state.mode; }
  // 시작 달의 마지막 3일 안에 '발송 X' 또는 '마지막 발송'을 찍으면 다음 달을 자동으로 이어 붙인다
  const lastDay = new Date(state.year, state.month + 1, 0).getDate();
  const st = state.marks[k];
  if(state.span === 1 && y === state.year && m === state.month && d >= lastDay - 2
     && (st === 'off' || st === 'allcut')){
    setSpan(2, true); return;
  }
  render();
}

function render(){
  const t = THEMES[state.theme];
  const banner = document.getElementById('banner');
  banner.style.setProperty('--b-accent', t.accent);
  banner.style.setProperty('--b-paper', t.paper);
  banner.style.setProperty('--b-accent-text', t.text);

  const ms = monthsInRange();
  if(ms.length === 1){
    document.getElementById('bEn').textContent = MONTH_EN[ms[0].m] + ' ' + ms[0].y + ' · DELIVERY CALENDAR';
    document.getElementById('bMonthNum').textContent = ms[0].m + 1;
    document.getElementById('bMonthUnit').textContent = '월';
  }else{
    const a = ms[0], b = ms[1];
    document.getElementById('bEn').textContent = MONTH_EN[a.m] + ' ' + a.y + ' – ' + MONTH_EN[b.m] + ' ' + b.y + ' · DELIVERY CALENDAR';
    document.getElementById('bMonthNum').textContent = (a.m + 1) + '–' + (b.m + 1);
    document.getElementById('bMonthUnit').textContent = '월';
  }
  document.getElementById('bTitle').textContent = document.getElementById('inpTitle').value || '';
  if(document.getElementById('chkAutoNotice').checked){
    document.getElementById('inpNotice').value = autoNotice();
  }
  document.getElementById('bNotice').textContent = document.getElementById('inpNotice').value || '';

  /* --- 주 선택 체크박스 (범위 전체 연속 주) --- */
  const rweeks = buildRangeWeeks();
  const ron = getRangeWeeksOn(rweeks.length);
  const wl = document.getElementById('weekList');
  wl.innerHTML = '';
  rweeks.forEach((week, i) => {
    const cells = week.filter(c => c);
    const f = cells[0], l = cells[cells.length-1];
    const range = (f.m+1) + '/' + f.d + ' ~ ' + (l.m+1) + '/' + l.d;
    const item = document.createElement('label');
    item.className = 'week-item' + (ron[i] ? ' on' : '');
    const cb = document.createElement('input');
    cb.type = 'checkbox'; cb.checked = ron[i];
    cb.addEventListener('change', () => { ron[i] = cb.checked; render(); });
    item.appendChild(cb);
    const span = document.createElement('span');
    span.textContent = (i+1) + '주차  (' + range + ')';
    item.appendChild(span);
    wl.appendChild(item);
  });

  /* --- 범례: 실제 사용된 표시만 노출 --- */
  const used = new Set(allEvents().map(e => e.v));
  const legend = document.getElementById('bLegend');
  legend.innerHTML = '';
  const order = ['allcut','off','resume'];
  const showTypes = order.filter(x => used.has(x));
  const finalTypes = showTypes.length ? showTypes : order;
  finalTypes.forEach(type => {
    const div = document.createElement('div');
    div.className = 'item';
    div.innerHTML = '<span class="dot ' + type + '"></span> ' + MARK_DEF[type].label;
    legend.appendChild(div);
  });

  /* --- 달력 (범위 전체를 연속으로, 선택된 주만) --- */
  const body = document.getElementById('calBody');
  body.innerHTML = '';
  const firstM = ms[0].m;
  rweeks.forEach((week, i) => {
    if(!ron[i]) return;
    const tr = document.createElement('tr');
    week.forEach((c, dow) => {
      const td = document.createElement('td');
      if(!c){ td.className = 'empty'; tr.appendChild(td); return; }
      if(dow === 0) td.classList.add('sun');
      if(c.m !== firstM) td.classList.add('next-month');
      const st = state.marks[keyOf(c.y, c.m, c.d)];
      if(st) td.classList.add('st-' + st);
      const label = (c.m !== firstM) ? (c.m+1) + '/' + c.d : String(c.d);
      let html = '';
      const rg = rangeOf(c.y, c.m, c.d);
      if(rg){
        td.classList.add('in-range');
        // 이 줄에서 구간의 첫 칸이면 띠지를 그린다 (구간이 이 줄에서 몇 칸 이어지는지 계산)
        const prev = dow > 0 ? week[dow-1] : null;
        const prevIn = prev && rangeOf(prev.y, prev.m, prev.d) === rg;
        if(!prevIn){
          let n = 1;
          for(let q = dow + 1; q < 7; q++){
            const cc = week[q];
            if(cc && rangeOf(cc.y, cc.m, cc.d) === rg) n++; else break;
          }
          const cont = rg.s.getTime() < new Date(c.y, c.m, c.d).getTime();
          html += '<span class="range-pill' + (cont ? ' cont' : '') + '" style="--n:' + n + '">'
                + rg.emoji + ' ' + rg.name + '</span>';
        }
      }
      html += '<span class="num' + (c.m !== firstM ? ' nm' : '') + '">' + label + '</span>';
      if(st){
        html += '<span class="tag ' + st + '">' + MARK_DEF[st].tag
              + (MARK_DEF[st].sub ? '<span class="sub">' + MARK_DEF[st].sub + '</span>' : '')
              + '</span>';
      }
      td.innerHTML = html;
      td.addEventListener('click', (ev) => onDayClick(c.y, c.m, c.d, ev));
      tr.appendChild(td);
    });
    body.appendChild(tr);
  });
  renderRangeList();
  renderHolidayCards();
  autosave();
}

/* --- 내보내기 --- */
async function exportImage(type){
  const banner = document.getElementById('banner');
  const canvas = await html2canvas(banner, {
    scale: 3,
    useCORS: true,
    backgroundColor: type === 'jpg' ? '#ffffff' : null,
  });
  const mime = type === 'jpg' ? 'image/jpeg' : 'image/png';
  const url = canvas.toDataURL(mime, 0.95);
  // 기록용 작은 썸네일
  try{
    const tc = document.createElement('canvas');
    const tw = 180, th = Math.round(canvas.height * tw / canvas.width);
    tc.width = tw; tc.height = th;
    tc.getContext('2d').drawImage(canvas, 0, 0, tw, th);
    addHistory(tc.toDataURL('image/jpeg', 0.6));
  }catch(e){ addHistory(''); }
  const ms = monthsInRange();
  const fname = state.year + '년' + ms.map(x => (x.m+1) + '월').join('_') + '_배송달력.' + type;

  // 결과 이미지를 화면에도 표시 (iframe 등 자동 다운로드가 막힌 환경 대비)
  const img = document.getElementById('resultImg');
  img.src = url;
  document.getElementById('resultWrap').style.display = 'block';

  try{
    const a = document.createElement('a');
    a.href = url; a.download = fname;
    document.body.appendChild(a); a.click(); a.remove();
  }catch(e){ /* 다운로드 차단 시 이미지 우클릭 저장으로 대체 */ }
}
document.getElementById('btnPng').addEventListener('click', () => exportImage('png'));
document.getElementById('btnJpg').addEventListener('click', () => exportImage('jpg'));

(function init(){
  let restored = false;
  try{ const raw = localStorage.getItem(LS_DRAFT); if(raw) restored = restore(JSON.parse(raw)); }catch(e){}
  if(restored && (Object.keys(state.marks).length || state.ranges.length)){
    document.getElementById('restoredNote').style.display = 'block';
  }
  refreshTitle();
  renderHistory();
  render();
})();
</script>
</body>
</html>
"""


def run_banner():
    st.title("🗓️ 배송 달력 배너 생성기")
    st.caption("날짜를 클릭해 휴무·재개·마감일을 표시하고 PNG/JPG로 저장합니다.")

    with st.expander("💡 사용법 / 저장이 안 될 때", expanded=False):
        st.markdown(
            "1. 왼쪽 패널에서 **연·월·테마·문구**를 설정합니다.  \n"
            "2. **표시 모드**(택배 발송 X / 연휴 전 마지막 발송일(13시 주문까지) / 발송 재개 / 지우기)를 "
            "고른 뒤 달력의 날짜를 클릭합니다.  \n"
            "3. **PNG 저장 / JPG 저장** 버튼을 누르면 이미지가 만들어집니다.  \n\n"
            "🔸 브라우저 보안 정책 때문에 앱 안(iframe)에서는 자동 다운로드가 "
            "막힐 수 있습니다. 그럴 때는 버튼 아래에 나타나는 **결과 이미지를 "
            "우클릭 → '이미지를 다른 이름으로 저장'**(모바일은 길게 누르기) 하시면 됩니다.  \n"
            "🔸 아래 버튼으로 HTML 파일을 내려받아 브라우저에서 직접 열면 "
            "자동 다운로드가 항상 정상 동작합니다."
        )
        st.download_button(
            "📥 배너 생성기 HTML 따로 받기",
            BANNER_HTML.encode("utf-8"),
            "배송달력_배너생성기.html",
            "text/html",
        )

    components.html(BANNER_HTML, height=1500, scrolling=True)


# ═════════════════════════════════════════════════════════════
if st.session_state.tool == "ledger":
    run_ledger()
elif st.session_state.tool == "option":
    run_option()
else:
    run_banner()
