"""
dart_disclosures.py — DART 공시 + 대량보유 변동

하루 한번 실행 → 전일 공시를 엑셀 두 시트로 출력:
  1. 대량보유 변동 (shareholding changes)
  2. 주요 공시 (major disclosures)

환경 변수:
    DART_API_KEY                — DART Open API key (https://opendart.fss.or.kr)
    DART_SHAREHOLDING_THRESHOLD — Min |delta %| to show (default: 1.0)

실행:
    export DART_API_KEY="your-key-here"
    python dart_disclosures.py

Public API:
    get_shareholding_df()       → pd.DataFrame
    get_major_disclosures_df()  → pd.DataFrame
"""

from __future__ import annotations

import os
import sys
from datetime import date as _date, timedelta
from typing import Optional

import pandas as pd
import regex as re
import requests
import xml.etree.ElementTree as ET
import OpenDartReader

DART_API_KEY = os.environ.get("DART_API_KEY", "")
DART_SHAREHOLDING_THRESHOLD = float(os.environ.get("DART_SHAREHOLDING_THRESHOLD", "1.0"))

if not DART_API_KEY:
    raise RuntimeError("Set DART_API_KEY environment variable (get one at https://opendart.fss.or.kr)")

dart = OpenDartReader(DART_API_KEY)


# ── XML parser ───────────────────────────────────────────────────────────────

try:
    from lxml import etree as _lxml_etree

    def _parse_xml_root(text: str):
        return _lxml_etree.fromstring(
            text.encode("utf-8"), _lxml_etree.XMLParser(recover=True))
except ImportError:
    def _parse_xml_root(text: str):
        return ET.fromstring(text)


def _parse_dart_xml(xml_text: str) -> tuple[dict, object]:
    cleaned = re.sub(r'&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)', '&amp;', xml_text)
    cleaned = re.sub(r'[\x00-\x08\x0B\x0C\x0E-\x1F]', '', cleaned)
    try:
        root = _parse_xml_root(cleaned)
    except Exception:
        return {}, None

    fields: dict = {}
    for tu in root.iter("TU"):
        key = tu.get("AUNIT")
        if key:
            fields[key] = tu.get("AUNITVALUE") or (tu.text or "").strip()
    for te in root.iter("TE"):
        key = te.get("ACODE")
        if key:
            fields[key] = (te.text or "").strip()
    for ex in root.iter("EXTRACTION"):
        key = ex.get("ACODE")
        if key:
            fields[key] = (ex.text or "").strip()
    return fields, root


def _extract_text(fields: dict, root) -> str:
    """XML에서 텍스트 요약 추출 (LLM 없이)."""
    parts = [
        v for v in fields.values()
        if v and len(v) > 8 and not re.fullmatch(r'[\d\s\-/.,]+', v)
        and not v.startswith(".xforms") and not v.startswith("{")
    ]
    if parts:
        return " | ".join(dict.fromkeys(parts))
    if root is None:
        return ""
    seen, out = set(), []
    for elem in root.iter():
        if not isinstance(elem.tag, str) or elem.tag.upper() in ("STYLE", "SCRIPT"):
            continue
        text = "".join(elem.itertext()).strip()
        if (text and len(text) > 8
                and not re.fullmatch(r'[\d\s\-/.,]+', text)
                and not text.startswith(".xforms")
                and not text.startswith("{")
                and text not in seen):
            seen.add(text)
            out.append(text)
    return " | ".join(out[:20])


# ── DART viewer fallback ─────────────────────────────────────────────────────

_VIEWER_MAIN = "https://dart.fss.or.kr/dsaf001/main.do"
_VIEWER_REPORT = "https://dart.fss.or.kr/report/viewer.do"
_DCM_RE = re.compile(r'viewDoc\(\s*"(\d+)"\s*,\s*"(\d+)"')


def _scrape_viewer(rcept_no: str) -> str:
    """dart.document()가 빈 결과일 때 웹 뷰어에서 본문 텍스트 스크래핑."""
    try:
        main = requests.get(_VIEWER_MAIN, params={"rcpNo": rcept_no}, timeout=15)
        m = _DCM_RE.search(main.text)
        if not m:
            return ""
        inner = requests.get(
            _VIEWER_REPORT,
            params={"rcpNo": rcept_no, "dcmNo": m.group(2),
                    "eleId": "0", "offset": "0", "length": "0", "dtd": "HTML"},
            timeout=15,
        )
        html = re.sub(r'<(style|script)[^>]*>.*?</\1>', ' ', inner.text,
                       flags=re.DOTALL | re.IGNORECASE)
        return re.sub(r'\s+', ' ', re.sub(r'<[^>]+>', ' ', html)).strip()
    except Exception:
        return ""


# ── Helpers ──────────────────────────────────────────────────────────────────

def _prev_business_day() -> str:
    """전 영업일 YYYYMMDD."""
    today = _date.today()
    wd = today.weekday()
    offset = 3 if wd == 0 else (2 if wd == 6 else 1)
    return (today - timedelta(days=offset)).strftime("%Y%m%d")


def _fetch_list(date_str: str | None = None) -> pd.DataFrame:
    """DART 공시 목록 가져오기. date_str이 None이면 전 영업일."""
    d = date_str or _prev_business_day()
    df = dart.list(start=d, end=d)
    return df if (df is not None and not df.empty) else pd.DataFrame()


def _clean_corp_name(name: str) -> str:
    for pat in [r",?\s*Inc\.?$", r",?\s*Corp\.?$", r",?\s*Ltd\.?$",
                r",?\s*Co\.,?\s*Ltd\.?$", r",?\s*Co\.$",
                r"\s*주식회사$", r"^주식회사\s*"]:
        name = re.sub(pat, "", name, flags=re.IGNORECASE).strip()
    return name.strip(" ,.")


def _corp_eng_name(corp_code: str) -> str:
    try:
        info = dart.company(corp_code)
        return (info.get("corp_name_eng") or info.get("corp_name") or "").strip()
    except Exception:
        return ""


_FILER_ENG_CACHE: dict[str, str] | None = None


def _filer_eng_name(filer_name: str) -> str:
    """보고자(filer) 한글명으로 DART 법인 영문명 조회. 개인이면 빈 문자열."""
    global _FILER_ENG_CACHE
    if _FILER_ENG_CACHE is None:
        try:
            cc = dart.corp_codes
            _FILER_ENG_CACHE = dict(zip(cc["corp_name"], cc["corp_eng_name"].fillna("")))
        except Exception:
            _FILER_ENG_CACHE = {}
    return _clean_corp_name(_FILER_ENG_CACHE.get(filer_name, ""))


# ── 1. 대량보유 변동 ─────────────────────────────────────────────────────────

def get_shareholding_df(date_str: str | None = None) -> pd.DataFrame:
    """전일 대량보유 변동 공시를 DataFrame으로 반환.

    Columns: 회사명, 종목코드, 보고자, 보고자(영문), 국적, 외국인,
             변동전(주), 변동후(주), 변동수(주),
             변동전(%), 변동후(%), 변동폭(%p), 직전보고일
    """
    df = _fetch_list(date_str)
    if df.empty:
        return pd.DataFrame()

    report_nm = df["report_nm"].fillna("")
    mask = (
        report_nm.str.contains("대량보유")
        & ~report_nm.str.contains("기재정정")
        & df["corp_cls"].isin(["Y", "K"])
    )
    filings = df[mask].reset_index(drop=True)
    if filings.empty:
        return pd.DataFrame()

    records = []
    for _, row in filings.iterrows():
        corp_name = _corp_eng_name(row["corp_code"]) or row["corp_name"]
        filer_eng = _filer_eng_name(row["flr_nm"])
        before, after, change, prev_date = None, None, None, None
        before_cnt, after_cnt, change_cnt = None, None, None
        nationality = ""

        try:
            xml_text = dart.document(row["rcept_no"])
            if xml_text:
                fields, _ = _parse_dart_xml(xml_text)
                # 비중(%)
                rb = fields.get("SUM_BMT_RT")
                ra = fields.get("SUM_TMT_RT")
                before = 0.0 if rb == "-" else float(rb) if rb not in (None, "") else None
                after = 0.0 if ra == "-" else float(ra) if ra not in (None, "") else None
                if before is not None and after is not None:
                    change = round(after - before, 4)
                # 주식수
                bc = fields.get("SUM_BMT_CNT")
                ac = fields.get("SUM_TMT_CNT")
                _strip = lambda v: int(str(v).replace(",", "")) if v not in (None, "", "-") else None
                before_cnt = _strip(bc)
                after_cnt = _strip(ac)
                if before_cnt is not None and after_cnt is not None:
                    change_cnt = after_cnt - before_cnt
                # 직전보고일
                raw_pd = str(fields.get("BFR_RPT_DT") or "").strip()
                if raw_pd and raw_pd != "-" and len(raw_pd) == 8 and raw_pd.isdigit():
                    prev_date = f"{raw_pd[:4]}-{raw_pd[4:6]}-{raw_pd[6:]}"
                # 보고자 국적
                nt = fields.get("IFR_NT", "")
                if nt and nt != "-":
                    nationality = nt
        except Exception:
            pass

        records.append({
            "회사명": _clean_corp_name(corp_name),
            "보고자(영문)": filer_eng,
            "종목코드": row["stock_code"],
            "보고자": row["flr_nm"],
            "국적": nationality,
            "외국인": nationality not in ("", "대한민국"),
            "변동전(주)": before_cnt,
            "변동후(주)": after_cnt,
            "변동수(주)": change_cnt,
            "변동전(%)": before,
            "변동후(%)": after,
            "변동폭(%p)": change,
            "직전보고일": prev_date,
        })

    result = pd.DataFrame(records)
    result = result[result["변동폭(%p)"].notna()
                    & (result["변동폭(%p)"].abs() > DART_SHAREHOLDING_THRESHOLD)]

    return result.reset_index(drop=True)


# ── 2. 주요 공시 ─────────────────────────────────────────────────────────────

def get_major_disclosures_df(date_str: str | None = None) -> pd.DataFrame:
    """전일 주요 공시(투자판단/기업가치/단일판매)를 DataFrame으로 반환.

    Columns: 회사명, 종목코드, 공시유형, 요약
    """
    df = _fetch_list(date_str)
    if df.empty:
        return pd.DataFrame()

    report_nm = df["report_nm"].fillna("")
    mask = (
        (report_nm.str.contains("투자판단")
         | report_nm.str.contains("기업가치")
         | report_nm.str.contains("단일판매"))
        & ~report_nm.str.contains("기재정정")
        & ~report_nm.str.contains("자회사")
        & ~report_nm.str.contains("투자설명서")
        & df["corp_cls"].isin(["Y", "K"])
    )
    filings = df[mask].reset_index(drop=True)
    if filings.empty:
        return pd.DataFrame()

    records = []
    for _, row in filings.iterrows():
        corp_name = _corp_eng_name(row["corp_code"]) or row["corp_name"]
        summary = ""
        try:
            xml_text = dart.document(row["rcept_no"])
            if xml_text:
                fields, root = _parse_dart_xml(xml_text)
                summary = _extract_text(fields, root)
        except Exception:
            pass
        if not summary:
            summary = _scrape_viewer(row["rcept_no"])

        records.append({
            "회사명": _clean_corp_name(corp_name),
            "종목코드": row.get("stock_code", ""),
            "공시유형": row["report_nm"],
            "요약": (summary or "")[:500],
        })

    return pd.DataFrame(records)


# ── CLI ──────────────────────────────────────────────────────────────────────

def _cli_main() -> None:
    from pathlib import Path

    date_str = None
    shr = get_shareholding_df(date_str)
    maj = get_major_disclosures_df(date_str)

    if shr.empty and maj.empty:
        print("[dart] No disclosures found.")
        sys.exit(0)

    out = Path.cwd() / f"dart_{_date.today().isoformat()}.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        if not shr.empty:
            shr.to_excel(w, sheet_name="대량보유변동", index=False, freeze_panes=(1, 0))
        if not maj.empty:
            maj.to_excel(w, sheet_name="주요공시", index=False, freeze_panes=(1, 0))

    parts = []
    if not shr.empty:
        parts.append(f"대량보유 {len(shr)}건")
    if not maj.empty:
        parts.append(f"주요공시 {len(maj)}건")
    print(f"[dart] {', '.join(parts)} → {out}")


if __name__ == "__main__":
    _cli_main()
