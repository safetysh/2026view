#!/usr/bin/python3
"""2026년 안전일터 조성지원 사업(건설업) 전국 7개 광역권 · 31개 기관 실적 집계 및 자동화 보고서 생성기.

7개 권역 ERP 엑셀 파일을 동적 헤더 매핑으로 파싱·검증하여 다음 산출물을 생성합니다:
  1. reports/전국_7개권역_2026년_사업실적_통합.xlsx (수식 연동 5개 시트)
  2. data/national_2026.json (웹 대시보드용 구조화 JSON)
  3. data/national_2026.js   (file:// 로컬 단독 실행 호환 JS 래퍼)

실행 예시:
  /usr/bin/python3 scripts/build_report.py
  /usr/bin/python3 scripts/build_report.py --input-dir ./raw_data --privacy mask
"""

from __future__ import annotations

import argparse
import datetime
import glob
import json
import os
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# =============================================================================
# 1. 2026년 전국 7개 광역권 · 31개 기관 목표물량 기준 (단위: 억원 -> 원)
# =============================================================================
REGIONS_SPEC: list[dict[str, Any]] = [
    {
        "region": "서울광역본부",
        "short": "서울권역",
        "cap_rate": 120,
        "orgs": [
            ("서울광역본부", 36.60, 2.00),
            ("강원지역본부", 11.60, 2.00),
            ("서울남부지사", 21.30, 1.00),
            ("서울동부지사", 28.70, 1.20),
            ("강원동부지사", 10.40, 1.50),
        ],
    },
    {
        "region": "부산광역본부",
        "short": "부산권역",
        "cap_rate": 120,
        "orgs": [
            ("부산광역본부", 15.27, 3.20),
            ("울산지역본부", 15.10, 4.10),
            ("경남지역본부", 17.60, 3.80),
            ("경남동부지사", 11.50, 3.40),
        ],
    },
    {
        "region": "광주광역본부",
        "short": "광주권역",
        "cap_rate": 120,
        "orgs": [
            ("광주광역본부", 21.70, 2.80),
            ("전북지역본부", 8.00, 2.50),
            ("전남지역본부", 6.20, 2.20),
            ("제주지역본부", 6.00, 2.50),
            ("전북서부지사", 7.60, 2.60),
            ("전남동부지사", 13.00, 3.10),
        ],
    },
    {
        "region": "대구광역본부",
        "short": "대구권역",
        "cap_rate": 120,
        "orgs": [
            ("대구광역본부", 24.20, 2.90),
            ("경북지역본부", 14.30, 3.80),
            ("대구서부지사", 9.20, 2.80),
            ("경북동부지사", 18.30, 2.70),
        ],
    },
    {
        "region": "인천광역본부",
        "short": "인천권역",
        "cap_rate": 120,
        "orgs": [
            ("인천광역본부", 28.50, 2.70),
            ("경기북부지사", 19.40, 3.40),
            ("고양파주지사", 12.80, 3.20),
            ("경기중부지사", 11.30, 2.40),
        ],
    },
    {
        "region": "대전세종광역본부",
        "short": "대전세종권역",
        "cap_rate": 120,
        "orgs": [
            ("대전세종광역본부", 27.70, 3.50),
            ("충북지역본부", 19.80, 3.40),
            ("충남지역본부", 22.00, 5.20),
            ("충북북부지사", 6.60, 2.60),
        ],
    },
    {
        "region": "경기광역본부",
        "short": "경기권역",
        "cap_rate": 120,
        "orgs": [
            ("경기광역본부", 27.50, 5.60),
            ("경기서부지사", 20.10, 3.90),
            ("경기동부지사", 24.00, 4.40),
            ("경기남부지사", 18.40, 4.60),
        ],
    },
]

EOK = 100_000_000

ORG_INFO: dict[str, dict[str, Any]] = {}
REGION_ORDER: list[str] = []
ORG_ORDER: list[str] = []

for r_spec in REGIONS_SPEC:
    r_name = r_spec["region"]
    REGION_ORDER.append(r_name)
    for org_name, b_eok, ig_eok in r_spec["orgs"]:
        b_won = int(round(b_eok * EOK))
        ig_won = int(round(ig_eok * EOK))
        ORG_INFO[org_name] = {
            "order": len(ORG_ORDER) + 1,
            "region": r_name,
            "region_short": r_spec["short"],
            "cap_rate": r_spec["cap_rate"],
            "target": {
                "B": b_won,
                "IG": ig_won,
                "ALL": b_won + ig_won,
            },
        }
        ORG_ORDER.append(org_name)

BIZ_META = {
    "ALL": {
        "key": "ALL",
        "label": "안전일터 조성지원 사업(건설업) 합계",
        "short": "통합 합계",
    },
    "B": {
        "key": "B",
        "label": "건설업 산재예방 안전시설 지원 사업",
        "short": "산재예방 안전시설(B)",
    },
    "IG": {
        "key": "IG",
        "label": "소규모 특화 안전일터 조성지원(떨어짐)",
        "short": "소규모 특화(I+G)",
    },
}

# 2026년 지급금액 수동 고정 보정 테이블 (ERP 원천 오지급·금액 오류 보정용)
# 엑셀을 최신본으로 재업로드해도 아래 재정지원번호의 2026년 지급금액은 항상 고정값으로 집계됩니다.
PAYMENT_2026_OVERRIDES: dict[str, dict[str, Any]] = {
    "2521B0007": {
        "org": "인천광역본부",
        "payment_2026": 5_824_000,
        "default_month": 1,
        "note": "인천광역본부 2521B0007 ERP 금액 오류 보정 (2026년 지급금액 5,824,000원 고정)",
    },
}

BASELINE_2026_11_30 = {
    "total_rows": 29155,
    "excluded_rows": 1670,
    "target": 62_967_000_000,
    "decision": 74_197_819_000,
    "payment": 48_704_886_299,
    "carryover": 14_068_354_000,
    "prepay_2026_amt": 669_522_000,
    "prepay_2026_cnt": 58,
    "special_500_cnt": 39,
}


# =============================================================================
# 2. 파싱 및 마스킹 유틸리티
# =============================================================================
def to_int(v: Any) -> int:
    if v is None or v == "":
        return 0
    if isinstance(v, (int, float)):
        return int(round(v))
    s = str(v).replace(",", "").strip()
    if not s:
        return 0
    return int(round(float(s)))


def parse_date(v: Any) -> datetime.date | None:
    if v is None or v == "":
        return None
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    s = str(v).strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d", "%Y%m%d"):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            pass
    try:
        return datetime.datetime.fromisoformat(s[:10]).date()
    except ValueError:
        return None


def fmt_date(d: datetime.date | None) -> str | None:
    return d.isoformat() if d is not None else None


CORP_PREFIX_RE = re.compile(
    r"^(\(주\)|㈜|주식회사\s*|\(유\)|유한회사\s*|\(합\)|합자회사\s*|\(사\)|\(재\)|농업회사법인\s*|영농조합법인\s*)"
)


def mask_company_name(name: str, mode: str = "mask") -> str:
    """공개 리포지토리용 사업장명 마스킹 처리.

    - mode == 'full': 원문 그대로 반환
    - mode == 'aggregate': 비공개 표기
    - mode == 'mask': 법인 접두어 보존 + 핵심 상호 앞 2글자 노출 후 '***' (예: '(주)마디***')
    """
    cleaned = (name or "").strip()
    if not cleaned:
        return "-"
    if mode == "full":
        return cleaned
    if mode == "aggregate":
        return "(비공개)"

    # '/' 뒤 현장·지점·주소 부가정보 제거
    base = cleaned.split("/")[0].strip()
    prefix = ""
    m = CORP_PREFIX_RE.match(base)
    if m:
        prefix = m.group(1).strip()
        core = base[m.end() :].strip()
    else:
        core = base

    # 후미 법인 표기 제거 후 핵심 상호만 마스킹
    core = re.sub(r"(\(주\)|㈜|주식회사|\(유\)|유한회사)$", "", core).strip()
    if not core:
        core = base
        prefix = ""

    if len(core) >= 3:
        masked_core = core[:2] + "***"
    elif len(core) == 2:
        masked_core = core[0] + "**"
    else:
        masked_core = "*"

    return f"{prefix}{masked_core}"


EXCEL_FORMULA_TRIGGER_CHARS = ("=", "+", "-", "@")
EXCEL_FORMULA_CONTROL_CHARS = ("\t", "\r", "\n")


def sanitize_excel_text(value: Any) -> Any:
    """원천 문자열의 Excel 수식 인젝션(Formula Injection) 방어.

    - 의도된 집계 수식(=SUM, =IF 등)이 아닌 원천 데이터 텍스트 셀에만 적용합니다.
    - '=', '+', '-', '@' 또는 제어문자(\\t, \\r, \\n)로 시작하는 문자열(선행 공백 포함)에
      작은따옴표(')를 붙여 일반 텍스트로 강제 처리합니다.
    - 단일 하이픈('-') 빈값 표기는 그대로 유지합니다.
    """
    if not isinstance(value, str) or not value or value == "-":
        return value
    stripped = value.lstrip(" \t\r\n")
    if value[0] in EXCEL_FORMULA_CONTROL_CHARS or (
        stripped and stripped[0] in EXCEL_FORMULA_TRIGGER_CHARS
    ):
        return "'" + value
    return value


REGION_FILE_RE = re.compile(
    r"^(경기|광주|대구|대전(?:세종)?|부산|서울|인천)권역.*\.xlsx$",
    re.IGNORECASE,
)
CANONICAL_REGION_KEYS = ("경기", "광주", "대구", "대전", "부산", "서울", "인천")


def _extract_region_key(filename: str) -> str | None:
    if filename.startswith("~$"):
        return None
    m = REGION_FILE_RE.match(filename)
    if not m:
        return None
    key = m.group(1)
    return "대전" if key.startswith("대전") else key


MAX_XLSX_FILE_BYTES = 50 * 1024 * 1024  # 50MB
MAX_XLSX_UNCOMPRESSED_BYTES = 250 * 1024 * 1024  # 250MB


def validate_xlsx_file(fp: Path) -> None:
    """XLSX 입력 파일 크기 및 압축 해제 총량(Zip Bomb) 사전 검증 (SEC-09)."""
    resolved = fp.resolve()
    if not resolved.is_file():
        raise FileNotFoundError(f"엑셀 파일이 존재하지 않습니다: {resolved}")
    file_size = resolved.stat().st_size
    if file_size > MAX_XLSX_FILE_BYTES:
        raise ValueError(
            f"엑셀 파일 크기 상한({MAX_XLSX_FILE_BYTES // (1024 * 1024)}MB) 초과: "
            f"{resolved.name} ({file_size:,} bytes)"
        )
    if not zipfile.is_zipfile(resolved):
        raise ValueError(f"유효한 XLSX(ZIP) 형식이 아닙니다: {resolved.name}")
    with zipfile.ZipFile(resolved, "r") as zf:
        total_uncompressed = sum(info.file_size for info in zf.infolist())
    if total_uncompressed > MAX_XLSX_UNCOMPRESSED_BYTES:
        raise ValueError(
            f"엑셀 내부 압축해제 크기 상한({MAX_XLSX_UNCOMPRESSED_BYTES // (1024 * 1024)}MB) 초과: "
            f"{resolved.name} ({total_uncompressed:,} bytes)"
        )


def serialize_js_json(json_text: str) -> str:
    """JS 래퍼(data/national_2026.js) 출력용 특수문자 안전 이스케이프 (SEC-10)."""
    return (
        json_text.replace("<", "\\u003c")
        .replace(">", "\\u003e")
        .replace("&", "\\u0026")
        .replace("\u2028", "\\u2028")
        .replace("\u2029", "\\u2029")
    )


def discover_input_files(input_dir: str | None) -> list[Path]:
    """7개 권역 엑셀 파일(*권역*.xlsx) 자동 탐색 (권역별 최신 파일 우선 선택)."""
    best_found: dict[str, Path] = {}
    search_dirs: list[Path] = []
    if input_dir:
        candidate = Path(input_dir).expanduser().resolve()
        if not candidate.is_dir():
            raise NotADirectoryError(f"--input-dir 경로가 유효한 디렉터리가 아닙니다: {candidate}")
        search_dirs.append(candidate)
    else:
        repo_root = Path(__file__).resolve().parent.parent
        env_input_dir = os.environ.get("REPORT_INPUT_DIR", "").strip()
        if env_input_dir:
            search_dirs.append(Path(env_input_dir).expanduser().resolve())
        home_dir = Path.home()
        search_dirs.extend(
            [
                home_dir / "upload",
                repo_root / "raw_data",
                repo_root,
                home_dir,
            ]
        )

    seen_dirs: set[Path] = set()
    for raw_d in search_dirs:
        d = raw_d.resolve()
        if d in seen_dirs or not d.is_dir():
            continue
        seen_dirs.add(d)
        escaped_base = glob.escape(str(d))
        raw_paths: list[Path] = []
        for pattern in ("*권역*.xlsx", "*/*권역*.xlsx"):
            raw_paths.extend(Path(p) for p in glob.glob(os.path.join(escaped_base, pattern)))

        by_region: dict[str, list[Path]] = {}
        for p in raw_paths:
            if not p.is_file():
                continue
            rkey = _extract_region_key(p.name)
            if rkey is None:
                continue
            by_region.setdefault(rkey, []).append(p)

        latest_per_region: dict[str, Path] = {
            rkey: max(paths, key=lambda x: (x.stat().st_mtime, x.name))
            for rkey, paths in by_region.items()
        }
        if len(latest_per_region) == 7:
            return [latest_per_region[k] for k in CANONICAL_REGION_KEYS]
        if len(latest_per_region) > len(best_found):
            best_found = latest_per_region

    if len(best_found) != 7:
        missing = [k for k in CANONICAL_REGION_KEYS if k not in best_found]
        raise FileNotFoundError(
            f"7개 권역 엑셀 파일(*권역*.xlsx)을 모두 찾지 못했습니다. "
            f"발견: {[p.name for p in best_found.values()]}, 누락 권역: {missing} "
            f"(탐색 경로 수: {len(seen_dirs)})"
        )
    return [best_found[k] for k in CANONICAL_REGION_KEYS]


# =============================================================================
# 3. 데이터 파싱 및 집계 (규칙 100% 준수)
# =============================================================================
def empty_bucket() -> dict[str, int]:
    return {
        "carryover": 0,
        "carryover_count": 0,
        "new_decision": 0,
        "new_decision_count": 0,
        "payment": 0,
        "payment_count": 0,
    }


def parse_and_aggregate(files: list[Path], privacy_mode: str) -> dict[str, Any]:
    total_rows = 0
    excluded_cancel_all = 0
    excluded_rejected = 0
    pending_past_count = 0
    region_mismatch_count = 0
    biz_cross_counts: Counter[tuple[str, str]] = Counter()
    max_dates: dict[str, datetime.date | None] = {
        "접수일": None,
        "결정일": None,
        "교부일": None,
        "선지급일": None,
    }

    # 기관별 × 사업구분('B', 'IG') 실적
    org_buckets: dict[str, dict[str, dict[str, int]]] = {
        org: {"B": empty_bucket(), "IG": empty_bucket()} for org in ORG_ORDER
    }

    # 월별 2026 실적: by_region[region][biz][month(1..12)]
    monthly_region: dict[str, dict[str, dict[int, dict[str, int]]]] = {
        r: {
            biz: {
                m: {
                    "new_decision": 0,
                    "new_decision_count": 0,
                    "payment": 0,
                    "payment_count": 0,
                }
                for m in range(1, 13)
            }
            for biz in ("B", "IG")
        }
        for r in REGION_ORDER
    }

    # 소규모 특화(I/G) 세부 집계 (전국 + 광역권별)
    ig_subtypes: dict[str, dict[str, int]] = {
        "I": {"decision": 0, "payment": 0, "decision_count": 0, "payment_count": 0, "carryover": 0},
        "G": {"decision": 0, "payment": 0, "decision_count": 0, "payment_count": 0, "carryover": 0},
    }
    ig_subtypes_by_region: dict[str, dict[str, dict[str, int]]] = {
        r: {
            "I": {"decision": 0, "payment": 0, "decision_count": 0, "payment_count": 0, "carryover": 0},
            "G": {"decision": 0, "payment": 0, "decision_count": 0, "payment_count": 0, "carryover": 0},
        }
        for r in REGION_ORDER
    }

    special_reductions: list[dict[str, Any]] = []
    prepay_monitoring: list[dict[str, Any]] = []
    pending_2026: list[dict[str, Any]] = []
    payment_overrides_applied: list[dict[str, Any]] = []

    required_headers = [
        "권역",
        "기관명",
        "재정지원번호",
        "사업장명",
        "접수일",
        "보조신청금액",
        "보완요청일",
        "보완제출일",
        "투자계획확인일",
        "확인자판단금액",
        "결정일",
        "심사위원회결과",
        "보조결정금액",
        "완료(설치)확인일",
        "보조확정금액",
        "교부일",
        "교부금액",
        "선지급일",
        "선지급금액",
        "환수일",
        "환수금액",
        "교부금액계",
        "환수사유",
        "취소범위",
        "반려일",
        "클린사업참여구분",
    ]

    def _open_xlsx_rows(fp: Path):
        validate_xlsx_file(fp)
        wb = openpyxl.load_workbook(fp, read_only=True, data_only=True)
        try:
            ws = wb.active
            if ws is None:
                raise ValueError(f"{fp.name} 활성 워크시트가 존재하지 않습니다.")
            raw_iter = ws.iter_rows(values_only=True)
            raw_headers = next(raw_iter, None)
            if raw_headers is None:
                raise ValueError(f"{fp.name} 시트가 비어 있어 1행 헤더를 읽을 수 없습니다.")
            headers = [str(h).strip() if h is not None else "" for h in raw_headers]

            # 1행 헤더명 동적 매핑 (컬럼 위치 하드코딩 금지)
            hmap_local: dict[str, int] = {}
            for idx, h in enumerate(headers):
                if h and h not in hmap_local:
                    hmap_local[h] = idx

            missing = [h for h in required_headers if h not in hmap_local]
            if missing:
                raise KeyError(f"{fp.name} 필수 헤더 누락: {missing}")
        except BaseException:
            wb.close()
            raise

        def _rows_with_close():
            try:
                yield from raw_iter
            finally:
                wb.close()

        return hmap_local, _rows_with_close()

    for fp in files:
        hmap, rows_iter = _open_xlsx_rows(fp)

        def get(row: tuple[Any, ...], col: str) -> Any:
            idx = hmap[col]
            return row[idx] if idx < len(row) else None

        for row in rows_iter:
            if row is None or all(v is None or str(v).strip() == "" for v in row):
                continue
            total_rows += 1

            # 1) 제외 대상 필터링
            cancel_scope = str(get(row, "취소범위") or "").strip()
            review_result = str(get(row, "심사위원회결과") or "").strip()
            reject_dt = parse_date(get(row, "반려일"))

            if cancel_scope == "전체":
                excluded_cancel_all += 1
                continue
            if review_result == "반려" or reject_dt is not None:
                excluded_rejected += 1
                continue

            # 2) 기관명·광역권·사업구분 매핑
            org = str(get(row, "기관명") or "").strip()
            if org not in ORG_INFO:
                raise ValueError(f"미등록 기관명 발견: {org!r} (파일: {fp.name})")
            region = ORG_INFO[org]["region"]
            reg_col = str(get(row, "권역") or "").strip()
            if reg_col and reg_col != region:
                region_mismatch_count += 1

            support_no = str(get(row, "재정지원번호") or "").strip()
            if len(support_no) < 5:
                raise ValueError(f"비정상 재정지원번호: {support_no!r} (파일: {fp.name})")
            code5 = support_no[4]
            clean_type = str(get(row, "클린사업참여구분") or "").strip()
            biz_cross_counts[(code5, clean_type)] += 1

            if code5 == "B":
                biz = "B"
                if "산재예방 안전시설" not in clean_type:
                    raise ValueError(f"사업구분 불일치: {support_no} vs {clean_type}")
            elif code5 in ("I", "G"):
                biz = "IG"
                if "소규모 특화" not in clean_type:
                    raise ValueError(f"사업구분 불일치: {support_no} vs {clean_type}")
            else:
                raise ValueError(f"알 수 없는 재정지원번호 5번째 코드: {support_no} ({code5})")

            # 3) 날짜/금액 파싱
            rcv_dt = parse_date(get(row, "접수일"))
            dec_dt = parse_date(get(row, "결정일"))
            conf_dt = parse_date(get(row, "완료(설치)확인일"))
            pay_dt = parse_date(get(row, "교부일"))
            pre_dt = parse_date(get(row, "선지급일"))
            rec_dt = parse_date(get(row, "환수일"))

            for k, d in (
                ("접수일", rcv_dt),
                ("결정일", dec_dt),
                ("교부일", pay_dt),
                ("선지급일", pre_dt),
            ):
                if d is not None and (max_dates[k] is None or d > max_dates[k]):
                    max_dates[k] = d

            dec_amt = to_int(get(row, "보조결정금액"))
            conf_amt = to_int(get(row, "보조확정금액"))
            pay_amt = to_int(get(row, "교부금액"))
            pre_amt = to_int(get(row, "선지급금액"))
            rec_amt = to_int(get(row, "환수금액"))
            net_pay = to_int(get(row, "교부금액계"))
            req_amt = to_int(get(row, "보조신청금액"))
            company_raw = str(get(row, "사업장명") or "").strip()
            company_masked = mask_company_name(company_raw, privacy_mode)

            # 4) 미결정 건 처리
            if dec_dt is None:
                if rcv_dt is not None and rcv_dt.year == 2026:
                    pending_2026.append(
                        {
                            "support_no": support_no,
                            "region": region,
                            "region_short": ORG_INFO[org]["region_short"],
                            "org": org,
                            "biz": biz,
                            "biz_code": code5,
                            "biz_name": BIZ_META[biz]["label"],
                            "company": company_masked,
                            "receipt_date": fmt_date(rcv_dt),
                            "request_amt": req_amt,
                            "supplement_req_date": fmt_date(parse_date(get(row, "보완요청일"))),
                            "supplement_sub_date": fmt_date(parse_date(get(row, "보완제출일"))),
                            "plan_check_date": fmt_date(parse_date(get(row, "투자계획확인일"))),
                            "reviewer_amt": to_int(get(row, "확인자판단금액")),
                            "review_result": review_result,
                        }
                    )
                else:
                    pending_past_count += 1
                continue

            bucket = org_buckets[org][biz]

            # 5) 이월금액 및 2026 신규 결정금액 집계 (이월금액은 보조결정금액 전액)
            is_carryover = False
            if dec_dt.year <= 2025:
                cond_unpaid = net_pay == 0 and pay_dt is None and pre_dt is None
                cond_paid_2026 = (pay_dt is not None and pay_dt.year >= 2026) or (
                    pre_dt is not None and pre_dt.year >= 2026
                )
                cond_prev_prepay_open = (
                    pre_dt is not None
                    and pre_dt.year <= 2025
                    and pay_dt is None
                    and (conf_amt == 0 or conf_amt > net_pay)
                )
                if cond_unpaid or cond_paid_2026 or cond_prev_prepay_open:
                    is_carryover = True
                    bucket["carryover"] += dec_amt
                    bucket["carryover_count"] += 1
                    if code5 in ("I", "G"):
                        for sub_target in (ig_subtypes[code5], ig_subtypes_by_region[region][code5]):
                            sub_target["carryover"] += dec_amt
                            sub_target["decision"] += dec_amt
                            sub_target["decision_count"] += 1
            elif dec_dt.year == 2026:
                bucket["new_decision"] += dec_amt
                bucket["new_decision_count"] += 1
                m_slot = monthly_region[region][biz][dec_dt.month]
                m_slot["new_decision"] += dec_amt
                m_slot["new_decision_count"] += 1
                if code5 in ("I", "G"):
                    for sub_target in (ig_subtypes[code5], ig_subtypes_by_region[region][code5]):
                        sub_target["decision"] += dec_amt
                        sub_target["decision_count"] += 1

            # 6) 2026 지급금액 집계 (전기 선지급 중복 합산 절대 금지)
            has_prev_prepay = pre_dt is not None and pre_dt.year <= 2025
            rec_2026 = rec_amt if (rec_dt is not None and rec_dt.year == 2026) else 0
            pay_2026 = 0
            pay_events: list[tuple[int, int]] = []

            if pay_dt is not None and pay_dt.year == 2026:
                pay_2026 = net_pay if not has_prev_prepay else (pay_amt - rec_2026)
                if (
                    not has_prev_prepay
                    and pre_dt is not None
                    and pre_dt.year == 2026
                    and pre_dt.month != pay_dt.month
                    and pre_amt > 0
                ):
                    pay_events.append((pre_dt.month, pre_amt))
                    pay_events.append((pay_dt.month, pay_2026 - pre_amt))
                else:
                    pay_events.append((pay_dt.month, pay_2026))
            elif pre_dt is not None and pre_dt.year == 2026:
                pay_2026 = pre_amt - rec_2026
                pay_events.append((pre_dt.month, pay_2026))

            override = PAYMENT_2026_OVERRIDES.get(support_no)
            if override is not None:
                raw_pay_2026 = pay_2026
                pay_2026 = int(override["payment_2026"])
                ov_month = (
                    pay_dt.month
                    if (pay_dt is not None and pay_dt.year == 2026)
                    else (
                        pre_dt.month
                        if (pre_dt is not None and pre_dt.year == 2026)
                        else int(override.get("default_month", 1))
                    )
                )
                pay_events = [(ov_month, pay_2026)]
                payment_overrides_applied.append(
                    {
                        "support_no": support_no,
                        "org": org,
                        "raw_payment_2026": raw_pay_2026,
                        "fixed_payment_2026": pay_2026,
                        "month": f"2026-{ov_month:02d}",
                        "note": override["note"],
                    }
                )

            if pay_events:
                bucket["payment"] += pay_2026
                if pay_2026 != 0:
                    bucket["payment_count"] += 1
                for ev_month, ev_amt in pay_events:
                    m_slot = monthly_region[region][biz][ev_month]
                    m_slot["payment"] += ev_amt
                    if ev_amt != 0:
                        m_slot["payment_count"] += 1
                if code5 in ("I", "G"):
                    for sub_target in (ig_subtypes[code5], ig_subtypes_by_region[region][code5]):
                        sub_target["payment"] += pay_2026
                        if pay_2026 != 0:
                            sub_target["payment_count"] += 1

            # 7) 2026 선지급 후 잔금 미교부 모니터링
            if pre_dt is not None and pre_dt.year == 2026 and pay_dt is None:
                prepay_rate = round((pre_amt / dec_amt) * 100, 1) if dec_amt > 0 else 0.0
                expected_balance = (conf_amt - pre_amt) if conf_amt > 0 else (dec_amt - pre_amt)
                status = "완료확인(잔금대기)" if conf_dt is not None or conf_amt > 0 else "투자진행중"
                prepay_monitoring.append(
                    {
                        "support_no": support_no,
                        "region": region,
                        "region_short": ORG_INFO[org]["region_short"],
                        "org": org,
                        "biz": biz,
                        "biz_code": code5,
                        "biz_name": BIZ_META[biz]["label"],
                        "company": company_masked,
                        "decision_date": fmt_date(dec_dt),
                        "prepay_date": fmt_date(pre_dt),
                        "confirm_date": fmt_date(conf_dt),
                        "decision_amt": dec_amt,
                        "prepay_amt": pre_amt,
                        "prepay_rate": prepay_rate,
                        "confirm_amt": conf_amt,
                        "expected_balance": expected_balance,
                        "status": status,
                    }
                )

            # 8) 특이사업장: 2026년 관련 건 중 현장확인 감액 500만원 이상
            reduction_amt = dec_amt - conf_amt
            if conf_amt > 0 and reduction_amt >= 5_000_000:
                is_2026_related = (
                    is_carryover
                    or dec_dt.year == 2026
                    or (pay_dt is not None and pay_dt.year == 2026)
                )
                if is_2026_related:
                    over_prepay = pre_amt > 0 and conf_amt < pre_amt
                    rec_reason = str(get(row, "환수사유") or "").strip()
                    if over_prepay:
                        if rec_amt >= (pre_amt - conf_amt):
                            status_txt = "초과선지급(환수완료)"
                        else:
                            status_txt = "초과선지급(환수필요)"
                    elif pay_dt is not None:
                        status_txt = "교부완료"
                    else:
                        status_txt = "미교부(확정)"

                    special_reductions.append(
                        {
                            "support_no": support_no,
                            "region": region,
                            "region_short": ORG_INFO[org]["region_short"],
                            "org": org,
                            "biz": biz,
                            "biz_code": code5,
                            "biz_name": BIZ_META[biz]["label"],
                            "company": company_masked,
                            "decision_date": fmt_date(dec_dt),
                            "confirm_date": fmt_date(conf_dt),
                            "payment_date": fmt_date(pay_dt),
                            "decision_amt": dec_amt,
                            "confirm_amt": conf_amt,
                            "reduction_amt": reduction_amt,
                            "reduction_rate": round((reduction_amt / dec_amt) * 100, 1)
                            if dec_amt > 0
                            else 0.0,
                            "over_10m": reduction_amt > 10_000_000,
                            "prepay_amt": pre_amt,
                            "over_prepay": over_prepay,
                            "recovery_amt": rec_amt,
                            "recovery_date": fmt_date(rec_dt),
                            "recovery_reason": rec_reason,
                            "status": status_txt,
                        }
                    )

    # 정렬
    special_reductions.sort(key=lambda x: (-x["reduction_amt"], x["support_no"]))
    prepay_monitoring.sort(key=lambda x: (x["prepay_date"] or "", x["support_no"]))
    pending_2026.sort(key=lambda x: (x["receipt_date"] or "", x["support_no"]))

    # 지표 계산 헬퍼
    def build_metric(target: int, b: dict[str, int]) -> dict[str, Any]:
        dec_total = b["carryover"] + b["new_decision"]
        dec_rate = round((dec_total / target) * 100, 1) if target > 0 else 0.0
        pay_rate = round((b["payment"] / target) * 100, 1) if target > 0 else 0.0
        return {
            "target": target,
            "limit_120": int(round(target * 1.2)),
            "limit_140": int(round(target * 1.4)),
            "decision": dec_total,
            "decision_rate": dec_rate,
            "payment": b["payment"],
            "payment_rate": pay_rate,
            "carryover": b["carryover"],
            "new_decision": b["new_decision"],
            "carryover_count": b["carryover_count"],
            "new_decision_count": b["new_decision_count"],
            "decision_count": b["carryover_count"] + b["new_decision_count"],
            "payment_count": b["payment_count"],
        }

    def sum_buckets(buckets: list[dict[str, int]]) -> dict[str, int]:
        out = empty_bucket()
        for b in buckets:
            for k in out:
                out[k] += b[k]
        return out

    # 31개 기관 집계
    institutions: list[dict[str, Any]] = []
    for org in ORG_ORDER:
        info = ORG_INFO[org]
        b_b = org_buckets[org]["B"]
        b_ig = org_buckets[org]["IG"]
        b_all = sum_buckets([b_b, b_ig])
        institutions.append(
            {
                "order": info["order"],
                "region": info["region"],
                "region_short": info["region_short"],
                "org": org,
                "cap_rate": info["cap_rate"],
                "metrics": {
                    "ALL": build_metric(info["target"]["ALL"], b_all),
                    "B": build_metric(info["target"]["B"], b_b),
                    "IG": build_metric(info["target"]["IG"], b_ig),
                },
            }
        )

    # 7개 광역권 집계
    regions: list[dict[str, Any]] = []
    for r_spec in REGIONS_SPEC:
        r_name = r_spec["region"]
        r_orgs = [o for o, _, _ in r_spec["orgs"]]
        t_b = sum(ORG_INFO[o]["target"]["B"] for o in r_orgs)
        t_ig = sum(ORG_INFO[o]["target"]["IG"] for o in r_orgs)
        b_b = sum_buckets([org_buckets[o]["B"] for o in r_orgs])
        b_ig = sum_buckets([org_buckets[o]["IG"] for o in r_orgs])
        b_all = sum_buckets([b_b, b_ig])
        regions.append(
            {
                "region": r_name,
                "short": r_spec["short"],
                "cap_rate": r_spec["cap_rate"],
                "org_count": len(r_orgs),
                "orgs": r_orgs,
                "metrics": {
                    "ALL": build_metric(t_b + t_ig, b_all),
                    "B": build_metric(t_b, b_b),
                    "IG": build_metric(t_ig, b_ig),
                },
            }
        )

    # 전국 합계
    nat_t_b = sum(r["metrics"]["B"]["target"] for r in regions)
    nat_t_ig = sum(r["metrics"]["IG"]["target"] for r in regions)
    nat_b_b = sum_buckets([org_buckets[o]["B"] for o in ORG_ORDER])
    nat_b_ig = sum_buckets([org_buckets[o]["IG"] for o in ORG_ORDER])
    nat_b_all = sum_buckets([nat_b_b, nat_b_ig])
    summary = {
        "ALL": build_metric(nat_t_b + nat_t_ig, nat_b_all),
        "B": build_metric(nat_t_b, nat_b_b),
        "IG": build_metric(nat_t_ig, nat_b_ig),
    }

    # 월별 2026 추이 (1월 ~ 최신월)
    latest_month = 1
    for r in REGION_ORDER:
        for biz in ("B", "IG"):
            for m in range(1, 13):
                slot = monthly_region[r][biz][m]
                if slot["new_decision"] != 0 or slot["payment"] != 0:
                    latest_month = max(latest_month, m)

    months_list = [f"2026-{m:02d}" for m in range(1, latest_month + 1)]

    def build_monthly_series(
        raw_by_month: dict[int, dict[str, int]], carryover_base: int
    ) -> list[dict[str, Any]]:
        series = []
        cum_dec = carryover_base
        cum_pay = 0
        for m in range(1, latest_month + 1):
            slot = raw_by_month[m]
            cum_dec += slot["new_decision"]
            cum_pay += slot["payment"]
            series.append(
                {
                    "month": f"2026-{m:02d}",
                    "label": f"{m}월",
                    "new_decision": slot["new_decision"],
                    "new_decision_count": slot["new_decision_count"],
                    "payment": slot["payment"],
                    "payment_count": slot["payment_count"],
                    "cum_decision": cum_dec,
                    "cum_payment": cum_pay,
                }
            )
        return series

    monthly_by_region: dict[str, dict[str, list[dict[str, Any]]]] = {}
    for r_obj in regions:
        r_name = r_obj["region"]
        all_by_m: dict[int, dict[str, int]] = {}
        for m in range(1, latest_month + 1):
            sb = monthly_region[r_name]["B"][m]
            sig = monthly_region[r_name]["IG"][m]
            all_by_m[m] = {
                "new_decision": sb["new_decision"] + sig["new_decision"],
                "new_decision_count": sb["new_decision_count"] + sig["new_decision_count"],
                "payment": sb["payment"] + sig["payment"],
                "payment_count": sb["payment_count"] + sig["payment_count"],
            }
        monthly_by_region[r_name] = {
            "ALL": build_monthly_series(all_by_m, r_obj["metrics"]["ALL"]["carryover"]),
            "B": build_monthly_series(monthly_region[r_name]["B"], r_obj["metrics"]["B"]["carryover"]),
            "IG": build_monthly_series(
                monthly_region[r_name]["IG"], r_obj["metrics"]["IG"]["carryover"]
            ),
        }

    monthly_national: dict[str, list[dict[str, Any]]] = {}
    for biz in ("ALL", "B", "IG"):
        nat_by_m: dict[int, dict[str, int]] = {}
        for idx_m, m in enumerate(range(1, latest_month + 1)):
            nat_by_m[m] = {
                "new_decision": sum(
                    monthly_by_region[r][biz][idx_m]["new_decision"] for r in REGION_ORDER
                ),
                "new_decision_count": sum(
                    monthly_by_region[r][biz][idx_m]["new_decision_count"] for r in REGION_ORDER
                ),
                "payment": sum(
                    monthly_by_region[r][biz][idx_m]["payment"] for r in REGION_ORDER
                ),
                "payment_count": sum(
                    monthly_by_region[r][biz][idx_m]["payment_count"] for r in REGION_ORDER
                ),
            }
        monthly_national[biz] = build_monthly_series(nat_by_m, summary[biz]["carryover"])

    # 내부 정합성 검증 (1원 오차도 불허)
    assert summary["ALL"]["target"] == 62_967_000_000, "전국 목표 합계 불일치"
    assert summary["B"]["target"] == 53_467_000_000, "B사업 목표 합계 불일치"
    assert summary["IG"]["target"] == 9_500_000_000, "I+G사업 목표 합계 불일치"
    assert monthly_national["ALL"][-1]["cum_decision"] == summary["ALL"]["decision"], "월별 누적 결정액 불일치"
    assert monthly_national["ALL"][-1]["cum_payment"] == summary["ALL"]["payment"], "월별 누적 지급액 불일치"
    assert region_mismatch_count == 0, f"권역-기관 매핑 불일치 {region_mismatch_count}건"

    excluded_total = excluded_cancel_all + excluded_rejected
    data_as_of = fmt_date(max_dates["결정일"]) or datetime.date.today().isoformat()

    # privacy_mode == 'aggregate'일 경우 개별 사업장 목록 제외
    # 보안 최소화(SEC-04): 웹 화면에 미사용되는 자유서술 필드(recovery_reason, review_result)는
    # 공개 JSON/JS에서 제외하고 내부 엑셀(_excel_lists)에만 유지합니다.
    out_special = (
        []
        if privacy_mode == "aggregate"
        else [{k: v for k, v in item.items() if k != "recovery_reason"} for item in special_reductions]
    )
    out_prepay = [] if privacy_mode == "aggregate" else prepay_monitoring
    out_pending = (
        []
        if privacy_mode == "aggregate"
        else [{k: v for k, v in item.items() if k != "review_result"} for item in pending_2026]
    )

    payload = {
        "meta": {
            "title": "2026년 안전일터 조성지원 사업(건설업) 전국 실적 통합 대시보드",
            "generated_at": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "data_as_of": data_as_of,
            "max_dates": {k: fmt_date(v) for k, v in max_dates.items()},
            "privacy_mode": privacy_mode,
            "source_file_count": len(files),
            "validation": {
                "total_rows": total_rows,
                "excluded_rows": excluded_total,
                "excluded_cancel_all": excluded_cancel_all,
                "excluded_rejected": excluded_rejected,
                "valid_rows": total_rows - excluded_total,
                "pending_2026_count": len(pending_2026),
                "pending_2026_request_amt": sum(x["request_amt"] for x in pending_2026),
                "pending_past_count": pending_past_count,
                "special_500_count": len(special_reductions),
                "special_1000_count": sum(1 for x in special_reductions if x["over_10m"]),
                "over_prepay_count": sum(1 for x in special_reductions if x["over_prepay"]),
                "prepay_2026_count": len(prepay_monitoring),
                "prepay_2026_amt": sum(x["prepay_amt"] for x in prepay_monitoring),
                "biz_cross_verified": True,
                "biz_cross_counts": {f"{k[0]}:{k[1]}": v for k, v in sorted(biz_cross_counts.items())},
                "region_mismatch_count": region_mismatch_count,
                "payment_overrides_count": len(payment_overrides_applied),
            },
        },
        "businesses": [
            {**BIZ_META["ALL"], "target": summary["ALL"]["target"]},
            {**BIZ_META["B"], "target": summary["B"]["target"]},
            {**BIZ_META["IG"], "target": summary["IG"]["target"]},
        ],
        "summary": summary,
        "ig_subtypes": {
            "I": {"label": "신속지원(Quick-pass)", **ig_subtypes["I"]},
            "G": {"label": "상시지원", **ig_subtypes["G"]},
        },
        "ig_subtypes_by_region": {
            r: {
                "I": {"label": "신속지원(Quick-pass)", **ig_subtypes_by_region[r]["I"]},
                "G": {"label": "상시지원", **ig_subtypes_by_region[r]["G"]},
            }
            for r in REGION_ORDER
        },
        "regions": regions,
        "institutions": institutions,
        "monthly": {
            "months": months_list,
            "national": monthly_national,
            "by_region": monthly_by_region,
        },
        "special_reductions": out_special,
        "prepay_monitoring": out_prepay,
        "pending_2026": out_pending,
        # 내부 엑셀·로컬 로그 전용 원천 데이터 (공개 JSON/JS 직렬화 시 제외)
        "_excel_lists": {
            "special_reductions": special_reductions,
            "prepay_monitoring": prepay_monitoring,
            "pending_2026": pending_2026,
        },
        "_payment_overrides_applied": payment_overrides_applied,
    }
    return payload


# =============================================================================
# 4. 수식 연동 통합 엑셀 보고서 생성 (5개 시트)
# =============================================================================
def build_excel_report(data: dict[str, Any], out_path: Path) -> None:
    wb = openpyxl.Workbook()
    # 기본 시트 제거 후 5개 시트 생성
    wb.remove(wb.active)

    # 스타일 정의
    FONT_NAME = "맑은 고딕"
    f_title = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
    f_subtitle = Font(name=FONT_NAME, size=9, italic=True, color="334155")
    f_block = Font(name=FONT_NAME, size=11, bold=True, color="0F172A")
    f_header = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
    f_data = Font(name=FONT_NAME, size=10, color="1E293B")
    f_data_bold = Font(name=FONT_NAME, size=10, bold=True, color="0F172A")
    f_total = Font(name=FONT_NAME, size=10, bold=True, color="0F172A")
    f_alert = Font(name=FONT_NAME, size=10, bold=True, color="B91C1C")
    f_warn = Font(name=FONT_NAME, size=10, bold=True, color="B45309")

    fill_title = PatternFill("solid", fgColor="1E3A5F")
    fill_block = PatternFill("solid", fgColor="E2E8F0")
    fill_header = PatternFill("solid", fgColor="2B4C7E")
    fill_total = PatternFill("solid", fgColor="DBEAFE")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_incheon = PatternFill("solid", fgColor="EFF6FF")
    fill_warn = PatternFill("solid", fgColor="FEF3C7")
    fill_alert = PatternFill("solid", fgColor="FEE2E2")

    thin = Side(style="thin", color="CBD5E1")
    med_top = Side(style="medium", color="1E3A5F")
    b_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_total = Border(left=thin, right=thin, top=med_top, bottom=med_top)

    al_left = Alignment(horizontal="left", vertical="center")
    al_center = Alignment(horizontal="center", vertical="center")
    al_right = Alignment(horizontal="right", vertical="center")
    al_header = Alignment(horizontal="center", vertical="center", wrap_text=True)

    FMT_WON = "#,##0"
    FMT_PCT = "0.0%"

    as_of = data["meta"]["data_as_of"]
    privacy_label = {
        "mask": "사업장명 마스킹 적용",
        "full": "사업장명 실명 포함",
        "aggregate": "기관별 집계 전용",
    }[data["meta"]["privacy_mode"]]

    def write_banner(ws, title: str, subtitle: str, max_col: int) -> int:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        c1 = ws.cell(1, 1, title)
        c1.font = f_title
        c1.fill = fill_title
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 30

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        c2 = ws.cell(2, 1, subtitle)
        c2.font = f_subtitle
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 20
        return 4

    # -------------------------------------------------------------------------
    # 시트 1 & 시트 2 먼저 생성 (시트 1은 시트 2를 SUMIFS로 참조)
    # -------------------------------------------------------------------------
    ws1 = wb.create_sheet("1_전국_광역권별_요약")
    ws2 = wb.create_sheet("2_전국_31개기관별_실적")
    ws3 = wb.create_sheet("3_특이사업장_500만원이상감액")
    ws4 = wb.create_sheet("4_2026_선지급_모니터링")
    ws5 = wb.create_sheet("5_2026_미결정_대기목록")

    for ws in (ws1, ws2, ws3, ws4, ws5):
        ws.views.sheetView[0].showGridLines = True

    # === 시트 2: 2_전국_31개기관별_실적 (3개 블록: 합계 / 산재예방 안전시설 / 소규모 특화) ===
    row2 = write_banner(
        ws2,
        "2026년 안전일터 조성지원 사업(건설업) 전국 31개 일선기관별 실적",
        f"기준일: {as_of} | 단위: 원 | 전국 7개 광역권 · 31개 기관 | 기본 결정한도 120%(본부 승인 시 최대 140%) | 합계 블록 수식 연동",
        10,
    )

    headers_s2 = [
        "광역권",
        "기관명",
        "목표물량(100%)",
        "120% 결정한도",
        "140% 결정한도",
        "2026 결정금액",
        "결정률",
        "2026 지급금액",
        "지급률",
        "이월금액",
    ]

    blocks_spec = [
        ("ALL", "[1] 안전일터 조성지원 사업(건설업) 합계 (2-1 + 2-2 통합)"),
        ("B", "[2] 건설업 산재예방 안전시설 지원 사업 (코드 B)"),
        ("IG", "[3] 소규모 특화 안전일터 조성지원(떨어짐) (코드 I+G)"),
    ]

    # 각 블록의 데이터 시작/종료 행 기록 (시트 1 SUMIFS 및 시트 2 합계 블록 수식 참조용)
    s2_ranges: dict[str, tuple[int, int]] = {}
    # 먼저 행 번호 계산: 각 블록은 제목(1) + 헤더(1) + 기관수(N) + 합계(1) + 공백(2) = N + 5행
    block_stride = len(data["institutions"]) + 5
    all_start_pre = row2 + 2
    b_start_pre = all_start_pre + block_stride
    ig_start_pre = b_start_pre + block_stride

    for b_idx, (biz_key, block_title) in enumerate(blocks_spec):
        ws2.merge_cells(start_row=row2, start_column=1, end_row=row2, end_column=10)
        cb = ws2.cell(row2, 1, block_title)
        cb.font = f_block
        cb.fill = fill_block
        cb.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws2.row_dimensions[row2].height = 24
        row2 += 1

        for col_i, h_text in enumerate(headers_s2, start=1):
            ch = ws2.cell(row2, col_i, h_text)
            ch.font = f_header
            ch.fill = fill_header
            ch.alignment = al_header
            ch.border = b_cell
        ws2.row_dimensions[row2].height = 26
        row2 += 1

        data_start = row2
        for i_idx, inst in enumerate(data["institutions"]):
            m = inst["metrics"][biz_key]
            r = row2
            is_incheon = inst["region"] == "인천광역본부"
            row_fill = fill_incheon if is_incheon else (fill_zebra if i_idx % 2 == 1 else None)

            ws2.cell(r, 1, sanitize_excel_text(inst["region_short"])).alignment = al_left
            ws2.cell(r, 2, sanitize_excel_text(inst["org"])).alignment = al_left

            if biz_key == "ALL":
                r_b = b_start_pre + i_idx
                r_ig = ig_start_pre + i_idx
                ws2.cell(r, 3, f"=C{r_b}+C{r_ig}")
                ws2.cell(r, 6, f"=F{r_b}+F{r_ig}")
                ws2.cell(r, 8, f"=H{r_b}+H{r_ig}")
                ws2.cell(r, 10, f"=J{r_b}+J{r_ig}")
            else:
                ws2.cell(r, 3, m["target"])
                ws2.cell(r, 6, m["decision"])
                ws2.cell(r, 8, m["payment"])
                ws2.cell(r, 10, m["carryover"])

            ws2.cell(r, 4, f"=ROUND(C{r}*1.2,0)")
            ws2.cell(r, 5, f"=ROUND(C{r}*1.4,0)")
            ws2.cell(r, 7, f"=IF(C{r}>0,F{r}/C{r},0)")
            ws2.cell(r, 9, f"=IF(C{r}>0,H{r}/C{r},0)")

            for c_i in range(1, 11):
                cell = ws2.cell(r, c_i)
                cell.font = f_data_bold if c_i == 2 else f_data
                cell.border = b_cell
                if row_fill is not None:
                    cell.fill = row_fill
                if c_i in (3, 4, 5, 6, 8, 10):
                    cell.number_format = FMT_WON
                    cell.alignment = al_right
                elif c_i in (7, 9):
                    cell.number_format = FMT_PCT
                    cell.alignment = al_right
            ws2.row_dimensions[r].height = 20
            row2 += 1

        data_end = row2 - 1
        s2_ranges[biz_key] = (data_start, data_end)

        # 합계 행
        ws2.cell(row2, 1, "전국 합계").alignment = al_center
        ws2.cell(row2, 2, "31개 기관").alignment = al_center
        for c_i in (3, 4, 5, 6, 8, 10):
            col_l = get_column_letter(c_i)
            ws2.cell(row2, c_i, f"=SUM({col_l}{data_start}:{col_l}{data_end})")
        ws2.cell(row2, 7, f"=IF(C{row2}>0,F{row2}/C{row2},0)")
        ws2.cell(row2, 9, f"=IF(C{row2}>0,H{row2}/C{row2},0)")

        for c_i in range(1, 11):
            cell = ws2.cell(row2, c_i)
            cell.font = f_total
            cell.fill = fill_total
            cell.border = b_total
            if c_i in (3, 4, 5, 6, 8, 10):
                cell.number_format = FMT_WON
                cell.alignment = al_right
            elif c_i in (7, 9):
                cell.number_format = FMT_PCT
                cell.alignment = al_right
        ws2.row_dimensions[row2].height = 23
        row2 += 3

    s2_widths = [18, 18, 17, 17, 17, 17, 11, 17, 11, 17]
    for idx, w in enumerate(s2_widths, start=1):
        ws2.column_dimensions[get_column_letter(idx)].width = w
    ws2.freeze_panes = "C6"

    # === 시트 1: 1_전국_광역권별_요약 (SUMIFS 수식 연동, 3개 블록) ===
    row1 = write_banner(
        ws1,
        "2026년 안전일터 조성지원 사업(건설업) 전국 7개 광역권별 요약",
        f"기준일: {as_of} | 단위: 원 | 전국 목표 629.67억원 (산재예방 534.67억 + 소규모 특화 95.00억) | 시트2 SUMIFS 수식 연동",
        9,
    )

    headers_s1 = [
        "광역권",
        "목표물량(100%)",
        "120% 결정한도",
        "140% 결정한도",
        "2026 결정금액",
        "결정률",
        "2026 지급금액",
        "지급률",
        "이월금액",
    ]
    s2_ref = "'2_전국_31개기관별_실적'"

    for biz_key, block_title in blocks_spec:
        s2_start, s2_end = s2_ranges[biz_key]
        ws1.merge_cells(start_row=row1, start_column=1, end_row=row1, end_column=9)
        cb = ws1.cell(row1, 1, block_title)
        cb.font = f_block
        cb.fill = fill_block
        cb.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws1.row_dimensions[row1].height = 24
        row1 += 1

        for col_i, h_text in enumerate(headers_s1, start=1):
            ch = ws1.cell(row1, col_i, h_text)
            ch.font = f_header
            ch.fill = fill_header
            ch.alignment = al_header
            ch.border = b_cell
        ws1.row_dimensions[row1].height = 26
        row1 += 1

        r_start = row1
        for r_idx, reg_obj in enumerate(data["regions"]):
            r = row1
            r_name = reg_obj["short"]
            is_incheon = reg_obj["region"] == "인천광역본부"
            row_fill = fill_incheon if is_incheon else (fill_zebra if r_idx % 2 == 1 else None)

            ws1.cell(r, 1, sanitize_excel_text(r_name)).alignment = al_left
            ws1.cell(r, 2, f"=SUMIFS({s2_ref}!$C${s2_start}:$C${s2_end},{s2_ref}!$A${s2_start}:$A${s2_end},$A{r})")
            ws1.cell(r, 3, f"=ROUND(B{r}*1.2,0)")
            ws1.cell(r, 4, f"=ROUND(B{r}*1.4,0)")
            ws1.cell(r, 5, f"=SUMIFS({s2_ref}!$F${s2_start}:$F${s2_end},{s2_ref}!$A${s2_start}:$A${s2_end},$A{r})")
            ws1.cell(r, 6, f"=IF(B{r}>0,E{r}/B{r},0)")
            ws1.cell(r, 7, f"=SUMIFS({s2_ref}!$H${s2_start}:$H${s2_end},{s2_ref}!$A${s2_start}:$A${s2_end},$A{r})")
            ws1.cell(r, 8, f"=IF(B{r}>0,G{r}/B{r},0)")
            ws1.cell(r, 9, f"=SUMIFS({s2_ref}!$J${s2_start}:$J${s2_end},{s2_ref}!$A${s2_start}:$A${s2_end},$A{r})")

            for c_i in range(1, 10):
                cell = ws1.cell(r, c_i)
                cell.font = f_data_bold if c_i == 1 else f_data
                cell.border = b_cell
                if row_fill is not None:
                    cell.fill = row_fill
                if c_i in (2, 3, 4, 5, 7, 9):
                    cell.number_format = FMT_WON
                    cell.alignment = al_right
                elif c_i in (6, 8):
                    cell.number_format = FMT_PCT
                    cell.alignment = al_right
            ws1.row_dimensions[r].height = 21
            row1 += 1

        r_end = row1 - 1
        ws1.cell(row1, 1, "전국 합계").alignment = al_center
        for c_i in (2, 3, 4, 5, 7, 9):
            col_l = get_column_letter(c_i)
            ws1.cell(row1, c_i, f"=SUM({col_l}{r_start}:{col_l}{r_end})")
        ws1.cell(row1, 6, f"=IF(B{row1}>0,E{row1}/B{row1},0)")
        ws1.cell(row1, 8, f"=IF(B{row1}>0,G{row1}/B{row1},0)")

        for c_i in range(1, 10):
            cell = ws1.cell(row1, c_i)
            cell.font = f_total
            cell.fill = fill_total
            cell.border = b_total
            if c_i in (2, 3, 4, 5, 7, 9):
                cell.number_format = FMT_WON
                cell.alignment = al_right
            elif c_i in (6, 8):
                cell.number_format = FMT_PCT
                cell.alignment = al_right
        ws1.row_dimensions[row1].height = 23
        row1 += 3

    s1_widths = [20, 18, 18, 18, 18, 11, 18, 11, 18]
    for idx, w in enumerate(s1_widths, start=1):
        ws1.column_dimensions[get_column_letter(idx)].width = w
    ws1.freeze_panes = "B6"

    excel_lists = data["_excel_lists"]

    # === 시트 3: 3_특이사업장_500만원이상감액 ===
    row3 = write_banner(
        ws3,
        "특이사업장 점검 목록 (현장확인 감액 500만원 이상)",
        f"기준일: {as_of} | 단위: 원 | 대상: 2026년 실적 관련 감액 500만원 이상 ({len(excel_lists['special_reductions'])}건, 1천만원 초과 {sum(1 for x in excel_lists['special_reductions'] if x['over_10m'])}건) | {privacy_label}",
        18,
    )
    headers_s3 = [
        "연번",
        "재정지원번호",
        "광역권",
        "기관명",
        "사업구분",
        "사업장명",
        "결정일",
        "완료확인일",
        "교부일",
        "보조결정금액",
        "보조확정금액",
        "감액금액",
        "감액률",
        "1천만원초과",
        "선지급금액",
        "초과선지급",
        "환수금액",
        "상태/비고",
    ]
    for c_i, h in enumerate(headers_s3, start=1):
        ch = ws3.cell(row3, c_i, h)
        ch.font = f_header
        ch.fill = fill_header
        ch.alignment = al_header
        ch.border = b_cell
    ws3.row_dimensions[row3].height = 26
    row3 += 1

    s3_start = row3
    for idx, item in enumerate(excel_lists["special_reductions"], start=1):
        r = row3
        vals = [
            idx,
            sanitize_excel_text(item["support_no"]),
            sanitize_excel_text(item["region_short"]),
            sanitize_excel_text(item["org"]),
            sanitize_excel_text(BIZ_META[item["biz"]]["short"]),
            sanitize_excel_text(item["company"]),
            sanitize_excel_text(item["decision_date"] or ""),
            sanitize_excel_text(item["confirm_date"] or ""),
            sanitize_excel_text(item["payment_date"] or ""),
            item["decision_amt"],
            item["confirm_amt"],
            f"=J{r}-K{r}",
            f"=IF(J{r}>0,L{r}/J{r},0)",
            f'=IF(L{r}>10000000,"초과","")',
            item["prepay_amt"],
            f'=IF(AND(O{r}>0,K{r}<O{r}),"초과선지급","")',
            item["recovery_amt"],
            sanitize_excel_text(item["status"]),
        ]
        s3_formula_cols = {12, 13, 14, 16}
        row_fill = (
            fill_alert
            if item["over_prepay"]
            else (fill_warn if item["over_10m"] else (fill_zebra if idx % 2 == 0 else None))
        )
        for c_i, v in enumerate(vals, start=1):
            cell = ws3.cell(r, c_i, v)
            if isinstance(v, str) and c_i not in s3_formula_cols:
                cell.data_type = "s"
            cell.font = (
                f_alert
                if (item["over_prepay"] and c_i in (16, 18))
                else (f_warn if (item["over_10m"] and c_i in (12, 14)) else f_data)
            )
            cell.border = b_cell
            if row_fill is not None:
                cell.fill = row_fill
            if c_i in (1, 2, 7, 8, 9, 14, 16, 18):
                cell.alignment = al_center
            elif c_i in (10, 11, 12, 15, 17):
                cell.number_format = FMT_WON
                cell.alignment = al_right
            elif c_i == 13:
                cell.number_format = FMT_PCT
                cell.alignment = al_right
            else:
                cell.alignment = al_left
        ws3.row_dimensions[r].height = 20
        row3 += 1

    s3_end = row3 - 1
    ws3.cell(row3, 1, "합계").alignment = al_center
    ws3.cell(row3, 2, f"{len(excel_lists['special_reductions'])}건").alignment = al_center
    if s3_end >= s3_start:
        for c_i in (10, 11, 12, 15, 17):
            col_l = get_column_letter(c_i)
            ws3.cell(row3, c_i, f"=SUM({col_l}{s3_start}:{col_l}{s3_end})")
        ws3.cell(row3, 13, f"=IF(J{row3}>0,L{row3}/J{row3},0)")
    for c_i in range(1, 19):
        cell = ws3.cell(row3, c_i)
        cell.font = f_total
        cell.fill = fill_total
        cell.border = b_total
        if c_i in (10, 11, 12, 15, 17):
            cell.number_format = FMT_WON
            cell.alignment = al_right
        elif c_i == 13:
            cell.number_format = FMT_PCT
            cell.alignment = al_right
    ws3.row_dimensions[row3].height = 23
    s3_widths = [6, 13, 16, 16, 18, 18, 12, 12, 12, 15, 15, 15, 9, 12, 14, 12, 14, 18]
    for idx, w in enumerate(s3_widths, start=1):
        ws3.column_dimensions[get_column_letter(idx)].width = w
    ws3.freeze_panes = "G5"

    # === 시트 4: 4_2026_선지급_모니터링 ===
    row4 = write_banner(
        ws4,
        "2026년 선지급 후 잔금 미교부 모니터링 현황",
        f"기준일: {as_of} | 단위: 원 | 2026년 선지급 실행 후 잔금 미교부 {len(excel_lists['prepay_monitoring'])}건 | 선지급 한도 70%·감액률 30% 초과 시 환수 리스크 점검 | {privacy_label}",
        15,
    )
    headers_s4 = [
        "연번",
        "재정지원번호",
        "광역권",
        "기관명",
        "사업구분",
        "사업장명",
        "결정일",
        "선지급일",
        "보조결정금액",
        "선지급금액",
        "선지급률",
        "완료확인일",
        "보조확정금액",
        "잔금예상액",
        "진행상태",
    ]
    for c_i, h in enumerate(headers_s4, start=1):
        ch = ws4.cell(row4, c_i, h)
        ch.font = f_header
        ch.fill = fill_header
        ch.alignment = al_header
        ch.border = b_cell
    ws4.row_dimensions[row4].height = 26
    row4 += 1

    s4_start = row4
    for idx, item in enumerate(excel_lists["prepay_monitoring"], start=1):
        r = row4
        vals = [
            idx,
            sanitize_excel_text(item["support_no"]),
            sanitize_excel_text(item["region_short"]),
            sanitize_excel_text(item["org"]),
            sanitize_excel_text(BIZ_META[item["biz"]]["short"]),
            sanitize_excel_text(item["company"]),
            sanitize_excel_text(item["decision_date"] or ""),
            sanitize_excel_text(item["prepay_date"] or ""),
            item["decision_amt"],
            item["prepay_amt"],
            f"=IF(I{r}>0,J{r}/I{r},0)",
            sanitize_excel_text(item["confirm_date"] or ""),
            item["confirm_amt"],
            f"=IF(M{r}>0,M{r}-J{r},I{r}-J{r})",
            sanitize_excel_text(item["status"]),
        ]
        s4_formula_cols = {11, 14}
        row_fill = fill_warn if item["status"] == "완료확인(잔금대기)" else (fill_zebra if idx % 2 == 0 else None)
        for c_i, v in enumerate(vals, start=1):
            cell = ws4.cell(r, c_i, v)
            if isinstance(v, str) and c_i not in s4_formula_cols:
                cell.data_type = "s"
            cell.font = f_data
            cell.border = b_cell
            if row_fill is not None:
                cell.fill = row_fill
            if c_i in (1, 2, 7, 8, 12, 15):
                cell.alignment = al_center
            elif c_i in (9, 10, 13, 14):
                cell.number_format = FMT_WON
                cell.alignment = al_right
            elif c_i == 11:
                cell.number_format = FMT_PCT
                cell.alignment = al_right
            else:
                cell.alignment = al_left
        ws4.row_dimensions[r].height = 20
        row4 += 1

    s4_end = row4 - 1
    ws4.cell(row4, 1, "합계").alignment = al_center
    ws4.cell(row4, 2, f"{len(excel_lists['prepay_monitoring'])}건").alignment = al_center
    if s4_end >= s4_start:
        for c_i in (9, 10, 13, 14):
            col_l = get_column_letter(c_i)
            ws4.cell(row4, c_i, f"=SUM({col_l}{s4_start}:{col_l}{s4_end})")
        ws4.cell(row4, 11, f"=IF(I{row4}>0,J{row4}/I{row4},0)")
    for c_i in range(1, 16):
        cell = ws4.cell(row4, c_i)
        cell.font = f_total
        cell.fill = fill_total
        cell.border = b_total
        if c_i in (9, 10, 13, 14):
            cell.number_format = FMT_WON
            cell.alignment = al_right
        elif c_i == 11:
            cell.number_format = FMT_PCT
            cell.alignment = al_right
    ws4.row_dimensions[row4].height = 23
    s4_widths = [6, 13, 16, 16, 18, 18, 12, 12, 15, 15, 10, 12, 15, 15, 18]
    for idx, w in enumerate(s4_widths, start=1):
        ws4.column_dimensions[get_column_letter(idx)].width = w
    ws4.freeze_panes = "G5"

    # === 시트 5: 5_2026_미결정_대기목록 ===
    row5 = write_banner(
        ws5,
        "2026년 접수 후 미결정 대기 목록",
        f"기준일: {as_of} | 단위: 원 | 2026년 접수 건 중 결정일 미기재 {len(excel_lists['pending_2026'])}건 (결정의사결정 대기) | {privacy_label}",
        13,
    )
    headers_s5 = [
        "연번",
        "재정지원번호",
        "광역권",
        "기관명",
        "사업구분",
        "사업장명",
        "접수일",
        "보조신청금액",
        "보완요청일",
        "보완제출일",
        "투자계획확인일",
        "확인자판단금액",
        "심사위원회결과",
    ]
    for c_i, h in enumerate(headers_s5, start=1):
        ch = ws5.cell(row5, c_i, h)
        ch.font = f_header
        ch.fill = fill_header
        ch.alignment = al_header
        ch.border = b_cell
    ws5.row_dimensions[row5].height = 26
    row5 += 1

    s5_start = row5
    for idx, item in enumerate(excel_lists["pending_2026"], start=1):
        r = row5
        vals = [
            idx,
            sanitize_excel_text(item["support_no"]),
            sanitize_excel_text(item["region_short"]),
            sanitize_excel_text(item["org"]),
            sanitize_excel_text(BIZ_META[item["biz"]]["short"]),
            sanitize_excel_text(item["company"]),
            sanitize_excel_text(item["receipt_date"] or ""),
            item["request_amt"],
            sanitize_excel_text(item["supplement_req_date"] or ""),
            sanitize_excel_text(item["supplement_sub_date"] or ""),
            sanitize_excel_text(item["plan_check_date"] or ""),
            item["reviewer_amt"],
            sanitize_excel_text(item["review_result"]),
        ]
        row_fill = fill_zebra if idx % 2 == 0 else None
        for c_i, v in enumerate(vals, start=1):
            cell = ws5.cell(r, c_i, v)
            if isinstance(v, str):
                cell.data_type = "s"
            cell.font = f_data
            cell.border = b_cell
            if row_fill is not None:
                cell.fill = row_fill
            if c_i in (1, 2, 7, 9, 10, 11, 13):
                cell.alignment = al_center
            elif c_i in (8, 12):
                cell.number_format = FMT_WON
                cell.alignment = al_right
            else:
                cell.alignment = al_left
        ws5.row_dimensions[r].height = 20
        row5 += 1

    s5_end = row5 - 1
    ws5.cell(row5, 1, "합계").alignment = al_center
    ws5.cell(row5, 2, f"{len(excel_lists['pending_2026'])}건").alignment = al_center
    if s5_end >= s5_start:
        for c_i in (8, 12):
            col_l = get_column_letter(c_i)
            ws5.cell(row5, c_i, f"=SUM({col_l}{s5_start}:{col_l}{s5_end})")
    for c_i in range(1, 14):
        cell = ws5.cell(row5, c_i)
        cell.font = f_total
        cell.fill = fill_total
        cell.border = b_total
        if c_i in (8, 12):
            cell.number_format = FMT_WON
            cell.alignment = al_right
    ws5.row_dimensions[row5].height = 23
    s5_widths = [6, 13, 16, 16, 18, 18, 12, 15, 12, 12, 14, 15, 14]
    for idx, w in enumerate(s5_widths, start=1):
        ws5.column_dimensions[get_column_letter(idx)].width = w
    ws5.freeze_panes = "G5"

    # 페이지 설정 (가로 인쇄 맞춤)
    for ws in (ws1, ws2, ws3, ws4, ws5):
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


# =============================================================================
# 5. 메인 실행 및 체크섬 출력
# =============================================================================
def main() -> int:
    parser = argparse.ArgumentParser(
        description="2026년 안전일터 조성지원 사업(건설업) 전국 7개 광역권 통합 실적 생성"
    )
    parser.add_argument(
        "--input-dir",
        default=None,
        help="7개 권역 엑셀(*권역*.xlsx) 폴더 경로 (미지정 시 자동 탐색 · 권역별 최신 파일 선택)",
    )
    parser.add_argument(
        "--privacy",
        choices=("mask", "full", "aggregate"),
        default="mask",
        help="공개 범위 옵션: mask(기본·사업장명 마스킹), full(내부용 실명 엑셀 전용·공개 data/ 미갱신), aggregate(기관 집계 전용)",
    )
    args = parser.parse_args()

    repo_root = Path(__file__).resolve().parent.parent
    files = discover_input_files(args.input_dir)
    print(f"[1/4] 7개 권역 엑셀 발견 ({len(files)}개): {[p.name for p in files]}")

    data = parse_and_aggregate(files, privacy_mode=args.privacy)

    # 엑셀 출력
    excel_out = repo_root / "reports" / "전국_7개권역_2026년_사업실적_통합.xlsx"
    print(f"[2/4] 통합 엑셀 생성: {excel_out}")
    build_excel_report(data, excel_out)

    # JSON / JS 출력 (내부 _excel_lists 제거)
    # 보안 가드(SEC-03): --privacy full(실명 포함)은 내부 엑셀 전용으로 제한하여 Public 배포 경로(data/) 덮어쓰기 차단
    if args.privacy == "full":
        print(
            "[3/4] JSON/JS 데이터 생성 건너뜀 (--privacy full 모드: "
            "내부 보고용 엑셀만 생성하며 공개 웹 경로 data/national_2026.{json,js}는 변경하지 않습니다.)"
        )
    else:
        json_payload = {k: v for k, v in data.items() if not k.startswith("_")}
        json_out = repo_root / "data" / "national_2026.json"
        js_out = repo_root / "data" / "national_2026.js"
        json_out.parent.mkdir(parents=True, exist_ok=True)

        json_text = json.dumps(json_payload, ensure_ascii=False, indent=2)
        json_out.write_text(json_text, encoding="utf-8")
        js_safe_text = serialize_js_json(json_text)
        js_out.write_text(f"window.__DASHBOARD_DATA__ = {js_safe_text};\n", encoding="utf-8")
        print(f"[3/4] JSON/JS 데이터 생성: {json_out} ({len(json_text):,} bytes)")

    # 자가 검증 체크섬 비교 리포트
    v = data["meta"]["validation"]
    s_all = data["summary"]["ALL"]
    s_b = data["summary"]["B"]
    s_ig = data["summary"]["IG"]

    print("\n[4/4] 자가 검증 체크섬 결과")
    print("=" * 72)
    checks = [
        ("원천 건수", v["total_rows"], BASELINE_2026_11_30["total_rows"], "건"),
        ("제외 건수", v["excluded_rows"], BASELINE_2026_11_30["excluded_rows"], "건"),
        ("목표물량(100%)", s_all["target"], BASELINE_2026_11_30["target"], "원"),
        ("2026 결정금액", s_all["decision"], BASELINE_2026_11_30["decision"], "원"),
        ("2026 지급금액", s_all["payment"], BASELINE_2026_11_30["payment"], "원"),
        ("이월금액", s_all["carryover"], BASELINE_2026_11_30["carryover"], "원"),
        ("2026 선지급액", v["prepay_2026_amt"], BASELINE_2026_11_30["prepay_2026_amt"], "원"),
        ("2026 선지급건", v["prepay_2026_count"], BASELINE_2026_11_30["prepay_2026_cnt"], "건"),
        ("500만↑ 감액건", v["special_500_count"], BASELINE_2026_11_30["special_500_cnt"], "건"),
    ]
    all_exact = True
    for label, actual, base, unit in checks:
        diff = actual - base
        status = "EXACT" if diff == 0 else f"DIFF {diff:+,}{unit}"
        if diff != 0:
            all_exact = False
        print(f"  - {label:12s}: {actual:>16,}{unit}  [{status}]")
    print("-" * 72)
    print(f"  - 기준일(최신 결정일): {data['meta']['data_as_of']} | 프라이버시: {args.privacy}")
    print(f"  - 합계 결정률/지급률 : {s_all['decision_rate']:.1f}% / {s_all['payment_rate']:.1f}%")
    print(f"  - 산재예방(B)       : 결정 {s_b['decision']:,}원 ({s_b['decision_rate']:.1f}%) | 지급 {s_b['payment']:,}원 ({s_b['payment_rate']:.1f}%)")
    print(f"  - 소규모특화(I+G)   : 결정 {s_ig['decision']:,}원 ({s_ig['decision_rate']:.1f}%) | 지급 {s_ig['payment']:,}원 ({s_ig['payment_rate']:.1f}%)")
    print(f"  - 2026 미결정 대기  : {v['pending_2026_count']}건 ({v['pending_2026_request_amt']:,}원)")
    overrides_log = data.get("_payment_overrides_applied") or v.get("payment_overrides_applied")
    if overrides_log:
        for ov in overrides_log:
            print(
                f"  - 지급액 고정 보정  : {ov['support_no']} ({ov['org']}) "
                f"{ov['raw_payment_2026']:,}원 -> {ov['fixed_payment_2026']:,}원 [{ov['month']}]"
            )
    print(f"  - 기준치(2026-11-30) 1원 단위 일치 여부: {'100% 일치' if all_exact else '최신 데이터 변동 발생'}")
    print("=" * 72)
    return 0


if __name__ == "__main__":
    sys.exit(main())
