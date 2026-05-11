#!/usr/bin/env python3
"""
KAMIS 찹쌀 2025년 일별 중도매인 판매가격 수집 스크립트
- 품목: 찹쌀 (식량작물)
- 등급: 상품
- 단위: 40kg
- 기간: 2025년 1월 1일 ~ 12월 31일
"""

import requests
import json
import time
import sys
from datetime import datetime, date, timedelta

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("openpyxl 설치 중...")
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

# ============================================================
# KAMIS 설정
# ============================================================
# KAMIS Open API 인증키 (https://www.kamis.or.kr/customer/reference/openapi_list.do 에서 발급)
# 아래에 발급받은 인증키를 입력하세요
CERT_KEY = "YOUR_API_KEY_HERE"   # 예: "abcd1234-ef56-7890-abcd-ef1234567890"
CERT_ID  = "YOUR_USER_ID_HERE"   # KAMIS 회원 ID

# ============================================================
# 찹쌀 파라미터
# ============================================================
ITEM_CATEGORY_CODE = "100"  # 식량작물
ITEM_CODE          = "112"  # 찹쌀
KIND_CODE          = "01"   # 일반계
PRODUCT_RANK_CODE  = "04"   # 상품 (04=상품, 05=중품)

# 지역 코드 (빈 값이면 전국 평균)
COUNTY_CODES = {
    "전국(평균)": "",
    "서울":       "1101",
    "부산":       "2100",
    "대구":       "2200",
    "광주":       "2401",
    "대전":       "2501",
}

START_DAY = "20250101"
END_DAY   = "20251231"

API_URL = "https://www.kamis.or.kr/service/price/xml.do"


def fetch_daily_price(start_day: str, end_day: str, county_code: str = "") -> list:
    """KAMIS API에서 일별 중도매인 판매가격 조회"""
    params = {
        "action":            "dailySalesList",
        "p_cert_key":        CERT_KEY,
        "p_cert_id":         CERT_ID,
        "p_returntype":      "json",
        "p_itemcategorycode": ITEM_CATEGORY_CODE,
        "p_itemcode":        ITEM_CODE,
        "p_kindcode":        KIND_CODE,
        "p_productrankcode": PRODUCT_RANK_CODE,
        "p_countycode":      county_code,
        "p_startday":        start_day,
        "p_endday":          end_day,
    }
    headers = {
        "User-Agent": "Mozilla/5.0",
        "Accept":     "application/json",
    }
    try:
        resp = requests.get(API_URL, params=params, headers=headers, timeout=30)
        resp.raise_for_status()
        data = resp.json()
        # 응답 구조: {"data": {"item": [{"yyyy":"2025","regday":"2025-01-02","price":"184800", ...}]}}
        items = data.get("data", {}).get("item", [])
        return items
    except Exception as e:
        print(f"  오류 ({county_code or '전국'}): {e}")
        return []


def fetch_all_regions() -> dict:
    """모든 지역의 일별 가격 데이터 수집"""
    all_data = {}  # {날짜: {지역: 가격}}

    for region_name, county_code in COUNTY_CODES.items():
        print(f"  [{region_name}] 데이터 수집 중...")
        items = fetch_daily_price(START_DAY, END_DAY, county_code)

        if not items:
            print(f"  [{region_name}] 데이터 없음")
            continue

        for item in items:
            day = item.get("regday", "").replace("/", "-").strip()
            if not day:
                continue
            price_str = item.get("price", "").replace(",", "").strip()
            try:
                price = int(price_str) if price_str and price_str != "-" else None
            except ValueError:
                price = None

            if day not in all_data:
                all_data[day] = {}
            all_data[day][region_name] = price

        print(f"  [{region_name}] {len(items)}건 수집 완료")
        time.sleep(0.3)

    return all_data


def fetch_via_website_period() -> dict:
    """
    KAMIS 웹사이트 기간별 조회 (API 키 없을 때 대안)
    중도매인 판매가격 > 기간별 > 찹쌀
    """
    all_data = {}
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                      "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept":          "application/json, text/javascript, */*; q=0.01",
        "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7",
        "X-Requested-With": "XMLHttpRequest",
        "Referer":          "https://www.kamis.or.kr/customer/price/wholesale/period.do",
        "Origin":           "https://www.kamis.or.kr",
    })

    # 월별로 분할하여 수집
    months = [
        ("20250101", "20250131"), ("20250201", "20250228"),
        ("20250301", "20250331"), ("20250401", "20250430"),
        ("20250501", "20250531"), ("20250601", "20250630"),
        ("20250701", "20250731"), ("20250801", "20250831"),
        ("20250901", "20250930"), ("20251001", "20251031"),
        ("20251101", "20251130"), ("20251201", "20251231"),
    ]

    url = "https://www.kamis.or.kr/customer/price/wholesale/period.do"

    for start, end in months:
        month_label = f"{start[:4]}-{start[4:6]}"
        print(f"  [{month_label}] 수집 중...")

        data = {
            "action":       "priceInfo",
            "itemcode":     "112",
            "kindcode":     "01",
            "gradecode":    "04",
            "countycode":   "",
            "startday":     f"{start[:4]}-{start[4:6]}-{start[6:]}",
            "endday":       f"{end[:4]}-{end[4:6]}-{end[6:]}",
            "displayperiod": "1",
        }

        try:
            resp = session.post(url, data=data, timeout=30)
            resp.raise_for_status()

            try:
                result = resp.json()
                items = result.get("data", {}).get("item", [])
                for item in items:
                    day = item.get("regday", "").strip()
                    price_str = str(item.get("price", "")).replace(",", "").strip()
                    try:
                        price = int(price_str) if price_str and price_str not in ("-", "") else None
                    except ValueError:
                        price = None
                    if day:
                        if day not in all_data:
                            all_data[day] = {}
                        all_data[day]["전국(평균)"] = price
                print(f"  [{month_label}] {len(items)}건")
            except Exception:
                print(f"  [{month_label}] JSON 파싱 실패 (HTML 응답)")

        except Exception as e:
            print(f"  [{month_label}] 오류: {e}")

        time.sleep(0.5)

    return all_data


def create_excel(all_data: dict, output_path: str):
    """수집된 데이터로 엑셀 파일 생성"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "찹쌀 일별 시세 2025"

    # ── 스타일 정의 ──────────────────────────────────────────
    header_fill   = PatternFill("solid", fgColor="1F4E79")
    header_font   = Font(name="맑은 고딕", bold=True, color="FFFFFF", size=10)
    title_fill    = PatternFill("solid", fgColor="2E75B6")
    title_font    = Font(name="맑은 고딕", bold=True, color="FFFFFF", size=11)
    subhdr_fill   = PatternFill("solid", fgColor="D6E4F0")
    subhdr_font   = Font(name="맑은 고딕", bold=True, size=10)
    data_font     = Font(name="맑은 고딕", size=10)
    center_align  = Alignment(horizontal="center", vertical="center")
    right_align   = Alignment(horizontal="right",  vertical="center")
    thin_border   = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    regions = list(COUNTY_CODES.keys())

    # ── 제목 행 ──────────────────────────────────────────────
    ws.merge_cells("A1:H1")
    title_cell = ws["A1"]
    title_cell.value = "(중도매인 판매가격) 식량작물 / 찹쌀,  등급 : 상품,  단위 : 40kg  (단위 : 원)"
    title_cell.font  = title_font
    title_cell.fill  = title_fill
    title_cell.alignment = center_align
    ws.row_dimensions[1].height = 22

    # ── 헤더 행 ──────────────────────────────────────────────
    headers = ["날짜", "요일"] + regions
    for col_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col_idx, value=h)
        cell.font       = header_font
        cell.fill       = header_fill
        cell.alignment  = center_align
        cell.border     = thin_border
    ws.row_dimensions[2].height = 18

    # ── 열 너비 설정 ─────────────────────────────────────────
    ws.column_dimensions["A"].width = 14  # 날짜
    ws.column_dimensions["B"].width = 8   # 요일
    for col_idx in range(3, 3 + len(regions)):
        ws.column_dimensions[get_column_letter(col_idx)].width = 13

    # ── 2025년 날짜 생성 ─────────────────────────────────────
    weekday_kr = ["월", "화", "수", "목", "금", "토", "일"]
    start_date = date(2025, 1, 1)
    end_date   = date(2025, 12, 31)
    row = 3

    current = start_date
    prev_month = None
    while current <= end_date:
        date_str  = current.strftime("%Y-%m-%d")
        month_str = current.strftime("%Y년 %m월")

        # 월 구분선
        if current.month != prev_month:
            ws.merge_cells(f"A{row}:{get_column_letter(len(headers))}{row}")
            month_cell = ws.cell(row=row, column=1, value=month_str)
            month_cell.font      = subhdr_font
            month_cell.fill      = subhdr_fill
            month_cell.alignment = center_align
            month_cell.border    = thin_border
            ws.row_dimensions[row].height = 16
            row += 1
            prev_month = current.month

        # 가격 데이터
        day_data = all_data.get(date_str, {})
        weekday  = weekday_kr[current.weekday()]

        row_data = [date_str, weekday]
        for region in regions:
            row_data.append(day_data.get(region))

        # 주말 배경색
        weekend_fill = PatternFill("solid", fgColor="F2F2F2") if current.weekday() >= 5 else None

        for col_idx, val in enumerate(row_data, 1):
            cell = ws.cell(row=row, column=col_idx, value=val)
            cell.font   = data_font
            cell.border = thin_border
            if col_idx <= 2:
                cell.alignment = center_align
            else:
                cell.alignment = right_align
                # 숫자 포맷
                if val is not None:
                    cell.number_format = "#,##0"
            if weekend_fill:
                cell.fill = weekend_fill

        ws.row_dimensions[row].height = 15
        row    += 1
        current = current + timedelta(days=1)

    # ── 요약 시트 ────────────────────────────────────────────
    ws_sum = wb.create_sheet("월별 평균 요약")
    sum_headers = ["월"] + regions
    for col_idx, h in enumerate(sum_headers, 1):
        cell = ws_sum.cell(row=1, column=col_idx, value=h)
        cell.font      = header_font
        cell.fill      = header_fill
        cell.alignment = center_align
        cell.border    = thin_border

    for m in range(1, 13):
        month_label = f"2025년 {m:02d}월"
        row_vals = [month_label]
        for region in regions:
            prices = []
            for day_str, day_data in all_data.items():
                try:
                    d = datetime.strptime(day_str, "%Y-%m-%d")
                    if d.year == 2025 and d.month == m:
                        p = day_data.get(region)
                        if p is not None:
                            prices.append(p)
                except ValueError:
                    pass
            row_vals.append(round(sum(prices) / len(prices)) if prices else None)

        for col_idx, val in enumerate(row_vals, 1):
            cell = ws_sum.cell(row=m + 1, column=col_idx, value=val)
            cell.font   = data_font
            cell.border = thin_border
            if col_idx == 1:
                cell.alignment = center_align
            elif val is not None:
                cell.number_format = "#,##0"
                cell.alignment     = right_align

    ws_sum.column_dimensions["A"].width = 14
    for col_idx in range(2, 2 + len(regions)):
        ws_sum.column_dimensions[get_column_letter(col_idx)].width = 13

    wb.save(output_path)
    print(f"\n✅ 엑셀 파일 저장 완료: {output_path}")


def main():
    print("=" * 60)
    print("KAMIS 찹쌀 2025년 일별 중도매인 판매가격 수집")
    print("  품목: 찹쌀 | 등급: 상품 | 단위: 40kg")
    print("=" * 60)

    # API 키 확인
    if CERT_KEY == "YOUR_API_KEY_HERE":
        print("\n⚠️  KAMIS Open API 인증키가 설정되지 않았습니다.")
        print("   1. https://www.kamis.or.kr 접속 후 회원가입")
        print("   2. 고객센터 > Open-API > 인증키 발급 신청")
        print("   3. 이 파일 상단 CERT_KEY / CERT_ID 변수에 입력")
        print("\n   [대안] 웹사이트 직접 조회 방식으로 시도합니다...\n")
        all_data = fetch_via_website_period()
    else:
        print("\n[1단계] 전 지역 일별 가격 수집 중...\n")
        all_data = fetch_all_regions()

    if not all_data:
        print("\n❌ 데이터를 가져오지 못했습니다.")
        print("   - KAMIS 웹사이트(www.kamis.or.kr)에서 직접 엑셀 다운로드를 이용하세요.")
        print("   - 또는 Open API 인증키를 발급받아 CERT_KEY에 입력하세요.")
        sys.exit(1)

    print(f"\n[2단계] 총 {len(all_data)}일치 데이터 수집 완료")
    print("[3단계] 엑셀 파일 생성 중...")

    output = "찹쌀_일별시세_2025_상품_40kg.xlsx"
    create_excel(all_data, output)

    total = sum(1 for d in all_data.values() for v in d.values() if v is not None)
    print(f"       수집된 가격 데이터: {total}건")
    print(f"       저장 위치: {output}")


if __name__ == "__main__":
    main()
