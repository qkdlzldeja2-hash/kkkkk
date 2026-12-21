#!/usr/bin/env python3
"""
건설공사 재료원(아스콘·레미콘·골재·석산골재) 기초조사 자동화 스크립트 (v4)
- 레미콘: 한국레미콘공업협동조합연합회(e-remicon.or.kr) 공식 전국 조합원사 공장 DB 실시간 연동
- 아스콘·골재·석산골재: 카카오 로컬 격자 검색(화이트리스트 제조공장 필터) + 공공데이터 CSV 연동
- 전 품목: 카카오모빌리티 자동차 길찾기 API로 실제 도로 운반거리(km)·소요시간(분) 산출
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import time
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import quote
from typing import Any, Dict, List, Optional, Tuple

import folium
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import requests


# =============================================================================
# 1. 기본 설정 및 키워드
# =============================================================================
DEFAULT_CONFIG = {
    "kakao_api_key": os.getenv("KAKAO_REST_API_KEY", ""),
    "site_address": "충청남도 천안시 동남구 목천읍 삼성리 100",
    "site_name": "건설공사 현장",
    "radius_km": 30.0,
    "quarry_csv": None,
    "factory_csv": None,
    "output_dir": "./survey_output",
    "cache_file": "./geocode_cache.json",
    "max_directions_per_category": 40,
    "filter_mode": "strict",
    "use_krmc_remicon": True,
}

MATERIAL_CATEGORIES: Dict[str, Dict[str, Any]] = {
    "아스콘": {
        "keywords": ["아스콘공장", "아스콘 플랜트", "아스콘", "아스팔트콘크리트"],
        "factory_terms": ["아스콘", "아스팔트 콘크리트", "아스팔트콘크리트"],
        "color": "#D9534F",
        "folium_color": "red",
        "max_good_km": 30.0,
        "max_warn_km": 50.0,
    },
    "레미콘": {
        "keywords": ["레미콘공장", "레미콘 제1공장", "레미콘"],
        "factory_terms": ["레미콘", "레디믹스트"],
        "color": "#0275D8",
        "folium_color": "blue",
        "max_good_min": 60.0,
        "max_warn_min": 90.0,
    },
    "골재": {
        "keywords": ["골재공장", "쇄석장", "골재"],
        "factory_terms": ["골재", "쇄석"],
        "color": "#5CB85C",
        "folium_color": "green",
        "max_good_km": 35.0,
        "max_warn_km": 55.0,
    },
    "석산골재": {
        "keywords": ["석산", "채석장", "쇄석장", "쇄골재"],
        "factory_terms": ["석산", "채석", "쇄골재"],
        "color": "#F0AD4E",
        "folium_color": "orange",
        "max_good_km": 40.0,
        "max_warn_km": 60.0,
    },
    "순환골재": {
        "keywords": ["순환골재", "순환골재공장", "재생골재"],
        "factory_terms": ["순환골재", "재생골재"],
        "color": "#8E44AD",
        "folium_color": "purple",
        "max_good_km": 35.0,
        "max_warn_km": 55.0,
    },
    "건설폐기물": {
        "keywords": ["건설폐기물 중간처리", "건설폐기물처리장", "건설폐기물"],
        "factory_terms": ["건설폐기물", "폐기물중간처리", "폐기물처리"],
        "color": "#795548",
        "folium_color": "darkred",
        "max_good_km": 35.0,
        "max_warn_km": 55.0,
    },
}

EXCLUDE_GENERAL_KEYWORDS = [
    "공인중개사", "부동산", "식당", "카페", "편의점", "주유소",
    "아파트", "빌라", "모텔", "호텔", "주차장", "버스정류장",
    "조합", "협회", "연합회", "병원", "의원", "약국", "학교", "교회",
]

HARD_OFFICE_KEYWORDS = [
    "본사", "사무실", "사무소", "영업소", "영업부", "지사", "지점",
    "출장소", "연구소", "기술연구소", "홍보관", "전시장", "대리점", "특판",
    "본점", "사옥", "센터", "팀", "본부",
]

EXCLUDE_NON_PLANT_KEYWORDS = [
    "물류", "운송", "운수", "통운", "화물", "배차", "펌프카", "중기", "크레인",
    "임대", "렌탈", "유통", "상사", "무역", "도매", "판매", "건재", "철물",
    "자재백화점", "건축자재", "종합건설", "건설", "토건", "엔지니어링", "설계",
    "감리", "컨설팅", "인력", "용역", "철거", "스크랩", "고물상", "행정사",
]

EXPLICIT_PLANT_NAME_KEYWORDS = [
    "공장", "플랜트", "채석장", "쇄석장", "석산", "크라샤", "크러셔",
    "배치플랜트", "B/P", "사업장", "생산기지", "야적장",
    "순환골재", "재생골재", "중간처리", "폐기물처리", "처리장",
    "사토장", "토취장", "토사장", "반입장", "성토장", "매립장", "선별장", "마사토",
]

MANUFACTURING_CATEGORY_KEYWORDS = [
    "제조", "시멘트", "콘크리트", "레미콘", "아스팔트", "아스콘",
    "골재", "석재", "광업", "채석", "산업,생산", "공장", "비금속",
    "폐기물", "재활용", "환경", "자원", "토사",
]

EXCLUDE_CATEGORY_PATTERNS = [
    "부동산", "음식점", "카페", "숙박", "주차장", "교통,수송", "물류", "운송",
    "기업빌딩", "오피스", "도소매", "철물", "건재", "건축자재", "인테리어",
    "협회,단체", "전문대행", "컨설팅", "설계", "엔지니어링", "중장비",
    "건설회사", "종합건설", "건축,토목", "서비스,산업",
]

OFFICE_ADDRESS_REGEX = re.compile(
    r"(\d+\s*층|\d+\s*호|제?[가-힣a-zA-Z]?\d+호|\d+\s*동\s*\d+|지하\s*\d+|B\d+|\d+F\b|빌딩|타워|오피스|씨티텔|시티텔|지식산업|비즈니스센터|테크노|프라자|플라자|상가|아파트|빌라|맨션|멘션|원룸|주택|하우스|팰리스|하이츠|리젠시|센트럴|스퀘어|아케이드|회관|코아|아이테코|밸리|사옥|주상복합|근린생활|테헤란로|여의대로|세종대로|종로)"
)

OFFICE_BUILDING_NAME_REGEX = re.compile(
    r"(빌딩|타워|오피스|상가|아파트|빌라|맨션|멘션|프라자|플라자|센터|밸리|하우스|팰리스|하이츠|스퀘어|회관|테코|파크|리빙텔|원룸|모텔|호텔|은행|병원|의원|교회|학교|주민센터|읍사무소|면사무소|시청|군청|구청|코아|아케이드|주상복합)"
)

PLANT_BUILDING_NAME_REGEX = re.compile(
    r"(공장|플랜트|석산(?!업)|채석|쇄석|골재|크라샤|크러셔|파쇄|선별|야적장|산업단지|산단|농공단지|석재단지|레미콘|아스콘)"
)

TOCYCLE_PLANT_NAME_REGEX = re.compile(
    r"(크라샤|크러셔|쇄석|파쇄|선별|석산(?!업)|채석|골재|순환|재생|석재|스톤|모래|자갈|공장|플랜트|채취장|야적장|광업|광산(?!업)|석회|레미콘|아스콘|콘크리트|환경|자원)"
)

TOCYCLE_EXPLICIT_PLANT_REGEX = re.compile(
    r"(크라샤|크러셔|쇄석|파쇄|선별|골재|공장|플랜트|채석장|석산(?!업))"
)

TOCYCLE_IND_SITE_REGEX = re.compile(
    r"(산업단지|산단|농공단지|석재단지|공단|공업단지|공장)"
)

TOCYCLE_NON_PLANT_NAME_REGEX = re.compile(
    r"(본사|사무실|사무소|영업소|지사|지점|출장소|연구소|대리점|해운|선박|해상|항만|물류|운송|운수|통운|중기|크레인|임대|렌탈|유통|상사|무역|도매|판매|건재|철물|종합건설|건설|토건|엔지니어링|이앤씨|E&C|설계|감리|컨설팅|인력|용역|철거|TEST|테스트)",
    re.IGNORECASE,
)

INDUSTRIAL_OR_RURAL_ADDR_REGEX = re.compile(
    r"(읍\s|면\s|리\s|산\s*\d+|산업단지|산단|농공단지|석재단지|공단|공업|기계단지|물류단지)"
)


def is_office_building_name(building_name: str) -> bool:
    """카카오 지오코딩 건물명이 일반 사무실·상가·주거용 건물인지 판정합니다."""
    bname = str(building_name or "").strip()
    if not bname:
        return False
    if PLANT_BUILDING_NAME_REGEX.search(bname):
        return False
    return bool(OFFICE_BUILDING_NAME_REGEX.search(bname))


def is_tocycle_valid_site(
    raw_type: str,
    name: str,
    address: str,
    building_name: str = "",
    filter_mode: str = "strict",
) -> bool:
    """
    토석정보공유시스템(TOCYCLE) 데이터를 용도별로 정밀 필터링합니다.
    - 사토장(토사 반입)·토취장(토사 반출/공급): 사무실/상가 건물 주소만 제외하고 등록 현장 유지
    - 순환골재: 사무실·비생산 중개/운송 업체 제외, 실제 파쇄·선별 공장 유지
    - 골재업체: 임야주소 여부와 무관하게 사무실·건설·엔지니어링·운송사를 제외하고
      크라샤·쇄석·파쇄·골재생산 공장 및 산업단지 입주 공장만 선별
    """
    mode = filter_mode or "strict"
    if mode == "off":
        return True

    type_str = str(raw_type or "").strip()
    name_str = str(name or "").strip()
    addr_str = str(address or "").strip()
    bname_str = str(building_name or "").strip()
    if not name_str or not addr_str:
        return False
    if "test" in name_str.lower() or "테스트" in name_str:
        return False
    if OFFICE_ADDRESS_REGEX.search(addr_str):
        return False
    if is_office_building_name(bname_str):
        return False

    # 사토장(흙 반입)·토취장(흙 반출/공급)은 실제 등록된 토사 현장이므로 공장 키워드 없이도 유지
    if "사토" in type_str or "토취" in type_str:
        return True

    if mode == "normal":
        return not any(w in name_str for w in HARD_OFFICE_KEYWORDS)

    # strict 모드: 비생산(건설·엔지니어링·운송·유통·사무실) 제외
    if TOCYCLE_NON_PLANT_NAME_REGEX.search(name_str) and not TOCYCLE_EXPLICIT_PLANT_REGEX.search(name_str):
        return False

    # 순환골재업체는 건설폐기물 파쇄(크라샤) 생산공장이므로 사무실 제외 후 통과
    if "순환" in type_str:
        return True

    # 골재업체: 실제 골재생산공장 키워드 또는 산업단지/공장 입지 필수 (임야주소만으로 통과시키지 않음)
    if TOCYCLE_PLANT_NAME_REGEX.search(name_str) or TOCYCLE_IND_SITE_REGEX.search(addr_str):
        return True
    if bname_str and PLANT_BUILDING_NAME_REGEX.search(bname_str):
        return True
    return False


# =============================================================================
# 2. 데이터 구조 및 유틸리티
# =============================================================================
@dataclass
class MaterialSource:
    category: str
    name: str
    address: str
    lat: float
    lng: float
    phone: str = ""
    source_type: str = "카카오맵"
    place_url: str = ""
    permit_purpose: str = ""
    permit_area_m2: Optional[float] = None
    permit_volume: Optional[float] = None
    straight_km: float = 0.0
    drive_km: Optional[float] = None
    drive_min: Optional[float] = None
    feasibility: str = "확인필요"
    extra_note: str = ""
    hourly_capacity_m3: Optional[float] = None
    mixer_trucks: Optional[int] = None


def haversine_km(lat1: float, lng1: float, lat2: float, lng2: float) -> float:
    r = 6371.0088
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lng2 - lng1)
    a = (
        math.sin(dphi / 2) ** 2
        + math.cos(phi1) * math.cos(phi2) * math.sin(dlambda / 2) ** 2
    )
    return 2 * r * math.atan2(math.sqrt(a), math.sqrt(1 - a))


def normalize_name(name: str) -> str:
    s = str(name or "").strip().lower()
    s = re.sub(r"\(주\)|주식회사|㈜|\(유\)|유한회사|합자회사", "", s)
    s = re.sub(r"[^0-9a-z가-힣]", "", s)
    return s


def read_korean_csv(path: str | Path) -> pd.DataFrame:
    for enc in ("utf-8-sig", "cp949", "euc-kr", "utf-8"):
        try:
            return pd.read_csv(path, encoding=enc, low_memory=False)
        except UnicodeDecodeError:
            continue
    raise ValueError(f"CSV 파일 인코딩을 판별할 수 없습니다: {path}")


def pick_column(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    for col in candidates:
        if col in df.columns:
            return col
    for col in df.columns:
        for cand in candidates:
            if cand in col:
                return col
    return None


def safe_float(value: Any) -> Optional[float]:
    try:
        if pd.isna(value):
            return None
        s = str(value).replace(",", "").strip()
        return float(s) if s else None
    except (ValueError, TypeError):
        return None


def is_noise_place(
    name: str,
    category_name: str = "",
    address: str = "",
    strict_plant_only: bool = True,
    filter_mode: Optional[str] = None,
) -> bool:
    mode = filter_mode or ("strict" if strict_plant_only else "off")
    name_str = str(name or "").strip()
    cat_str = str(category_name or "").strip()
    addr_str = str(address or "").strip()
    combined = f"{name_str} {cat_str}"

    if any(bad in combined for bad in EXCLUDE_GENERAL_KEYWORDS):
        return True
    if mode == "off":
        return False
    if any(w in name_str for w in HARD_OFFICE_KEYWORDS):
        return True
    if addr_str and OFFICE_ADDRESS_REGEX.search(addr_str):
        return True

    has_explicit_plant = any(pk in name_str for pk in EXPLICIT_PLANT_NAME_KEYWORDS)
    has_non_plant_name = any(nk in name_str for nk in EXCLUDE_NON_PLANT_KEYWORDS)
    has_excluded_cat = bool(cat_str and any(c in cat_str for c in EXCLUDE_CATEGORY_PATTERNS))

    if (has_non_plant_name or has_excluded_cat) and not has_explicit_plant:
        return True
    if mode == "normal":
        return False
    if has_explicit_plant:
        return False

    is_industrial_or_rural = bool(addr_str and INDUSTRIAL_OR_RURAL_ADDR_REGEX.search(addr_str))
    is_mfg_category = bool(cat_str and any(mc in cat_str for mc in MANUFACTURING_CATEGORY_KEYWORDS))
    if is_industrial_or_rural and is_mfg_category:
        return False

    return True


# =============================================================================
# 3. 한국레미콘공업협동조합연합회(e-remicon.or.kr) 공식 전국 레미콘 DB 연동
# =============================================================================
KRMC_BASE_URL = "http://www.e-remicon.or.kr:8089"
KRMC_MAP_PAGE = f"{KRMC_BASE_URL}/krmc/member/countryMap"
KRMC_LIST_URL = f"{KRMC_BASE_URL}/krmc/member/cty_getRmcList"
KRMC_MAP_URL = f"{KRMC_BASE_URL}/krmc/member/cty_getRmcMap"
KRMC_INFO_URL = f"{KRMC_BASE_URL}/krmc/member/cty_getRmcInfo"


def _extract_krmc_url(html: str, endpoint_name: str, default_url: str) -> str:
    """HTML 스크립트 내 실제 URL(;jsessionid 포함)을 동적으로 추출합니다."""
    m = re.search(rf'["\'](/krmc/member/{endpoint_name}[^"\']*)["\']', html)
    if m:
        return f"{KRMC_BASE_URL}{m.group(1)}"
    return default_url


def fetch_krmc_remicon_sources(
    site_lat: float,
    site_lng: float,
    radius_km: float,
    api: Optional["KakaoAPIClient"] = None,
    site_sido: str = "",
    timeout: int = 15,
) -> Tuple[List[MaterialSource], Optional[str]]:
    """
    한국레미콘공업협동조합연합회 전국레미콘업체현황 사이트에서
    반경 내 공식 레미콘 조합원사(생산공장) 목록을 가져옵니다.
    1차: cty_getRmcMap(좌표 일괄 조회) 시도
    2차: 404 등 실패 시 cty_getRmcInfo(지역 조합원 목록 테이블) + 카카오 지오코딩 자동 대체
    """
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
            )
        }
    )

    try:
        # 1) 페이지 접속해 세션 쿠키 및 실제 AJAX URL(;jsessionid 포함) 추출
        page_resp = session.get(KRMC_MAP_PAGE, timeout=timeout)
        page_resp.raise_for_status()
        html = page_resp.text

        list_url = _extract_krmc_url(html, "cty_getRmcList", KRMC_LIST_URL)
        map_url = _extract_krmc_url(html, "cty_getRmcMap", KRMC_MAP_URL)
        info_url = _extract_krmc_url(html, "cty_getRmcInfo", KRMC_INFO_URL)

        ajax_headers = {
            "Referer": KRMC_MAP_PAGE,
            "Origin": KRMC_BASE_URL,
            "X-Requested-With": "XMLHttpRequest",
        }

        # 2) 전국 조합 목록 조회
        list_resp = session.post(list_url, data={"rmcId": 977}, headers=ajax_headers, timeout=timeout)
        list_resp.raise_for_status()
        list_json = list_resp.json()
        coops = list_json.get("dat", [])
        if str(list_json.get("rstCd")) != "200" or not coops:
            return [], "레미콘연합회 조합 목록 응답이 비정상입니다."

        all_opts = [x for x in coops if x.get("CPN_ID") == "LTE="]
        target = all_opts[0] if all_opts else coops[0]
        cpn_id = target.get("CPN_ID", "LTE=")
        co_seq = target.get("CO_SEQ", "")
        li_tf = target.get("LI_TF", "")

        # 3) 1차 시도: cty_getRmcMap 좌표 일괄 조회
        map_data = None
        try:
            map_resp = session.post(
                map_url,
                data={
                    "companyId": cpn_id,
                    "searchCondText": "",
                    "coSeq": co_seq,
                    "liTF": li_tf,
                },
                headers=ajax_headers,
                timeout=timeout,
            )
            if map_resp.ok:
                mj = map_resp.json()
                if str(mj.get("rstCd")) == "200" and mj.get("dat"):
                    map_data = mj["dat"]
        except requests.RequestException:
            map_data = None

        sources: List[MaterialSource] = []

        if map_data:
            nearby_raw: List[Dict[str, Any]] = []
            for row in map_data:
                lat = safe_float(row.get("CPN_LTTD"))
                lng = safe_float(row.get("CPN_LGTD"))
                if lat is None or lng is None or lat == 0 or lng == 0:
                    continue
                dist = haversine_km(site_lat, site_lng, lat, lng)
                if dist <= radius_km:
                    nearby_raw.append(
                        {
                            "name": str(row.get("CPN_NM") or "").strip(),
                            "lat": lat,
                            "lng": lng,
                            "straight_km": round(dist, 2),
                        }
                    )

            for item in sorted(nearby_raw, key=lambda x: x["straight_km"]):
                addr, phone, extra_parts = "", "", []
                try:
                    info_resp = session.post(
                        info_url,
                        data={
                            "companyId": cpn_id,
                            "start": 1,
                            "length": 10,
                            "searchCondText": item["name"],
                            "CoSeq": co_seq,
                            "LiTF": li_tf,
                        },
                        headers=ajax_headers,
                        timeout=10,
                    )
                    if info_resp.ok:
                        ij = info_resp.json()
                        for info_row in ij.get("dat", []):
                            if str(info_row.get("CPN_NM") or "").strip() == item["name"]:
                                addr = str(info_row.get("CPN_ADDR") or "").strip()
                                phone = str(info_row.get("CPN_TEL") or "").strip()
                                fax = str(info_row.get("CPN_FAX") or "").strip()
                                ceo = str(info_row.get("BS_NM") or "").strip()
                                if ceo:
                                    extra_parts.append(f"대표: {ceo}")
                                if fax:
                                    extra_parts.append(f"FAX: {fax}")
                                break
                except requests.RequestException:
                    pass

                kakao_map_link = f"https://map.kakao.com/link/map/{item['name']},{item['lat']},{item['lng']}"
                sources.append(
                    MaterialSource(
                        category="레미콘",
                        name=item["name"],
                        address=addr or f"좌표({item['lat']:.5f}, {item['lng']:.5f})",
                        lat=item["lat"],
                        lng=item["lng"],
                        phone=phone,
                        source_type="레미콘연합회(공식)",
                        place_url=kakao_map_link,
                        straight_km=item["straight_km"],
                        extra_note=" / ".join(extra_parts),
                    )
                )
                time.sleep(0.03)
            return sources, None

        # 4) 2차 대체: cty_getRmcMap이 404일 때 cty_getRmcInfo(업체 목록 테이블) + 카카오 지오코딩 사용
        if api is None:
            return [], "레미콘연합회 지도 API(404) 대체 조회에 카카오 API 클라이언트가 필요합니다."

        neighbors = get_neighbor_sidos(site_sido)
        target_coops = []
        for c in coops:
            if c.get("CPN_ID") == "LTE=":
                continue
            cname = str(c.get("FULL_COMPANY_NM") or "")
            if not neighbors or any(nb in cname for nb in neighbors):
                target_coops.append(c)
        if not target_coops:
            target_coops = [target]

        seen_rows = set()
        for coop in target_coops:
            page = 1
            while page <= 15:
                info_resp = session.post(
                    info_url,
                    data={
                        "companyId": coop.get("CPN_ID", "LTE="),
                        "start": page,
                        "length": 100,
                        "searchCondText": "",
                        "CoSeq": coop.get("CO_SEQ", ""),
                        "LiTF": coop.get("LI_TF", ""),
                    },
                    headers=ajax_headers,
                    timeout=timeout,
                )
                if not info_resp.ok:
                    break
                ij = info_resp.json()
                rows = ij.get("dat", [])
                if not rows:
                    break

                for row in rows:
                    name = str(row.get("CPN_NM") or "").strip()
                    addr = str(row.get("CPN_ADDR") or "").strip()
                    if not name or not addr:
                        continue
                    key = (name, addr)
                    if key in seen_rows:
                        continue
                    seen_rows.add(key)

                    geo = api.geocode(addr)
                    if not geo:
                        continue
                    dist = haversine_km(site_lat, site_lng, geo["lat"], geo["lng"])
                    if dist > radius_km:
                        continue

                    phone = str(row.get("CPN_TEL") or "").strip()
                    fax = str(row.get("CPN_FAX") or "").strip()
                    ceo = str(row.get("BS_NM") or "").strip()
                    extra_parts = []
                    if ceo:
                        extra_parts.append(f"대표: {ceo}")
                    if fax:
                        extra_parts.append(f"FAX: {fax}")

                    kakao_map_link = f"https://map.kakao.com/link/map/{name},{geo['lat']},{geo['lng']}"
                    sources.append(
                        MaterialSource(
                            category="레미콘",
                            name=name,
                            address=addr,
                            lat=geo["lat"],
                            lng=geo["lng"],
                            phone=phone,
                            source_type="레미콘연합회(공식)",
                            place_url=kakao_map_link,
                            straight_km=round(dist, 2),
                            extra_note=" / ".join(extra_parts),
                        )
                    )

                tot_cnt = int(rows[0].get("TOT_CNT") or 0)
                if page * 100 >= tot_cnt:
                    break
                page += 1
                time.sleep(0.05)

        api.save_cache()
        if not sources:
            return [], "레미콘연합회 목록 API에서 반경 내 업체를 찾지 못했습니다."
        return sources, None

    except requests.RequestException as exc:
        return [], f"레미콘연합회(e-remicon.or.kr) 서버 연결 오류: {exc}"


# =============================================================================
# 4. 카카오 로컬 & 모빌리티 API 클라이언트
# =============================================================================
class KakaoAPIClient:
    LOCAL_ADDRESS_URL = "https://dapi.kakao.com/v2/local/search/address.json"
    LOCAL_KEYWORD_URL = "https://dapi.kakao.com/v2/local/search/keyword.json"
    MOBILITY_DIRECTIONS_URL = "https://apis-navi.kakaomobility.com/v1/directions"

    def __init__(self, rest_api_key: str, cache_path: str | Path = "./geocode_cache.json"):
        if not rest_api_key:
            raise ValueError(
                "카카오 REST API 키가 필요합니다. "
                "환경변수 KAKAO_REST_API_KEY를 설정하거나 --api-key 옵션을 전달하세요."
            )
        self.headers = {"Authorization": f"KakaoAK {rest_api_key}"}
        self.session = requests.Session()
        self.session.headers.update(self.headers)
        self.cache_path = Path(cache_path)
        self.geocode_cache: Dict[str, Optional[Dict[str, Any]]] = self._load_cache()

    def _load_cache(self) -> Dict[str, Optional[Dict[str, Any]]]:
        if self.cache_path.exists():
            try:
                return json.loads(self.cache_path.read_text(encoding="utf-8"))
            except json.JSONDecodeError:
                return {}
        return {}

    def save_cache(self) -> None:
        self.cache_path.parent.mkdir(parents=True, exist_ok=True)
        self.cache_path.write_text(
            json.dumps(self.geocode_cache, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def geocode(self, address: str) -> Optional[Dict[str, Any]]:
        clean_addr = re.sub(r"\s+", " ", str(address or "")).strip()
        if not clean_addr:
            return None
        if clean_addr in self.geocode_cache:
            return self.geocode_cache[clean_addr]

        res = self._get(self.LOCAL_ADDRESS_URL, {"query": clean_addr, "size": 1})
        docs = res.get("documents", []) if res else []

        if not docs:
            res = self._get(self.LOCAL_KEYWORD_URL, {"query": clean_addr, "size": 1})
            docs = res.get("documents", []) if res else []

        if not docs:
            self.geocode_cache[clean_addr] = None
            return None

        doc = docs[0]
        road_info = doc.get("road_address") or {}
        jibun_info = doc.get("address") or {}
        addr_info = jibun_info or road_info or {}
        result = {
            "lat": float(doc["y"]),
            "lng": float(doc["x"]),
            "sido": addr_info.get("region_1depth_name", ""),
            "sigungu": addr_info.get("region_2depth_name", ""),
            "address": doc.get("road_address_name")
            or doc.get("address_name")
            or clean_addr,
            "building_name": str(road_info.get("building_name") or "").strip(),
        }
        self.geocode_cache[clean_addr] = result
        return result

    def search_keyword_grid(
        self,
        center_lat: float,
        center_lng: float,
        radius_km: float,
        keyword: str,
    ) -> List[Dict[str, Any]]:
        cell_radius_km = min(radius_km, 15.0) if radius_km > 15.0 else radius_km
        step_km = cell_radius_km * 1.35

        lat_deg_per_km = 1.0 / 111.32
        lng_deg_per_km = 1.0 / (111.32 * math.cos(math.radians(center_lat)))

        n_steps = max(0, math.ceil(radius_km / step_km)) if radius_km > 15.0 else 0
        grid_points: List[Tuple[float, float]] = []
        for i in range(-n_steps, n_steps + 1):
            for j in range(-n_steps, n_steps + 1):
                pt_lat = center_lat + (i * step_km * lat_deg_per_km)
                pt_lng = center_lng + (j * step_km * lng_deg_per_km)
                if haversine_km(center_lat, center_lng, pt_lat, pt_lng) <= radius_km + cell_radius_km:
                    grid_points.append((pt_lat, pt_lng))

        seen_ids = set()
        results: List[Dict[str, Any]] = []
        radius_m = int(min(cell_radius_km * 1000, 20000))

        for pt_lat, pt_lng in grid_points:
            for page in range(1, 4):
                params = {
                    "query": keyword,
                    "x": f"{pt_lng:.7f}",
                    "y": f"{pt_lat:.7f}",
                    "radius": radius_m,
                    "page": page,
                    "size": 15,
                    "sort": "distance",
                }
                data = self._get(self.LOCAL_KEYWORD_URL, params)
                if not data:
                    break

                for doc in data.get("documents", []):
                    pid = doc.get("id")
                    if pid in seen_ids:
                        continue
                    lat, lng = float(doc["y"]), float(doc["x"])
                    dist = haversine_km(center_lat, center_lng, lat, lng)
                    if dist <= radius_km:
                        seen_ids.add(pid)
                        results.append(doc)

                if data.get("meta", {}).get("is_end", True):
                    break
                time.sleep(0.08)

        return results

    def get_driving_route(
        self,
        origin_lat: float,
        origin_lng: float,
        dest_lat: float,
        dest_lng: float,
        priority: str = "RECOMMEND",
    ) -> Tuple[Optional[float], Optional[float]]:
        params = {
            "origin": f"{origin_lng:.7f},{origin_lat:.7f}",
            "destination": f"{dest_lng:.7f},{dest_lat:.7f}",
            "priority": priority,
            "summary": "true",
        }
        data = self._get(self.MOBILITY_DIRECTIONS_URL, params)
        if not data:
            return None, None

        routes = data.get("routes", [])
        if not routes or routes[0].get("result_code") != 0:
            return None, None

        summary = routes[0].get("summary", {})
        dist_m = summary.get("distance")
        dur_s = summary.get("duration")
        if dist_m is None or dur_s is None:
            return None, None
        return round(dist_m / 1000.0, 2), round(dur_s / 60.0, 1)

    def _get(self, url: str, params: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        try:
            resp = self.session.get(url, params=params, timeout=10)
            if resp.status_code == 429:
                time.sleep(1.0)
                resp = self.session.get(url, params=params, timeout=10)
            resp.raise_for_status()
            return resp.json()
        except requests.RequestException as exc:
            print(f"[API 경고] {url} 호출 실패: {exc}")
            return None


# =============================================================================
# 5. 공공데이터 CSV 로더
# =============================================================================
def get_neighbor_sidos(sido: str) -> List[str]:
    sido_aliases = {
        "서울": ["서울", "서울특별시"],
        "인천": ["인천", "인천광역시"],
        "경기": ["경기", "경기도"],
        "강원": ["강원", "강원도", "강원특별자치도"],
        "충북": ["충북", "충청북도"],
        "충남": ["충남", "충청남도"],
        "대전": ["대전", "대전광역시"],
        "세종": ["세종", "세종특별자치시"],
        "전북": ["전북", "전라북도", "전북특별자치도"],
        "전남": ["전남", "전라남도"],
        "광주": ["광주", "광주광역시"],
        "경북": ["경북", "경상북도"],
        "대구": ["대구", "대구광역시"],
        "경남": ["경남", "경상남도"],
        "부산": ["부산", "부산광역시"],
        "울산": ["울산", "울산광역시"],
        "제주": ["제주", "제주특별자치도"],
    }
    sido_map = {
        "서울": ["서울", "경기", "인천"],
        "인천": ["인천", "경기", "서울"],
        "경기": ["경기", "서울", "인천", "강원", "충북", "충남"],
        "강원": ["강원", "경기", "충북", "경북"],
        "충북": ["충북", "경기", "강원", "충남", "대전", "세종", "경북", "전북"],
        "충남": ["충남", "경기", "충북", "대전", "세종", "전북"],
        "대전": ["대전", "충남", "충북", "세종", "전북"],
        "세종": ["세종", "충남", "충북", "대전"],
        "전북": ["전북", "충남", "충북", "전남", "경남", "경북"],
        "전남": ["전남", "광주", "전북", "경남"],
        "광주": ["광주", "전남", "전북"],
        "경북": ["경북", "대구", "강원", "충북", "전북", "경남", "울산"],
        "대구": ["대구", "경북", "경남"],
        "경남": ["경남", "부산", "울산", "대구", "경북", "전북", "전남"],
        "부산": ["부산", "경남", "울산"],
        "울산": ["울산", "부산", "경남", "경북"],
        "제주": ["제주"],
    }
    matched_key = None
    for key, aliases in sido_aliases.items():
        if any(alias in sido for alias in aliases):
            matched_key = key
            break
    if not matched_key:
        return []
    expanded: List[str] = []
    for nb in sido_map[matched_key]:
        for alias in sido_aliases.get(nb, [nb]):
            if alias not in expanded:
                expanded.append(alias)
    return expanded


def load_quarry_csv(
    csv_path: str | Path,
    api: KakaoAPIClient,
    site_lat: float,
    site_lng: float,
    site_sido: str,
    radius_km: float,
) -> List[MaterialSource]:
    df = read_korean_csv(csv_path)
    col_name = pick_column(df, ["토석채취허가업소명", "업체명", "업소명"])
    col_sido = pick_column(df, ["시도명", "시도"])
    col_permit_road = pick_column(df, ["허가지도로명주소"])
    col_permit_jibun = pick_column(df, ["허가지지번주소"])
    col_addr_road = pick_column(df, ["소재지도로명주소", "도로명주소"])
    col_addr_jibun = pick_column(df, ["소재지지번주소", "지번주소"])
    col_phone = pick_column(df, ["허가지사무실연락처", "전화번호", "연락처"])
    col_purpose = pick_column(df, ["토석채취용도", "채취용도"])
    col_area = pick_column(df, ["허가면적"])
    col_vol = pick_column(df, ["허가량"])

    if not col_name:
        return []

    neighbors = get_neighbor_sidos(site_sido)
    if col_sido and neighbors:
        pattern = "|".join(neighbors)
        df = df[df[col_sido].astype(str).str.contains(pattern, na=False)]

    if col_purpose:
        mask = df[col_purpose].astype(str).str.contains("쇄골재|토목|골재", na=False)
        if mask.any():
            df = df[mask]

    sources: List[MaterialSource] = []
    for _, row in df.iterrows():
        raw_addr = ""
        for col in (col_permit_road, col_permit_jibun, col_addr_road, col_addr_jibun):
            if col and pd.notna(row.get(col)) and str(row[col]).strip():
                raw_addr = str(row[col]).strip()
                break
        if not raw_addr:
            continue

        geo_query = re.sub(r"외\s*\d+필.*$|등\s*\d+필.*$", "", raw_addr).strip()
        geo = api.geocode(geo_query)
        if not geo:
            continue

        dist = haversine_km(site_lat, site_lng, geo["lat"], geo["lng"])
        if dist > radius_km:
            continue

        sources.append(
            MaterialSource(
                category="석산골재",
                name=str(row[col_name]).strip(),
                address=raw_addr,
                lat=geo["lat"],
                lng=geo["lng"],
                phone=str(row[col_phone]).strip() if col_phone and pd.notna(row.get(col_phone)) else "",
                source_type="공공데이터(토석채취허가)",
                permit_purpose=str(row[col_purpose]).strip() if col_purpose and pd.notna(row.get(col_purpose)) else "",
                permit_area_m2=safe_float(row.get(col_area)) if col_area else None,
                permit_volume=safe_float(row.get(col_vol)) if col_vol else None,
                straight_km=round(dist, 2),
            )
        )

    api.save_cache()
    return sources


def load_factory_csv(
    csv_path: str | Path,
    api: KakaoAPIClient,
    site_lat: float,
    site_lng: float,
    site_sido: str,
    radius_km: float,
) -> List[MaterialSource]:
    df = read_korean_csv(csv_path)
    col_name = pick_column(df, ["회사명", "업체명", "공장명"])
    col_addr = pick_column(df, ["공장주소", "소재지도로명주소", "도로명주소", "소재지"])
    col_prod = pick_column(df, ["생산품", "주생산품", "업종명"])
    col_phone = pick_column(df, ["전화번호", "대표전화번호", "연락처"])

    if not col_name or not col_addr or not col_prod:
        return []

    neighbors = get_neighbor_sidos(site_sido)
    if neighbors:
        pattern = "|".join(neighbors)
        df = df[df[col_addr].astype(str).str.contains(pattern, na=False)]

    all_terms = [t for cfg in MATERIAL_CATEGORIES.values() for t in cfg["factory_terms"]]
    term_pattern = "|".join(set(all_terms))
    df = df[df[col_prod].astype(str).str.contains(term_pattern, na=False)]

    sources: List[MaterialSource] = []
    for _, row in df.iterrows():
        prod_text = str(row[col_prod])
        matched_cat = None
        for cat, cfg in MATERIAL_CATEGORIES.items():
            if any(t in prod_text for t in cfg["factory_terms"]):
                matched_cat = cat
                break
        if not matched_cat:
            continue

        raw_addr = str(row[col_addr]).strip()
        geo = api.geocode(raw_addr)
        if not geo:
            continue

        dist = haversine_km(site_lat, site_lng, geo["lat"], geo["lng"])
        if dist > radius_km:
            continue

        sources.append(
            MaterialSource(
                category=matched_cat,
                name=str(row[col_name]).strip(),
                address=raw_addr,
                lat=geo["lat"],
                lng=geo["lng"],
                phone=str(row[col_phone]).strip() if col_phone and pd.notna(row.get(col_phone)) else "",
                source_type="공공데이터(등록공장)",
                extra_note=f"생산품: {prod_text[:60]}",
                straight_km=round(dist, 2),
            )
        )

    api.save_cache()
    return sources




def _classify_tocycle_category(type_text: str, name_text: str, extra_text: str = "") -> Optional[str]:
    """토싸이클 구분·업체명·품목 문자열을 8개 재료원 카테고리로 자동 매핑합니다."""
    combined = f"{type_text} {name_text} {extra_text}"
    if any(k in combined for k in ("토취장", "토취", "토사채취", "마사토")):
        return "토취장"
    if any(k in combined for k in ("사토장", "사토처리", "토사반입", "성토장")):
        return "사토장"
    if any(k in combined for k in ("순환골재", "재생골재")):
        return "순환골재"
    if any(k in combined for k in ("건설폐기물", "폐기물중간처리", "폐기물처리")):
        return "건설폐기물"
    if any(k in combined for k in ("석산", "채석", "쇄골재", "산림골재")):
        return "석산골재"
    if any(k in combined for k in ("아스콘", "아스팔트")):
        return "아스콘"
    if any(k in combined for k in ("레미콘", "레디믹스트")):
        return "레미콘"
    if any(k in combined for k in ("골재", "쇄석", "선별파쇄", "선별세척", "파쇄업", "석재", "모래", "자갈")):
        return "골재"
    return None


def _promote_header_row(df: pd.DataFrame) -> pd.DataFrame:
    """정부/공공기관 엑셀 상단에 제목 줄이 있는 경우 실제 헤더 행을 자동 탐지해 승격합니다."""
    if df is None or df.empty:
        return df
    header_hints = ("사업체명", "업체명", "상호", "사업장명", "소재지", "주소", "등록업종", "구분", "업종")
    cols_text = " ".join(str(c) for c in df.columns)
    if any(h in cols_text for h in header_hints):
        return df
    max_scan = min(10, len(df))
    for idx in range(max_scan):
        row_vals = [str(v).strip() for v in df.iloc[idx].tolist()]
        row_text = " ".join(row_vals)
        if sum(1 for h in header_hints if h in row_text) >= 2:
            new_df = df.iloc[idx + 1 :].copy()
            new_df.columns = [v if v and v.lower() != "nan" else f"col_{i}" for i, v in enumerate(row_vals)]
            return new_df.reset_index(drop=True)
    return df


def _parse_spreadsheetml_xml(raw_bytes: bytes) -> Optional[pd.DataFrame]:
    """한국 공공기관(.xls)에서 자주 쓰이는 Excel 2003 XML(SpreadsheetML) 형식을 파싱합니다."""
    import xml.etree.ElementTree as ET

    text = None
    for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr", "utf-16"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if not text:
        return None
    # XML 선언부 인코딩 불일치 방지
    text = re.sub(r'encoding=["\x27][^"\x27]+["\x27]', 'encoding="utf-8"', text, count=1)
    try:
        root = ET.fromstring(text.encode("utf-8"))
    except Exception:
        return None

    rows: List[List[str]] = []
    for elem in root.iter():
        tag = elem.tag.split("}")[-1].lower()
        if tag == "row":
            row_vals: List[str] = []
            for cell in elem:
                if cell.tag.split("}")[-1].lower() != "cell":
                    continue
                # ss:Index 속성(빈 셀 건너뛰기) 지원
                for k, v in cell.attrib.items():
                    if k.split("}")[-1].lower() == "index":
                        try:
                            target_idx = int(v) - 1
                            while len(row_vals) < target_idx:
                                row_vals.append("")
                        except ValueError:
                            pass
                val = "".join(cell.itertext()).strip()
                row_vals.append(val)
            if any(row_vals):
                rows.append(row_vals)

    if len(rows) < 2:
        return None
    max_len = max(len(r) for r in rows)
    padded = [r + [""] * (max_len - len(r)) for r in rows]
    df = pd.DataFrame(padded[1:], columns=padded[0])
    return _promote_header_row(df)


def _parse_html_table_bs4(raw_bytes: bytes) -> Optional[pd.DataFrame]:
    """깨진 HTML 형식 .xls 파일을 BeautifulSoup으로 직접 파싱합니다."""
    try:
        from bs4 import BeautifulSoup
    except ImportError:
        return None

    text = None
    for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr", "utf-16"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if not text:
        text = raw_bytes.decode("cp949", errors="ignore")

    soup = BeautifulSoup(text, "html.parser")
    tables = soup.find_all("table")
    best_rows: List[List[str]] = []
    for tbl in tables:
        cur_rows: List[List[str]] = []
        for tr in tbl.find_all("tr"):
            cells = [c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])]
            if any(cells):
                cur_rows.append(cells)
        if len(cur_rows) > len(best_rows):
            best_rows = cur_rows

    if len(best_rows) < 2:
        return None
    max_len = max(len(r) for r in best_rows)
    padded = [r + [""] * (max_len - len(r)) for r in best_rows]
    df = pd.DataFrame(padded[1:], columns=padded[0])
    return _promote_header_row(df)


def read_table_file(path: str | Path) -> pd.DataFrame:
    """
    CSV, Excel(.xlsx/.xls), 구형 BIFF(.xls), Excel 2003 XML(SpreadsheetML),
    HTML 표 위장 .xls, UTF-16 TSV 등 국내 공공기관 파일 형식을 모두 자동 판별해 읽습니다.
    """
    p = Path(path)
    raw = p.read_bytes()
    head = raw[:8192]
    head_lower = head.lower()
    errors: List[str] = []

    # 1) Excel 2003 XML (SpreadsheetML: <Workbook>, <Worksheet>, <Row>)
    if b"<workbook" in head_lower or b"schemas-microsoft-com:office:spreadsheet" in head_lower:
        df_xml = _parse_spreadsheetml_xml(raw)
        if df_xml is not None and not df_xml.empty:
            return df_xml

    # 2) HTML 표로 저장된 .xls/.xlsx (국내 공공기관 사이트에서 가장 흔함)
    if any(tag in head_lower for tag in (b"<html", b"<table", b"<!doctype", b"<tr", b"<meta", b"<td")):
        for enc in ("utf-8", "cp949", "euc-kr"):
            try:
                tables = pd.read_html(p, encoding=enc)
                if tables:
                    best = max(tables, key=lambda t: len(t))
                    return _promote_header_row(best)
            except Exception as e:
                errors.append(f"read_html({enc}): {e}")
        df_bs = _parse_html_table_bs4(raw)
        if df_bs is not None and not df_bs.empty:
            return df_bs

    # 3) 실제 ZIP 기반 최신 Excel (.xlsx)
    if head.startswith(b"PK\x03\x04"):
        for engine in ("openpyxl", "calamine"):
            try:
                return _promote_header_row(pd.read_excel(p, engine=engine))
            except Exception as e:
                errors.append(f"{engine}: {e}")

    # 4) 구형 OLE2 바이너리 Excel (.xls)
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        for engine in ("xlrd", "calamine"):
            try:
                return _promote_header_row(pd.read_excel(p, engine=engine))
            except Exception as e:
                errors.append(f"{engine}: {e}")

    # 5) 확장자 기반 일반 Excel 시도
    if p.suffix.lower() in (".xlsx", ".xls"):
        for engine in ("openpyxl", "xlrd", "calamine"):
            try:
                return _promote_header_row(pd.read_excel(p, engine=engine))
            except Exception as e:
                errors.append(f"{engine}: {e}")

    # 6) UTF-16 탭 구분 텍스트 (.xls로 저장된 경우) 또는 일반 CSV 시도
    for enc in ("utf-8-sig", "cp949", "euc-kr", "utf-8", "utf-16", "utf-16le", "utf-16be"):
        for sep in (",", "\t"):
            try:
                df_txt = pd.read_csv(p, encoding=enc, sep=sep, low_memory=False)
                if df_txt is not None and df_txt.shape[1] >= 2:
                    return _promote_header_row(df_txt)
            except Exception:
                continue

    # 7) 최후 수단: HTML 파서 한 번 더 시도 (파일 앞부분에 공백/주석이 8KB 이상인 경우)
    df_bs_last = _parse_html_table_bs4(raw)
    if df_bs_last is not None and not df_bs_last.empty:
        return df_bs_last

    sig = head[:16].hex()
    detail = " | ".join(errors[:2]) if errors else f"sig={sig}"
    raise ValueError(
        f"업로드한 엑셀 파일({p.name}) 형식을 자동으로 읽지 못했습니다. "
        f"컴퓨터의 엑셀(Excel)에서 이 파일을 연 뒤 [파일 → 다른 이름으로 저장 → Excel 통합 문서(*.xlsx)]로 "
        f"다시 저장해서 올려주세요. (참고: {detail})"
    )

def load_tocycle_file(
    file_path: str | Path,
    api: KakaoAPIClient,
    site_lat: float,
    site_lng: float,
    site_sido: str,
    radius_km: float,
    filter_mode: str = "strict",
    source_label: str = "토싸이클(TOCYCLE)",
) -> Tuple[List[MaterialSource], int]:
    """
    토싸이클(토석정보공유시스템)에서 내려받은 전국 업체 목록(Excel/CSV)을 읽어
    실무 사무실(빌딩·층·호수·상가·본사·영업소·운송/건설사)을 자동 제외한 뒤
    반경 내 골재·순환골재·석산골재·사토장·토취장·건설폐기물 업체만 반환합니다.
    반환값: (MaterialSource 리스트, 제외된 사무실/비생산 건수)
    """
    df = read_table_file(file_path)
    col_type = pick_column(df, ["등록업종", "구분", "업종", "분류", "업체구분", "시설구분", "유형"])
    col_name = pick_column(df, ["사업체명", "업체명", "상호", "사업장명", "회사명", "업소명", "현장명"])
    col_addr = pick_column(df, ["주소", "소재지", "도로명주소", "지번주소", "사업장주소", "현장주소"])
    col_phone = pick_column(df, ["전화번호", "연락처", "대표전화", "휴대폰"])
    col_ceo = pick_column(df, ["대표자", "성명", "대표자명"])
    col_note = pick_column(df, ["용도", "품목", "생산품", "비고", "세부종류"])

    if not col_name or not col_addr:
        return [], 0

    neighbors = get_neighbor_sidos(site_sido)
    if neighbors:
        pattern = "|".join(neighbors)
        df = df[df[col_addr].astype(str).str.contains(pattern, na=False)]

    sources: List[MaterialSource] = []
    excluded_offices = 0
    seen_local = set()

    for _, row in df.iterrows():
        name = str(row.get(col_name) or "").strip()
        raw_addr = str(row.get(col_addr) or "").strip()
        if not name or not raw_addr or name.lower() == "nan" or raw_addr.lower() == "nan":
            continue

        dedup_key = (normalize_name(name), raw_addr)
        if dedup_key in seen_local:
            continue
        seen_local.add(dedup_key)

        raw_type = str(row.get(col_type) or "").strip() if col_type else ""
        raw_note = str(row.get(col_note) or "").strip() if col_note else ""
        cat = _classify_tocycle_category(raw_type, name, raw_note)
        if not cat:
            continue

        # 1차 사전 필터: 사무실·비생산 업체 제외 (사토장·토취장은 등록 현장 유지, 골재업체는 생산공장만 선별)
        if not is_tocycle_valid_site(raw_type, name, raw_addr, filter_mode=filter_mode):
            excluded_offices += 1
            continue

        geo_query = re.sub(r"외\s*\d+필.*$|등\s*\d+필.*$", "", raw_addr).strip()
        geo = api.geocode(geo_query)
        if not geo:
            cleaned_q = re.sub(r"\s+[a-zA-Z0-9_-]{4,}$", "", geo_query).strip()
            if cleaned_q and cleaned_q != geo_query:
                geo = api.geocode(cleaned_q)
        if not geo:
            continue

        # 2차 지오코딩 후 필터: 카카오 건물명이 사무실·상가·주거용 빌딩이면 제외
        bname = geo.get("building_name", "")
        if not is_tocycle_valid_site(raw_type, name, raw_addr, building_name=bname, filter_mode=filter_mode):
            excluded_offices += 1
            continue

        dist = haversine_km(site_lat, site_lng, geo["lat"], geo["lng"])
        if dist > radius_km:
            continue

        phone = str(row.get(col_phone) or "").strip() if col_phone and pd.notna(row.get(col_phone)) else ""
        ceo = str(row.get(col_ceo) or "").strip() if col_ceo and pd.notna(row.get(col_ceo)) else ""
        notes = []
        if cat == "사토장":
            notes.append("사토장(토사 반입)")
        elif cat == "토취장":
            notes.append("토취장(토사 반출·공급)")
        elif raw_type and raw_type.lower() != "nan":
            notes.append(f"구분: {raw_type}")
        if ceo and ceo.lower() != "nan":
            notes.append(f"대표: {ceo}")
        if bname:
            notes.append(f"시설: {bname}")
        if raw_note and raw_note.lower() != "nan":
            notes.append(raw_note[:40])

        kakao_link = f"https://map.kakao.com/link/map/{name},{geo['lat']},{geo['lng']}"
        sources.append(
            MaterialSource(
                category=cat,
                name=name,
                address=raw_addr,
                lat=geo["lat"],
                lng=geo["lng"],
                phone=phone,
                source_type=source_label,
                place_url=kakao_link,
                straight_km=round(dist, 2),
                extra_note=" / ".join(notes),
            )
        )

    api.save_cache()
    return sources, excluded_offices




def load_agris_file(
    file_path: str | Path,
    api: KakaoAPIClient,
    site_lat: float,
    site_lng: float,
    site_sido: str,
    radius_km: float,
    filter_mode: str = "strict",
) -> Tuple[List[MaterialSource], int]:
    """골재정보시스템(agris.go.kr)에서 내려받은 골재채취업체 현황(Excel/CSV)을 읽어 사무실을 제외하고 반영합니다."""
    return load_tocycle_file(
        file_path=file_path,
        api=api,
        site_lat=site_lat,
        site_lng=site_lng,
        site_sido=site_sido,
        radius_km=radius_km,
        filter_mode=filter_mode,
        source_label="골재정보시스템(AGRIS)",
    )



def load_ascon_file(
    file_path: str | Path,
    api: KakaoAPIClient,
    site_lat: float,
    site_lng: float,
    site_sido: str,
    radius_km: float,
) -> List[MaterialSource]:
    """한국아스콘공업협동조합연합회 공식 전국 아스콘 업체 현황(ascon_db.csv/.xlsx)을 읽어 반경 내 공장만 반환합니다."""
    df = read_table_file(file_path)
    col_name = pick_column(df, ["업체명", "사업체명", "상호", "회사명"])
    col_addr = pick_column(df, ["주소", "소재지", "도로명주소", "지번주소"])
    col_kind = pick_column(df, ["구분", "유형"])
    col_phone = pick_column(df, ["전화번호", "TEL", "연락처"])
    col_ceo = pick_column(df, ["대표자", "대표자명"])

    if not col_name or not col_addr:
        return []

    neighbors = get_neighbor_sidos(site_sido)
    if neighbors:
        pattern = "|".join(neighbors)
        df = df[df[col_addr].astype(str).str.contains(pattern, na=False)]

    sources: List[MaterialSource] = []
    seen = set()
    for _, row in df.iterrows():
        kind_val = str(row.get(col_kind) or "").replace(" ", "") if col_kind else ""
        if "사무실" in kind_val:
            continue
        name = str(row.get(col_name) or "").strip()
        raw_addr = str(row.get(col_addr) or "").strip()
        if not name or not raw_addr or name.lower() == "nan" or raw_addr.lower() == "nan":
            continue
        key = (normalize_name(name), raw_addr)
        if key in seen:
            continue
        seen.add(key)

        geo = api.geocode(raw_addr)
        if not geo:
            continue
        dist = haversine_km(site_lat, site_lng, geo["lat"], geo["lng"])
        if dist > radius_km:
            continue

        phone = str(row.get(col_phone) or "").strip() if col_phone else ""
        if phone.lower() == "nan":
            phone = ""
        ceo = str(row.get(col_ceo) or "").strip() if col_ceo else ""
        note = f"대표: {ceo}" if ceo and ceo.lower() != "nan" else ""

        sources.append(
            MaterialSource(
                category="아스콘",
                name=name,
                address=geo.get("address") or raw_addr,
                lat=geo["lat"],
                lng=geo["lng"],
                phone=phone,
                source_type="아스콘연합회(공식DB)",
                place_url=f"https://map.kakao.com/link/map/{quote(name.replace(',', ' '))},{geo['lat']},{geo['lng']}",
                straight_km=round(dist, 2),
            )
        )
    api.save_cache()
    return sources


def load_remicon_file(
    file_path: str | Path,
    api: KakaoAPIClient,
    site_lat: float,
    site_lng: float,
    site_sido: str,
    radius_km: float,
) -> List[MaterialSource]:
    """전국등록공장현황 기반 레미콘 공장 내장 DB(remicon_db.csv/.xlsx)를 읽어 반경 내 생산공장만 반환합니다."""
    df = read_table_file(file_path)
    col_name = pick_column(df, ["업체명", "회사명", "사업체명", "상호"])
    col_addr = pick_column(df, ["주소", "공장주소", "소재지", "도로명주소", "지번주소"])
    col_prod = pick_column(df, ["생산품", "품목", "업종"])
    col_complex = pick_column(df, ["단지명"])

    if not col_name or not col_addr:
        return []

    neighbors = get_neighbor_sidos(site_sido)
    if neighbors:
        pattern = "|".join(neighbors)
        df = df[df[col_addr].astype(str).str.contains(pattern, na=False)]

    sources: List[MaterialSource] = []
    seen = set()
    for _, row in df.iterrows():
        name = str(row.get(col_name) or "").strip()
        raw_addr = str(row.get(col_addr) or "").strip()
        if not name or not raw_addr or name.lower() == "nan" or raw_addr.lower() == "nan":
            continue
        if is_noise_place(name, "레미콘 제조", raw_addr, filter_mode="strict"):
            continue
        key = (normalize_name(name), raw_addr)
        if key in seen:
            continue
        seen.add(key)

        geo = api.geocode(raw_addr)
        if not geo:
            continue
        dist = haversine_km(site_lat, site_lng, geo["lat"], geo["lng"])
        if dist > radius_km:
            continue

        prod = str(row.get(col_prod) or "").strip() if col_prod else ""
        comp = str(row.get(col_complex) or "").strip() if col_complex else ""
        note_parts = []
        if prod and prod.lower() != "nan":
            note_parts.append(prod)
        if comp and comp.lower() != "nan":
            note_parts.append(comp)

        sources.append(
            MaterialSource(
                category="레미콘",
                name=name,
                address=geo.get("address") or raw_addr,
                lat=geo["lat"],
                lng=geo["lng"],
                source_type="전국등록공장(레미콘DB)",
                place_url=f"https://map.kakao.com/link/map/{quote(name.replace(',', ' '))},{geo['lat']},{geo['lng']}",
                straight_km=round(dist, 2),
                extra_note=" / ".join(note_parts),
            )
        )
    api.save_cache()
    return sources

# =============================================================================
# 6. 중복 병합 및 적합성 판정
# =============================================================================
def deduplicate_sources(items: List[MaterialSource]) -> List[MaterialSource]:
    merged: List[MaterialSource] = []
    for item in items:
        norm = normalize_name(item.name)
        matched = None
        for existing in merged:
            if existing.category != item.category:
                continue
            same_name = norm and norm == normalize_name(existing.name)
            very_close = haversine_km(existing.lat, existing.lng, item.lat, item.lng) <= 0.4
            if same_name and very_close:
                matched = existing
                break

        if matched is None:
            merged.append(item)
        else:
            if item.source_type not in matched.source_type:
                matched.source_type = f"{matched.source_type} + {item.source_type}"
            if not matched.phone and item.phone:
                matched.phone = item.phone
            if not matched.place_url and item.place_url:
                matched.place_url = item.place_url
            if not matched.permit_purpose and item.permit_purpose:
                matched.permit_purpose = item.permit_purpose
            if matched.permit_area_m2 is None and item.permit_area_m2 is not None:
                matched.permit_area_m2 = item.permit_area_m2
            if matched.permit_volume is None and item.permit_volume is not None:
                matched.permit_volume = item.permit_volume
            if matched.hourly_capacity_m3 is None and item.hourly_capacity_m3 is not None:
                matched.hourly_capacity_m3 = item.hourly_capacity_m3
            if matched.mixer_trucks is None and item.mixer_trucks is not None:
                matched.mixer_trucks = item.mixer_trucks
            if not matched.extra_note and item.extra_note:
                matched.extra_note = item.extra_note
    return merged


def _normalize_phone_digits(phone: str) -> str:
    digits = re.sub(r"[^0-9]", "", str(phone or ""))
    return digits if len(digits) >= 8 else ""


def _strip_remicon_suffix(norm_name: str) -> str:
    s = re.sub(r"(제?\d+공장|공장|본사|지점|사업장|사업소)$", "", norm_name)
    return s or norm_name


def _extract_addr_tokens(addr: str) -> List[str]:
    clean = re.sub(r"\([^)]*\)", " ", str(addr or ""))
    tokens = [t for t in re.split(r"[\s,]+", clean) if len(t) >= 2]
    return tokens


def enrich_remicon_capacities(
    sources: List[MaterialSource],
    capacity_csv_path: str | Path | None,
) -> int:
    """
    한국레미콘공업협회(KRMCA) 공식 시간당 생산능력 DB(remicon_capacity_db.csv)를 매칭하여
    레미콘 공장의 시간당 생산능력(m³/hr) 및 믹서트럭 보유대수를 자동 보강합니다.
    반환값: 생산능력 정보가 매칭된 레미콘 공장 수
    """
    if capacity_csv_path is None:
        return 0
    cap_path = Path(capacity_csv_path)
    if not cap_path.exists():
        return 0

    try:
        df = read_korean_csv(cap_path)
    except Exception:
        return 0
    if df is None or df.empty:
        return 0

    col_name = pick_column(df, ["업체명", "회사명", "상호"])
    col_addr = pick_column(df, ["주소", "소재지"])
    col_phone = pick_column(df, ["전화번호", "연락처"])
    col_cap = pick_column(df, ["시간당생산능력_m3_hr", "시간당생산능력", "생산능력"])
    col_trk = pick_column(df, ["믹서트럭_대수", "믹서트럭", "트럭"])
    if not col_name or not col_cap:
        return 0

    records: List[Dict[str, Any]] = []
    by_phone: Dict[str, Dict[str, Any]] = {}
    by_norm: Dict[str, List[Dict[str, Any]]] = {}
    by_core: Dict[str, List[Dict[str, Any]]] = {}

    for _, row in df.iterrows():
        name = str(row.get(col_name) or "").strip()
        if not name or name.lower() == "nan":
            continue
        cap_val = safe_float(row.get(col_cap))
        trk_raw = safe_float(row.get(col_trk)) if col_trk else None
        trk_val = int(round(trk_raw)) if trk_raw is not None else None
        if cap_val is None and trk_val is None:
            continue
        addr = str(row.get(col_addr) or "").strip() if col_addr else ""
        if addr.lower() == "nan":
            addr = ""
        phone = str(row.get(col_phone) or "").strip() if col_phone else ""
        if phone.lower() == "nan":
            phone = ""
        norm = normalize_name(name)
        core = _strip_remicon_suffix(norm)
        rec = {
            "name": name,
            "norm": norm,
            "core": core,
            "addr": addr,
            "tokens": set(_extract_addr_tokens(addr)),
            "phone": phone,
            "phone_digits": _normalize_phone_digits(phone),
            "cap": cap_val,
            "trucks": trk_val,
        }
        records.append(rec)
        if rec["phone_digits"]:
            by_phone[rec["phone_digits"]] = rec
        if norm:
            by_norm.setdefault(norm, []).append(rec)
        if core:
            by_core.setdefault(core, []).append(rec)

    matched_count = 0
    for s in sources:
        if s.category != "레미콘":
            continue
        s_norm = normalize_name(s.name)
        s_core = _strip_remicon_suffix(s_norm)
        s_phone = _normalize_phone_digits(s.phone)
        s_tokens = set(_extract_addr_tokens(s.address))

        hit: Optional[Dict[str, Any]] = None
        # 1) 전화번호 정확 일치
        if s_phone and s_phone in by_phone:
            hit = by_phone[s_phone]

        # 2) 정규화 업체명 / 핵심명 일치 (다수 공장이 있는 대기업은 주소 토큰 겹침으로 정확 분기)
        if hit is None:
            cands = by_norm.get(s_norm) or by_core.get(s_core) or []
            if len(cands) == 1:
                hit = cands[0]
            elif len(cands) > 1:
                best_c = None
                best_ov = 0
                for c in cands:
                    ov = len(s_tokens & c["tokens"])
                    if ov > best_ov:
                        best_ov = ov
                        best_c = c
                if best_c is not None and best_ov >= 2:
                    hit = best_c

        # 3) 부분 포함 업체명 + 주소 토큰 2개 이상 일치 (예: "(주)삼표산업 풍납공장" vs "삼표산업")
        if hit is None and s_core and len(s_core) >= 2 and len(s_tokens) >= 2:
            best_c = None
            best_score = 0
            for rec in records:
                if not rec["core"] or len(rec["core"]) < 2:
                    continue
                if rec["core"] in s_core or s_core in rec["core"]:
                    ov = len(s_tokens & rec["tokens"])
                    if ov >= 2 and ov > best_score:
                        best_score = ov
                        best_c = rec
            if best_c is not None:
                hit = best_c

        if hit is not None:
            if hit["cap"] is not None:
                s.hourly_capacity_m3 = hit["cap"]
            if hit["trucks"] is not None:
                s.mixer_trucks = hit["trucks"]
            if not s.phone and hit["phone"]:
                s.phone = hit["phone"]
            matched_count += 1

    return matched_count


def evaluate_feasibility(item: MaterialSource) -> str:
    cfg = MATERIAL_CATEGORIES[item.category]
    if item.category == "레미콘":
        if item.drive_min is None:
            return "경로확인필요"
        if item.drive_min <= cfg["max_good_min"]:
            return "적정 (60분 이내)"
        if item.drive_min <= cfg["max_warn_min"]:
            return "주의 (60~90분)"
        return "부적합 (90분 초과)"

    dist = item.drive_km if item.drive_km is not None else item.straight_km
    if dist <= cfg["max_good_km"]:
        return f"적정 ({int(cfg['max_good_km'])}km 이내)"
    if dist <= cfg["max_warn_km"]:
        return f"주의 ({int(cfg['max_good_km'])}~{int(cfg['max_warn_km'])}km)"
    return f"원거리 ({int(cfg['max_warn_km'])}km 초과)"


# =============================================================================
# 7. 엑셀(.xlsx) 및 반경 지도(.html) 생성
# =============================================================================
def export_excel(
    sources: List[MaterialSource],
    site_name: str,
    site_address: str,
    site_lat: float,
    site_lng: float,
    radius_km: float,
    output_path: Path,
) -> None:
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "요약"

    header_fill = PatternFill("solid", fgColor="1F4E78")
    sub_fill = PatternFill("solid", fgColor="D9E1F2")
    good_fill = PatternFill("solid", fgColor="E2EFDA")
    warn_fill = PatternFill("solid", fgColor="FFF2CC")
    bad_fill = PatternFill("solid", fgColor="FCE4D6")

    header_font = Font(name="맑은 고딕", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="맑은 고딕", size=14, bold=True, color="1F4E78")
    body_font = Font(name="맑은 고딕", size=10)
    link_font = Font(name="맑은 고딕", size=10, color="0563C1", underline="single")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws_sum["A1"] = f"건설공사 재료원 기초조사 결과 ({site_name})"
    ws_sum["A1"].font = title_font
    meta_rows = [
        ("현장 주소", site_address),
        ("현장 좌표 (위도, 경도)", f"{site_lat:.6f}, {site_lng:.6f}"),
        ("조사 반경", f"{radius_km:.1f} km"),
        ("총 수집 제조공장·채취장 수", len(sources)),
    ]
    for idx, (k, v) in enumerate(meta_rows, start=3):
        ws_sum.cell(row=idx, column=1, value=k).fill = sub_fill
        ws_sum.cell(row=idx, column=1).font = Font(name="맑은 고딕", size=10, bold=True)
        ws_sum.cell(row=idx, column=2, value=v).font = body_font
        ws_sum.cell(row=idx, column=1).border = border
        ws_sum.cell(row=idx, column=2).border = border

    sum_headers = ["재료 구분", "후보 공장 수", "최단 실주행거리(km)", "최소 소요시간(분)", "적정 판정 건수"]
    for c_idx, text in enumerate(sum_headers, start=1):
        cell = ws_sum.cell(row=9, column=c_idx, value=text)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for r_offset, cat in enumerate(MATERIAL_CATEGORIES.keys(), start=10):
        cat_items = [s for s in sources if s.category == cat]
        drive_dists = [s.drive_km for s in cat_items if s.drive_km is not None]
        drive_mins = [s.drive_min for s in cat_items if s.drive_min is not None]
        good_cnt = sum(1 for s in cat_items if s.feasibility.startswith("적정"))

        row_vals = [
            cat,
            len(cat_items),
            min(drive_dists) if drive_dists else "-",
            min(drive_mins) if drive_mins else "-",
            good_cnt,
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_sum.cell(row=r_offset, column=c_idx, value=val)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(horizontal="center" if c_idx != 1 else "left")

    ws_sum.column_dimensions["A"].width = 28
    ws_sum.column_dimensions["B"].width = 48
    ws_sum.column_dimensions["C"].width = 22
    ws_sum.column_dimensions["D"].width = 20
    ws_sum.column_dimensions["E"].width = 18

    detail_headers = [
        "순위", "업체명", "주소", "전화번호",
        "직선거리(km)", "실주행거리(km)", "소요시간(분)", "1차 판정",
        "데이터 출처", "허가용도", "허가면적(㎡)", "허가량", "카카오맵", "비고",
    ]
    col_widths = [7, 26, 42, 16, 13, 14, 13, 18, 24, 18, 14, 14, 12, 26]
    remicon_headers = [
        "순위", "업체명", "주소", "전화번호",
        "직선거리(km)", "실주행거리(km)", "소요시간(분)", "1차 판정",
        "시간당생산능력(m³/hr)", "유효출하능력(80%)", "믹서트럭(대)",
        "데이터 출처", "카카오맵", "비고",
    ]
    remicon_widths = [7, 26, 42, 16, 13, 14, 13, 18, 20, 18, 13, 24, 12, 26]

    for cat in MATERIAL_CATEGORIES.keys():
        ws = wb.create_sheet(title=cat)
        ws.freeze_panes = "A2"
        is_rm = (cat == "레미콘")
        cur_headers = remicon_headers if is_rm else detail_headers
        cur_widths = remicon_widths if is_rm else col_widths

        for c_idx, (text, width) in enumerate(zip(cur_headers, cur_widths), start=1):
            cell = ws.cell(row=1, column=c_idx, value=text)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
            ws.column_dimensions[get_column_letter(c_idx)].width = width

        cat_items = sorted(
            [s for s in sources if s.category == cat],
            key=lambda x: (x.drive_km is None, x.drive_km or 9999, x.straight_km),
        )

        for rank, item in enumerate(cat_items, start=1):
            r = rank + 1
            if is_rm:
                eff_cap = round(item.hourly_capacity_m3 * 0.8, 1) if item.hourly_capacity_m3 is not None else None
                values = [
                    rank,
                    item.name,
                    item.address,
                    item.phone,
                    item.straight_km,
                    item.drive_km,
                    item.drive_min,
                    item.feasibility,
                    item.hourly_capacity_m3,
                    eff_cap,
                    item.mixer_trucks,
                    item.source_type,
                    "지도보기" if (item.place_url or (item.lat and item.lng)) else "",
                    item.extra_note,
                ]
            else:
                values = [
                    rank,
                    item.name,
                    item.address,
                    item.phone,
                    item.straight_km,
                    item.drive_km,
                    item.drive_min,
                    item.feasibility,
                    item.source_type,
                    item.permit_purpose,
                    item.permit_area_m2,
                    item.permit_volume,
                    "지도보기" if (item.place_url or (item.lat and item.lng)) else "",
                    item.extra_note,
                ]
            for c_idx, val in enumerate(values, start=1):
                cell = ws.cell(row=r, column=c_idx, value=val)
                cell.font = body_font
                cell.border = border
                num_cols = (1, 5, 6, 7, 9, 10, 11) if is_rm else (1, 5, 6, 7, 11, 12)
                fmt_cols = (9, 10, 11) if is_rm else (11, 12)
                if c_idx in num_cols:
                    cell.alignment = Alignment(horizontal="right" if c_idx != 1 else "center")
                if c_idx in fmt_cols and val is not None:
                    cell.number_format = "#,##0"
                if c_idx == 8:
                    cell.alignment = Alignment(horizontal="center")
                    if str(val).startswith("적정"):
                        cell.fill = good_fill
                    elif str(val).startswith("주의"):
                        cell.fill = warn_fill
                    elif str(val).startswith("부적합") or str(val).startswith("원거리"):
                        cell.fill = bad_fill
                if c_idx == 13:
                    map_url = item.place_url or (
                        f"https://map.kakao.com/link/map/{quote(item.name.replace(',', ' '))},{item.lat},{item.lng}"
                        if (item.lat and item.lng) else ""
                    )
                    if map_url:
                        cell.hyperlink = map_url
                    cell.font = link_font
                    cell.alignment = Alignment(horizontal="center")

        ws.auto_filter.ref = f"A1:{get_column_letter(len(cur_headers))}{max(1, len(cat_items) + 1)}"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)

# =============================================================================
# 7-2. 일러스트(.svg) 및 한글 보고서(.hwpx) 자동 생성 (사내 양식 기준)
# =============================================================================
CATEGORY_CODE_PREFIX: Dict[str, str] = {
    "레미콘": "RC",
    "아스콘": "AC",
    "석산골재": "S",
    "골재": "Q",
    "순환골재": "E",
    "건설폐기물": "CW",
    "사토장": "SP",
    "토취장": "BR",
}

REPORT_CATEGORY_ORDER: List[str] = [
    "레미콘",
    "아스콘",
    "석산골재",
    "골재",
    "순환골재",
    "건설폐기물",
    "사토장",
    "토취장",
]


def _source_sort_distance(s: MaterialSource) -> float:
    return float(s.drive_km) if s.drive_km is not None else float(s.straight_km)


def assign_material_codes(sources: List[MaterialSource]) -> Dict[int, str]:
    """자재별로 거리순 정렬 후 사내 양식 기호(RC-1, AC-1, S-1, Q-1, ET-1...)를 부여합니다."""
    code_map: Dict[int, str] = {}
    seen_cats: List[str] = [c for c in REPORT_CATEGORY_ORDER if any(s.category == c for s in sources)]
    for s in sources:
        if s.category not in seen_cats:
            seen_cats.append(s.category)

    for cat in seen_cats:
        prefix = CATEGORY_CODE_PREFIX.get(cat, "M")
        cat_items = sorted(
            [s for s in sources if s.category == cat],
            key=_source_sort_distance,
        )
        for idx, item in enumerate(cat_items, start=1):
            code_map[id(item)] = f"{prefix}-{idx}"
    return code_map


def _fetch_basemap_png_base64(
    center_lat: float,
    center_lng: float,
    zoom: int,
    canvas_w: int,
    canvas_h: int,
) -> Optional[str]:
    """API 키가 필요 없는 무료 지도 타일(ArcGIS World Street / OSM / ArcGIS Topo)을 이어 붙여 배경 지도 PNG(base64)를 생성합니다."""
    import base64
    from io import BytesIO

    try:
        from PIL import Image
    except ImportError:
        return None

    tile_size = 256
    n = 2 ** zoom
    cx_world = (center_lng + 180.0) / 360.0 * n * tile_size
    lat_rad = math.radians(center_lat)
    cy_world = (1.0 - math.log(math.tan(lat_rad) + 1.0 / math.cos(lat_rad)) / math.pi) / 2.0 * n * tile_size

    left_px = cx_world - canvas_w / 2.0
    top_px = cy_world - canvas_h / 2.0
    right_px = left_px + canvas_w
    bottom_px = top_px + canvas_h

    tx_min = int(math.floor(left_px / tile_size))
    tx_max = int(math.floor(right_px / tile_size))
    ty_min = int(math.floor(top_px / tile_size))
    ty_max = int(math.floor(bottom_px / tile_size))

    mosaic_w = (tx_max - tx_min + 1) * tile_size
    mosaic_h = (ty_max - ty_min + 1) * tile_size
    mosaic = Image.new("RGB", (mosaic_w, mosaic_h), (244, 246, 248))

    # CartoDB(API KEY REQUIRED 워터마크)를 제거하고 무료 공개 타일 서버만 사용
    tile_providers = [
        ("arcgis_street", "https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{z}/{y}/{x}"),
        ("osm", "https://tile.openstreetmap.org/{z}/{x}/{y}.png"),
        ("arcgis_topo", "https://server.arcgisonline.com/ArcGIS/rest/services/World_Topo_Map/MapServer/tile/{z}/{y}/{x}"),
    ]
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) MaterialSurveyMap/2.1",
        "Accept": "image/png,image/jpeg,image/*;q=0.8",
    }

    session = requests.Session()
    fetched_count = 0

    for _pname, tmpl in tile_providers:
        provider_ok = 0
        temp_mosaic = Image.new("RGB", (mosaic_w, mosaic_h), (244, 246, 248))
        for tx in range(tx_min, tx_max + 1):
            for ty in range(ty_min, ty_max + 1):
                if ty < 0 or ty >= n:
                    continue
                tx_wrap = tx % n
                try:
                    resp = session.get(tmpl.format(z=zoom, x=tx_wrap, y=ty), headers=headers, timeout=5)
                    if resp.status_code == 200 and resp.content and len(resp.content) > 800:
                        tile_img = Image.open(BytesIO(resp.content)).convert("RGB")
                        temp_mosaic.paste(tile_img, ((tx - tx_min) * tile_size, (ty - ty_min) * tile_size))
                        provider_ok += 1
                except Exception:
                    continue
        if provider_ok > 0:
            mosaic = temp_mosaic
            fetched_count = provider_ok
            break

    if fetched_count == 0:
        return None

    crop_x = int(round(left_px - tx_min * tile_size))
    crop_y = int(round(top_px - ty_min * tile_size))
    cropped = mosaic.crop((crop_x, crop_y, crop_x + canvas_w, crop_y + canvas_h))
    buf = BytesIO()
    cropped.save(buf, format="PNG", optimize=True)
    return base64.b64encode(buf.getvalue()).decode("ascii")


def _rects_overlap(
    a: Tuple[float, float, float, float],
    b: Tuple[float, float, float, float],
    pad: float = 0.0,
) -> bool:
    """축 정렬 사각형(x1, y1, x2, y2)의 겹침 여부를 pad 여백을 포함해 반환합니다."""
    return not (
        a[2] + pad < b[0]
        or a[0] > b[2] + pad
        or a[3] + pad < b[1]
        or a[1] > b[3] + pad
    )


def _segments_intersect(
    p1: Tuple[float, float],
    p2: Tuple[float, float],
    p3: Tuple[float, float],
    p4: Tuple[float, float],
    eps: float = 1e-4,
) -> bool:
    """두 선분 (p1-p2), (p3-p4)의 교차 여부를 판정합니다. 동일 좌표 출발점(0.5pt 미만)은 무시합니다."""
    if (
        max(p1[0], p2[0]) < min(p3[0], p4[0]) - eps
        or max(p3[0], p4[0]) < min(p1[0], p2[0]) - eps
        or max(p1[1], p2[1]) < min(p3[1], p4[1]) - eps
        or max(p3[1], p4[1]) < min(p1[1], p2[1]) - eps
    ):
        return False

    for a in (p1, p2):
        for b in (p3, p4):
            if math.hypot(a[0] - b[0], a[1] - b[1]) < 0.5:
                return False

    def cross(o: Tuple[float, float], a: Tuple[float, float], b: Tuple[float, float]) -> float:
        return (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0])

    d1 = cross(p3, p4, p1)
    d2 = cross(p3, p4, p2)
    d3 = cross(p1, p2, p3)
    d4 = cross(p1, p2, p4)

    if ((d1 > eps and d2 < -eps) or (d1 < -eps and d2 > eps)) and (
        (d3 > eps and d4 < -eps) or (d3 < -eps and d4 > eps)
    ):
        return True

    def on_segment_strict(
        a: Tuple[float, float], b: Tuple[float, float], p: Tuple[float, float]
    ) -> bool:
        return (
            min(a[0], b[0]) + eps < p[0] < max(a[0], b[0]) - eps
            or min(a[1], b[1]) + eps < p[1] < max(a[1], b[1]) - eps
        )

    if abs(d1) <= eps and on_segment_strict(p3, p4, p1):
        return True
    if abs(d2) <= eps and on_segment_strict(p3, p4, p2):
        return True
    if abs(d3) <= eps and on_segment_strict(p1, p2, p3):
        return True
    if abs(d4) <= eps and on_segment_strict(p1, p2, p4):
        return True
    return False


def _segment_intersects_rect(
    p1: Tuple[float, float],
    p2: Tuple[float, float],
    rect: Tuple[float, float, float, float],
    shrink: float = 0.8,
) -> bool:
    """선분이 사각형(rect 내부 shrink만큼 축소)과 관통·교차하는지 판정합니다."""
    x1, y1, x2, y2 = rect
    if x2 - x1 > shrink * 2.0:
        x1 += shrink
        x2 -= shrink
    if y2 - y1 > shrink * 2.0:
        y1 += shrink
        y2 -= shrink

    if x1 < p1[0] < x2 and y1 < p1[1] < y2:
        return True
    if x1 < p2[0] < x2 and y1 < p2[1] < y2:
        return True

    edges = (
        ((x1, y1), (x2, y1)),
        ((x2, y1), (x2, y2)),
        ((x2, y2), (x1, y2)),
        ((x1, y2), (x1, y1)),
    )
    for e1, e2 in edges:
        if _segments_intersect(p1, p2, e1, e2):
            return True
    return False


def _polylines_intersect(
    poly1: List[Tuple[float, float]],
    poly2: List[Tuple[float, float]],
) -> bool:
    """두 폴리라인의 교차 여부를 판정합니다."""
    if len(poly1) < 2 or len(poly2) < 2:
        return False
    for i in range(len(poly1) - 1):
        for j in range(len(poly2) - 1):
            if _segments_intersect(poly1[i], poly1[i + 1], poly2[j], poly2[j + 1]):
                return True
    return False


def _polyline_intersects_rect(
    poly: List[Tuple[float, float]],
    rect: Tuple[float, float, float, float],
    shrink: float = 0.8,
) -> bool:
    """폴리라인이 사각형과 관통·교차하는지 판정합니다."""
    if len(poly) < 2:
        return False
    for i in range(len(poly) - 1):
        if _segment_intersects_rect(poly[i], poly[i + 1], rect, shrink=shrink):
            return True
    return False


def _polyline_length(poly: List[Tuple[float, float]]) -> float:
    """폴리라인의 전체 길이를 반환합니다."""
    total = 0.0
    for i in range(len(poly) - 1):
        total += math.hypot(poly[i + 1][0] - poly[i][0], poly[i + 1][1] - poly[i][1])
    return total


def _trim_start_point(
    px: float,
    py: float,
    tx: float,
    ty: float,
    offset: float,
) -> Tuple[float, float]:
    """아이콘 중심 (px, py)에서 목표점 (tx, ty) 방향으로 offset만큼 띄운 시작점을 반환합니다."""
    vx = tx - px
    vy = ty - py
    seg_len = math.hypot(vx, vy)
    if seg_len <= 1e-6 or seg_len <= offset + 0.4:
        return (px, py)
    ratio = offset / seg_len
    return (px + vx * ratio, py + vy * ratio)


def _build_leader_polyline(
    px: float,
    py: float,
    bx: float,
    by: float,
    bw: float,
    bh: float,
    icon_r: float,
) -> List[Tuple[float, float]]:
    """
    아이콘 테두리 바깥(icon_r + 1.2)에서 출발해 라벨 박스 가장 가까운 변 중앙으로 이어지는
    45도 + 수평(또는 수직) 꺾은선 지시선 좌표를 생성합니다.
    """
    start_offset = icon_r + 1.2
    bcx = bx + bw / 2.0
    bcy = by + bh / 2.0
    dx = bcx - px
    dy = bcy - py

    # 수평/측면 연결 우선
    if abs(dx) >= bw * 0.45 or abs(dy) < bh * 0.8:
        if bcx >= px:
            ex, ey = bx, bcy
            avail_x = ex - px
            if avail_x > icon_r + 2.0:
                if abs(ey - py) <= 2.5:
                    sx, sy = _trim_start_point(px, py, ex, ey, start_offset)
                    return [(sx, sy), (ex, ey)]
                stub = min(10.0, max(4.0, avail_x * 0.32))
                if avail_x >= abs(ey - py) + stub:
                    kx, ky = px + abs(ey - py), ey
                else:
                    kx, ky = ex - stub, ey
                sx, sy = _trim_start_point(px, py, kx, ky, start_offset)
                return [(sx, sy), (kx, ky), (ex, ey)]
        else:
            ex, ey = bx + bw, bcy
            avail_x = px - ex
            if avail_x > icon_r + 2.0:
                if abs(ey - py) <= 2.5:
                    sx, sy = _trim_start_point(px, py, ex, ey, start_offset)
                    return [(sx, sy), (ex, ey)]
                stub = min(10.0, max(4.0, avail_x * 0.32))
                if avail_x >= abs(ey - py) + stub:
                    kx, ky = px - abs(ey - py), ey
                else:
                    kx, ky = ex + stub, ey
                sx, sy = _trim_start_point(px, py, kx, ky, start_offset)
                return [(sx, sy), (kx, ky), (ex, ey)]

    # 수직/상하 연결 (라벨이 아이콘 바로 위/아래이거나 수평 여유가 부족한 경우)
    ex = bcx
    ey = by if bcy >= py else (by + bh)
    abs_dx = abs(ex - px)
    avail_y = abs(ey - py)
    v_stub = min(8.0, avail_y * 0.35)
    if abs_dx <= 2.5:
        sx, sy = _trim_start_point(px, py, ex, ey, start_offset)
        return [(sx, sy), (ex, ey)]
    if avail_y >= abs_dx + v_stub:
        kx = ex
        ky = py + (abs_dx if ey > py else -abs_dx)
        sx, sy = _trim_start_point(px, py, kx, ky, start_offset)
        return [(sx, sy), (kx, ky), (ex, ey)]
    sx, sy = _trim_start_point(px, py, ex, ey, start_offset)
    return [(sx, sy), (ex, ey)]


def _compute_clean_label_layout(
    entries: List[Dict[str, Any]],
    canvas_w: float,
    canvas_h: float,
    center_x: float,
    center_y: float,
    fixed_obstacles: List[Tuple[float, float, float, float]],
    icon_r: float,
    margin: float = 10.0,
    box_pad: float = 2.8,
) -> List[Dict[str, Any]]:
    """
    지시선 최소화형 라벨 배치 알고리즘:
    - Pass 1: 여유 구간은 아이콘 바로 옆에 지시선 없이(needs_leader=False) 배치
    - Pass 2: 밀집 구간만 바깥 방향 확장 링 + 교차 패널티 최소화로 짧은 꺾은선 지시선 배치
    - Pass 3: 지시선 교차 쌍에 대해 2-opt 스왑으로 선 교차 최소화
    """
    n_entries = len(entries)
    if n_entries == 0:
        return []

    icon_boxes: List[Tuple[float, float, float, float]] = [
        (
            e["px"] - icon_r - 1.5,
            e["py"] - icon_r - 1.5,
            e["px"] + icon_r + 1.5,
            e["py"] + icon_r + 1.5,
        )
        for e in entries
    ]

    neighbor_counts: List[int] = [0] * n_entries
    theta_outs: List[float] = [0.0] * n_entries
    for i, e in enumerate(entries):
        px, py = e["px"], e["py"]
        n_cnt = 0
        sum_dx, sum_dy, far_cnt = 0.0, 0.0, 0
        for j, other in enumerate(entries):
            if i == j:
                continue
            ddx = other["px"] - px
            ddy = other["py"] - py
            dist = math.hypot(ddx, ddy)
            if dist <= 40.0:
                n_cnt += 1
            if dist <= 65.0:
                sum_dx += other["px"]
                sum_dy += other["py"]
                far_cnt += 1
        neighbor_counts[i] = n_cnt
        if far_cnt > 0:
            avg_x = sum_dx / far_cnt
            avg_y = sum_dy / far_cnt
            ox = px - avg_x
            oy = py - avg_y
            if math.hypot(ox, oy) > 1.0:
                theta_outs[i] = math.atan2(oy, ox)
            else:
                theta_outs[i] = math.atan2(py - center_y, px - center_x)
        else:
            theta_outs[i] = math.atan2(py - center_y, px - center_x)

    results: List[Optional[Dict[str, Any]]] = [None] * n_entries
    placed_boxes: List[Tuple[float, float, float, float]] = []
    placed_indices: List[int] = []
    placed_leader_indices: List[int] = []

    def is_box_clear(rect: Tuple[float, float, float, float]) -> bool:
        for obs in fixed_obstacles:
            if _rects_overlap(rect, obs, pad=1.5):
                return False
        for ib in icon_boxes:
            if _rects_overlap(rect, ib, pad=1.0):
                return False
        for pb in placed_boxes:
            if _rects_overlap(rect, pb, pad=box_pad):
                return False
        return True

    # Pass 1: 여유 구간은 지시선 없이 아이콘 인접 배치
    g = icon_r + 3.2
    pass1_order = sorted(
        range(n_entries),
        key=lambda idx: (
            neighbor_counts[idx],
            math.hypot(entries[idx]["px"] - center_x, entries[idx]["py"] - center_y),
        ),
    )
    unplaced: List[int] = []

    for idx in pass1_order:
        e = entries[idx]
        px, py, bw, bh = e["px"], e["py"], e["bw"], e["bh"]
        raw_cands = [
            (px + g, py - bh / 2.0, True),
            (px - g - bw, py - bh / 2.0, True),
            (px - bw / 2.0, py + g, True),
            (px - bw / 2.0, py - g - bh, True),
            (px + g * 0.85, py + g * 0.55, False),
            (px + g * 0.85, py - g * 0.55 - bh, False),
            (px - g * 0.85 - bw, py + g * 0.55, False),
            (px - g * 0.85 - bw, py - g * 0.55 - bh, False),
        ]
        if neighbor_counts[idx] > 0:
            tx = math.cos(theta_outs[idx])
            ty = math.sin(theta_outs[idx])

            def cand_align_score(cand: Tuple[float, float, bool]) -> float:
                cbx, cby, is_card = cand
                vx = (cbx + bw / 2.0) - px
                vy = (cby + bh / 2.0) - py
                vlen = math.hypot(vx, vy)
                dot = (vx * tx + vy * ty) / vlen if vlen > 1e-6 else 0.0
                return -(dot + (0.05 if is_card else 0.0))

            raw_cands.sort(key=cand_align_score)

        placed = False
        for cbx, cby, _is_card in raw_cands:
            if (
                cbx < margin
                or cby < margin
                or cbx + bw > canvas_w - margin
                or cby + bh > canvas_h - margin
            ):
                continue
            rect = (cbx, cby, cbx + bw, cby + bh)
            if is_box_clear(rect):
                results[idx] = {
                    "id_key": e["id_key"],
                    "cat": e["cat"],
                    "code": e["code"],
                    "px": px,
                    "py": py,
                    "bw": bw,
                    "bh": bh,
                    "bx": cbx,
                    "by": cby,
                    "needs_leader": False,
                    "polyline": [],
                }
                placed_boxes.append(rect)
                placed_indices.append(idx)
                placed = True
                break
        if not placed:
            unplaced.append(idx)

    # Pass 2: 밀집 구간만 짧은 비교차 꺾은선 지시선 배치
    unplaced.sort(
        key=lambda idx: (
            math.atan2(entries[idx]["py"] - center_y, entries[idx]["px"] - center_x),
            -math.hypot(entries[idx]["px"] - center_x, entries[idx]["py"] - center_y),
        )
    )
    rings = (24.0, 34.0, 46.0, 60.0, 76.0, 94.0, 114.0, 138.0, 166.0, 198.0, 235.0, 275.0)
    angle_deltas = (0, 15, -15, 30, -30, 45, -45, 65, -65, 90, -90, 120, -120, 150, -150, 180)

    for idx in unplaced:
        e = entries[idx]
        px, py, bw, bh = e["px"], e["py"], e["bw"], e["bh"]
        theta_out = theta_outs[idx]

        best_score = float("inf")
        best_pos: Optional[Tuple[float, float, List[Tuple[float, float]]]] = None
        first_valid_ring_idx: Optional[int] = None

        for r_idx, dist in enumerate(rings):
            ring_has_clean = False
            for d_deg in angle_deltas:
                ang = theta_out + math.radians(d_deg)
                cx_t = px + dist * math.cos(ang)
                cy_t = py + dist * math.sin(ang)
                bx = max(margin, min(canvas_w - bw - margin, cx_t - bw / 2.0))
                by = max(margin, min(canvas_h - bh - margin, cy_t - bh / 2.0))
                rect = (bx, by, bx + bw, by + bh)
                if not is_box_clear(rect):
                    continue
                if first_valid_ring_idx is None:
                    first_valid_ring_idx = r_idx

                poly = _build_leader_polyline(px, py, bx, by, bw, bh, icon_r)
                leader_crossings = 0
                for li in placed_leader_indices:
                    other_res = results[li]
                    if other_res is not None and _polylines_intersect(poly, other_res["polyline"]):
                        leader_crossings += 1
                box_hits = 0
                for pb in placed_boxes:
                    if _polyline_intersects_rect(poly, pb, shrink=0.8):
                        box_hits += 1
                icon_hits = 0
                for j, ib in enumerate(icon_boxes):
                    if j != idx and _polyline_intersects_rect(poly, ib, shrink=0.8):
                        icon_hits += 1

                score = (
                    dist
                    + 0.25 * abs(d_deg)
                    + 5000.0 * leader_crossings
                    + 2500.0 * box_hits
                    + 600.0 * icon_hits
                )
                if score < best_score:
                    best_score = score
                    best_pos = (bx, by, poly)
                if leader_crossings == 0 and box_hits == 0 and icon_hits == 0:
                    ring_has_clean = True

            if ring_has_clean:
                break
            if first_valid_ring_idx is not None and r_idx >= first_valid_ring_idx + 2:
                break

        # 초밀집 지역 폴백: 겹침 면적이 가장 적은 위치를 선택
        if best_pos is None:
            fb_best_pen = float("inf")
            fb_pos: Tuple[float, float] = (
                max(margin, min(canvas_w - bw - margin, px + 24.0)),
                max(margin, min(canvas_h - bh - margin, py - bh / 2.0)),
            )
            for dist in (36.0, 72.0, 118.0, 172.0, 235.0):
                for d_deg in (0, 30, -30, 60, -60, 90, -90, 120, -120, 150, -150, 180):
                    ang = theta_out + math.radians(d_deg)
                    bx = max(margin, min(canvas_w - bw - margin, px + dist * math.cos(ang) - bw / 2.0))
                    by = max(margin, min(canvas_h - bh - margin, py + dist * math.sin(ang) - bh / 2.0))
                    rect = (bx, by, bx + bw, by + bh)
                    pen = 0.0
                    for obs in fixed_obstacles:
                        if _rects_overlap(rect, obs, pad=1.0):
                            pen += 100.0
                    for ib in icon_boxes:
                        if _rects_overlap(rect, ib, pad=1.0):
                            pen += 40.0
                    for pb in placed_boxes:
                        if _rects_overlap(rect, pb, pad=box_pad):
                            ox = max(0.0, min(rect[2], pb[2]) - max(rect[0], pb[0]))
                            oy = max(0.0, min(rect[3], pb[3]) - max(rect[1], pb[1]))
                            pen += 10.0 + ox * oy
                    pen += dist * 0.02
                    if pen < fb_best_pen:
                        fb_best_pen = pen
                        fb_pos = (bx, by)
            bx, by = fb_pos
            poly = _build_leader_polyline(px, py, bx, by, bw, bh, icon_r)
            best_pos = (bx, by, poly)

        bx, by, poly = best_pos
        rect = (bx, by, bx + bw, by + bh)
        results[idx] = {
            "id_key": e["id_key"],
            "cat": e["cat"],
            "code": e["code"],
            "px": px,
            "py": py,
            "bw": bw,
            "bh": bh,
            "bx": bx,
            "by": by,
            "needs_leader": True,
            "polyline": poly,
        }
        placed_boxes.append(rect)
        placed_indices.append(idx)
        placed_leader_indices.append(idx)

    # Pass 3: 2-opt 교차 해제 스왑 (최대 4회 반복)
    if len(placed_leader_indices) >= 2:
        box_rect_by_idx: Dict[int, Tuple[float, float, float, float]] = {}
        for idx in placed_indices:
            r = results[idx]
            if r is not None:
                box_rect_by_idx[idx] = (r["bx"], r["by"], r["bx"] + r["bw"], r["by"] + r["bh"])

        def is_swap_box_clear(rect: Tuple[float, float, float, float], skip_a: int, skip_b: int) -> bool:
            for obs in fixed_obstacles:
                if _rects_overlap(rect, obs, pad=1.5):
                    return False
            for ib in icon_boxes:
                if _rects_overlap(rect, ib, pad=1.0):
                    return False
            for k, pb in box_rect_by_idx.items():
                if k == skip_a or k == skip_b:
                    continue
                if _rects_overlap(rect, pb, pad=box_pad):
                    return False
            return True

        def pair_crossings_and_len(
            i_idx: int,
            j_idx: int,
            poly_i: List[Tuple[float, float]],
            poly_j: List[Tuple[float, float]],
        ) -> Tuple[int, float]:
            cross = 1 if _polylines_intersect(poly_i, poly_j) else 0
            for k in placed_leader_indices:
                if k == i_idx or k == j_idx:
                    continue
                rk = results[k]
                if rk is None:
                    continue
                pk = rk["polyline"]
                if _polylines_intersect(poly_i, pk):
                    cross += 1
                if _polylines_intersect(poly_j, pk):
                    cross += 1
            return cross, _polyline_length(poly_i) + _polyline_length(poly_j)

        for _pass in range(4):
            swapped_any = False
            m_len = len(placed_leader_indices)
            for a_pos in range(m_len):
                i_idx = placed_leader_indices[a_pos]
                ri = results[i_idx]
                if ri is None:
                    continue
                for b_pos in range(a_pos + 1, m_len):
                    j_idx = placed_leader_indices[b_pos]
                    rj = results[j_idx]
                    if rj is None:
                        continue
                    if not _polylines_intersect(ri["polyline"], rj["polyline"]):
                        continue

                    ci_x = ri["bx"] + ri["bw"] / 2.0
                    ci_y = ri["by"] + ri["bh"] / 2.0
                    cj_x = rj["bx"] + rj["bw"] / 2.0
                    cj_y = rj["by"] + rj["bh"] / 2.0

                    ni_bx = max(margin, min(canvas_w - ri["bw"] - margin, cj_x - ri["bw"] / 2.0))
                    ni_by = max(margin, min(canvas_h - ri["bh"] - margin, cj_y - ri["bh"] / 2.0))
                    nj_bx = max(margin, min(canvas_w - rj["bw"] - margin, ci_x - rj["bw"] / 2.0))
                    nj_by = max(margin, min(canvas_h - rj["bh"] - margin, ci_y - rj["bh"] / 2.0))

                    ni_rect = (ni_bx, ni_by, ni_bx + ri["bw"], ni_by + ri["bh"])
                    nj_rect = (nj_bx, nj_by, nj_bx + rj["bw"], nj_by + rj["bh"])
                    if _rects_overlap(ni_rect, nj_rect, pad=box_pad):
                        continue
                    if not is_swap_box_clear(ni_rect, i_idx, j_idx):
                        continue
                    if not is_swap_box_clear(nj_rect, i_idx, j_idx):
                        continue

                    new_poly_i = _build_leader_polyline(
                        ri["px"], ri["py"], ni_bx, ni_by, ri["bw"], ri["bh"], icon_r
                    )
                    new_poly_j = _build_leader_polyline(
                        rj["px"], rj["py"], nj_bx, nj_by, rj["bw"], rj["bh"], icon_r
                    )

                    old_cross, old_len = pair_crossings_and_len(
                        i_idx, j_idx, ri["polyline"], rj["polyline"]
                    )
                    new_cross, new_len = pair_crossings_and_len(
                        i_idx, j_idx, new_poly_i, new_poly_j
                    )
                    if new_cross < old_cross or (new_cross == old_cross and new_len < old_len - 1.0):
                        ri["bx"], ri["by"], ri["polyline"] = ni_bx, ni_by, new_poly_i
                        rj["bx"], rj["by"], rj["polyline"] = nj_bx, nj_by, new_poly_j
                        box_rect_by_idx[i_idx] = ni_rect
                        box_rect_by_idx[j_idx] = nj_rect
                        swapped_any = True
            if not swapped_any:
                break

    return [r for r in results if r is not None]


def _svg_symbol_markup(category: str, cx: float, cy: float, size: float = 8.0, fill: str = "#555555") -> str:
    """재료원 조사.ai 양식에 맞춘 자재별 기하 도형(■/▲/●/✡/◆ 등) SVG 요소를 반환합니다."""
    s = size
    stroke = 'stroke="#FFFFFF" stroke-width="1.6" stroke-linejoin="round"'
    if category == "레미콘":
        return f'<rect x="{cx - s:.1f}" y="{cy - s:.1f}" width="{s * 2:.1f}" height="{s * 2:.1f}" fill="{fill}" {stroke}/>'
    if category == "아스콘":
        pts = f"{cx:.1f},{cy - s * 1.15:.1f} {cx - s * 1.1:.1f},{cy + s * 0.95:.1f} {cx + s * 1.1:.1f},{cy + s * 0.95:.1f}"
        return f'<polygon points="{pts}" fill="{fill}" {stroke}/>'
    if category == "석산골재":
        return f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{s:.1f}" fill="{fill}" {stroke}/>'
    if category == "골재":
        pts = []
        for i in range(12):
            ang = math.radians(-90 + i * 30)
            rr = s * 1.25 if i % 2 == 0 else s * 0.58
            pts.append(f"{cx + rr * math.cos(ang):.1f},{cy + rr * math.sin(ang):.1f}")
        return f'<polygon points="{" ".join(pts)}" fill="{fill}" {stroke}/>'
    if category == "순환골재":
        pts = f"{cx:.1f},{cy - s * 1.2:.1f} {cx + s * 1.2:.1f},{cy:.1f} {cx:.1f},{cy + s * 1.2:.1f} {cx - s * 1.2:.1f},{cy:.1f}"
        return f'<polygon points="{pts}" fill="{fill}" {stroke}/>'
    if category == "건설폐기물":
        pts = f"{cx - s * 1.1:.1f},{cy - s * 0.9:.1f} {cx + s * 1.1:.1f},{cy - s * 0.9:.1f} {cx:.1f},{cy + s * 1.15:.1f}"
        return f'<polygon points="{pts}" fill="{fill}" {stroke}/>'
    if category == "사토장":
        pts = []
        for i in range(5):
            ang = math.radians(-90 + i * 72)
            pts.append(f"{cx + s * 1.15 * math.cos(ang):.1f},{cy + s * 1.15 * math.sin(ang):.1f}")
        return f'<polygon points="{" ".join(pts)}" fill="{fill}" {stroke}/>'
    pts = []
    for i in range(6):
        ang = math.radians(-90 + i * 60)
        pts.append(f"{cx + s * 1.15 * math.cos(ang):.1f},{cy + s * 1.15 * math.sin(ang):.1f}")
    return f'<polygon points="{" ".join(pts)}" fill="{fill}" {stroke}/>'


def export_illustrator_svg(
    sources: List[MaterialSource],
    site_name: str,
    site_address: str,
    site_lat: float,
    site_lng: float,
    radius_km: float,
    out_path: str | Path,
    fetch_basemap: bool = True,
) -> Path:
    """
    업로드하신 '재료원 조사.ai' 양식과 동일한 구성의 Adobe Illustrator 편집용 벡터 위치도(.svg)를 생성합니다.
    - 가로형 1200x720 캔버스 (재료원 조사.ai 비율 509.67x306.14pt 일치)
    - 6개 레이어 그룹: 01_배경지도, 02_반경원, 03_지시선(자재별), 04_자재별_아이콘(자재별), 05_기호_라벨(자재별), 06_현장_및_범례
    - 지시선 최소화형: 여유 구간은 아이콘 바로 옆에 선 없이 배치하고, 밀집 구간만 짧은 45° 꺾은선 연결
    """
    from xml.sax.saxutils import escape as xml_esc

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    W, H = 1200, 720
    cx, cy = W / 2.0, H / 2.0
    r_km = max(float(radius_km), 5.0)
    cos_lat = math.cos(math.radians(site_lat))

    zoom = 10
    for z_cand in range(14, 6, -1):
        m_per_px_cand = 156543.03392 * cos_lat / (2 ** z_cand)
        if (r_km * 1000.0 / m_per_px_cand) <= 325.0:
            zoom = z_cand
            break

    m_per_px = 156543.03392 * cos_lat / (2 ** zoom)
    n = 2 ** zoom
    tile_size = 256.0

    def world_xy(lat: float, lng: float) -> Tuple[float, float]:
        wx = (lng + 180.0) / 360.0 * n * tile_size
        lr = math.radians(lat)
        wy = (1.0 - math.log(math.tan(lr) + 1.0 / math.cos(lr)) / math.pi) / 2.0 * n * tile_size
        return wx, wy

    site_wx, site_wy = world_xy(site_lat, site_lng)

    def to_canvas(lat: float, lng: float) -> Tuple[float, float]:
        wx, wy = world_xy(lat, lng)
        return cx + (wx - site_wx), cy + (wy - site_wy)

    code_map = assign_material_codes(sources)
    basemap_b64 = _fetch_basemap_png_base64(site_lat, site_lng, zoom, W, H) if fetch_basemap else None

    parts: List[str] = [
        '<?xml version="1.0" encoding="UTF-8" standalone="no"?>',
        f'<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="{W}" height="{H}" viewBox="0 0 {W} {H}">',
        '  <defs>',
        '    <style>',
        '      .ring-label { font-family: "Malgun Gothic", "Apple SD Gothic Neo", "Noto Sans KR", sans-serif; font-size: 12px; font-weight: 700; fill: #FFFFFF; }',
        '      .code-label { font-family: "Malgun Gothic", "Apple SD Gothic Neo", "Noto Sans KR", sans-serif; font-size: 10px; font-weight: 700; fill: #222222; }',
        '      .legend-title { font-family: "Malgun Gothic", "Apple SD Gothic Neo", "Noto Sans KR", sans-serif; font-size: 13px; font-weight: 700; fill: #FFFFFF; }',
        '      .legend-text { font-family: "Malgun Gothic", "Apple SD Gothic Neo", "Noto Sans KR", sans-serif; font-size: 12px; font-weight: 600; fill: #222222; }',
        '    </style>',
        '  </defs>',
        # Layer 1: 배경 지도
        '  <g id="01_배경지도">',
        f'    <rect x="0" y="0" width="{W}" height="{H}" fill="#EFECE6"/>',
    ]
    if basemap_b64:
        parts.append(
            f'    <image x="0" y="0" width="{W}" height="{H}" href="data:image/png;base64,{basemap_b64}" preserveAspectRatio="none"/>'
        )
    parts.append('  </g>')

    # Layer 2: 반경원 (재료원 조사.ai 스타일 이중 점선 + 우하단 32도 방향 거리 알약 라벨)
    parts.append('  <g id="02_반경원">')
    step_val = 5.0 if r_km <= 25.0 else 10.0
    ring_steps: List[float] = []
    cur_r = step_val
    while cur_r < r_km - 1e-6:
        ring_steps.append(cur_r)
        cur_r += step_val
    ring_steps.append(r_km)

    fixed_obstacles: List[Tuple[float, float, float, float]] = []
    diag_ang = math.radians(32.0)
    for rk in ring_steps:
        rp = rk * 1000.0 / m_per_px
        parts.append(
            f'    <g id="반경_{rk:.0f}km">'
            f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{rp:.1f}" fill="none" stroke="#FFFFFF" stroke-width="3.2" stroke-opacity="0.9"/>'
            f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="{rp:.1f}" fill="none" stroke="#333333" stroke-width="1.8" stroke-dasharray="7,5"/>'
        )
        lx = cx + rp * math.cos(diag_ang)
        ly = cy + rp * math.sin(diag_ang)
        if 24 <= lx <= W - 36 and 20 <= ly <= H - 20:
            pill_w = 42.0 if rk < 10 else 48.0
            fixed_obstacles.append((lx - pill_w / 2.0, ly - 10.0, lx + pill_w / 2.0, ly + 10.0))
            parts.append(
                f'<rect x="{lx - pill_w / 2:.1f}" y="{ly - 10:.1f}" width="{pill_w:.1f}" height="20" rx="10" ry="10" fill="#6E6E6E" stroke="#FFFFFF" stroke-width="1.2"/>'
                f'<text x="{lx:.1f}" y="{ly + 4.2:.1f}" text-anchor="middle" class="ring-label">{rk:.0f}km</text>'
            )
        parts.append('    </g>')
    parts.append('  </g>')

    # 좌표 매핑 및 라벨 레이아웃 계산 (지시선 최소화형)
    by_cat: Dict[str, List[Tuple[MaterialSource, str, float, float]]] = {}
    for s in sorted(sources, key=_source_sort_distance):
        px, py = to_canvas(s.lat, s.lng)
        if 16 <= px <= W - 16 and 16 <= py <= H - 16:
            code = code_map.get(id(s), "")
            by_cat.setdefault(s.category, []).append((s, code, px, py))

    ordered_cats = [c for c in REPORT_CATEGORY_ORDER if c in by_cat] + [
        c for c in by_cat.keys() if c not in REPORT_CATEGORY_ORDER
    ]

    legend_cats = ordered_cats if ordered_cats else ["레미콘", "아스콘", "석산골재", "골재", "순환골재"]
    leg_w = 138.0
    leg_header_h = 26.0
    leg_row_h = 24.0
    leg_h = leg_header_h + len(legend_cats) * leg_row_h + 6.0
    leg_x = 18.0
    leg_y = H - leg_h - 18.0
    fixed_obstacles.append((leg_x - 8.0, leg_y - 8.0, leg_x + leg_w + 8.0, leg_y + leg_h + 8.0))
    fixed_obstacles.append((cx - 16.0, cy - 16.0, cx + 16.0, cy + 16.0))

    icon_r = 7.0
    label_entries: List[Dict[str, Any]] = []
    for cat in ordered_cats:
        for s, code, px, py in by_cat[cat]:
            if not code:
                continue
            bw = max(36.0, len(code) * 6.8 + 10.0)
            bh = 16.5
            label_entries.append({
                "id_key": id(s),
                "cat": cat,
                "code": code,
                "px": px,
                "py": py,
                "bw": bw,
                "bh": bh,
            })

    layout_items = _compute_clean_label_layout(
        label_entries,
        canvas_w=float(W),
        canvas_h=float(H),
        center_x=cx,
        center_y=cy,
        fixed_obstacles=fixed_obstacles,
        icon_r=icon_r,
        margin=10.0,
        box_pad=2.8,
    )
    layout_by_cat: Dict[str, List[Dict[str, Any]]] = {}
    for item in layout_items:
        layout_by_cat.setdefault(item["cat"], []).append(item)

    # Layer 3: 지시선 (자재별 그룹, 필요한 밀집 구간만)
    parts.append('  <g id="03_지시선">')
    for cat in ordered_cats:
        cat_leaders = [it for it in layout_by_cat.get(cat, []) if it["needs_leader"] and len(it["polyline"]) >= 2]
        if not cat_leaders:
            continue
        safe_cat_id = re.sub(r"[^0-9a-zA-Z가-힣_]", "_", cat)
        parts.append(f'    <g id="지시선_{safe_cat_id}">')
        for it in cat_leaders:
            pts_str = " ".join(f"{x:.1f},{y:.1f}" for x, y in it["polyline"])
            parts.append(
                f'      <polyline id="지시선_{xml_esc(it["code"])}" points="{pts_str}" fill="none" stroke="#525252" stroke-width="0.9" stroke-linecap="round" stroke-linejoin="round"/>'
            )
        parts.append('    </g>')
    parts.append('  </g>')

    # Layer 4: 자재별 아이콘
    parts.append('  <g id="04_자재별_아이콘">')
    for cat in ordered_cats:
        safe_cat_id = re.sub(r"[^0-9a-zA-Z가-힣_]", "_", cat)
        parts.append(f'    <g id="아이콘_{safe_cat_id}">')
        for s, code, px, py in by_cat[cat]:
            safe_id = xml_esc(re.sub(r"[^0-9a-zA-Z가-힣_-]", "_", f"{code}_{s.name}"))
            parts.append(f'      <g id="{safe_id}">{_svg_symbol_markup(cat, px, py, size=icon_r, fill="#555555")}</g>')
        parts.append('    </g>')
    parts.append('  </g>')

    # Layer 5: 기호 라벨 (자재별 그룹)
    parts.append('  <g id="05_기호_라벨">')
    for cat in ordered_cats:
        cat_labels = layout_by_cat.get(cat, [])
        if not cat_labels:
            continue
        safe_cat_id = re.sub(r"[^0-9a-zA-Z가-힣_]", "_", cat)
        parts.append(f'    <g id="라벨_{safe_cat_id}">')
        for it in cat_labels:
            bx, by, bw, bh = it["bx"], it["by"], it["bw"], it["bh"]
            code = it["code"]
            parts.append(
                f'      <g id="라벨_{xml_esc(code)}">'
                f'<rect x="{bx:.1f}" y="{by:.1f}" width="{bw:.1f}" height="{bh:.1f}" rx="3.5" ry="3.5" fill="#FFFFFF" stroke="#595959" stroke-width="0.9"/>'
                f'<text x="{bx + bw / 2.0:.1f}" y="{by + 11.8:.1f}" text-anchor="middle" class="code-label">{xml_esc(code)}</text>'
                f'</g>'
            )
        parts.append('    </g>')
    parts.append('  </g>')

    # Layer 6: 현장 위치 + 좌하단 범례 박스 (재료원 조사.ai 스타일)
    parts.append('  <g id="06_현장_및_범례">')
    parts.append(
        f'    <g id="현장위치">'
        f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="12" fill="#DC2626" fill-opacity="0.22" stroke="#DC2626" stroke-width="1.8"/>'
        f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="5.5" fill="#DC2626" stroke="#FFFFFF" stroke-width="1.6"/>'
        f'</g>'
    )

    parts.append('    <g id="범례">')
    parts.append(
        f'      <rect x="{leg_x:.1f}" y="{leg_y:.1f}" width="{leg_w:.1f}" height="{leg_h:.1f}" fill="#FFFFFF" stroke="#555555" stroke-width="1.2"/>'
    )
    parts.append(
        f'      <rect x="{leg_x:.1f}" y="{leg_y:.1f}" width="{leg_w:.1f}" height="{leg_header_h:.1f}" fill="#6E6E6E"/>'
    )
    parts.append(
        f'      <text x="{leg_x + leg_w / 2:.1f}" y="{leg_y + 17.5:.1f}" text-anchor="middle" class="legend-title">범  례</text>'
    )
    for idx, cat in enumerate(legend_cats):
        ry = leg_y + leg_header_h + 3.0 + idx * leg_row_h + leg_row_h / 2.0
        parts.append(f'      {_svg_symbol_markup(cat, leg_x + 22.0, ry, size=6.2, fill="#555555")}')
        parts.append(
            f'      <text x="{leg_x + 42.0:.1f}" y="{ry + 4.2:.1f}" class="legend-text">{xml_esc(cat)}</text>'
        )
    parts.append('    </g>')
    parts.append('  </g>')
    parts.append('</svg>')

    out_path.write_text("\n".join(parts), encoding="utf-8")
    return out_path


def _draw_pdf_symbol(c, category: str, cx: float, cy: float, size: float = 5.5) -> None:
    """재료원 조사.ai 양식에 맞춘 자재별 기하 도형(■/▲/●/✡/◆ 등)을 벡터 패스로 그립니다."""
    c.saveState()
    c.setFillColorRGB(0.33, 0.33, 0.33)
    c.setStrokeColorRGB(1.0, 1.0, 1.0)
    c.setLineWidth(1.2)
    c.setLineJoin(1)
    s = size
    if category == "레미콘":
        c.rect(cx - s, cy - s, s * 2, s * 2, stroke=1, fill=1)
    elif category == "석산골재":
        c.circle(cx, cy, s, stroke=1, fill=1)
    else:
        p = c.beginPath()
        if category == "아스콘":
            pts = [(cx, cy + s * 1.15), (cx - s * 1.1, cy - s * 0.95), (cx + s * 1.1, cy - s * 0.95)]
        elif category == "골재":
            pts = []
            for i in range(12):
                ang = math.radians(90 + i * 30)
                rr = s * 1.25 if i % 2 == 0 else s * 0.58
                pts.append((cx + rr * math.cos(ang), cy + rr * math.sin(ang)))
        elif category == "순환골재":
            pts = [(cx, cy + s * 1.2), (cx + s * 1.2, cy), (cx, cy - s * 1.2), (cx - s * 1.2, cy)]
        elif category == "건설폐기물":
            pts = [(cx - s * 1.1, cy + s * 0.9), (cx + s * 1.1, cy + s * 0.9), (cx, cy - s * 1.15)]
        elif category == "사토장":
            pts = [(cx + s * 1.15 * math.cos(math.radians(90 + i * 72)), cy + s * 1.15 * math.sin(math.radians(90 + i * 72))) for i in range(5)]
        else:
            pts = [(cx + s * 1.15 * math.cos(math.radians(90 + i * 60)), cy + s * 1.15 * math.sin(math.radians(90 + i * 60))) for i in range(6)]
        p.moveTo(pts[0][0], pts[0][1])
        for x, y in pts[1:]:
            p.lineTo(x, y)
        p.close()
        c.drawPath(p, stroke=1, fill=1)
    c.restoreState()


def _register_korean_pdf_font() -> str:
    """시스템 한글 TTF 폰트(맑은 고딕/나눔고딕/NotoSansKR)를 우선 등록하고, 없으면 표준 CID 한글 폰트를 반환합니다."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.pdfbase.ttfonts import TTFont

    ttf_candidates = [
        ("SurveyKoreanGothic", Path("C:/Windows/Fonts/malgun.ttf")),
        ("SurveyKoreanGothic", Path("C:/Windows/Fonts/malgunbd.ttf")),
        ("SurveyKoreanGothic", Path("/usr/share/fonts/truetype/nanum/NanumGothic.ttf")),
        ("SurveyKoreanGothic", Path("/usr/share/fonts/truetype/nanum/NanumBarunGothic.ttf")),
        ("SurveyKoreanGothic", Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc")),
        ("SurveyKoreanGothic", Path("/System/Library/Fonts/AppleSDGothicNeo.ttc")),
    ]
    for fname, fpath in ttf_candidates:
        if fpath.exists():
            try:
                pdfmetrics.getFont(fname)
                return fname
            except KeyError:
                try:
                    pdfmetrics.registerFont(TTFont(fname, str(fpath)))
                    return fname
                except Exception:
                    continue

    cid_name = "HYGothic-Medium"
    try:
        pdfmetrics.getFont(cid_name)
    except KeyError:
        pdfmetrics.registerFont(UnicodeCIDFont(cid_name))
    return cid_name


def _add_ocg_layers_to_pdf(pdf_path: Path, layer_names: List[Tuple[str, str]]) -> None:
    """생성된 PDF-호환 .ai 파일에 Adobe Illustrator 레이어 패널용 OCG(Optional Content Groups)를 등록합니다."""
    try:
        from pypdf import PdfReader, PdfWriter
        from pypdf.generic import ArrayObject, DictionaryObject, NameObject, TextStringObject
    except ImportError:
        return

    reader = PdfReader(str(pdf_path))
    writer = PdfWriter()
    writer.append(reader)

    page = writer.pages[0]
    resources = page.get("/Resources")
    if resources is None:
        resources = DictionaryObject()
        page[NameObject("/Resources")] = resources
    else:
        resources = resources.get_object()

    props = resources.get("/Properties")
    if props is None:
        props = DictionaryObject()
        resources[NameObject("/Properties")] = props
    else:
        props = props.get_object()

    ocg_refs = ArrayObject()
    for tag, display_name in layer_names:
        ocg = DictionaryObject({
            NameObject("/Type"): NameObject("/OCG"),
            NameObject("/Name"): TextStringObject(display_name),
        })
        ocg_ref = writer._add_object(ocg)
        props[NameObject(f"/{tag}")] = ocg_ref
        ocg_refs.append(ocg_ref)

    oc_props = DictionaryObject({
        NameObject("/OCGs"): ocg_refs,
        NameObject("/D"): DictionaryObject({
            NameObject("/Name"): TextStringObject("Default"),
            NameObject("/Order"): ocg_refs,
            NameObject("/ON"): ocg_refs,
        }),
    })
    writer._root_object[NameObject("/OCProperties")] = oc_props

    tmp_path = pdf_path.with_suffix(".ai.tmp")
    with open(tmp_path, "wb") as f:
        writer.write(f)
    tmp_path.replace(pdf_path)


def export_illustrator_ai(
    sources: List[MaterialSource],
    site_name: str,
    site_address: str,
    site_lat: float,
    site_lng: float,
    radius_km: float,
    out_path: str | Path,
    fetch_basemap: bool = True,
) -> Path:
    """
    업로드하신 '###울산함양 샘플.ai' 아트보드 크기(1536.62 x 841.89 pt)와 '재료원 조사.ai' 기호 양식을 반영한
    Adobe Illustrator 레이어 분리형 벡터 파일(.ai)을 생성합니다.
    - 독립 OCG 레이어: 01_배경지도, 02_반경원, 03_지시선_{자재}, 04_아이콘_{자재}, 05_라벨_{자재}, 06_현장_및_범례
    - 무료 공개 지도 타일(ArcGIS/OSM) 빽판 자동 삽입 (API KEY 워터마크 없음)
    - 지시선 최소화형: 여유 구간은 아이콘 바로 옆에 선 없이 배치하고, 밀집 구간만 비교차 45° 꺾은선 + 2-opt 교차 해제
    """
    import base64
    from io import BytesIO
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.lib.utils import ImageReader

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    kr_font = _register_korean_pdf_font()
    code_font = "Helvetica-Bold"

    # ###울산함양 샘플.ai 실제 아트보드 크기 (1536.62 x 841.89 pt) 일치
    W_PT, H_PT = 1536.62, 841.89
    CX, CY = W_PT / 2.0, H_PT / 2.0
    MAP_PX_W, MAP_PX_H = 1920, 1052
    scale_x = W_PT / MAP_PX_W
    scale_y = H_PT / MAP_PX_H

    r_km = max(float(radius_km), 5.0)
    cos_lat = math.cos(math.radians(site_lat))

    zoom = 10
    for z_cand in range(14, 6, -1):
        m_per_px_cand = 156543.03392 * cos_lat / (2 ** z_cand)
        if (r_km * 1000.0 / m_per_px_cand) <= 440.0:
            zoom = z_cand
            break

    m_per_px = 156543.03392 * cos_lat / (2 ** zoom)
    n = 2 ** zoom
    tile_size = 256.0

    def world_xy(lat: float, lng: float) -> Tuple[float, float]:
        wx = (lng + 180.0) / 360.0 * n * tile_size
        lr = math.radians(lat)
        wy = (1.0 - math.log(math.tan(lr) + 1.0 / math.cos(lr)) / math.pi) / 2.0 * n * tile_size
        return wx, wy

    site_wx, site_wy = world_xy(site_lat, site_lng)

    def to_pdf_pt(lat: float, lng: float) -> Tuple[float, float]:
        wx, wy = world_xy(lat, lng)
        px = MAP_PX_W / 2.0 + (wx - site_wx)
        py = MAP_PX_H / 2.0 + (wy - site_wy)
        return px * scale_x, H_PT - (py * scale_y)

    code_map = assign_material_codes(sources)
    basemap_b64 = _fetch_basemap_png_base64(site_lat, site_lng, zoom, MAP_PX_W, MAP_PX_H) if fetch_basemap else None

    c = rl_canvas.Canvas(str(out_path), pagesize=(W_PT, H_PT))
    c.setTitle(f"{site_name} 재료원 조사 위치도")
    c.setAuthor("건설공사 재료원 기초조사 자동화")

    layer_specs: List[Tuple[str, str]] = []

    # Layer 1: 01_배경지도
    layer_specs.append(("L1", "01_배경지도"))
    c._code.append("/OC /L1 BDC")
    c.saveState()
    c.setFillColorRGB(0.95, 0.94, 0.92)
    c.rect(0, 0, W_PT, H_PT, stroke=0, fill=1)
    if basemap_b64:
        try:
            img_bytes = base64.b64decode(basemap_b64)
            c.drawImage(ImageReader(BytesIO(img_bytes)), 0, 0, width=W_PT, height=H_PT)
        except Exception:
            pass
    c.restoreState()
    c._code.append("EMC")

    # Layer 2: 02_반경원
    layer_specs.append(("L2", "02_반경원"))
    c._code.append("/OC /L2 BDC")
    step_val = 5.0 if r_km <= 20.0 else 10.0
    ring_steps: List[float] = []
    cur_r = step_val
    while cur_r < r_km - 1e-6:
        ring_steps.append(cur_r)
        cur_r += step_val
    ring_steps.append(r_km)

    fixed_obstacles: List[Tuple[float, float, float, float]] = []
    diag_ang = math.radians(-32.0)
    for rk in ring_steps:
        rp = (rk * 1000.0 / m_per_px) * scale_x
        c.saveState()
        c.setStrokeColorRGB(1.0, 1.0, 1.0)
        c.setLineWidth(3.2)
        c.circle(CX, CY, rp, stroke=1, fill=0)
        c.setStrokeColorRGB(0.18, 0.18, 0.18)
        c.setLineWidth(1.6)
        c.setDash(7, 4.5)
        c.circle(CX, CY, rp, stroke=1, fill=0)
        c.restoreState()

        lx = CX + rp * math.cos(diag_ang)
        ly = CY + rp * math.sin(diag_ang)
        if 30 <= lx <= W_PT - 40 and 20 <= ly <= H_PT - 20:
            pill_w = 46.0 if rk < 10 else 52.0
            pill_h = 20.0
            fixed_obstacles.append((lx - pill_w / 2.0, ly - pill_h / 2.0, lx + pill_w / 2.0, ly + pill_h / 2.0))
            c.saveState()
            c.setFillColorRGB(0.40, 0.40, 0.40)
            c.setStrokeColorRGB(1.0, 1.0, 1.0)
            c.setLineWidth(1.2)
            c.roundRect(lx - pill_w / 2.0, ly - pill_h / 2.0, pill_w, pill_h, 10.0, stroke=1, fill=1)
            c.setFillColorRGB(1.0, 1.0, 1.0)
            c.setFont(code_font, 11.0)
            c.drawCentredString(lx, ly - 3.8, f"{rk:.0f}km")
            c.restoreState()
    c._code.append("EMC")

    # 좌표 매핑
    by_cat: Dict[str, List[Tuple[MaterialSource, str, float, float]]] = {}
    for s in sorted(sources, key=_source_sort_distance):
        px, py = to_pdf_pt(s.lat, s.lng)
        if 20 <= px <= W_PT - 20 and 20 <= py <= H_PT - 20:
            by_cat.setdefault(s.category, []).append((s, code_map.get(id(s), ""), px, py))

    ordered_cats = [cat for cat in REPORT_CATEGORY_ORDER if cat in by_cat] + [
        cat for cat in by_cat.keys() if cat not in REPORT_CATEGORY_ORDER
    ]

    # 범례 영역 및 현장 마커를 라벨 배치 금지 구역에 등록
    legend_cats = ordered_cats if ordered_cats else ["레미콘", "아스콘", "석산골재", "골재", "순환골재"]
    leg_w = 152.0
    leg_hdr_h = 28.0
    leg_row_h = 26.0
    leg_h = leg_hdr_h + len(legend_cats) * leg_row_h + 8.0
    leg_x = 24.0
    leg_y = 24.0
    fixed_obstacles.append((leg_x - 8.0, leg_y - 8.0, leg_x + leg_w + 8.0, leg_y + leg_h + 8.0))
    fixed_obstacles.append((CX - 16.0, CY - 16.0, CX + 16.0, CY + 16.0))

    icon_r = 6.5
    label_entries: List[Dict[str, Any]] = []
    for cat in ordered_cats:
        for s, code, px, py in by_cat[cat]:
            if not code:
                continue
            bw = max(36.0, len(code) * 6.4 + 10.0)
            bh = 16.0
            label_entries.append({
                "id_key": id(s),
                "cat": cat,
                "code": code,
                "px": px,
                "py": py,
                "bw": bw,
                "bh": bh,
            })

    layout_items = _compute_clean_label_layout(
        label_entries,
        canvas_w=W_PT,
        canvas_h=H_PT,
        center_x=CX,
        center_y=CY,
        fixed_obstacles=fixed_obstacles,
        icon_r=icon_r,
        margin=10.0,
        box_pad=2.8,
    )
    layout_by_cat: Dict[str, List[Dict[str, Any]]] = {}
    for item in layout_items:
        layout_by_cat.setdefault(item["cat"], []).append(item)

    # Layer 3: 03_지시선_{자재} (지시선이 필요한 밀집 구간만 자재별 분리 생성)
    for idx, cat in enumerate(ordered_cats, start=1):
        cat_leaders = [it for it in layout_by_cat.get(cat, []) if it["needs_leader"] and len(it["polyline"]) >= 2]
        if not cat_leaders:
            continue
        tag = f"L3_{idx}"
        layer_specs.append((tag, f"03_지시선_{cat}"))
        c._code.append(f"/OC /{tag} BDC")
        c.saveState()
        c.setStrokeColorRGB(0.32, 0.32, 0.32)
        c.setLineWidth(0.75)
        c.setLineCap(1)
        c.setLineJoin(1)
        for it in cat_leaders:
            pts = it["polyline"]
            p = c.beginPath()
            p.moveTo(pts[0][0], pts[0][1])
            for x, y in pts[1:]:
                p.lineTo(x, y)
            c.drawPath(p, stroke=1, fill=0)
        c.restoreState()
        c._code.append("EMC")

    # Layer 4: 04_아이콘_{자재}
    for idx, cat in enumerate(ordered_cats, start=1):
        tag = f"L4_{idx}"
        layer_specs.append((tag, f"04_아이콘_{cat}"))
        c._code.append(f"/OC /{tag} BDC")
        for s, code, px, py in by_cat[cat]:
            _draw_pdf_symbol(c, cat, px, py, size=icon_r)
        c._code.append("EMC")

    # Layer 5: 05_라벨_{자재}
    for idx, cat in enumerate(ordered_cats, start=1):
        cat_labels = layout_by_cat.get(cat, [])
        if not cat_labels:
            continue
        tag = f"L5_{idx}"
        layer_specs.append((tag, f"05_라벨_{cat}"))
        c._code.append(f"/OC /{tag} BDC")
        for it in cat_labels:
            bx, by, bw, bh = it["bx"], it["by"], it["bw"], it["bh"]
            code = it["code"]
            c.saveState()
            c.setFillColorRGB(1.0, 1.0, 1.0)
            c.setStrokeColorRGB(0.35, 0.35, 0.35)
            c.setLineWidth(0.85)
            c.roundRect(bx, by, bw, bh, 3.5, stroke=1, fill=1)
            c.setFillColorRGB(0.10, 0.10, 0.10)
            c.setFont(code_font, 9.0)
            c.drawCentredString(bx + bw / 2.0, by + 4.8, code)
            c.restoreState()
        c._code.append("EMC")

    # Layer 6: 06_현장_및_범례
    layer_specs.append(("L6", "06_현장_및_범례"))
    c._code.append("/OC /L6 BDC")
    c.saveState()
    c.setFillColorRGB(0.86, 0.15, 0.15)
    c.setStrokeColorRGB(0.86, 0.15, 0.15)
    c.setLineWidth(2.0)
    c.circle(CX, CY, 12.0, stroke=1, fill=0)
    c.setStrokeColorRGB(1.0, 1.0, 1.0)
    c.setLineWidth(1.6)
    c.circle(CX, CY, 5.5, stroke=1, fill=1)
    c.restoreState()

    c.saveState()
    c.setFillColorRGB(1.0, 1.0, 1.0)
    c.setStrokeColorRGB(0.30, 0.30, 0.30)
    c.setLineWidth(1.2)
    c.rect(leg_x, leg_y, leg_w, leg_h, stroke=1, fill=1)
    c.setFillColorRGB(0.42, 0.42, 0.42)
    c.rect(leg_x, leg_y + leg_h - leg_hdr_h, leg_w, leg_hdr_h, stroke=0, fill=1)
    c.setFillColorRGB(1.0, 1.0, 1.0)
    c.setFont(kr_font, 13.0)
    c.drawCentredString(leg_x + leg_w / 2.0, leg_y + leg_h - 19.0, "범  례")
    for idx, cat in enumerate(legend_cats):
        ry = leg_y + leg_h - leg_hdr_h - 4.0 - (idx + 0.5) * leg_row_h
        _draw_pdf_symbol(c, cat, leg_x + 24.0, ry, size=6.2)
        c.setFillColorRGB(0.12, 0.12, 0.12)
        c.setFont(kr_font, 12.0)
        c.drawString(leg_x + 46.0, ry - 4.2, cat)
    c.restoreState()
    c._code.append("EMC")

    c.showPage()
    c.save()

    _add_ocg_layers_to_pdf(out_path, layer_specs)
    return out_path


def export_hwpx_report(
    sources: List[MaterialSource],
    site_name: str,
    site_address: str,
    site_lat: float,
    site_lng: float,
    radius_km: float,
    out_path: str | Path,
) -> Path:
    """
    업로드하신 '250725토목시공_재료원 및 사토장조사.hwp' 양식에 맞춰 섹션별 1페이지에 딱 맞게
    한컴오피스 표준 한글 보고서(.hwpx)를 생성합니다.
    - 표지: 사업명 / 재료원 및 사토장 조사 / 작성년월
    - Ⅰ. 재료원 조사 - 1. 레미콘/아스콘 업체 (지도 칸 + 가. 레미콘 + 나. 아스콘 + 다. 검토결과 -> 1페이지 맞춤)
    - Ⅰ. 재료원 조사 - 2. 골재 업체 (지도 칸 + 가. 골재 + 나. 순환골재 + 다. 검토결과 -> 1페이지 맞춤)
    - Ⅱ. 사토장 조사 (사토장·토취장·건설폐기물 조회 결과 있을 시 -> 1페이지 맞춤)
    """
    import zipfile
    from datetime import datetime
    from xml.sax.saxutils import escape as xml_esc

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    code_map = assign_material_codes(sources)
    ym_str = datetime.now().strftime("%Y. %m")

    # 기준 지역명 추출 (예: "충북 음성군" 등 앞 2단어)
    addr_tokens = (site_address or "").strip().split()
    region_label = " ".join(addr_tokens[:2]) if len(addr_tokens) >= 2 else (site_address or site_name)

    tbl_counter = [1000]
    para_counter = [1]

    def p_xml(text: str, char_pr: int = 0, para_pr: int = 0, page_break: bool = False) -> str:
        pid = para_counter[0]
        para_counter[0] += 1
        pb = "1" if page_break else "0"
        return (
            f'<hp:p id="{pid}" paraPrIDRef="{para_pr}" styleIDRef="0" pageBreak="{pb}" columnBreak="0" merged="0">'
            f'<hp:run charPrIDRef="{char_pr}"><hp:t>{xml_esc(text)}</hp:t></hp:run>'
            f'</hp:p>'
        )

    def make_banner(roman: str, main_title: str, sub_title: str, page_break: bool = True) -> str:
        """상단 장 제목 배너 (Ⅰ | 재료원 조사 / 건설공사 / 사업명) - 1페이지 맞춤용 컴팩트 박스."""
        tbl_counter[0] += 1
        tid = tbl_counter[0]
        pid = para_counter[0]
        para_counter[0] += 1
        pb = "1" if page_break else "0"
        c0_w, c1_w = 5500, 45524
        total_w = c0_w + c1_w
        row_h = 2200
        return (
            f'<hp:p id="{pid}" paraPrIDRef="0" styleIDRef="0" pageBreak="{pb}" columnBreak="0" merged="0">'
            f'<hp:run charPrIDRef="0">'
            f'<hp:tbl id="{tid}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="0" rowCnt="1" colCnt="2" cellSpacing="0" borderFillIDRef="2" noAdjust="0">'
            f'<hp:sz width="{total_w}" widthRelTo="ABSOLUTE" height="{row_h}" heightRelTo="ABSOLUTE" protect="0"/>'
            f'<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
            f'<hp:outMargin left="0" right="0" top="0" bottom="140"/>'
            f'<hp:inMargin left="180" right="180" top="60" bottom="60"/>'
            f'<hp:tr>'
            f'<hp:tc name="" header="0" hasMargin="1" protect="0" editable="0" dirty="0" borderFillIDRef="4">'
            f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">'
            f'{p_xml(roman, char_pr=7, para_pr=1)}'
            f'</hp:subList>'
            f'<hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/>'
            f'<hp:cellSz width="{c0_w}" height="{row_h}"/><hp:cellMargin left="120" right="120" top="60" bottom="60"/>'
            f'</hp:tc>'
            f'<hp:tc name="" header="0" hasMargin="1" protect="0" editable="0" dirty="0" borderFillIDRef="3">'
            f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">'
            f'{p_xml(main_title, char_pr=5, para_pr=0)}'
            f'{p_xml(sub_title, char_pr=8, para_pr=0)}'
            f'</hp:subList>'
            f'<hp:cellAddr colAddr="1" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/>'
            f'<hp:cellSz width="{c1_w}" height="{row_h}"/><hp:cellMargin left="220" right="180" top="60" bottom="60"/>'
            f'</hp:tc>'
            f'</hp:tr>'
            f'</hp:tbl>'
            f'</hp:run></hp:p>'
        )

    def make_map_placeholder(caption: str, box_height: int = 12000) -> str:
        """지도 삽입용 1칸 박스 (높이를 동적으로 조절해 1페이지 안에 딱 맞게 유지)."""
        tbl_counter[0] += 1
        tid = tbl_counter[0]
        pid = para_counter[0]
        para_counter[0] += 1
        total_w = 51024
        return (
            f'<hp:p id="{pid}" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
            f'<hp:run charPrIDRef="0">'
            f'<hp:tbl id="{tid}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="0" rowCnt="1" colCnt="1" cellSpacing="0" borderFillIDRef="2" noAdjust="0">'
            f'<hp:sz width="{total_w}" widthRelTo="ABSOLUTE" height="{box_height}" heightRelTo="ABSOLUTE" protect="0"/>'
            f'<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
            f'<hp:outMargin left="0" right="0" top="60" bottom="120"/>'
            f'<hp:inMargin left="180" right="180" top="60" bottom="60"/>'
            f'<hp:tr>'
            f'<hp:tc name="" header="0" hasMargin="1" protect="0" editable="0" dirty="0" borderFillIDRef="5">'
            f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">'
            f'{p_xml(caption, char_pr=8, para_pr=1)}'
            f'</hp:subList>'
            f'<hp:cellAddr colAddr="0" rowAddr="0"/><hp:cellSpan colSpan="1" rowSpan="1"/>'
            f'<hp:cellSz width="{total_w}" height="{box_height}"/><hp:cellMargin left="120" right="120" top="60" bottom="60"/>'
            f'</hp:tc>'
            f'</hp:tr>'
            f'</hp:tbl>'
            f'</hp:run></hp:p>'
        )

    def make_table(
        rows: List[List[str]],
        col_widths: List[int],
        header_rows: int = 1,
        center_cols: Optional[set] = None,
        row_height: int = 1350,
    ) -> str:
        center_cols = center_cols or set()
        tbl_counter[0] += 1
        tid = tbl_counter[0]
        pid = para_counter[0]
        para_counter[0] += 1
        total_w = sum(col_widths)
        row_cnt = len(rows)
        col_cnt = len(col_widths)
        tr_parts: List[str] = []
        for r_idx, row_vals in enumerate(rows):
            is_hdr = r_idx < header_rows
            tc_parts: List[str] = []
            rh = int(row_height * 1.15) if is_hdr else row_height
            for c_idx in range(col_cnt):
                val = str(row_vals[c_idx]) if c_idx < len(row_vals) else ""
                bf_id = "3" if is_hdr else "2"
                cp_id = 2 if is_hdr else 0
                pp_id = 1 if (is_hdr or c_idx in center_cols) else 0
                w = col_widths[c_idx]
                tc_parts.append(
                    f'<hp:tc name="" header="{1 if is_hdr else 0}" hasMargin="1" protect="0" editable="0" dirty="0" borderFillIDRef="{bf_id}">'
                    f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">'
                    f'{p_xml(val, char_pr=cp_id, para_pr=pp_id)}'
                    f'</hp:subList>'
                    f'<hp:cellAddr colAddr="{c_idx}" rowAddr="{r_idx}"/>'
                    f'<hp:cellSpan colSpan="1" rowSpan="1"/>'
                    f'<hp:cellSz width="{w}" height="{rh}"/>'
                    f'<hp:cellMargin left="140" right="140" top="55" bottom="55"/>'
                    f'</hp:tc>'
                )
            tr_parts.append(f'<hp:tr>{"".join(tc_parts)}</hp:tr>')

        return (
            f'<hp:p id="{pid}" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
            f'<hp:run charPrIDRef="0">'
            f'<hp:tbl id="{tid}" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="1" rowCnt="{row_cnt}" colCnt="{col_cnt}" cellSpacing="0" borderFillIDRef="2" noAdjust="0">'
            f'<hp:sz width="{total_w}" widthRelTo="ABSOLUTE" height="{row_cnt * row_height}" heightRelTo="ABSOLUTE" protect="0"/>'
            f'<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/>'
            f'<hp:outMargin left="0" right="0" top="50" bottom="110"/>'
            f'<hp:inMargin left="140" right="140" top="55" bottom="55"/>'
            f'{"".join(tr_parts)}'
            f'</hp:tbl>'
            f'</hp:run></hp:p>'
        )

    def _sort_key_time_dist(s: MaterialSource) -> Tuple[float, float]:
        t = float(s.drive_min) if s.drive_min is not None else 9999.0
        d = _source_sort_distance(s)
        return (t, d)

    def _build_rows(items: List[MaterialSource], company_col: str, max_rows: int = 8) -> Tuple[List[List[str]], List[MaterialSource], int]:
        sorted_items = sorted(items, key=_sort_key_time_dist)
        shown = sorted_items[:max_rows]
        rows: List[List[str]] = [["구분", company_col, "주소", "연락처", "운반거리(km)", "소요시간(min)"]]
        if shown:
            for it in shown:
                code = code_map.get(id(it), "-")
                dist_txt = f"{it.drive_km:.1f}" if it.drive_km is not None else f"{it.straight_km:.1f}"
                min_txt = f"{int(round(it.drive_min))}" if it.drive_min is not None else "-"
                rows.append([code, it.name, it.address, it.phone or "-", dist_txt, min_txt])
        else:
            rows.append(["-", "반경 내 해당 업체 없음", "-", "-", "-", "-"])
        return rows, shown, len(sorted_items)

    def _summary_line(label: str, items: List[MaterialSource], total_cnt: int, max_rows: int = 8) -> str:
        if not items:
            return f"ㆍ{region_label} 일대 {radius_km:.0f}km 반경 조사결과 해당 {label} 업체가 검색되지 않음."
        first_it = items[0]
        last_it = items[-1]
        c1 = code_map.get(id(first_it), "")
        c2 = code_map.get(id(last_it), "")
        if first_it.drive_min is not None and last_it.drive_min is not None:
            metric = f"최소 소요시간 {c1} {first_it.name} {int(round(first_it.drive_min))}분 / 최대 소요시간 {c2} {last_it.name} {int(round(last_it.drive_min))}분"
        else:
            d1 = _source_sort_distance(first_it)
            d2 = _source_sort_distance(last_it)
            metric = f"최단 거리 {c1} {first_it.name} {d1:.1f}km / 최장 거리 {c2} {last_it.name} {d2:.1f}km"
        extra = f" (상위 {len(items)}개소 표기 / 전체 {total_cnt}개소)" if total_cnt > max_rows else ""
        return f"ㆍ{region_label} 일대 {radius_km:.0f}km 반경 조사결과 {label} {metric}으로 조사됨.{extra}"

    # 6열 폭 합계 = 51024 HWPUNIT (A4 180mm 본문 폭에 정확히 맞춤)
    COL_W = [4200, 10500, 19524, 7000, 4900, 4900]
    CENTER_COLS = {0, 3, 4, 5}
    SUB_HEADER = f"건설공사 / {site_name}"

    body_parts: List[str] = []

    # =========================================================================
    # Page 1: 표지 (250725토목시공_재료원 및 사토장조사.hwp 양식)
    # =========================================================================
    for _ in range(7):
        body_parts.append(p_xml("", char_pr=0, para_pr=1))
    body_parts.append(p_xml(site_name, char_pr=4, para_pr=1))
    body_parts.append(p_xml("", char_pr=0, para_pr=1))
    body_parts.append(p_xml("재료원 및 사토장 조사", char_pr=3, para_pr=1))
    body_parts.append(p_xml("", char_pr=0, para_pr=1))
    body_parts.append(p_xml(ym_str, char_pr=4, para_pr=1))
    for _ in range(4):
        body_parts.append(p_xml("", char_pr=0, para_pr=1))
    body_parts.append(p_xml(f"기준 현장 : {site_address} (조사 반경 {radius_km:.0f}km)", char_pr=8, para_pr=1))

    # =========================================================================
    # Page 2: Ⅰ. 재료원 조사 - 1. 레미콘/아스콘 업체 (1페이지 고정 맞춤)
    # =========================================================================
    rc_all = [s for s in sources if s.category == "레미콘"]
    ac_all = [s for s in sources if s.category == "아스콘"]
    rc_rows, rc_shown, rc_tot = _build_rows(rc_all, "회사명", max_rows=8)
    ac_rows, ac_shown, ac_tot = _build_rows(ac_all, "회사명", max_rows=8)

    total_p2_rows = len(rc_rows) + len(ac_rows)
    p2_map_h = max(8500, min(14500, 27000 - total_p2_rows * 1050))

    body_parts.append(make_banner("Ⅰ", "재료원 조사", SUB_HEADER, page_break=True))
    body_parts.append(p_xml("1. 레미콘/아스콘 업체", char_pr=6, para_pr=0))
    body_parts.append(make_map_placeholder("지도 (함께 다운로드한 일러스트 위치도 .ai 또는 반경 지도 이미지를 삽입하세요)", box_height=p2_map_h))
    body_parts.append(p_xml("가. 레미콘", char_pr=9, para_pr=0))
    body_parts.append(make_table(rc_rows, COL_W, header_rows=1, center_cols=CENTER_COLS, row_height=1300))
    body_parts.append(p_xml("나. 아스콘", char_pr=9, para_pr=0))
    body_parts.append(make_table(ac_rows, COL_W, header_rows=1, center_cols=CENTER_COLS, row_height=1300))
    body_parts.append(p_xml("다. 검토결과", char_pr=9, para_pr=0))
    body_parts.append(p_xml(_summary_line("레미콘", rc_shown, rc_tot, max_rows=8), char_pr=0, para_pr=0))
    body_parts.append(p_xml(_summary_line("아스콘", ac_shown, ac_tot, max_rows=8), char_pr=0, para_pr=0))

    # =========================================================================
    # Page 3: Ⅰ. 재료원 조사 - 2. 골재 업체 (1페이지 고정 맞춤)
    # =========================================================================
    ag_all = [s for s in sources if s.category in ("골재", "석산골재")]
    et_all = [s for s in sources if s.category == "순환골재"]
    ag_rows, ag_shown, ag_tot = _build_rows(ag_all, "업체명", max_rows=8)
    et_rows, et_shown, et_tot = _build_rows(et_all, "업체명", max_rows=8)

    total_p3_rows = len(ag_rows) + len(et_rows)
    p3_map_h = max(8500, min(14500, 27000 - total_p3_rows * 1050))

    body_parts.append(make_banner("Ⅰ", "재료원 조사", SUB_HEADER, page_break=True))
    body_parts.append(p_xml("2. 골재 업체", char_pr=6, para_pr=0))
    body_parts.append(make_map_placeholder("지도 (함께 다운로드한 일러스트 위치도 .ai 또는 반경 지도 이미지를 삽입하세요)", box_height=p3_map_h))
    body_parts.append(p_xml("가. 골재 (골재·석산골재)", char_pr=9, para_pr=0))
    body_parts.append(make_table(ag_rows, COL_W, header_rows=1, center_cols=CENTER_COLS, row_height=1300))
    body_parts.append(p_xml("나. 순환골재", char_pr=9, para_pr=0))
    body_parts.append(make_table(et_rows, COL_W, header_rows=1, center_cols=CENTER_COLS, row_height=1300))
    body_parts.append(p_xml("다. 검토결과", char_pr=9, para_pr=0))
    body_parts.append(p_xml(_summary_line("골재", ag_shown, ag_tot, max_rows=8), char_pr=0, para_pr=0))
    body_parts.append(p_xml(_summary_line("순환골재", et_shown, et_tot, max_rows=8), char_pr=0, para_pr=0))

    # =========================================================================
    # Page 4: Ⅱ. 사토장 조사 (사토장 / 토취장 / 건설폐기물, 1페이지 고정 맞춤)
    # =========================================================================
    sp_all = [s for s in sources if s.category == "사토장"]
    br_all = [s for s in sources if s.category in ("토취장", "건설폐기물")]
    sp_rows, sp_shown, sp_tot = _build_rows(sp_all, "업체명", max_rows=8)
    br_rows, br_shown, br_tot = _build_rows(br_all, "업체명", max_rows=8)

    total_p4_rows = len(sp_rows) + len(br_rows)
    p4_map_h = max(8500, min(14500, 27000 - total_p4_rows * 1050))

    body_parts.append(make_banner("Ⅱ", "사토장 조사", SUB_HEADER, page_break=True))
    body_parts.append(p_xml("1. 사토장 및 기타 재료원 현황", char_pr=6, para_pr=0))
    body_parts.append(make_map_placeholder("지도 (사토장·토취장·건설폐기물 위치도 삽입 영역)", box_height=p4_map_h))
    body_parts.append(p_xml("가. 사토장", char_pr=9, para_pr=0))
    body_parts.append(make_table(sp_rows, COL_W, header_rows=1, center_cols=CENTER_COLS, row_height=1300))
    body_parts.append(p_xml("나. 토취장 / 건설폐기물", char_pr=9, para_pr=0))
    body_parts.append(make_table(br_rows, COL_W, header_rows=1, center_cols=CENTER_COLS, row_height=1300))
    body_parts.append(p_xml("다. 검토결과", char_pr=9, para_pr=0))
    body_parts.append(p_xml(_summary_line("사토장", sp_shown, sp_tot, max_rows=8), char_pr=0, para_pr=0))
    body_parts.append(p_xml(_summary_line("토취장/건설폐기물", br_shown, br_tot, max_rows=8), char_pr=0, para_pr=0))

    section_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<hs:sec xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
        'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
        'xmlns:hp10="http://www.hancom.co.kr/hwpml/2016/paragraph" '
        'xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" '
        'xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" '
        'xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head">'
        '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
        '<hp:run charPrIDRef="0">'
        '<hp:secPr id="" textDirection="HORIZONTAL" spaceColumns="1134" tabStop="8000" tabStopVal="4000" tabStopUnit="HWPUNIT" outlineShapeIDRef="1" memoShapeIDRef="0" textVerticalWidthHead="0" masterPageCnt="0">'
        '<hp:grid lineGrid="0" charGrid="0" wonggojiFormat="0"/>'
        '<hp:startNum pageStartsOn="BOTH" page="0" pic="0" tbl="0" equation="0"/>'
        '<hp:visibility hideFirstHeader="0" hideFirstFooter="0" hideFirstMasterPage="0" border="SHOW_ALL" fill="SHOW_ALL" hideFirstPageNum="0" hideFirstEmptyLine="0" showLineNumber="0"/>'
        '<hp:lineNumberShape restartType="0" countBy="0" distance="0" startNumber="0"/>'
        '<hp:pagePr landscape="WIDELY" width="59528" height="84188" gutterType="LEFT_ONLY">'
        '<hp:margin header="1700" footer="1700" gutter="0" left="4252" right="4252" top="3400" bottom="3400"/>'
        '</hp:pagePr>'
        '<hp:footNotePr><hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"/><hp:noteLine length="-1" type="SOLID" width="0.12 mm" color="#000000"/><hp:noteSpacing betweenNotes="283" belowLine="567" aboveLine="850"/><hp:numbering type="CONTINUOUS" newNum="1"/><hp:placement place="EACH_COLUMN" beneathText="0"/></hp:footNotePr>'
        '<hp:endNotePr><hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"/><hp:noteLine length="14692344" type="SOLID" width="0.12 mm" color="#000000"/><hp:noteSpacing betweenNotes="0" belowLine="567" aboveLine="850"/><hp:numbering type="CONTINUOUS" newNum="1"/><hp:placement place="END_OF_DOCUMENT" beneathText="0"/></hp:endNotePr>'
        '<hp:pageBorderFill type="BOTH" borderFillIDRef="1" textBorder="PAPER" headerInside="0" footerInside="0" fillArea="PAPER"><hp:offset left="1417" right="1417" top="1417" bottom="1417"/></hp:pageBorderFill>'
        '</hp:secPr>'
        '<hp:ctrl><hp:colPr id="" type="NEWSPAPER" layout="LEFT" colCount="1" sameSz="1" sameGap="0"/></hp:ctrl>'
        '</hp:run></hp:p>'
        + "".join(body_parts)
        + '</hs:sec>'
    )

    font_entry = (
        '<hh:font id="0" face="함초롬돋움" type="TTF" isEmbedded="0">'
        '<hh:typeInfo familyType="FCAT_GOTHIC" weight="6" proportion="4" contrast="0" strokeVariation="1" armStyle="1" letterform="1" midline="1" xHeight="1"/>'
        '</hh:font>'
        '<hh:font id="1" face="맑은 고딕" type="TTF" isEmbedded="0">'
        '<hh:typeInfo familyType="FCAT_GOTHIC" weight="6" proportion="4" contrast="0" strokeVariation="1" armStyle="1" letterform="1" midline="1" xHeight="1"/>'
        '</hh:font>'
    )
    fontfaces_xml = "".join(
        f'<hh:fontface lang="{lang}" fontCnt="2">{font_entry}</hh:fontface>'
        for lang in ("HANGUL", "LATIN", "HANJA", "JAPANESE", "OTHER", "SYMBOL", "USER")
    )

    def _char_pr(cid: int, h: int, color: str = "#000000", bold: bool = False) -> str:
        btag = "<hh:bold/>" if bold else ""
        return (
            f'<hh:charPr id="{cid}" height="{h}" textColor="{color}" shadeColor="none" useFontSpace="0" useKerning="0" symMark="NONE" borderFillIDRef="1">'
            '<hh:fontRef hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>'
            '<hh:ratio hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100"/>'
            '<hh:spacing hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>'
            '<hh:relSz hangul="100" latin="100" hanja="100" japanese="100" other="100" symbol="100" user="100"/>'
            '<hh:offset hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0"/>'
            f'{btag}</hh:charPr>'
        )

    char_prs = "".join([
        _char_pr(0, 800, "#111111", False),   # 8pt 표 본문 / 검토결과
        _char_pr(1, 900, "#111111", False),   # 9pt 일반 본문
        _char_pr(2, 820, "#111111", True),    # 8.2pt 표 헤더 Bold
        _char_pr(3, 2400, "#111111", True),   # 24pt 표지 대제목
        _char_pr(4, 1400, "#222222", True),   # 14pt 표지 사업명 / 날짜
        _char_pr(5, 1300, "#1F4E78", True),   # 13pt 배너 장 제목
        _char_pr(6, 1050, "#1F4E78", True),   # 10.5pt 섹션 제목 (1. 레미콘/아스콘 업체)
        _char_pr(7, 1500, "#FFFFFF", True),   # 15pt 배너 로마숫자 (Ⅰ, Ⅱ)
        _char_pr(8, 800, "#555555", False),   # 8pt 보조 안내 문구
        _char_pr(9, 900, "#222222", True),    # 9pt 소제목 (가. 레미콘, 나. 아스콘, 다. 검토결과)
    ])

    header_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<hh:head xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" version="1.4" secCnt="1">'
        '<hh:beginNum page="1" footnote="1" endnote="1" pic="1" tbl="1" equation="1"/>'
        '<hh:refList>'
        f'<hh:fontfaces itemCnt="7">{fontfaces_xml}</hh:fontfaces>'
        '<hh:borderFills itemCnt="5">'
        '<hh:borderFill id="1" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">'
        '<hh:slash type="NONE" Crooked="0" isCounter="0"/><hh:backSlash type="NONE" Crooked="0" isCounter="0"/>'
        '<hh:leftBorder type="NONE" width="0.1 mm" color="#000000"/><hh:rightBorder type="NONE" width="0.1 mm" color="#000000"/>'
        '<hh:topBorder type="NONE" width="0.1 mm" color="#000000"/><hh:bottomBorder type="NONE" width="0.1 mm" color="#000000"/>'
        '<hh:diagonal type="SOLID" width="0.1 mm" color="#000000"/>'
        '</hh:borderFill>'
        '<hh:borderFill id="2" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">'
        '<hh:slash type="NONE" Crooked="0" isCounter="0"/><hh:backSlash type="NONE" Crooked="0" isCounter="0"/>'
        '<hh:leftBorder type="SOLID" width="0.12 mm" color="#666666"/><hh:rightBorder type="SOLID" width="0.12 mm" color="#666666"/>'
        '<hh:topBorder type="SOLID" width="0.12 mm" color="#666666"/><hh:bottomBorder type="SOLID" width="0.12 mm" color="#666666"/>'
        '<hh:diagonal type="SOLID" width="0.1 mm" color="#000000"/>'
        '</hh:borderFill>'
        '<hh:borderFill id="3" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">'
        '<hh:slash type="NONE" Crooked="0" isCounter="0"/><hh:backSlash type="NONE" Crooked="0" isCounter="0"/>'
        '<hh:leftBorder type="SOLID" width="0.12 mm" color="#666666"/><hh:rightBorder type="SOLID" width="0.12 mm" color="#666666"/>'
        '<hh:topBorder type="SOLID" width="0.4 mm" color="#1F4E78"/><hh:bottomBorder type="SOLID" width="0.25 mm" color="#1F4E78"/>'
        '<hh:diagonal type="SOLID" width="0.1 mm" color="#000000"/>'
        '<hc:fillBrush><hc:winBrush faceColor="#E8EEF5" hatchColor="#999999" alpha="0"/></hc:fillBrush>'
        '</hh:borderFill>'
        '<hh:borderFill id="4" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">'
        '<hh:slash type="NONE" Crooked="0" isCounter="0"/><hh:backSlash type="NONE" Crooked="0" isCounter="0"/>'
        '<hh:leftBorder type="SOLID" width="0.12 mm" color="#1F4E78"/><hh:rightBorder type="SOLID" width="0.12 mm" color="#1F4E78"/>'
        '<hh:topBorder type="SOLID" width="0.4 mm" color="#1F4E78"/><hh:bottomBorder type="SOLID" width="0.25 mm" color="#1F4E78"/>'
        '<hh:diagonal type="SOLID" width="0.1 mm" color="#000000"/>'
        '<hc:fillBrush><hc:winBrush faceColor="#1F4E78" hatchColor="#999999" alpha="0"/></hc:fillBrush>'
        '</hh:borderFill>'
        '<hh:borderFill id="5" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">'
        '<hh:slash type="NONE" Crooked="0" isCounter="0"/><hh:backSlash type="NONE" Crooked="0" isCounter="0"/>'
        '<hh:leftBorder type="SOLID" width="0.12 mm" color="#999999"/><hh:rightBorder type="SOLID" width="0.12 mm" color="#999999"/>'
        '<hh:topBorder type="SOLID" width="0.12 mm" color="#999999"/><hh:bottomBorder type="SOLID" width="0.12 mm" color="#999999"/>'
        '<hh:diagonal type="SOLID" width="0.1 mm" color="#000000"/>'
        '<hc:fillBrush><hc:winBrush faceColor="#F8FAFC" hatchColor="#999999" alpha="0"/></hc:fillBrush>'
        '</hh:borderFill>'
        '</hh:borderFills>'
        f'<hh:charProperties itemCnt="10">{char_prs}</hh:charProperties>'
        '<hh:tabProperties itemCnt="3"><hh:tabPr id="0" autoTabLeft="0" autoTabRight="0"/><hh:tabPr id="1" autoTabLeft="1" autoTabRight="0"/><hh:tabPr id="2" autoTabLeft="0" autoTabRight="1"/></hh:tabProperties>'
        '<hh:numberings itemCnt="1"><hh:numbering id="1" start="0"><hh:paraHead start="1" level="1" align="LEFT" useInstWidth="1" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="50" numFormat="DIGIT" charPrIDRef="4294967295" checkable="0">^1.</hh:paraHead></hh:numbering></hh:numberings>'
        '<hh:paraProperties itemCnt="2">'
        '<hh:paraPr id="0" tabPrIDRef="0" condense="0" fontLineHeight="0" snapToGrid="1" suppressLineNumbers="0" checked="0">'
        '<hh:align horizontal="LEFT" vertical="BASELINE"/><hh:heading type="NONE" idRef="0" level="0"/>'
        '<hh:breakSetting breakLatinWord="KEEP_WORD" breakNonLatinWord="KEEP_WORD" widowOrphan="0" keepWithNext="0" keepLines="0" pageBreakBefore="0" lineWrap="BREAK"/>'
        '<hh:autoSpacing eAsianEng="0" eAsianNum="0"/>'
        '<hh:margin><hc:intent value="0" unit="HWPUNIT"/><hc:left value="0" unit="HWPUNIT"/><hc:right value="0" unit="HWPUNIT"/><hc:prev value="0" unit="HWPUNIT"/><hc:next value="60" unit="HWPUNIT"/></hh:margin>'
        '<hh:lineSpacing type="PERCENT" value="120" unit="HWPUNIT"/>'
        '<hh:border borderFillIDRef="1" offsetLeft="0" offsetRight="0" offsetTop="0" offsetBottom="0" connect="0" ignoreMargin="0"/>'
        '</hh:paraPr>'
        '<hh:paraPr id="1" tabPrIDRef="0" condense="0" fontLineHeight="0" snapToGrid="1" suppressLineNumbers="0" checked="0">'
        '<hh:align horizontal="CENTER" vertical="BASELINE"/><hh:heading type="NONE" idRef="0" level="0"/>'
        '<hh:breakSetting breakLatinWord="KEEP_WORD" breakNonLatinWord="KEEP_WORD" widowOrphan="0" keepWithNext="0" keepLines="0" pageBreakBefore="0" lineWrap="BREAK"/>'
        '<hh:autoSpacing eAsianEng="0" eAsianNum="0"/>'
        '<hh:margin><hc:intent value="0" unit="HWPUNIT"/><hc:left value="0" unit="HWPUNIT"/><hc:right value="0" unit="HWPUNIT"/><hc:prev value="0" unit="HWPUNIT"/><hc:next value="40" unit="HWPUNIT"/></hh:margin>'
        '<hh:lineSpacing type="PERCENT" value="120" unit="HWPUNIT"/>'
        '<hh:border borderFillIDRef="1" offsetLeft="0" offsetRight="0" offsetTop="0" offsetBottom="0" connect="0" ignoreMargin="0"/>'
        '</hh:paraPr>'
        '</hh:paraProperties>'
        '<hh:styles itemCnt="1">'
        '<hh:style id="0" type="PARA" name="바탕글" engName="Normal" paraPrIDRef="0" charPrIDRef="0" nextStyleIDRef="0" langID="1042" lockForm="0"/>'
        '</hh:styles>'
        '</hh:refList>'
        '<hh:compatibleDocument targetProgram="HWP201X"><hh:layoutCompatibility/></hh:compatibleDocument>'
        '</hh:head>'
    )

    version_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" '
        'tagetApplication="WORDPROCESSOR" major="5" minor="1" micro="1" buildNumber="0" os="1" xmlVersion="1.4" application="Hancom Office Hangul" appVersion="11.0.0.0"/>'
    )

    settings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<ha:HWPApplicationSetting xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0">'
        '<ha:CaretPosition listIDRef="0" paraIDRef="0" pos="0"/>'
        '</ha:HWPApplicationSetting>'
    )

    container_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container" xmlns:hpf="http://www.hancom.co.kr/schema/2011/hpf">'
        '<ocf:rootfiles><ocf:rootfile full-path="Contents/content.hpf" media-type="application/hwpml-package+xml"/></ocf:rootfiles>'
        '</ocf:container>'
    )

    manifest_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<odf:manifest xmlns:odf="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>'
    )

    content_hpf = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<opf:package xmlns:opf="http://www.idpf.org/2007/opf/" version="" unique-identifier="" id="">'
        '<opf:metadata>'
        f'<opf:title>{xml_esc(site_name)} 재료원 및 사토장 조사</opf:title>'
        '<opf:language>ko</opf:language>'
        '</opf:metadata>'
        '<opf:manifest>'
        '<opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>'
        '<opf:item id="section0" href="Contents/section0.xml" media-type="application/xml"/>'
        '<opf:item id="settings" href="settings.xml" media-type="application/xml"/>'
        '</opf:manifest>'
        '<opf:spine><opf:itemref idref="section0" linear="yes"/></opf:spine>'
        '</opf:package>'
    )

    prv_text = f"{site_name}\n재료원 및 사토장 조사\n{ym_str}\n"

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("mimetype", "application/hwp+zip", compress_type=zipfile.ZIP_STORED)
        zf.writestr("version.xml", version_xml.encode("utf-8"))
        zf.writestr("settings.xml", settings_xml.encode("utf-8"))
        zf.writestr("META-INF/container.xml", container_xml.encode("utf-8"))
        zf.writestr("META-INF/manifest.xml", manifest_xml.encode("utf-8"))
        zf.writestr("Preview/PrvText.txt", prv_text.encode("utf-8"))
        zf.writestr("Contents/content.hpf", content_hpf.encode("utf-8"))
        zf.writestr("Contents/header.xml", header_xml.encode("utf-8"))
        zf.writestr("Contents/section0.xml", section_xml.encode("utf-8"))

    return out_path


def export_radius_map(
    sources: List[MaterialSource],
    site_name: str,
    site_address: str,
    site_lat: float,
    site_lng: float,
    radius_km: float,
    output_path: Path,
) -> None:
    m = folium.Map(location=[site_lat, site_lng], zoom_start=11, tiles="OpenStreetMap")

    folium.Marker(
        location=[site_lat, site_lng],
        tooltip=f"[현장] {site_name}",
        popup=folium.Popup(
            f"<b>{site_name}</b><br>{site_address}<br>조사 반경: {radius_km:.1f} km",
            max_width=300,
        ),
        icon=folium.Icon(color="black", icon="star"),
    ).add_to(m)

    ring_steps = [r for r in (10, 20, 30, 40, 50) if r < radius_km] + [radius_km]
    for r_km in ring_steps:
        is_outer = r_km == radius_km
        folium.Circle(
            location=[site_lat, site_lng],
            radius=r_km * 1000,
            color="#1F4E78" if is_outer else "#7F8C8D",
            weight=2.5 if is_outer else 1.2,
            dash_array=None if is_outer else "6, 6",
            fill=is_outer,
            fill_color="#1F4E78",
            fill_opacity=0.05 if is_outer else 0.0,
            tooltip=f"반경 {r_km:.0f} km",
        ).add_to(m)

    for cat, cfg in MATERIAL_CATEGORIES.items():
        fg = folium.FeatureGroup(name=f"{cat} ({sum(1 for s in sources if s.category == cat)}개소)")
        for item in [s for s in sources if s.category == cat]:
            drive_txt = (
                f"{item.drive_km} km / 약 {item.drive_min}분"
                if item.drive_km is not None
                else "미조회"
            )
            permit_txt = (
                f"<br><b>허가량:</b> {item.permit_volume:,.0f}"
                if item.permit_volume is not None
                else ""
            )
            note_txt = f"<br><b>비고:</b> {item.extra_note}" if item.extra_note else ""
            link_txt = (
                f'<br><a href="{item.place_url}" target="_blank">카카오맵 열기</a>'
                if item.place_url
                else ""
            )
            popup_html = (
                f"<div style='font-size:12px;line-height:1.45;'>"
                f"<b>[{item.category}] {item.name}</b><br>"
                f"<b>판정:</b> {item.feasibility}<br>"
                f"<b>실주행:</b> {drive_txt} (직선 {item.straight_km} km)<br>"
                f"<b>주소:</b> {item.address}<br>"
                f"<b>전화:</b> {item.phone or '-'}<br>"
                f"<b>출처:</b> {item.source_type}"
                f"{permit_txt}{note_txt}{link_txt}</div>"
            )
            folium.CircleMarker(
                location=[item.lat, item.lng],
                radius=7,
                color=cfg["color"],
                fill=True,
                fill_color=cfg["color"],
                fill_opacity=0.85,
                tooltip=f"[{item.category}] {item.name} ({item.drive_km or item.straight_km}km)",
                popup=folium.Popup(popup_html, max_width=320),
            ).add_to(fg)
        fg.add_to(m)

    folium.LayerControl(collapsed=False).add_to(m)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    m.save(str(output_path))


# =============================================================================
# 8. CLI 실행 파이프라인
# =============================================================================
def run_survey(args: argparse.Namespace) -> None:
    api = KakaoAPIClient(args.api_key, cache_path=args.cache_file)
    site_geo = api.geocode(args.site_address)
    if not site_geo:
        raise RuntimeError(f"현장 주소를 좌표로 변환하지 못했습니다: {args.site_address}")
    site_lat, site_lng, site_sido = site_geo["lat"], site_geo["lng"], site_geo["sido"]

    all_sources: List[MaterialSource] = []
    krmc_ok = False
    if args.use_krmc_remicon:
        krmc_items, krmc_err = fetch_krmc_remicon_sources(site_lat, site_lng, args.radius_km, api=api, site_sido=site_sido)
        if krmc_err:
            print(f"[안내] {krmc_err} -> 카카오맵 검색으로 대체합니다.")
        else:
            krmc_ok = True
            all_sources.extend(krmc_items)

    for cat, cfg in MATERIAL_CATEGORIES.items():
        if cat == "레미콘" and krmc_ok:
            continue
        for kw in cfg["keywords"]:
            docs = api.search_keyword_grid(site_lat, site_lng, args.radius_km, kw)
            for doc in docs:
                name = doc.get("place_name", "").strip()
                cat_name = doc.get("category_name", "")
                addr = doc.get("road_address_name") or doc.get("address_name") or ""
                if is_noise_place(name, cat_name, addr, filter_mode=args.filter_mode):
                    continue
                lat, lng = float(doc["y"]), float(doc["x"])
                all_sources.append(
                    MaterialSource(
                        category=cat,
                        name=name,
                        address=addr,
                        lat=lat,
                        lng=lng,
                        phone=doc.get("phone", ""),
                        source_type="카카오맵(제조공장)",
                        place_url=doc.get("place_url", ""),
                        straight_km=round(haversine_km(site_lat, site_lng, lat, lng), 2),
                    )
                )

    if args.quarry_csv and Path(args.quarry_csv).exists():
        all_sources.extend(load_quarry_csv(args.quarry_csv, api, site_lat, site_lng, site_sido, args.radius_km))
    if args.factory_csv and Path(args.factory_csv).exists():
        all_sources.extend(load_factory_csv(args.factory_csv, api, site_lat, site_lng, site_sido, args.radius_km))

    merged = deduplicate_sources(all_sources)
    for cat in MATERIAL_CATEGORIES.keys():
        cat_items = sorted([s for s in merged if s.category == cat], key=lambda x: x.straight_km)
        for idx, item in enumerate(cat_items):
            if idx < args.max_directions:
                item.drive_km, item.drive_min = api.get_driving_route(item.lat, item.lng, site_lat, site_lng)
                time.sleep(0.06)
            item.feasibility = evaluate_feasibility(item)

    api.save_cache()
    out_dir = Path(args.output_dir)
    safe_site = re.sub(r"[^0-9a-zA-Z가-힣_-]", "_", args.site_name)
    excel_path = out_dir / f"{safe_site}_재료원기초조사_{int(args.radius_km)}km.xlsx"
    map_path = out_dir / f"{safe_site}_재료원반경지도_{int(args.radius_km)}km.html"
    export_excel(merged, args.site_name, args.site_address, site_lat, site_lng, args.radius_km, excel_path)
    export_radius_map(merged, args.site_name, args.site_address, site_lat, site_lng, args.radius_km, map_path)
    print(f"완료! 총 {len(merged)}개소 저장")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="건설공사 재료원 기초조사 자동화")
    parser.add_argument("--api-key", default=DEFAULT_CONFIG["kakao_api_key"])
    parser.add_argument("--site-address", default=DEFAULT_CONFIG["site_address"])
    parser.add_argument("--site-name", default=DEFAULT_CONFIG["site_name"])
    parser.add_argument("--radius-km", type=float, default=DEFAULT_CONFIG["radius_km"])
    parser.add_argument("--quarry-csv", default=DEFAULT_CONFIG["quarry_csv"])
    parser.add_argument("--factory-csv", default=DEFAULT_CONFIG["factory_csv"])
    parser.add_argument("--output-dir", default=DEFAULT_CONFIG["output_dir"])
    parser.add_argument("--cache-file", default=DEFAULT_CONFIG["cache_file"])
    parser.add_argument("--max-directions", type=int, default=DEFAULT_CONFIG["max_directions_per_category"])
    parser.add_argument("--filter-mode", choices=["strict", "normal", "off"], default="strict")
    parser.add_argument("--no-krmc", action="store_false", dest="use_krmc_remicon", default=True)
    return parser.parse_args()


if __name__ == "__main__":
    run_survey(parse_args())
