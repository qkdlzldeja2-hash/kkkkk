#!/usr/bin/env python3
"""
토목공사 재료원(아스콘·레미콘·골재·석산골재) 기초조사 자동화 스크립트

기능:
1. 현장 주소를 카카오 로컬 API로 위·경도 좌표 변환 (지오코딩)
2. 카카오 로컬 키워드 API 격자(Grid) 검색으로 반경(20km 초과 포함) 내 재료원 수집
3. 공공데이터포털 CSV(전국토석채취허가업체표준데이터, 전국등록공장현황) 연동 및 병합
4. 카카오모빌리티 자동차 길찾기 API로 실제 도로 운반거리(km) 및 소요시간(분) 산출
5. 자재별 시트가 구분된 엑셀 조사표(.xlsx)와 반경별 인터랙티브 지도(.html) 자동 생성

필수 패키지 설치:
    pip install requests pandas openpyxl folium

실행 예시:
    export KAKAO_REST_API_KEY="여기에_카카오_REST_API_키_입력"
    python material_source_survey.py \
        --site-address "충청남도 천안시 동남구 목천읍 삼성리 100" \
        --radius-km 30 \
        --quarry-csv "./전국토석채취허가업체표준데이터.csv" \
        --factory-csv "./전국등록공장현황.csv" \
        --output-dir "./output"
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import folium
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import requests


# =============================================================================
# 1. 기본 설정 (CLI 인자 없이 바로 실행할 때 사용할 값)
# =============================================================================
DEFAULT_CONFIG = {
    "kakao_api_key": os.getenv("KAKAO_REST_API_KEY", ""),
    "site_address": "충청남도 천안시 동남구 목천읍 삼성리 100",
    "site_name": "토목공사 현장",
    "radius_km": 30.0,
    "quarry_csv": None,   # 예: "./전국토석채취허가업체표준데이터.csv"
    "factory_csv": None,  # 예: "./전국등록공장현황.csv"
    "output_dir": "./survey_output",
    "cache_file": "./geocode_cache.json",
    "max_directions_per_category": 40,  # 자재별 길찾기 API 최대 조회 건수 (직선거리 가까운 순)
}

# 자재별 검색 키워드 및 지도 표시 색상
MATERIAL_CATEGORIES: Dict[str, Dict[str, Any]] = {
    "아스콘": {
        "keywords": ["아스콘", "아스팔트콘크리트"],
        "factory_terms": ["아스콘", "아스팔트 콘크리트", "아스팔트콘크리트"],
        "color": "#D9534F",  # 빨강
        "folium_color": "red",
        "max_good_km": 30.0,
        "max_warn_km": 50.0,
    },
    "레미콘": {
        "keywords": ["레미콘"],
        "factory_terms": ["레미콘", "레디믹스트"],
        "color": "#0275D8",  # 파랑
        "folium_color": "blue",
        "max_good_min": 60.0,
        "max_warn_min": 90.0,
    },
    "골재": {
        "keywords": ["골재", "쇄석장", "모래자갈"],
        "factory_terms": ["골재", "쇄석", "순환골재"],
        "color": "#5CB85C",  # 초록
        "folium_color": "green",
        "max_good_km": 35.0,
        "max_warn_km": 55.0,
    },
    "석산골재": {
        "keywords": ["석산", "채석장"],
        "factory_terms": ["석산", "채석", "쇄골재"],
        "color": "#F0AD4E",  # 주황
        "folium_color": "orange",
        "max_good_km": 40.0,
        "max_warn_km": 60.0,
    },
}

# 실제 생산공장·채취장이 아닌 노이즈 업체 필터링 키워드
EXCLUDE_NAME_KEYWORDS = [
    "공인중개사", "부동산", "식당", "카페", "편의점", "주유소",
    "아파트", "빌라", "모텔", "호텔", "주차장", "버스정류장",
    "조합", "협회", "연합회",
]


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


def haversine_km(lat1: float, lng1: float, lat2: float, lng2: float) -> float:
    """두 위·경도 좌표 사이의 직선거리(km)를 계산합니다."""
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
    """중복 판별을 위해 법인 표기와 공백을 정리합니다."""
    s = str(name or "").strip().lower()
    s = re.sub(r"\(주\)|주식회사|㈜|\(유\)|유한회사|합자회사", "", s)
    s = re.sub(r"[^0-9a-z가-힣]", "", s)
    return s


def read_korean_csv(path: str | Path) -> pd.DataFrame:
    """공공데이터 CSV의 다양한 한글 인코딩을 자동으로 감지해 읽습니다."""
    for enc in ("utf-8-sig", "cp949", "euc-kr", "utf-8"):
        try:
            return pd.read_csv(path, encoding=enc, low_memory=False)
        except UnicodeDecodeError:
            continue
    raise ValueError(f"CSV 파일 인코딩을 판별할 수 없습니다: {path}")


def pick_column(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    """컬럼명 후보 목록 중 데이터프레임에 존재하는 첫 번째 컬럼을 반환합니다."""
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


# =============================================================================
# 3. 카카오 로컬 & 모빌리티 API 클라이언트 (지오코딩 캐시 포함)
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
        """주소 문자열을 위·경도 좌표 및 행정구역 정보로 변환합니다."""
        clean_addr = re.sub(r"\s+", " ", str(address or "")).strip()
        if not clean_addr:
            return None
        if clean_addr in self.geocode_cache:
            return self.geocode_cache[clean_addr]

        # 주소 검색 1차 시도
        res = self._get(self.LOCAL_ADDRESS_URL, {"query": clean_addr, "size": 1})
        docs = res.get("documents", []) if res else []

        # 주소 검색 실패 시 키워드 검색 2차 시도
        if not docs:
            res = self._get(self.LOCAL_KEYWORD_URL, {"query": clean_addr, "size": 1})
            docs = res.get("documents", []) if res else []

        if not docs:
            self.geocode_cache[clean_addr] = None
            return None

        doc = docs[0]
        addr_info = doc.get("address") or doc.get("road_address") or {}
        result = {
            "lat": float(doc["y"]),
            "lng": float(doc["x"]),
            "sido": addr_info.get("region_1depth_name", ""),
            "sigungu": addr_info.get("region_2depth_name", ""),
            "address": doc.get("road_address_name")
            or doc.get("address_name")
            or clean_addr,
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
        """
        카카오 로컬 키워드 API의 반경(20km)·건수(45건) 제한을 보완하기 위해
        격자(Grid) 중심점을 생성해 반경 전체를 빠짐없이 검색합니다.
        """
        cell_radius_km = min(radius_km, 15.0) if radius_km > 15.0 else radius_km
        step_km = cell_radius_km * 1.35  # 원이 겹치도록 간격 설정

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
            for page in range(1, 4):  # 카카오 로컬 API는 최대 3페이지(45건) 반환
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
        """
        카카오모빌리티 자동차 길찾기 API로 실제 주행거리(km)와 소요시간(분)을 조회합니다.
        출발지: 재료원 공장/석산 -> 목적지: 토목공사 현장
        """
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
# 4. 공공데이터 CSV 로더 (토석채취허가업체 / 전국등록공장현황)
# =============================================================================
def get_neighbor_sidos(sido: str) -> List[str]:
    """현장이 광역 경계에 있을 때 인접 시·도 공공데이터까지 함께 검토합니다."""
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
    for key, neighbors in sido_map.items():
        if key in sido:
            return neighbors
    return []


def load_quarry_csv(
    csv_path: str | Path,
    api: KakaoAPIClient,
    site_lat: float,
    site_lng: float,
    site_sido: str,
    radius_km: float,
) -> List[MaterialSource]:
    """공공데이터포털 '전국토석채취허가업체표준데이터' CSV에서 반경 내 석산골재를 추출합니다."""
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
        print("[경고] 토석채취허가 CSV에서 업체명 컬럼을 찾지 못했습니다.")
        return []

    # 1차 필터: 현장 시·도 및 인접 시·도로 지오코딩 대상 축소
    neighbors = get_neighbor_sidos(site_sido)
    if col_sido and neighbors:
        pattern = "|".join(neighbors)
        df = df[df[col_sido].astype(str).str.contains(pattern, na=False)]

    # 2차 필터: 쇄골재 또는 토목용 허가 건 우선 추출
    if col_purpose:
        mask = df[col_purpose].astype(str).str.contains("쇄골재|토목|골재", na=False)
        if mask.any():
            df = df[mask]

    sources: List[MaterialSource] = []
    for _, row in df.iterrows():
        # 허가지 주소(실제 채취장)를 본사 소재지보다 우선 사용
        raw_addr = ""
        for col in (col_permit_road, col_permit_jibun, col_addr_road, col_addr_jibun):
            if col and pd.notna(row.get(col)) and str(row[col]).strip():
                raw_addr = str(row[col]).strip()
                break
        if not raw_addr:
            continue

        # "외 8필지" 같은 부가 문구는 지오코딩 정확도를 위해 제거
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
    """공공데이터포털 '한국산업단지공단 전국등록공장현황' CSV에서 레미콘·아스콘·골재 공장을 추출합니다."""
    df = read_korean_csv(csv_path)
    col_name = pick_column(df, ["회사명", "업체명", "공장명"])
    col_addr = pick_column(df, ["공장주소", "소재지도로명주소", "도로명주소", "소재지"])
    col_prod = pick_column(df, ["생산품", "주생산품", "업종명"])
    col_phone = pick_column(df, ["전화번호", "대표전화번호", "연락처"])

    if not col_name or not col_addr or not col_prod:
        print("[경고] 전국등록공장 CSV의 필수 컬럼(회사명/공장주소/생산품)을 확인하세요.")
        return []

    neighbors = get_neighbor_sidos(site_sido)
    if neighbors:
        pattern = "|".join(neighbors)
        df = df[df[col_addr].astype(str).str.contains(pattern, na=False)]

    # 재료원 관련 생산품만 선별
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


# =============================================================================
# 5. 중복 병합, 적합성 판정 및 길찾기 거리 계산
# =============================================================================
def is_noise_place(name: str, category_name: str = "") -> bool:
    combined = f"{name} {category_name}"
    return any(bad in combined for bad in EXCLUDE_NAME_KEYWORDS)


def deduplicate_sources(items: List[MaterialSource]) -> List[MaterialSource]:
    """같은 카테고리 내에서 이름·좌표가 중복되는 업체를 병합합니다."""
    merged: List[MaterialSource] = []
    for item in items:
        norm = normalize_name(item.name)
        matched = None
        for existing in merged:
            if existing.category != item.category:
                continue
            same_name = norm and norm == normalize_name(existing.name)
            very_close = haversine_km(existing.lat, existing.lng, item.lat, item.lng) <= 0.35
            if same_name and very_close:
                matched = existing
                break

        if matched is None:
            merged.append(item)
        else:
            # 공공데이터 정보와 카카오맵 링크·전화번호를 상호 보완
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
    return merged


def evaluate_feasibility(item: MaterialSource) -> str:
    """토목 실무 기준(운반시간·운반거리)으로 1차 적합성을 판정합니다."""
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
# 6. 엑셀(.xlsx) 및 반경 지도(.html) 생성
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

    # 요약 시트 구성
    ws_sum["A1"] = f"토목공사 재료원 기초조사 결과 ({site_name})"
    ws_sum["A1"].font = title_font
    meta_rows = [
        ("현장 주소", site_address),
        ("현장 좌표 (위도, 경도)", f"{site_lat:.6f}, {site_lng:.6f}"),
        ("조사 반경", f"{radius_km:.1f} km"),
        ("총 수집 업체 수", len(sources)),
    ]
    for idx, (k, v) in enumerate(meta_rows, start=3):
        ws_sum.cell(row=idx, column=1, value=k).fill = sub_fill
        ws_sum.cell(row=idx, column=1).font = Font(name="맑은 고딕", size=10, bold=True)
        ws_sum.cell(row=idx, column=2, value=v).font = body_font
        ws_sum.cell(row=idx, column=1).border = border
        ws_sum.cell(row=idx, column=2).border = border

    sum_headers = ["재료 구분", "후보 업체 수", "최단 실주행거리(km)", "최소 소요시간(분)", "적정 판정 건수"]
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

    ws_sum.column_dimensions["A"].width = 24
    ws_sum.column_dimensions["B"].width = 48
    ws_sum.column_dimensions["C"].width = 22
    ws_sum.column_dimensions["D"].width = 20
    ws_sum.column_dimensions["E"].width = 18

    # 자재별 상세 시트 생성
    detail_headers = [
        "순위", "업체명", "주소", "전화번호",
        "직선거리(km)", "실주행거리(km)", "소요시간(분)", "1차 판정",
        "데이터 출처", "허가용도", "허가면적(㎡)", "허가량", "카카오맵", "비고",
    ]
    col_widths = [7, 26, 42, 16, 13, 14, 13, 18, 24, 18, 14, 14, 12, 24]

    for cat in MATERIAL_CATEGORIES.keys():
        ws = wb.create_sheet(title=cat)
        ws.freeze_panes = "A2"

        for c_idx, (text, width) in enumerate(zip(detail_headers, col_widths), start=1):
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
                "지도보기" if item.place_url else "",
                item.extra_note,
            ]
            for c_idx, val in enumerate(values, start=1):
                cell = ws.cell(row=r, column=c_idx, value=val)
                cell.font = body_font
                cell.border = border
                if c_idx in (1, 5, 6, 7, 11, 12):
                    cell.alignment = Alignment(horizontal="right" if c_idx != 1 else "center")
                if c_idx in (11, 12) and val is not None:
                    cell.number_format = "#,##0"
                if c_idx == 8:
                    cell.alignment = Alignment(horizontal="center")
                    if str(val).startswith("적정"):
                        cell.fill = good_fill
                    elif str(val).startswith("주의"):
                        cell.fill = warn_fill
                    elif str(val).startswith("부적합") or str(val).startswith("원거리"):
                        cell.fill = bad_fill
                if c_idx == 13 and item.place_url:
                    cell.hyperlink = item.place_url
                    cell.font = link_font
                    cell.alignment = Alignment(horizontal="center")

        ws.auto_filter.ref = f"A1:{get_column_letter(len(detail_headers))}{max(1, len(cat_items) + 1)}"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def export_radius_map(
    sources: List[MaterialSource],
    site_name: str,
    site_address: str,
    site_lat: float,
    site_lng: float,
    radius_km: float,
    output_path: Path,
) -> None:
    """현장 기준 동심원 반경과 자재별 토글 레이어가 포함된 HTML 지도를 생성합니다."""
    m = folium.Map(location=[site_lat, site_lng], zoom_start=11, tiles="OpenStreetMap")

    # 현장 마커
    folium.Marker(
        location=[site_lat, site_lng],
        tooltip=f"[현장] {site_name}",
        popup=folium.Popup(
            f"<b>{site_name}</b><br>{site_address}<br>조사 반경: {radius_km:.1f} km",
            max_width=300,
        ),
        icon=folium.Icon(color="black", icon="star"),
    ).add_to(m)

    # 동심원 반경 표시 (10km 단위 + 최대 반경)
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

    # 자재별 레이어 추가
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
                f"{permit_txt}{link_txt}</div>"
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
# 7. 메인 실행 파이프라인
# =============================================================================
def run_survey(args: argparse.Namespace) -> None:
    api = KakaoAPIClient(args.api_key, cache_path=args.cache_file)

    print(f"[1/5] 현장 주소 좌표 변환 중: {args.site_address}")
    site_geo = api.geocode(args.site_address)
    if not site_geo:
        raise RuntimeError(f"현장 주소를 좌표로 변환하지 못했습니다: {args.site_address}")
    site_lat, site_lng = site_geo["lat"], site_geo["lng"]
    site_sido = site_geo["sido"]
    print(f"      -> 좌표: ({site_lat:.6f}, {site_lng:.6f}), 행정구역: {site_sido} {site_geo['sigungu']}")

    all_sources: List[MaterialSource] = []

    print(f"[2/5] 카카오 로컬 API 격자 검색 중 (반경 {args.radius_km} km)...")
    for cat, cfg in MATERIAL_CATEGORIES.items():
        for kw in cfg["keywords"]:
            docs = api.search_keyword_grid(site_lat, site_lng, args.radius_km, kw)
            for doc in docs:
                name = doc.get("place_name", "").strip()
                cat_name = doc.get("category_name", "")
                if is_noise_place(name, cat_name):
                    continue
                lat, lng = float(doc["y"]), float(doc["x"])
                all_sources.append(
                    MaterialSource(
                        category=cat,
                        name=name,
                        address=doc.get("road_address_name") or doc.get("address_name") or "",
                        lat=lat,
                        lng=lng,
                        phone=doc.get("phone", ""),
                        source_type="카카오맵",
                        place_url=doc.get("place_url", ""),
                        straight_km=round(haversine_km(site_lat, site_lng, lat, lng), 2),
                    )
                )

    print("[3/5] 공공데이터 CSV 연동 및 중복 병합 중...")
    if args.quarry_csv and Path(args.quarry_csv).exists():
        quarries = load_quarry_csv(
            args.quarry_csv, api, site_lat, site_lng, site_sido, args.radius_km
        )
        print(f"      -> 토석채취허가업체(석산) {len(quarries)}건 반영")
        all_sources.extend(quarries)

    if args.factory_csv and Path(args.factory_csv).exists():
        factories = load_factory_csv(
            args.factory_csv, api, site_lat, site_lng, site_sido, args.radius_km
        )
        print(f"      -> 전국등록공장현황 {len(factories)}건 반영")
        all_sources.extend(factories)

    merged = deduplicate_sources(all_sources)
    print(f"      -> 중복 병합 후 총 {len(merged)}개소 확보")

    print("[4/5] 카카오모빌리티 자동차 길찾기 API로 실주행거리·소요시간 계산 중...")
    for cat in MATERIAL_CATEGORIES.keys():
        cat_items = sorted(
            [s for s in merged if s.category == cat],
            key=lambda x: x.straight_km,
        )
        for idx, item in enumerate(cat_items):
            if idx < args.max_directions:
                drive_km, drive_min = api.get_driving_route(
                    origin_lat=item.lat,
                    origin_lng=item.lng,
                    dest_lat=site_lat,
                    dest_lng=site_lng,
                )
                item.drive_km = drive_km
                item.drive_min = drive_min
                time.sleep(0.06)
            item.feasibility = evaluate_feasibility(item)

    api.save_cache()

    print("[5/5] 엑셀 조사표 및 인터랙티브 반경 지도 생성 중...")
    out_dir = Path(args.output_dir)
    safe_site = re.sub(r"[^0-9a-zA-Z가-힣_-]", "_", args.site_name)
    excel_path = out_dir / f"{safe_site}_재료원기초조사_{int(args.radius_km)}km.xlsx"
    map_path = out_dir / f"{safe_site}_재료원반경지도_{int(args.radius_km)}km.html"

    export_excel(merged, args.site_name, args.site_address, site_lat, site_lng, args.radius_km, excel_path)
    export_radius_map(merged, args.site_name, args.site_address, site_lat, site_lng, args.radius_km, map_path)

    print("완료되었습니다!")
    print(f"  - 엑셀 파일: {excel_path.resolve()}")
    print(f"  - 반경 지도: {map_path.resolve()}")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="토목공사 재료원(아스콘·레미콘·골재·석산골재) 기초조사 자동화 스크립트"
    )
    parser.add_argument("--api-key", default=DEFAULT_CONFIG["kakao_api_key"], help="카카오 REST API 키")
    parser.add_argument("--site-address", default=DEFAULT_CONFIG["site_address"], help="공사 현장 주소")
    parser.add_argument("--site-name", default=DEFAULT_CONFIG["site_name"], help="공사 현장명")
    parser.add_argument("--radius-km", type=float, default=DEFAULT_CONFIG["radius_km"], help="조사 반경(km)")
    parser.add_argument("--quarry-csv", default=DEFAULT_CONFIG["quarry_csv"], help="전국토석채취허가업체표준데이터 CSV 경로")
    parser.add_argument("--factory-csv", default=DEFAULT_CONFIG["factory_csv"], help="전국등록공장현황 CSV 경로")
    parser.add_argument("--output-dir", default=DEFAULT_CONFIG["output_dir"], help="결과물 저장 폴더")
    parser.add_argument("--cache-file", default=DEFAULT_CONFIG["cache_file"], help="지오코딩 캐시 JSON 경로")
    parser.add_argument(
        "--max-directions",
        type=int,
        default=DEFAULT_CONFIG["max_directions_per_category"],
        help="자재별 길찾기 API 최대 조회 건수",
    )
    return parser.parse_args()


if __name__ == "__main__":
    run_survey(parse_args())
