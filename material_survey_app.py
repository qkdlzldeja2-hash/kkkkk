#!/usr/bin/env python3
"""
건설공사 재료원 기초조사 자동화 - 팀 공유 및 웹 배포용 Streamlit 앱 (v4)
- 한국레미콘공업협동조합연합회(e-remicon.or.kr) 공식 전국 레미콘 공장 DB 실시간 연동
"""

from __future__ import annotations

import json
import os
import sys
import re
import tempfile
import time
import uuid
from dataclasses import asdict
from datetime import datetime
from pathlib import Path
from typing import Dict, List
from urllib.parse import quote

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from material_source_survey import (
    MATERIAL_CATEGORIES,
    KakaoAPIClient,
    MaterialSource,
    deduplicate_sources,
    enrich_remicon_capacities,
    evaluate_feasibility,
    export_excel,
    export_illustrator_ai,
    export_illustrator_svg,
    export_hwpx_report,
    export_radius_map,
    fetch_krmc_remicon_sources,
    haversine_km,
    is_noise_place,
    load_factory_csv,
    load_quarry_csv,
    load_agris_file,
    load_ascon_file,
    load_remicon_file,
    load_tocycle_file,
    read_table_file,
)


st.set_page_config(
    page_title="건설공사 재료원 기초조사 자동화",
    page_icon="🏗️",
    layout="wide",
)


def _get_exe_user_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _get_bundle_dir() -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent


def get_secret(key: str, default: str = "") -> str:
    try:
        if key in st.secrets:
            return str(st.secrets[key]).strip()
    except Exception:
        pass
    if key == "KAKAO_REST_API_KEY":
        key_file = _get_exe_user_dir() / "kakao_api_key.txt"
        if key_file.exists():
            val = key_file.read_text(encoding="utf-8-sig").strip()
            if val:
                return val
    return os.getenv(key, default).strip()


team_password = get_secret("TEAM_PASSWORD", "")
if team_password:
    if not st.session_state.get("team_authenticated"):
        st.title("🏗️ 건설공사 재료원 기초조사 (사내 전용)")
        pwd = st.text_input("팀 접속 비밀번호를 입력하세요", type="password")
        if st.button("접속하기", type="primary"):
            if pwd == team_password:
                st.session_state["team_authenticated"] = True
                st.rerun()
            else:
                st.error("비밀번호가 올바르지 않습니다.")
        st.stop()


FILTER_MODE_LABELS = {
    "매우 엄격 (실제 제조공장·채취장만)": "strict",
    "보통 (명백한 사무실·영업소만 제외)": "normal",
    "필터 끄기 (전체 표시)": "off",
}


def sources_to_dataframe(sources: List[MaterialSource], category: str) -> pd.DataFrame:
    items = sorted(
        [s for s in sources if s.category == category],
        key=lambda x: (x.drive_km is None, x.drive_km or 9999, x.straight_km),
    )
    rows = []
    for rank, item in enumerate(items, start=1):
        row_data = {
            "순위": rank,
            "업체명": item.name,
            "1차 판정": item.feasibility,
            "실주행거리(km)": item.drive_km,
            "소요시간(분)": item.drive_min,
            "직선거리(km)": item.straight_km,
        }
        if category == "레미콘":
            row_data["시간당 생산능력(m³/hr)"] = item.hourly_capacity_m3
            row_data["유효 출하능력(80%)"] = (
                round(item.hourly_capacity_m3 * 0.8, 1)
                if item.hourly_capacity_m3 is not None
                else None
            )
            row_data["믹서트럭(대)"] = item.mixer_trucks
        row_data.update(
            {
                "주소": item.address,
                "전화번호": item.phone,
                "데이터 출처": item.source_type,
                "허가용도": item.permit_purpose,
                "허가량": item.permit_volume,
                "비고": item.extra_note,
                "카카오맵": item.place_url or (f"https://map.kakao.com/link/map/{quote(item.name.replace(',', ' '))},{item.lat},{item.lng}" if (item.lat and item.lng) else None),
            }
        )
        rows.append(row_data)
    return pd.DataFrame(rows)



def find_bundled_db_file(stem: str) -> Path | None:
    """실행 파일(.exe) 옆 폴더 및 내장 리소스 폴더에서 DB 파일(.xlsx/.csv/.xls)을 자동 탐색합니다."""
    search_dirs = [_get_exe_user_dir(), _get_bundle_dir()]
    seen_dirs = []
    for d in search_dirs:
        if d not in seen_dirs:
            seen_dirs.append(d)
    for base_dir in seen_dirs:
        for ext in (".xlsx", ".csv", ".xls"):
            candidate = base_dir / f"{stem}{ext}"
            if candidate.exists():
                return candidate
    return None


def save_uploaded_to_temp(uploaded_file) -> Path:
    suffix = Path(uploaded_file.name).suffix or ".csv"
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(uploaded_file.getvalue())
        return Path(tmp.name)



SAVED_PROJECTS_PATH = _get_exe_user_dir() / "saved_projects.json"


def _load_saved_projects() -> List[Dict]:
    if not SAVED_PROJECTS_PATH.exists():
        return []
    try:
        data = json.loads(SAVED_PROJECTS_PATH.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def _write_saved_projects(projects: List[Dict]) -> None:
    SAVED_PROJECTS_PATH.write_text(
        json.dumps(projects, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _rebuild_result_from_project(proj: Dict) -> Dict:
    valid_fields = set(MaterialSource.__dataclass_fields__.keys())
    sources = [MaterialSource(**{k: v for k, v in s.items() if k in valid_fields}) for s in proj.get("sources", [])]
    site_name = proj.get("site_name") or proj.get("project_name") or "건설공사 현장"
    site_address = proj.get("site_address", "")
    site_lat = float(proj.get("site_lat", 0.0))
    site_lng = float(proj.get("site_lng", 0.0))
    radius_km = float(proj.get("radius_km", 30.0))
    raw_selected = proj.get("selected_categories") or list(MATERIAL_CATEGORIES.keys())
    selected_categories = [c for c in raw_selected if c in MATERIAL_CATEGORIES] or list(MATERIAL_CATEGORIES.keys())
    sources = [s for s in sources if s.category in MATERIAL_CATEGORIES]
    enrich_remicon_capacities(sources, find_bundled_db_file("remicon_capacity_db"))

    safe_site = re.sub(r"[^0-9a-zA-Z가-힣_-]", "_", proj.get("project_name") or site_name)
    excel_filename = f"{safe_site}_재료원기초조사_{int(radius_km)}km.xlsx"
    map_filename = f"{safe_site}_재료원반경지도_{int(radius_km)}km.html"
    ai_filename = f"{safe_site}_일러스트위치도_{int(radius_km)}km.ai"
    hwpx_filename = f"{safe_site}_재료원조사보고서_{int(radius_km)}km.hwpx"

    with tempfile.TemporaryDirectory() as tmpdir:
        excel_path = Path(tmpdir) / excel_filename
        map_path = Path(tmpdir) / map_filename
        ai_path = Path(tmpdir) / ai_filename
        hwpx_path = Path(tmpdir) / hwpx_filename
        export_excel(sources, site_name, site_address, site_lat, site_lng, radius_km, excel_path)
        export_radius_map(sources, site_name, site_address, site_lat, site_lng, radius_km, map_path)
        export_illustrator_ai(sources, site_name, site_address, site_lat, site_lng, radius_km, ai_path)
        export_hwpx_report(sources, site_name, site_address, site_lat, site_lng, radius_km, hwpx_path)
        excel_bytes = excel_path.read_bytes()
        map_html = map_path.read_text(encoding="utf-8")
        ai_bytes = ai_path.read_bytes()
        hwpx_bytes = hwpx_path.read_bytes()

    return {
        "site_name": site_name,
        "site_address": site_address,
        "site_lat": site_lat,
        "site_lng": site_lng,
        "radius_km": radius_km,
        "selected_categories": selected_categories,
        "sources": sources,
        "excel_bytes": excel_bytes,
        "excel_filename": excel_filename,
        "map_html": map_html,
        "map_filename": map_filename,
        "ai_bytes": ai_bytes,
        "ai_filename": ai_filename,
        "hwpx_bytes": hwpx_bytes,
        "hwpx_filename": hwpx_filename,
        "loaded_from_project": proj.get("project_name", ""),
        "filter_mode": "strict",
        "public_csv_only": False,
        "krmc_succeeded": False,
        "filtered_out_count": 0,
    }


def detect_uploaded_db_kind(file_path: Path, original_name: str = "") -> str:
    """업로드된 엑셀/CSV의 파일명과 항목(컬럼)을 보고 데이터 종류를 자동 판별합니다."""
    fname = (original_name or file_path.name).lower()
    cols_text = ""
    try:
        df = read_table_file(file_path)
        cols_text = " ".join(str(c) for c in df.columns)
    except Exception:
        cols_text = ""

    if any(k in cols_text for k in ("토석채취허가업소명", "허가지도로명주소", "토석채취용도")) or "토석채취" in fname:
        return "quarry"
    if any(k in cols_text for k in ("공장대표주소", "단지명")) or ("업종명" in cols_text and "생산품" in cols_text) or "등록공장" in fname:
        return "factory"
    if "remicon" in fname or "레미콘" in fname:
        return "remicon"
    if "ascon" in fname or "아스콘" in fname:
        return "ascon"
    if "agris" in fname or "골재채취" in fname or ("등록업종" in cols_text and "사업체명" in cols_text):
        return "agris"
    return "tocycle"


def run_survey_pipeline(
    api_key: str,
    site_name: str,
    site_address: str,
    radius_km: float,
    selected_categories: List[str],
    max_directions: int,
    filter_mode: str,
    use_krmc_remicon: bool,
    krmc_only_for_remicon: bool,
    public_csv_only: bool,
    extra_data_files: List | None,
    bundled_agris_path: Path | None,
    bundled_ascon_path: Path | None,
    bundled_remicon_path: Path | None,
    bundled_remicon_cap_path: Path | None,
    bundled_tocycle_path: Path | None,
) -> Dict:
    cache_path = Path(tempfile.gettempdir()) / "material_survey_geocode_cache.json"
    api = KakaoAPIClient(api_key, cache_path=cache_path)

    with st.status("재료원 기초조사를 진행하고 있습니다...", expanded=True) as status:
        st.write(f"1/5 현장 주소 좌표 변환 중: `{site_address}`")
        site_geo = api.geocode(site_address)
        if not site_geo:
            raise RuntimeError(f"현장 주소를 좌표로 변환할 수 없습니다: {site_address}")
        site_lat, site_lng = site_geo["lat"], site_geo["lng"]
        site_sido = site_geo["sido"]
        st.write(f"→ 확인된 위치: {site_sido} {site_geo['sigungu']} ({site_lat:.5f}, {site_lng:.5f})")

        all_sources: List[MaterialSource] = []
        filtered_out_count = 0
        krmc_count = 0
        krmc_warning = None

        # 레미콘연합회(e-remicon.or.kr) 공식 DB 조회
        krmc_succeeded = False
        if use_krmc_remicon and "레미콘" in selected_categories and not public_csv_only:
            st.write("2/5 한국레미콘공업협동조합연합회(e-remicon.or.kr) 공식 레미콘 공장 조회 중...")
            krmc_items, krmc_err = fetch_krmc_remicon_sources(site_lat, site_lng, radius_km, api=api, site_sido=site_sido)
            if krmc_err:
                krmc_warning = krmc_err
                st.warning(f"레미콘연합회 서버 연결에 실패해 카카오맵 제조공장 검색으로 자동 대체합니다. ({krmc_err})")
            else:
                krmc_succeeded = True
                krmc_count = len(krmc_items)
                all_sources.extend(krmc_items)
                st.write(f"→ 레미콘연합회 공식 생산공장 {krmc_count}개소 확보!")

        # 카카오 로컬 API 검색 (레미콘연합회 전용 모드 시 레미콘은 건너뜀)
        if not public_csv_only:
            st.write(f"2-2/5 카카오 로컬 API 격자 검색 중 (반경 {radius_km:.0f}km)...")
            for cat in selected_categories:
                if cat == "레미콘" and krmc_succeeded and krmc_only_for_remicon:
                    continue
                cfg = MATERIAL_CATEGORIES[cat]
                for kw in cfg["keywords"]:
                    docs = api.search_keyword_grid(site_lat, site_lng, radius_km, kw)
                    for doc in docs:
                        name = doc.get("place_name", "").strip()
                        cat_name = doc.get("category_name", "")
                        addr = doc.get("road_address_name") or doc.get("address_name") or ""
                        if is_noise_place(name, cat_name, addr, filter_mode=filter_mode):
                            filtered_out_count += 1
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
            st.write(f"→ 시내 사무실·본사·비생산 업체 {filtered_out_count}건 자동 제외됨")

        st.write("3/5 관련 데이터(내장·추가 DB) 연동 및 중복 병합 중...")
        temp_paths: List[Path] = []
        agris_count = 0
        ascon_count = 0
        remicon_db_count = 0
        tocycle_count = 0
        uploaded_kinds = set()
        try:
            for up_file in (extra_data_files or []):
                u_path = save_uploaded_to_temp(up_file)
                temp_paths.append(u_path)
                kind = detect_uploaded_db_kind(u_path, getattr(up_file, "name", ""))
                uploaded_kinds.add(kind)

                if kind == "quarry":
                    if "석산골재" in selected_categories:
                        quarries = load_quarry_csv(u_path, api, site_lat, site_lng, site_sido, radius_km)
                        st.write(f"→ 토석채취허가업체({up_file.name}) {len(quarries)}건 반영")
                        all_sources.extend(quarries)
                elif kind == "factory":
                    factories = load_factory_csv(u_path, api, site_lat, site_lng, site_sido, radius_km)
                    factories = [f for f in factories if f.category in selected_categories]
                    st.write(f"→ 전국등록공장현황({up_file.name}) {len(factories)}건 반영")
                    all_sources.extend(factories)
                elif kind == "remicon":
                    if "레미콘" in selected_categories:
                        rm_items = load_remicon_file(u_path, api, site_lat, site_lng, site_sido, radius_km)
                        remicon_db_count += len(rm_items)
                        st.write(f"→ 레미콘 공장 DB({up_file.name}) {len(rm_items)}개소 반영")
                        all_sources.extend(rm_items)
                elif kind == "ascon":
                    if "아스콘" in selected_categories:
                        as_items = load_ascon_file(u_path, api, site_lat, site_lng, site_sido, radius_km)
                        ascon_count += len(as_items)
                        st.write(f"→ 아스콘연합회({up_file.name}) 공식 공장 {len(as_items)}개소 반영")
                        all_sources.extend(as_items)
                elif kind == "agris":
                    ag_items, ag_excl = load_agris_file(
                        u_path, api, site_lat, site_lng, site_sido, radius_km, filter_mode=filter_mode
                    )
                    ag_items = [x for x in ag_items if x.category in selected_categories]
                    agris_count += len(ag_items)
                    filtered_out_count += ag_excl
                    st.write(f"→ 골재정보시스템({up_file.name}) 현장·공장 {len(ag_items)}개소 반영 (사무실 {ag_excl}건 제외)")
                    all_sources.extend(ag_items)
                else:
                    tc_items, tc_excl = load_tocycle_file(
                        u_path, api, site_lat, site_lng, site_sido, radius_km, filter_mode=filter_mode
                    )
                    tc_items = [x for x in tc_items if x.category in selected_categories]
                    tocycle_count += len(tc_items)
                    filtered_out_count += tc_excl
                    st.write(f"→ 추가 데이터({up_file.name}) 현장·공장 {len(tc_items)}개소 반영 (사무실 {tc_excl}건 제외)")
                    all_sources.extend(tc_items)

            if "remicon" not in uploaded_kinds and "레미콘" in selected_categories and bundled_remicon_path is not None and bundled_remicon_path.exists():
                rm_items = load_remicon_file(bundled_remicon_path, api, site_lat, site_lng, site_sido, radius_km)
                remicon_db_count += len(rm_items)
                st.write(f"→ 전국등록공장현황 레미콘 내장 DB 공장 {len(rm_items)}개소 반영")
                all_sources.extend(rm_items)

            if "ascon" not in uploaded_kinds and "아스콘" in selected_categories and bundled_ascon_path is not None and bundled_ascon_path.exists():
                as_items = load_ascon_file(bundled_ascon_path, api, site_lat, site_lng, site_sido, radius_km)
                ascon_count += len(as_items)
                st.write(f"→ 한국아스콘공업협동조합연합회 공식 내장 DB 공장 {len(as_items)}개소 반영")
                all_sources.extend(as_items)

            if "agris" not in uploaded_kinds and bundled_agris_path is not None and bundled_agris_path.exists():
                ag_items, ag_excl = load_agris_file(
                    bundled_agris_path, api, site_lat, site_lng, site_sido, radius_km, filter_mode=filter_mode
                )
                ag_items = [x for x in ag_items if x.category in selected_categories]
                agris_count += len(ag_items)
                filtered_out_count += ag_excl
                st.write(f"→ 골재정보시스템 내장 DB 현장·공장 {len(ag_items)}개소 반영 (사무실 {ag_excl}건 제외)")
                all_sources.extend(ag_items)

            if "tocycle" not in uploaded_kinds and bundled_tocycle_path is not None and bundled_tocycle_path.exists():
                tc_items, tc_excl = load_tocycle_file(
                    bundled_tocycle_path, api, site_lat, site_lng, site_sido, radius_km, filter_mode=filter_mode
                )
                tc_items = [x for x in tc_items if x.category in selected_categories]
                tocycle_count += len(tc_items)
                filtered_out_count += tc_excl
                st.write(f"→ 토싸이클 내장 DB 현장·공장 {len(tc_items)}개소 반영 (사무실 {tc_excl}건 제외)")
                all_sources.extend(tc_items)
        finally:
            for p in temp_paths:
                p.unlink(missing_ok=True)

        merged = deduplicate_sources(all_sources)
        remicon_cap_matched = enrich_remicon_capacities(merged, bundled_remicon_cap_path)
        if remicon_cap_matched > 0:
            st.write(f"→ 한국레미콘공업협회(KRMCA) 공식 시간당 생산능력 매칭 완료: {remicon_cap_matched}개소")
        st.write(f"→ 중복 병합 완료: 총 {len(merged)}개소 (제조공장·채취장)")

        st.write("4/5 카카오모빌리티 자동차 길찾기 API로 실주행거리·소요시간 계산 중...")
        progress_bar = st.progress(0)
        targets: List[MaterialSource] = []
        for cat in selected_categories:
            cat_items = sorted([s for s in merged if s.category == cat], key=lambda x: x.straight_km)
            targets.extend(cat_items[:max_directions])

        total_targets = max(1, len(targets))
        for idx, item in enumerate(targets, start=1):
            drive_km, drive_min = api.get_driving_route(
                origin_lat=item.lat,
                origin_lng=item.lng,
                dest_lat=site_lat,
                dest_lng=site_lng,
            )
            item.drive_km = drive_km
            item.drive_min = drive_min
            time.sleep(0.05)
            progress_bar.progress(min(1.0, idx / total_targets))

        for item in merged:
            item.feasibility = evaluate_feasibility(item)
        api.save_cache()

        st.write("5/5 엑셀 조사표 및 반경 지도 생성 중...")
        safe_site = re.sub(r"[^0-9a-zA-Z가-힣_-]", "_", site_name)
        excel_filename = f"{safe_site}_재료원기초조사_{int(radius_km)}km.xlsx"
        map_filename = f"{safe_site}_재료원반경지도_{int(radius_km)}km.html"
        ai_filename = f"{safe_site}_일러스트위치도_{int(radius_km)}km.ai"
        hwpx_filename = f"{safe_site}_재료원조사보고서_{int(radius_km)}km.hwpx"

        with tempfile.TemporaryDirectory() as tmpdir:
            excel_path = Path(tmpdir) / excel_filename
            map_path = Path(tmpdir) / map_filename
            ai_path = Path(tmpdir) / ai_filename
            hwpx_path = Path(tmpdir) / hwpx_filename
            export_excel(merged, site_name, site_address, site_lat, site_lng, radius_km, excel_path)
            export_radius_map(merged, site_name, site_address, site_lat, site_lng, radius_km, map_path)
            export_illustrator_ai(merged, site_name, site_address, site_lat, site_lng, radius_km, ai_path)
            export_hwpx_report(merged, site_name, site_address, site_lat, site_lng, radius_km, hwpx_path)

            excel_bytes = excel_path.read_bytes()
            map_html = map_path.read_text(encoding="utf-8")
            ai_bytes = ai_path.read_bytes()
            hwpx_bytes = hwpx_path.read_bytes()

        status.update(label="재료원 기초조사가 완료되었습니다!", state="complete", expanded=False)

    return {
        "site_name": site_name,
        "site_address": site_address,
        "site_lat": site_lat,
        "site_lng": site_lng,
        "radius_km": radius_km,
        "selected_categories": selected_categories,
        "sources": merged,
        "filtered_out_count": filtered_out_count,
        "krmc_count": krmc_count,
        "agris_count": agris_count,
        "ascon_count": ascon_count,
        "remicon_db_count": remicon_db_count,
        "tocycle_count": tocycle_count,
        "krmc_succeeded": krmc_succeeded,
        "krmc_warning": krmc_warning,
        "filter_mode": filter_mode,
        "public_csv_only": public_csv_only,
        "excel_bytes": excel_bytes,
        "excel_filename": excel_filename,
        "map_html": map_html,
        "map_filename": map_filename,
        "ai_bytes": ai_bytes,
        "ai_filename": ai_filename,
        "hwpx_bytes": hwpx_bytes,
        "hwpx_filename": hwpx_filename,
    }


preset_api_key = get_secret("KAKAO_REST_API_KEY", "")

with st.sidebar:
    st.header("조사 조건 설정")

    if preset_api_key:
        st.success("사내 공용 카카오 API 키가 자동 연결되었습니다.")
        api_key = preset_api_key
    else:
        api_key = st.text_input(
            "카카오 REST API 키",
            value="",
            type="password",
            help="카카오디벨로퍼스 앱의 REST API 키를 입력하세요.",
        )

    site_name = st.text_input("공사 현장명", value="건설공사 현장")
    site_address = st.text_input(
        "현장 주소 (도로명 또는 지번)",
        value="충청남도 천안시 동남구 목천읍 삼성리 100",
    )
    radius_km = st.slider("조사 반경 (km)", min_value=5, max_value=50, value=30, step=5)
    selected_categories = st.multiselect(
        "조사 대상 재료원",
        options=list(MATERIAL_CATEGORIES.keys()),
        default=list(MATERIAL_CATEGORIES.keys()),
    )

    st.divider()
    st.subheader("레미콘 연합회 공식 DB 연동")
    use_krmc_remicon = st.checkbox(
        "레미콘연합회(e-remicon) 전국 공장 데이터 사용",
        value=True,
        help="한국레미콘공업협동조합연합회 공식 사이트에서 실제 레미콘 제조공장만 가져옵니다.",
    )
    krmc_only_for_remicon = st.checkbox(
        "레미콘은 연합회 공식 공장만 표시 (카카오맵 제외)",
        value=True,
        disabled=not use_krmc_remicon,
        help="체크하면 레미콘 탭에 사무실이 섞이지 않고 연합회 공식 공장만 깔끔하게 표시됩니다.",
    )

    st.divider()
    filter_label = st.radio(
        "제조공장·처리장 필터 강도",
        options=list(FILTER_MODE_LABELS.keys()),
        index=0,
    )
    filter_mode = FILTER_MODE_LABELS[filter_label]

    max_directions = st.number_input(
        "자재별 길찾기 최대 조회 수",
        min_value=5,
        max_value=100,
        value=30,
        step=5,
    )

    st.divider()
    st.subheader("관련 데이터 추가")
    bundled_agris_path = find_bundled_db_file("agris_db")
    if bundled_agris_path is not None:
        st.success(f"골재정보시스템 내장 DB 자동 연결됨 ({bundled_agris_path.name})")
    bundled_remicon_path = find_bundled_db_file("remicon_db")
    if bundled_remicon_path is not None:
        st.success(f"전국등록공장 레미콘 내장 DB 자동 연결됨 ({bundled_remicon_path.name})")
    bundled_remicon_cap_path = find_bundled_db_file("remicon_capacity_db")
    if bundled_remicon_cap_path is not None:
        st.success(f"레미콘 시간당 생산능력 공식 DB 자동 연결됨 ({bundled_remicon_cap_path.name})")
    bundled_ascon_path = find_bundled_db_file("ascon_db")
    if bundled_ascon_path is not None:
        st.success(f"한국아스콘공업협동조합연합회 내장 DB 자동 연결됨 ({bundled_ascon_path.name})")
    bundled_tocycle_path = find_bundled_db_file("tocycle_db")
    if bundled_tocycle_path is not None:
        st.success(f"토석정보공유시스템(TOCYCLE) 내장 DB 자동 연결됨 ({bundled_tocycle_path.name})")

    extra_data_files = st.file_uploader(
        "업체 목록 파일 추가 (.xlsx / .xls / .csv)",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        help="골재정보시스템(AGRIS), 토싸이클(TOCYCLE), 토석채취허가업체, 전국등록공장현황 파일을 한 칸에 여러 개 올릴 수 있습니다. 파일 형식을 자동으로 판별해 반영합니다.",
    )
    has_any_db = bool(extra_data_files) or any([bundled_agris_path, bundled_ascon_path, bundled_remicon_path, bundled_tocycle_path])
    public_csv_only = st.checkbox(
        "추가·내장 데이터만 단독 조회 (카카오맵 제외)",
        value=False,
        disabled=not has_any_db,
    )

    run_clicked = st.button("재료원 기초조사 실행", type="primary", use_container_width=True)


st.title("🏗️ 건설공사 재료원 기초조사 자동화")
st.caption("공식 내장 DB(레미콘·생산능력·아스콘·골재·토석정보공유시스템) + 카카오 길찾기 API로 실제 생산공장·채취장의 실주행거리와 소요시간을 산출하고, 일러스트(.ai)·한글 보고서(.hwpx)를 자동 생성합니다. [최신버전 v27 적용됨]")

main_tab_survey, main_tab_archive = st.tabs(["🔍 재료원 조사 결과", "🗂️ 저장된 프로젝트 관리"])

if run_clicked:
    if not api_key.strip():
        st.error("좌측 사이드바에 카카오 REST API 키를 입력해 주세요.")
    elif not site_address.strip():
        st.error("공사 현장 주소를 입력해 주세요.")
    elif not selected_categories:
        st.error("조사 대상 재료원을 1개 이상 선택해 주세요.")
    else:
        try:
            st.session_state["survey_result"] = run_survey_pipeline(
                api_key=api_key.strip(),
                site_name=site_name.strip() or "건설공사 현장",
                site_address=site_address.strip(),
                radius_km=float(radius_km),
                selected_categories=selected_categories,
                max_directions=int(max_directions),
                filter_mode=filter_mode,
                use_krmc_remicon=use_krmc_remicon,
                krmc_only_for_remicon=krmc_only_for_remicon,
                public_csv_only=public_csv_only,
                extra_data_files=extra_data_files,
                bundled_agris_path=bundled_agris_path,
                bundled_ascon_path=bundled_ascon_path,
                bundled_remicon_path=bundled_remicon_path,
                bundled_remicon_cap_path=bundled_remicon_cap_path,
                bundled_tocycle_path=bundled_tocycle_path,
            )
        except Exception as exc:
            st.error(f"조사 중 오류가 발생했습니다: {exc}")

with main_tab_survey:
    result = st.session_state.get("survey_result")

    if result:
        sources: List[MaterialSource] = result["sources"]

        if result.get("loaded_from_project"):
            st.info(f"📂 저장된 프로젝트 **{result['loaded_from_project']}**의 조사 결과를 불러왔습니다.")

        status_notes = []
        if result.get("krmc_succeeded"):
            status_notes.append(f"레미콘연합회 공식 공장 {result.get('krmc_count', 0)}개소 연동")
        if result.get("remicon_db_count", 0) > 0:
            status_notes.append(f"레미콘 공장 내장 DB {result.get('remicon_db_count', 0)}개소 반영")
        if result.get("ascon_count", 0) > 0:
            status_notes.append(f"아스콘연합회 공식 공장 {result.get('ascon_count', 0)}개소 반영")
        if result.get("agris_count", 0) > 0:
            status_notes.append(f"골재정보시스템(AGRIS) {result.get('agris_count', 0)}개소 반영")
        if result.get("tocycle_count", 0) > 0:
            status_notes.append(f"토싸이클(TOCYCLE) {result.get('tocycle_count', 0)}개소 반영")
        if result.get("filter_mode") == "strict" and not result.get("public_csv_only") and result.get("filtered_out_count", 0) > 0:
            status_notes.append(f"사무실·비생산 업체 {result.get('filtered_out_count', 0)}건 제외")
        if status_notes:
            st.caption("✅ " + " · ".join(status_notes))

        # 프로젝트 이름으로 저장하기 박스
        with st.container(border=True):
            sv_c1, sv_c2, sv_c3 = st.columns([2.2, 2.0, 1.1])
            with sv_c1:
                save_proj_name = st.text_input(
                    "저장할 프로젝트 이름",
                    value=result.get("loaded_from_project") or result.get("site_name", ""),
                    key="save_proj_name_input",
                    placeholder="예: 천안 목천 도로공사 1공구",
                )
            with sv_c2:
                save_proj_memo = st.text_input(
                    "메모 (선택)",
                    value="",
                    key="save_proj_memo_input",
                    placeholder="예: 설계 초기안, 2026년 12월 검토",
                )
            with sv_c3:
                st.write("")
                save_clicked = st.button("💾 프로젝트 저장", use_container_width=True, key="btn_save_project")

            if save_clicked:
                pname = save_proj_name.strip()
                if not pname:
                    st.warning("저장할 프로젝트 이름을 입력해 주세요.")
                else:
                    projects = _load_saved_projects()
                    record = {
                        "id": uuid.uuid4().hex[:10],
                        "project_name": pname,
                        "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                        "site_name": result.get("site_name", pname),
                        "site_address": result.get("site_address", ""),
                        "site_lat": result.get("site_lat", 0.0),
                        "site_lng": result.get("site_lng", 0.0),
                        "radius_km": result.get("radius_km", 30.0),
                        "selected_categories": result.get("selected_categories", []),
                        "memo": save_proj_memo.strip(),
                        "sources": [asdict(s) for s in sources],
                    }
                    # 같은 프로젝트 이름이 이미 있으면 최신 내용으로 덮어쓰기(업데이트)
                    existing_idx = next((i for i, p in enumerate(projects) if p.get("project_name") == pname), None)
                    if existing_idx is not None:
                        record["id"] = projects[existing_idx].get("id", record["id"])
                        projects[existing_idx] = record
                        _write_saved_projects(projects)
                        st.success(f"**{pname}** 프로젝트가 최신 조사 결과로 업데이트되었습니다. (`저장된 프로젝트 관리` 탭에서 언제든 불러올 수 있습니다.)")
                    else:
                        projects.insert(0, record)
                        _write_saved_projects(projects)
                        st.success(f"**{pname}** 프로젝트가 저장되었습니다! (`저장된 프로젝트 관리` 탭에서 확인하세요.)")

        metric_items = [("총 생산공장·처리장", f"{len(sources)}개소", None)]
        for cat in result["selected_categories"]:
            cnt = sum(1 for s in sources if s.category == cat)
            good_cnt = sum(1 for s in sources if s.category == cat and s.feasibility.startswith("적정"))
            metric_items.append((cat, f"{cnt}개소", f"적정 {good_cnt}"))

        cols_per_row = 5
        for start_i in range(0, len(metric_items), cols_per_row):
            row_items = metric_items[start_i:start_i + cols_per_row]
            row_cols = st.columns(len(row_items))
            for col, (label, val, delta) in zip(row_cols, row_items):
                col.metric(label, val, delta)

        dl_col1, dl_col2, dl_col3, dl_col4 = st.columns(4)
        with dl_col1:
            st.download_button(
                label="📊 엑셀 조사표 (.xlsx)",
                data=result["excel_bytes"],
                file_name=result["excel_filename"],
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with dl_col2:
            st.download_button(
                label="📝 한글 보고서 (.hwpx)",
                data=result.get("hwpx_bytes", b""),
                file_name=result.get("hwpx_filename", "재료원조사보고서.hwpx"),
                mime="application/hwp+zip",
                use_container_width=True,
            )
        with dl_col3:
            st.download_button(
                label="🎨 일러스트 위치도 (.ai)",
                data=result.get("ai_bytes", b""),
                file_name=result.get("ai_filename", "재료원_일러스트위치도.ai"),
                mime="application/postscript",
                use_container_width=True,
            )
        with dl_col4:
            st.download_button(
                label="🗺️ 반경 지도 (.html)",
                data=result["map_html"].encode("utf-8"),
                file_name=result["map_filename"],
                mime="text/html",
                use_container_width=True,
            )

        st.caption("💡 한글 보고서(.hwpx)는 파일 확장자를 .hwp로 직접 바꾸지 마시고, 한글에서 바로 더블클릭해 여신 뒤 필요할 때만 [파일 → 다른 이름으로 저장 → HWP]로 저장하세요.")

        st.subheader(f"반경 지도 미리보기 ({result['site_name']} · 반경 {result['radius_km']:.0f}km)")
        components.html(result["map_html"], height=560, scrolling=False)

        st.subheader("자재별 생산공장·채취장 목록 (실주행거리 순)")
        tabs = st.tabs(result["selected_categories"])
        for tab, cat in zip(tabs, result["selected_categories"]):
            with tab:
                df = sources_to_dataframe(sources, cat)
                if df.empty:
                    st.info(f"반경 {result['radius_km']:.0f}km 이내에서 검색된 {cat} 생산공장이 없습니다.")
                else:
                    if cat == "레미콘":
                        rm_sources = [s for s in sources if s.category == "레미콘"]
                        with st.container(border=True):
                            st.markdown("#### 📊 레미콘 시간당 생산량 분석 (한국레미콘공업협회 공식 설비 기준)")
                            an_c1, an_c2, an_c3 = st.columns([1.4, 1.4, 1.2])
                            with an_c1:
                                time_scope = st.selectbox(
                                    "분석 대상 운반시간 기준",
                                    options=["60분 이내 (적정)", "90분 이내 (주의 포함)", "반경 내 전체"],
                                    index=0,
                                    key="rm_cap_time_scope",
                                )
                            with an_c2:
                                util_pct = st.slider(
                                    "출하 가동률 (%) · 국토부 기준 80%",
                                    min_value=50,
                                    max_value=100,
                                    value=80,
                                    step=5,
                                    key="rm_cap_util_pct",
                                )
                            with an_c3:
                                target_pour = st.number_input(
                                    "현장 목표 타설량 (m³/hr)",
                                    min_value=10,
                                    max_value=2000,
                                    value=120,
                                    step=10,
                                    key="rm_cap_target_pour",
                                )

                            if time_scope == "60분 이내 (적정)":
                                scoped_rm = [s for s in rm_sources if s.drive_min is not None and s.drive_min <= 60.0]
                            elif time_scope == "90분 이내 (주의 포함)":
                                scoped_rm = [s for s in rm_sources if s.drive_min is not None and s.drive_min <= 90.0]
                            else:
                                scoped_rm = rm_sources

                            matched_rm = [s for s in scoped_rm if s.hourly_capacity_m3 is not None]
                            total_cap = sum(s.hourly_capacity_m3 for s in matched_rm if s.hourly_capacity_m3 is not None)
                            eff_cap = total_cap * (util_pct / 100.0)
                            daily_cap = eff_cap * 8.0
                            total_trucks = sum(s.mixer_trucks for s in scoped_rm if s.mixer_trucks is not None)
                            ratio_str = f"목표 대비 {eff_cap / target_pour:.1f}배" if target_pour > 0 else ""

                            km1, km2, km3, km4 = st.columns(4)
                            km1.metric("생산능력 확인 공장", f"{len(matched_rm)} / {len(scoped_rm)}개소")
                            km2.metric("합산 시간당 생산능력", f"{total_cap:,.0f} m³/hr")
                            km3.metric(
                                f"유효 출하능력 ({util_pct}%)",
                                f"{eff_cap:,.0f} m³/hr",
                                delta=f"1일(8h) {daily_cap:,.0f} m³",
                            )
                            km4.metric(
                                "보유 믹서트럭 합계",
                                f"{total_trucks:,}대",
                                delta=ratio_str if eff_cap >= target_pour else f"목표 대비 부족 ({ratio_str})",
                                delta_color="normal" if eff_cap >= target_pour else "inverse",
                            )

                            if matched_rm:
                                chart_rows = sorted(
                                    matched_rm,
                                    key=lambda x: x.hourly_capacity_m3 or 0.0,
                                    reverse=True,
                                )[:15]
                                chart_df = pd.DataFrame(
                                    {
                                        "업체명": [s.name for s in chart_rows],
                                        "시간당 생산능력(m³/hr)": [s.hourly_capacity_m3 for s in chart_rows],
                                        f"유효 출하능력({util_pct}%)": [
                                            round((s.hourly_capacity_m3 or 0.0) * (util_pct / 100.0), 1)
                                            for s in chart_rows
                                        ],
                                    }
                                ).set_index("업체명")
                                st.bar_chart(chart_df, height=280)
                            else:
                                st.caption("선택된 운반시간 조건에 생산능력 정보가 매칭된 공장이 없습니다. 운반시간 기준을 넓혀 확인해 보세요.")

                    st.dataframe(
                        df,
                        use_container_width=True,
                        hide_index=True,
                        column_config={
                            "카카오맵": st.column_config.LinkColumn("카카오맵", display_text="지도보기"),
                            "허가량": st.column_config.NumberColumn("허가량", format="%,.0f"),
                            "시간당 생산능력(m³/hr)": st.column_config.NumberColumn("시간당 생산능력(m³/hr)", format="%,.0f"),
                            "유효 출하능력(80%)": st.column_config.NumberColumn("유효 출하능력(80%)", format="%,.1f"),
                            "믹서트럭(대)": st.column_config.NumberColumn("믹서트럭(대)", format="%,.0f"),
                        },
                    )
    else:
        st.info("좌측 사이드바에서 현장 주소를 입력한 뒤 **재료원 기초조사 실행**을 누르거나, **저장된 프로젝트 관리** 탭에서 이전 조사 결과를 불러오세요.")

with main_tab_archive:
    st.subheader("저장된 프로젝트 목록")
    st.caption("조사한 결과를 프로젝트 이름으로 한곳에 모아 검색·열람·삭제할 수 있습니다. (서버 재시작에 대비해 아래 백업 파일로 내 PC에 보관할 수 있습니다.)")

    saved_projects = _load_saved_projects()

    # 백업 / 복원 영역
    with st.expander("📦 전체 프로젝트 백업 내려받기 / 복원 (안전 보관용)"):
        bk_c1, bk_c2 = st.columns(2)
        with bk_c1:
            backup_bytes = json.dumps(saved_projects, ensure_ascii=False, indent=2).encode("utf-8")
            st.download_button(
                label=f"⬇️ 전체 저장함 백업 (.json) · {len(saved_projects)}건",
                data=backup_bytes,
                file_name=f"재료원조사_저장함_백업_{datetime.now().strftime('%Y%m%d')}.json",
                mime="application/json",
                disabled=len(saved_projects) == 0,
                use_container_width=True,
            )
        with bk_c2:
            restore_file = st.file_uploader("⬆️ 백업 파일(.json) 복원하기", type=["json"], key="restore_projects_json")
            if restore_file is not None:
                try:
                    incoming = json.loads(restore_file.getvalue().decode("utf-8"))
                    if isinstance(incoming, list):
                        existing_names = {p.get("project_name") for p in saved_projects}
                        added = 0
                        for item in incoming:
                            if isinstance(item, dict) and item.get("project_name") and item.get("project_name") not in existing_names:
                                saved_projects.append(item)
                                existing_names.add(item.get("project_name"))
                                added += 1
                        _write_saved_projects(saved_projects)
                        st.success(f"백업 파일에서 신규 프로젝트 {added}건을 복원했습니다. (새로고침하면 목록에 표시됩니다.)")
                    else:
                        st.error("올바른 백업 파일 형식이 아닙니다.")
                except Exception as exc:
                    st.error(f"복원 중 오류: {exc}")

    search_q = st.text_input("🔎 프로젝트명 · 주소 · 메모 검색", placeholder="찾을 프로젝트 이름이나 지역을 입력하세요")
    filtered_projects = saved_projects
    if search_q.strip():
        q_low = search_q.strip().lower()
        filtered_projects = [
            p for p in saved_projects
            if q_low in str(p.get("project_name", "")).lower()
            or q_low in str(p.get("site_address", "")).lower()
            or q_low in str(p.get("memo", "")).lower()
        ]

    if not saved_projects:
        st.info("아직 저장된 프로젝트가 없습니다. 재료를 조사한 뒤 결과 화면 상단의 **💾 프로젝트 저장** 버튼을 눌러보세요.")
    elif not filtered_projects:
        st.warning(f"'{search_q}'에 해당하는 프로젝트가 없습니다.")
    else:
        st.caption(f"총 {len(filtered_projects)}건 표시됨")
        for proj in filtered_projects:
            pid = proj.get("id", proj.get("project_name", ""))
            pname = proj.get("project_name", "이름 없음")
            src_cnt = len(proj.get("sources", []))
            cats_str = ", ".join(proj.get("selected_categories", []))
            with st.container(border=True):
                c_info, c_load, c_del = st.columns([4.2, 1.1, 0.8])
                with c_info:
                    st.markdown(f"**📁 {pname}** &nbsp;·&nbsp; `{proj.get('saved_at', '')}` &nbsp;·&nbsp; **{src_cnt}개소**")
                    st.caption(f"📍 {proj.get('site_address', '')}  |  반경 {proj.get('radius_km', 30):.0f}km  |  항목: {cats_str}")
                    if proj.get("memo"):
                        st.caption(f"📝 메모: {proj.get('memo')}")
                with c_load:
                    if st.button("열기", key=f"load_{pid}", use_container_width=True, type="primary"):
                        try:
                            st.session_state["survey_result"] = _rebuild_result_from_project(proj)
                            st.success(f"**{pname}** 불러오기 완료! 왼쪽 **`🔍 재료원 조사 결과`** 탭을 눌러 확인하세요.")
                        except Exception as exc:
                            st.error(f"불러오기 오류: {exc}")
                with c_del:
                    if st.button("삭제", key=f"del_{pid}", use_container_width=True):
                        remaining = [p for p in saved_projects if p.get("id") != proj.get("id")]
                        _write_saved_projects(remaining)
                        st.rerun()
