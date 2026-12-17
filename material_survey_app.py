#!/usr/bin/env python3
"""
토목공사 재료원 기초조사 자동화 - 팀 공유 및 웹 배포용 Streamlit 앱 (v4)
- 한국레미콘공업협동조합연합회(e-remicon.or.kr) 공식 전국 레미콘 공장 DB 실시간 연동
"""

from __future__ import annotations

import os
import re
import tempfile
import time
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
    evaluate_feasibility,
    export_excel,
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
    page_title="토목공사 재료원 기초조사 자동화",
    page_icon="🏗️",
    layout="wide",
)


def get_secret(key: str, default: str = "") -> str:
    try:
        if key in st.secrets:
            return str(st.secrets[key]).strip()
    except Exception:
        pass
    return os.getenv(key, default).strip()


team_password = get_secret("TEAM_PASSWORD", "")
if team_password:
    if not st.session_state.get("team_authenticated"):
        st.title("🏗️ 토목공사 재료원 기초조사 (사내 전용)")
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
        rows.append(
            {
                "순위": rank,
                "업체명": item.name,
                "1차 판정": item.feasibility,
                "실주행거리(km)": item.drive_km,
                "소요시간(분)": item.drive_min,
                "직선거리(km)": item.straight_km,
                "주소": item.address,
                "전화번호": item.phone,
                "데이터 출처": item.source_type,
                "허가용도": item.permit_purpose,
                "허가량": item.permit_volume,
                "비고": item.extra_note,
                "카카오맵": item.place_url or (f"https://map.kakao.com/link/map/{quote(item.name.replace(',', ' '))},{item.lat},{item.lng}" if (item.lat and item.lng) else None),
            }
        )
    return pd.DataFrame(rows)



def find_bundled_db_file(stem: str) -> Path | None:
    """GitHub 저장소(앱과 같은 폴더)에 올려둔 내장 DB 파일(.xlsx/.csv/.xls)을 자동 탐색합니다."""
    app_dir = Path(__file__).resolve().parent
    for ext in (".xlsx", ".csv", ".xls"):
        candidate = app_dir / f"{stem}{ext}"
        if candidate.exists():
            return candidate
    return None


def save_uploaded_to_temp(uploaded_file) -> Path:
    suffix = Path(uploaded_file.name).suffix or ".csv"
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(uploaded_file.getvalue())
        return Path(tmp.name)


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

        with tempfile.TemporaryDirectory() as tmpdir:
            excel_path = Path(tmpdir) / excel_filename
            map_path = Path(tmpdir) / map_filename
            export_excel(merged, site_name, site_address, site_lat, site_lng, radius_km, excel_path)
            export_radius_map(merged, site_name, site_address, site_lat, site_lng, radius_km, map_path)

            excel_bytes = excel_path.read_bytes()
            map_html = map_path.read_text(encoding="utf-8")

        status.update(label="재료원 기초조사가 완료되었습니다!", state="complete", expanded=False)

    return {
        "site_name": site_name,
        "site_address": site_address,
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

    site_name = st.text_input("공사 현장명", value="토목공사 현장")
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
        "제조공장·처리장·사토/토취장 필터 강도",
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
    if use_krmc_remicon:
        st.success("한국레미콘공업협동조합 연합회 내장 DB 자동 연결됨")
    bundled_remicon_path = find_bundled_db_file("remicon_db")
    if bundled_remicon_path is not None:
        st.success(f"전국등록공장 레미콘 내장 DB 자동 연결됨 ({bundled_remicon_path.name})")
    bundled_ascon_path = find_bundled_db_file("ascon_db")
    if bundled_ascon_path is not None:
        st.success(f"한국아스콘공업협동조합연합회 내장 DB 자동 연결됨 ({bundled_ascon_path.name})")
    bundled_tocycle_path = find_bundled_db_file("tocycle_db")
    if bundled_tocycle_path is not None:
        st.success(f"토싸이클 내장 DB 자동 연결됨 ({bundled_tocycle_path.name})")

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


st.title("🏗️ 토목공사 재료원 기초조사 자동화")
st.caption("레미콘연합회 공식 DB + 카카오 길찾기 API로 실제 생산공장·채취장의 실주행거리와 소요시간을 자동 산출합니다.")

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
                site_name=site_name.strip() or "토목공사 현장",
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
                bundled_tocycle_path=bundled_tocycle_path,
            )
        except Exception as exc:
            st.error(f"조사 중 오류가 발생했습니다: {exc}")


result = st.session_state.get("survey_result")

if result:
    sources: List[MaterialSource] = result["sources"]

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
    if result.get("filter_mode") == "strict" and not result.get("public_csv_only"):
        status_notes.append(f"사무실·비생산 업체 {result.get('filtered_out_count', 0)}건 제외")
    if status_notes:
        st.caption("✅ " + " · ".join(status_notes))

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

    dl_col1, dl_col2 = st.columns(2)
    with dl_col1:
        st.download_button(
            label="📊 엑셀 조사표 다운로드 (.xlsx)",
            data=result["excel_bytes"],
            file_name=result["excel_filename"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with dl_col2:
        st.download_button(
            label="🗺️ 반경 지도 다운로드 (.html)",
            data=result["map_html"].encode("utf-8"),
            file_name=result["map_filename"],
            mime="text/html",
            use_container_width=True,
        )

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
                st.dataframe(
                    df,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "카카오맵": st.column_config.LinkColumn("카카오맵", display_text="지도보기"),
                        "허가량": st.column_config.NumberColumn("허가량", format="%,.0f"),
                    },
                )
else:
    st.info("좌측 사이드바에서 현장 주소를 입력한 뒤 **재료원 기초조사 실행**을 눌러주세요.")
