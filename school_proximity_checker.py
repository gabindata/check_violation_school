"""
학교 반경 200m 내 금지시설 확인 도구
=====================================
필요한 패키지 설치:
    pip install pandas openpyxl folium requests

엑셀 파일 형식:
    - 시트1 (학교): 학교명, 주소, 위도, 경도 컬럼 필요
    - 시트2 (금지시설): 시설명, 주소, 금지시설 구분 컬럼 필요 (위도/경도 자동 변환)
"""

import pandas as pd
import folium
import requests
import time
from math import radians, cos, sin, asin, sqrt

# ─────────────────────────────────────────────
# 설정값 (여기만 수정하세요)
# ─────────────────────────────────────────────
EXCEL_FILE = "종로구_금지시설_데이터.xlsx"

SCHOOL_SHEET   = 0
FACILITY_SHEET = 1

SCHOOL_NAME_COL  = "학교명"
SCHOOL_ADDR_COL  = "소재지도로명주소"
SCHOOL_LAT_COL   = "위도"
SCHOOL_LON_COL   = "경도"

FACILITY_NAME_COL = "사업장명"
FACILITY_ADDR_COL = "주소"
FACILITY_TYPE_COL = "금지시설 구분"   # 종류별 마커 색상 구분에 사용

DISTANCE_LIMIT = 200  # 고정 반경 (미터)
# ─────────────────────────────────────────────

# 금지시설 구분별 마커 색상 (최대 10종 자동 할당)
FACILITY_COLORS = [
    "red", "purple", "darkblue", "darkgreen", "orange",
    "darkred", "lightred", "beige", "darkpurple", "cadetblue",
]


def clean_address(address: str) -> str:
    """Nominatim 인식률을 높이기 위한 주소 전처리
    - 괄호 및 괄호 안 내용 제거: (종로6가), (서린동, 영풍빌딩) 등
    - 쉼표 이후 건물명 제거: , 하나로빌딩 912호
    - 연속 공백 정리
    """
    import re
    addr = address
    addr = re.sub(r'\(.*?\)', '', addr)   # (괄호 내용) 제거
    addr = re.sub(r',.*$', '', addr)      # 쉼표 이후 전부 제거
    addr = re.sub(r'\s+', ' ', addr)      # 연속 공백 정리
    return addr.strip()


def geocode(address: str):
    url = "https://nominatim.openstreetmap.org/search"
    params = {"q": address, "format": "json", "limit": 1, "countrycodes": "kr"}
    headers = {"User-Agent": "school-proximity-checker/1.0"}
    try:
        resp = requests.get(url, params=params, headers=headers, timeout=10)
        results = resp.json()
        if results:
            return float(results[0]["lat"]), float(results[0]["lon"])
    except Exception as e:
        print(f"  [오류] {address} → {e}")
    return None


def haversine(lat1, lon1, lat2, lon2) -> float:
    R = 6371000
    lat1, lon1, lat2, lon2 = map(radians, [lat1, lon1, lat2, lon2])
    dlat, dlon = lat2 - lat1, lon2 - lon1
    a = sin(dlat/2)**2 + cos(lat1)*cos(lat2)*sin(dlon/2)**2
    return 2 * R * asin(sqrt(a))


def geocode_facilities(df: pd.DataFrame) -> pd.DataFrame:
    lats, lons = [], []
    print(f"\n[금지시설] 주소 변환 중... (총 {len(df)}건)")
    print("  ※ 무료 API 사용 — 1건/초 속도로 진행됩니다")
    for i, row in df.iterrows():
        raw_addr   = str(row[FACILITY_ADDR_COL])
        clean_addr = clean_address(raw_addr)

        # 1차: 전처리 주소로 시도 (괄호·건물명 제거)
        result = geocode(clean_addr)
        time.sleep(1)

        # 2차: 실패 시 원본 주소로 재시도
        if not result and clean_addr != raw_addr:
            print(f"  ↩ 원본 주소로 재시도: {raw_addr}")
            result = geocode(raw_addr)
            time.sleep(1)

        idx = i + 1
        if result:
            lats.append(result[0])
            lons.append(result[1])
            print(f"  ✓ ({idx}/{len(df)}) {row[FACILITY_NAME_COL]} → ({result[0]:.5f}, {result[1]:.5f})")
        else:
            lats.append(None)
            lons.append(None)
            print(f"  ✗ ({idx}/{len(df)}) {row[FACILITY_NAME_COL]} → 변환 실패 [{clean_addr}]")
    df = df.copy()
    df["lat"] = lats
    df["lon"] = lons
    return df


def build_facility_color_map(facilities: pd.DataFrame) -> dict:
    types = sorted(facilities[FACILITY_TYPE_COL].dropna().astype(str).str.strip().unique())
    return {t: FACILITY_COLORS[i % len(FACILITY_COLORS)] for i, t in enumerate(types)}


def check_proximity(schools: pd.DataFrame, facilities: pd.DataFrame) -> list:
    results = []
    for _, school in schools.iterrows():
        lat = school[SCHOOL_LAT_COL]
        lon = school[SCHOOL_LON_COL]
        if pd.isna(lat) or pd.isna(lon):
            print(f"  ⚠️  좌표 없음, 건너뜀: {school[SCHOOL_NAME_COL]}")
            continue

        violations = []
        for _, fac in facilities.iterrows():
            if pd.isna(fac["lat"]) or pd.isna(fac["lon"]):
                continue
            dist = haversine(float(lat), float(lon), fac["lat"], fac["lon"])
            if dist <= DISTANCE_LIMIT:
                violations.append({
                    "시설명": fac[FACILITY_NAME_COL],
                    "시설구분": str(fac.get(FACILITY_TYPE_COL, "미분류")).strip(),
                    "시설주소": fac[FACILITY_ADDR_COL],
                    "거리(m)": round(dist, 1),
                })

        results.append({
            "학교명": school[SCHOOL_NAME_COL],
            "학교주소": school.get(SCHOOL_ADDR_COL, ""),
            "위반여부": "위반" if violations else "정상",
            "위반시설수": len(violations),
            "위반시설목록": ", ".join([f"{v['시설명']}({v['시설구분']})" for v in violations]),
            "위반시설거리": ", ".join([f"{v['거리(m)']}m" for v in violations]),
            "lat": float(lat),
            "lon": float(lon),
            "violations": violations,
        })
    return results


def create_map(results: list, facilities: pd.DataFrame) -> folium.Map:
    valid = [r for r in results if r["lat"]]
    center_lat = sum(r["lat"] for r in valid) / len(valid) if valid else 37.5
    center_lon = sum(r["lon"] for r in valid) / len(valid) if valid else 127.0

    m = folium.Map(location=[center_lat, center_lon], zoom_start=13)
    fac_color_map = build_facility_color_map(facilities)

    # 학교 레이어 (위반/정상)
    layer_violation = folium.FeatureGroup(name="🔴 위반 학교", show=True)
    layer_normal    = folium.FeatureGroup(name="🔵 정상 학교", show=True)

    # 금지시설 구분별 레이어
    fac_layers = {
        ftype: folium.FeatureGroup(name=f"⚠️ {ftype}", show=True)
        for ftype in fac_color_map
    }

    # 학교 마커 + 반경 원
    for r in results:
        is_violation = r["위반여부"] == "위반"
        layer = layer_violation if is_violation else layer_normal
        marker_color = "red" if is_violation else "blue"

        popup_html = (
            f"<b>{r['학교명']}</b><br>"
            f"{r['학교주소']}<br>"
            f"상태: <b style='color:{'red' if is_violation else 'green'}'>{r['위반여부']}</b><br>"
            f"위반 시설 수: {r['위반시설수']}"
        )
        if r["violations"]:
            popup_html += "<br><hr><b>위반 시설:</b><br>"
            for v in r["violations"]:
                popup_html += f"• [{v['시설구분']}] {v['시설명']} ({v['거리(m)']}m)<br>"

        folium.Marker(
            location=[r["lat"], r["lon"]],
            popup=folium.Popup(popup_html, max_width=320),
            tooltip=f"🏫 {r['학교명']} | {r['위반여부']}",
            icon=folium.Icon(color=marker_color, icon="home", prefix="fa"),
        ).add_to(layer)

        folium.Circle(
            location=[r["lat"], r["lon"]],
            radius=DISTANCE_LIMIT,
            color=marker_color,
            fill=True, fill_opacity=0.06, weight=1.5,
            tooltip=f"{r['학교명']} 반경 {DISTANCE_LIMIT}m",
        ).add_to(layer)

    # 금지시설 마커
    for _, fac in facilities.iterrows():
        if pd.isna(fac["lat"]) or pd.isna(fac["lon"]):
            continue
        ftype = str(fac.get(FACILITY_TYPE_COL, "미분류")).strip()
        color = fac_color_map.get(ftype, "gray")
        layer = fac_layers.get(ftype)
        if layer is None:
            continue

        folium.Marker(
            location=[fac["lat"], fac["lon"]],
            popup=folium.Popup(
                f"<b>[{ftype}] {fac[FACILITY_NAME_COL]}</b><br>{fac[FACILITY_ADDR_COL]}",
                max_width=220,
            ),
            tooltip=f"⚠️ [{ftype}] {fac[FACILITY_NAME_COL]}",
            icon=folium.Icon(color=color, icon="exclamation-triangle", prefix="fa"),
        ).add_to(layer)

    # 레이어를 지도에 추가
    for layer in [layer_violation, layer_normal, *fac_layers.values()]:
        layer.add_to(m)

    folium.LayerControl(collapsed=False).add_to(m)

    # 범례
    fac_legend_rows = "".join(
        f"<span style='color:{c}'>●</span> {t}<br>"
        for t, c in fac_color_map.items()
    )
    legend_html = f"""
    <div style="position:fixed;bottom:30px;left:30px;background:white;padding:14px;
                border-radius:8px;border:2px solid #aaa;font-size:13px;z-index:999;
                max-width:200px;line-height:1.9">
        <b>학교</b><br>
        🔴 위반 학교<br>
        🔵 정상 학교<br>
        ○ 반경 200m<br>
        <hr style="margin:6px 0">
        <b>금지시설 구분</b><br>
        {fac_legend_rows}
    </div>"""
    m.get_root().html.add_child(folium.Element(legend_html))
    return m


def save_result_excel(results: list, output_path: str):
    rows = [{
        "학교명": r["학교명"],
        "학교주소": r["학교주소"],
        "위반여부": r["위반여부"],
        "위반시설수": r["위반시설수"],
        "위반시설목록(구분포함)": r["위반시설목록"],
        "위반시설거리(m)": r["위반시설거리"],
    } for r in results]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        pd.DataFrame(rows).to_excel(writer, sheet_name="분석결과", index=False)

        from openpyxl.styles import PatternFill, Font, Alignment
        ws = writer.sheets["분석결과"]

        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")

        red_fill   = PatternFill("solid", start_color="FFCCCC")
        green_fill = PatternFill("solid", start_color="CCFFCC")

        for row in ws.iter_rows(min_row=2):
            fill = red_fill if row[2].value == "위반" else green_fill
            for cell in row:
                cell.fill = fill
            row[2].font = Font(bold=True, color="CC0000" if row[2].value == "위반" else "006600")

        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(
                max(len(str(c.value or "")) for c in col) + 4, 55
            )

    print(f"✅ 결과 엑셀 저장 완료: {output_path}")


def main():
    print(f"📂 파일 읽는 중: {EXCEL_FILE}")
    schools_raw    = pd.read_excel(EXCEL_FILE, sheet_name=SCHOOL_SHEET)
    facilities_raw = pd.read_excel(EXCEL_FILE, sheet_name=FACILITY_SHEET)
    print(f"  학교 {len(schools_raw)}개 / 금지시설 {len(facilities_raw)}개 로드 완료")
    print(f"  학교 컬럼: {list(schools_raw.columns)}")
    print(f"  금지시설 컬럼: {list(facilities_raw.columns)}")

    if FACILITY_TYPE_COL in facilities_raw.columns:
        print(f"  금지시설 구분: {dict(facilities_raw[FACILITY_TYPE_COL].value_counts())}")

    facilities = geocode_facilities(facilities_raw)

    failed = facilities[facilities["lat"].isna()]
    if not failed.empty:
        print(f"\n  ⚠️  지오코딩 실패 {len(failed)}건 (분석에서 제외):")
        for _, row in failed.iterrows():
            print(f"     - {row[FACILITY_NAME_COL]}: {row[FACILITY_ADDR_COL]}")

    print("\n📏 거리 계산 중...")
    results = check_proximity(schools_raw, facilities)

    total      = len(results)
    violations = [r for r in results if r["위반여부"] == "위반"]
    print(f"\n{'='*55}")
    print(f"  📊 분석 결과 요약")
    print(f"{'='*55}")
    print(f"  전체 학교: {total}개  |  ✅ 정상: {total-len(violations)}개  |  ❌ 위반: {len(violations)}개")
    if violations:
        print(f"\n  위반 학교 목록:")
        for r in violations:
            print(f"    - {r['학교명']}")
            for v in r["violations"]:
                print(f"        ↳ [{v['시설구분']}] {v['시설명']} ({v['거리(m)']}m)")
    print(f"{'='*55}")

    save_result_excel(results, "결과_학교반경분석.xlsx")

    print("\n🗺️  지도 생성 중...")
    create_map(results, facilities).save("결과_지도시각화.html")
    print("✅ 지도 저장 완료: 결과_지도시각화.html")
    print("\n🎉 완료! '결과_지도시각화.html'을 브라우저로 열어 확인하세요.")


if __name__ == "__main__":
    main()