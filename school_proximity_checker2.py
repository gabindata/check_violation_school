"""
학교 반경 200m 내 금지시설 확인 도구
=====================================
필요한 패키지 설치:
    pip install pandas openpyxl folium requests

엑셀 파일 형식:
    - 시트1 (학교): 학교명, 주소, 위도, 경도 컬럼 필요
    - 시트2 (금지시설): 시설명, 주소, 금지시설 구분 컬럼 필요 (위도/경도 자동 변환)

거리 구분:
    - 50m 이내  → 위반 (심각)
    - 50~200m  → 위반 (경미)
    - 200m 초과 → 정상
"""

import re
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
FACILITY_SHEET = 2

SCHOOL_NAME_COL  = "학교명"
SCHOOL_ADDR_COL  = "소재지도로명주소"
SCHOOL_LAT_COL   = "위도"
SCHOOL_LON_COL   = "경도"

FACILITY_NAME_COL = "사업장명"
FACILITY_ADDR_COL = "주소"
FACILITY_TYPE_COL = "금지시설 구분"

INNER_RADIUS = 50    # 심각 위반 반경 (m)
OUTER_RADIUS = 200   # 경미 위반 반경 (m)
# ─────────────────────────────────────────────

# 색상 10종 + 아이콘 4종 조합으로 최대 40가지 구분 가능
FACILITY_COLORS = [
    "red", "blue", "green", "purple", "orange",
    "darkred", "darkblue", "darkgreen", "darkpurple", "cadetblue",
]
FACILITY_ICONS = ["circle", "square", "star", "bookmark"]   # fa 아이콘


def clean_address(address: str) -> str:
    addr = re.sub(r'\(.*?\)', '', address)
    addr = re.sub(r',.*$', '', addr)
    addr = re.sub(r'\s+', ' ', addr)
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

        result = geocode(clean_addr)
        time.sleep(1)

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


def build_facility_style_map(facilities: pd.DataFrame) -> dict:
    """시설 구분별 색상+아이콘 조합 자동 할당"""
    types = sorted(facilities[FACILITY_TYPE_COL].dropna().astype(str).str.strip().unique())
    style_map = {}
    for i, t in enumerate(types):
        color = FACILITY_COLORS[i % len(FACILITY_COLORS)]
        icon  = FACILITY_ICONS[(i // len(FACILITY_COLORS)) % len(FACILITY_ICONS)]
        style_map[t] = {"color": color, "icon": icon}
    return style_map


def check_proximity(schools: pd.DataFrame, facilities: pd.DataFrame) -> list:
    results = []
    for _, school in schools.iterrows():
        lat = school[SCHOOL_LAT_COL]
        lon = school[SCHOOL_LON_COL]
        if pd.isna(lat) or pd.isna(lon):
            print(f"  ⚠️  좌표 없음, 건너뜀: {school[SCHOOL_NAME_COL]}")
            continue

        inner_viols = []  # 50m 이내 (심각)
        outer_viols = []  # 50~200m (경미)

        for _, fac in facilities.iterrows():
            if pd.isna(fac["lat"]) or pd.isna(fac["lon"]):
                continue
            dist = haversine(float(lat), float(lon), fac["lat"], fac["lon"])
            if dist > OUTER_RADIUS:
                continue
            entry = {
                "시설명":   fac[FACILITY_NAME_COL],
                "시설구분": str(fac.get(FACILITY_TYPE_COL, "미분류")).strip(),
                "시설주소": fac[FACILITY_ADDR_COL],
                "거리(m)":  round(dist, 1),
            }
            if dist <= INNER_RADIUS:
                inner_viols.append(entry)
            else:
                outer_viols.append(entry)

        all_viols = inner_viols + outer_viols
        if inner_viols and outer_viols:
            status = "위반(심각+경미)"
        elif inner_viols:
            status = "위반(심각)"
        elif outer_viols:
            status = "위반(경미)"
        else:
            status = "정상"

        results.append({
            "학교명":           school[SCHOOL_NAME_COL],
            "학교주소":         school.get(SCHOOL_ADDR_COL, ""),
            "위반여부":         status,
            "심각위반수":       len(inner_viols),
            "경미위반수":       len(outer_viols),
            "심각위반시설":     ", ".join([f"{v['시설명']}({v['시설구분']})" for v in inner_viols]),
            "심각위반거리(m)":  ", ".join([f"{v['거리(m)']}m" for v in inner_viols]),
            "경미위반시설":     ", ".join([f"{v['시설명']}({v['시설구분']})" for v in outer_viols]),
            "경미위반거리(m)":  ", ".join([f"{v['거리(m)']}m" for v in outer_viols]),
            "lat":              float(lat),
            "lon":              float(lon),
            "inner_viols":      inner_viols,
            "outer_viols":      outer_viols,
        })
    return results


def create_map(results: list, facilities: pd.DataFrame) -> folium.Map:
    valid = [r for r in results if r["lat"]]
    center_lat = sum(r["lat"] for r in valid) / len(valid) if valid else 37.5
    center_lon = sum(r["lon"] for r in valid) / len(valid) if valid else 127.0

    m = folium.Map(location=[center_lat, center_lon], zoom_start=13)
    style_map = build_facility_style_map(facilities)

    # 학교 레이어
    layer_severe  = folium.FeatureGroup(name="🔴 위반(심각) — 50m 이내", show=True)
    layer_minor   = folium.FeatureGroup(name="🟠 위반(경미) — 50~200m", show=True)
    layer_both    = folium.FeatureGroup(name="🟣 위반(심각+경미)", show=True)
    layer_normal  = folium.FeatureGroup(name="🔵 정상", show=True)

    # 금지시설 구분별 레이어
    fac_layers = {
        ftype: folium.FeatureGroup(name=f"⚠️ {ftype}", show=True)
        for ftype in style_map
    }

    status_layer = {
        "위반(심각)":      layer_severe,
        "위반(경미)":      layer_minor,
        "위반(심각+경미)": layer_both,
        "정상":            layer_normal,
    }
    status_color = {
        "위반(심각)":      "red",
        "위반(경미)":      "orange",
        "위반(심각+경미)": "purple",
        "정상":            "blue",
    }

    for r in results:
        status = r["위반여부"]
        layer  = status_layer.get(status, layer_normal)
        mcolor = status_color.get(status, "blue")

        popup_html = (
            f"<b>{r['학교명']}</b><br>{r['학교주소']}<br>"
            f"상태: <b>{status}</b><br>"
            f"심각 위반: {r['심각위반수']}건 / 경미 위반: {r['경미위반수']}건"
        )
        if r["inner_viols"]:
            popup_html += "<br><hr><b>🔴 50m 이내 (심각):</b><br>"
            for v in r["inner_viols"]:
                popup_html += f"• [{v['시설구분']}] {v['시설명']} ({v['거리(m)']}m)<br>"
        if r["outer_viols"]:
            popup_html += "<br><b>🟠 50~200m (경미):</b><br>"
            for v in r["outer_viols"]:
                popup_html += f"• [{v['시설구분']}] {v['시설명']} ({v['거리(m)']}m)<br>"

        folium.Marker(
            location=[r["lat"], r["lon"]],
            popup=folium.Popup(popup_html, max_width=340),
            tooltip=f"🏫 {r['학교명']} | {status}",
            icon=folium.Icon(color=mcolor, icon="home", prefix="fa"),
        ).add_to(layer)

        # 50m 원 (심각 구역) — 위반 학교만
        if r["inner_viols"] or r["심각위반수"] > 0 or status != "정상":
            folium.Circle(
                location=[r["lat"], r["lon"]],
                radius=INNER_RADIUS,
                color="red", fill=True, fill_opacity=0.10, weight=2,
                tooltip=f"{r['학교명']} 반경 {INNER_RADIUS}m",
            ).add_to(layer)

        # 200m 원
        folium.Circle(
            location=[r["lat"], r["lon"]],
            radius=OUTER_RADIUS,
            color=mcolor, fill=True, fill_opacity=0.04, weight=1.5,
            tooltip=f"{r['학교명']} 반경 {OUTER_RADIUS}m",
        ).add_to(layer)

    # 금지시설 마커
    for _, fac in facilities.iterrows():
        if pd.isna(fac["lat"]) or pd.isna(fac["lon"]):
            continue
        ftype = str(fac.get(FACILITY_TYPE_COL, "미분류")).strip()
        style = style_map.get(ftype, {"color": "gray", "icon": "circle"})
        layer = fac_layers.get(ftype)
        if layer is None:
            continue

        folium.Marker(
            location=[fac["lat"], fac["lon"]],
            popup=folium.Popup(
                f"<b>[{ftype}] {fac[FACILITY_NAME_COL]}</b><br>{fac[FACILITY_ADDR_COL]}",
                max_width=240,
            ),
            tooltip=f"⚠️ [{ftype}] {fac[FACILITY_NAME_COL]}",
            icon=folium.Icon(color=style["color"], icon=style["icon"], prefix="fa"),
        ).add_to(layer)

    for layer in [layer_severe, layer_minor, layer_both, layer_normal, *fac_layers.values()]:
        layer.add_to(m)

    folium.LayerControl(collapsed=False).add_to(m)

    # 범례
    fac_legend_rows = "".join(
        f"<span style='color:{s['color']}'>●</span> {t}<br>"
        for t, s in style_map.items()
    )
    legend_html = f"""
    <div style="position:fixed;bottom:30px;left:30px;background:white;padding:14px;
                border-radius:8px;border:2px solid #aaa;font-size:12px;z-index:999;
                max-width:210px;line-height:1.9">
        <b>학교 위반 현황</b><br>
        🔴 심각 (50m 이내)<br>
        🟠 경미 (50~200m)<br>
        🟣 심각+경미 혼재<br>
        🔵 정상<br>
        <span style='color:red'>○</span> 50m 반경 &nbsp;
        <span style='color:gray'>○</span> 200m 반경<br>
        <hr style="margin:6px 0">
        <b>금지시설 구분</b><br>
        {fac_legend_rows}
    </div>"""
    m.get_root().html.add_child(folium.Element(legend_html))
    return m


def save_result_excel(results: list, output_path: str):
    rows = [{
        "학교명":           r["학교명"],
        "학교주소":         r["학교주소"],
        "위반여부":         r["위반여부"],
        "심각위반수(50m)":  r["심각위반수"],
        "심각위반시설":     r["심각위반시설"],
        "심각위반거리(m)":  r["심각위반거리(m)"],
        "경미위반수(200m)": r["경미위반수"],
        "경미위반시설":     r["경미위반시설"],
        "경미위반거리(m)":  r["경미위반거리(m)"],
    } for r in results]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        pd.DataFrame(rows).to_excel(writer, sheet_name="분석결과", index=False)

        from openpyxl.styles import PatternFill, Font, Alignment
        ws = writer.sheets["분석결과"]

        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center")

        fill_map = {
            "위반(심각)":      PatternFill("solid", start_color="FFCCCC"),  # 연빨강
            "위반(경미)":      PatternFill("solid", start_color="FFF3CD"),  # 연주황
            "위반(심각+경미)": PatternFill("solid", start_color="F0CCFF"),  # 연보라
            "정상":            PatternFill("solid", start_color="CCFFCC"),  # 연초록
        }
        color_map = {
            "위반(심각)":      "CC0000",
            "위반(경미)":      "CC6600",
            "위반(심각+경미)": "6600CC",
            "정상":            "006600",
        }

        for row in ws.iter_rows(min_row=2):
            status = row[2].value
            fill = fill_map.get(status, fill_map["정상"])
            for cell in row:
                cell.fill = fill
            row[2].font = Font(bold=True, color=color_map.get(status, "000000"))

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
        type_counts = dict(facilities_raw[FACILITY_TYPE_COL].value_counts())
        print(f"  금지시설 구분 ({len(type_counts)}종): {type_counts}")

    facilities = geocode_facilities(facilities_raw)

    failed = facilities[facilities["lat"].isna()]
    if not failed.empty:
        print(f"\n  ⚠️  지오코딩 실패 {len(failed)}건 (분석에서 제외):")
        for _, row in failed.iterrows():
            print(f"     - {row[FACILITY_NAME_COL]}: {row[FACILITY_ADDR_COL]}")

    print("\n📏 거리 계산 중...")
    results = check_proximity(schools_raw, facilities)

    total         = len(results)
    severe        = [r for r in results if r["심각위반수"] > 0]
    minor         = [r for r in results if r["경미위반수"] > 0]
    any_violation = [r for r in results if r["위반여부"] != "정상"]

    print(f"\n{'='*60}")
    print(f"  📊 분석 결과 요약")
    print(f"{'='*60}")
    print(f"  전체 학교    : {total}개")
    print(f"  ✅ 정상       : {total - len(any_violation)}개")
    print(f"  🔴 심각 위반  : {len(severe)}개  (50m 이내)")
    print(f"  🟠 경미 위반  : {len(minor)}개  (50~200m)")

    if any_violation:
        print(f"\n  위반 학교 목록:")
        for r in any_violation:
            print(f"    - {r['학교명']} [{r['위반여부']}]")
            for v in r["inner_viols"]:
                print(f"        🔴 [{v['시설구분']}] {v['시설명']} ({v['거리(m)']}m)")
            for v in r["outer_viols"]:
                print(f"        🟠 [{v['시설구분']}] {v['시설명']} ({v['거리(m)']}m)")
    print(f"{'='*60}")

    save_result_excel(results, "결과_학교반경분석.xlsx")

    print("\n🗺️  지도 생성 중...")
    create_map(results, facilities).save("결과_지도시각화.html")
    print("✅ 지도 저장 완료: 결과_지도시각화.html")
    print("\n🎉 완료! '결과_지도시각화.html'을 브라우저로 열어 확인하세요.")


if __name__ == "__main__":
    main()