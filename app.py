import streamlit as st
import os
import re
import io
import datetime
import urllib.request
from pathlib import Path
from fpdf import FPDF
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from image_fetcher import inject_plant_links, get_images_for_item
from plant_db import PLANTS
from calendar_db import CALENDAR, MONTHS_KO, CATS, PRIORITY_COLOR, CAT_COLOR

# ── 기본 설정 ──────────────────────────────────────────────
BASE_DIR = Path(__file__).parent / "조경데이터"

def get_korean_font() -> str:
    """한글 폰트 경로 반환. 없으면 NanumGothic 자동 다운로드."""
    candidates = [
        "C:/Windows/Fonts/malgun.ttf",
        "C:/Windows/Fonts/NanumGothic.ttf",
        "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
        str(Path(__file__).parent / "NanumGothic.ttf"),
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    # 다운로드 (Streamlit Cloud 등 Linux 환경)
    dest = str(Path(__file__).parent / "NanumGothic.ttf")
    url = "https://github.com/google/fonts/raw/main/ofl/nanumgothic/NanumGothic-Regular.ttf"
    try:
        urllib.request.urlretrieve(url, dest)
        return dest
    except Exception:
        return ""

CATEGORIES = {
    "01_제주기후토양":        "🌤 제주 기후·토양",
    "02_식재수종":            "🌳 식재 수종",
    "03_조경공사방법":        "🔨 조경 공사 방법",
    "04_조경관리":            "✂️ 조경 관리",
    "05_원가산출표준품셈":     "💰 원가 산출",
    "06_정원디자인및사례":     "🎨 정원 디자인",
    "07_관련법규":            "📋 관련 법규",
    "08_오답노트":            "📝 검수 기록",
    "09_정원시공사례및방법":   "🏡 정원 시공 사례 및 방법",
}

# ── 데이터 로드 ────────────────────────────────────────────
@st.cache_data(ttl=0)
def load_all_files():
    data = {}
    for folder, label in CATEGORIES.items():
        folder_path = BASE_DIR / folder
        if not folder_path.exists():
            continue
        files = {}
        for md_file in sorted(folder_path.glob("*.md")):
            content = md_file.read_text(encoding="utf-8")
            files[md_file.stem] = content
        data[folder] = {"label": label, "files": files}
    return data

def search_all(query, data):
    results = []
    query_lower = query.lower()
    for folder, info in data.items():
        for filename, content in info["files"].items():
            if query_lower in content.lower():
                # 주변 컨텍스트 추출
                idx = content.lower().find(query_lower)
                start = max(0, idx - 60)
                end = min(len(content), idx + 120)
                snippet = content[start:end].replace("\n", " ").strip()
                results.append({
                    "category": info["label"],
                    "folder": folder,
                    "filename": filename,
                    "snippet": f"...{snippet}...",
                })
    return results

# ── PDF 내보내기 ───────────────────────────────────────────
def export_pdf(title, content):
    pdf = FPDF()

    fp = get_korean_font()
    if not fp:
        st.error("한글 폰트를 불러올 수 없습니다.")
        return None
    pdf.add_font("Korean", "", fp)

    pdf.set_margins(15, 15, 15)
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_font("Korean", size=15)
    pdf.multi_cell(pdf.epw, 10, title)
    pdf.set_font("Korean", size=9)
    pdf.ln(3)

    # 마크다운 기호 정리
    clean = re.sub(r"#{1,6}\s*", "", content)
    clean = re.sub(r"\*{1,3}([^*]+)\*{1,3}", r"\1", clean)
    clean = re.sub(r"`([^`]+)`", r"\1", clean)
    clean = re.sub(r"-{3,}", "-" * 40, clean)
    # 표 구분선 행 제거 (|---|---|)
    clean = re.sub(r"^\s*\|[-|\s:]+\|\s*$", "", clean, flags=re.MULTILINE)

    for line in clean.split("\n"):
        line = line.strip()
        if not line:
            pdf.ln(2)
            continue
        # 렌더링 불가 문자 제거 (제어문자 등)
        safe = "".join(c for c in line if c >= " " or c == "\t")
        if not safe.strip():
            continue
        try:
            pdf.multi_cell(pdf.epw, 5, safe)
        except Exception:
            pass  # 렌더링 안 되는 줄은 건너뜀

    return bytes(pdf.output())


# ── 견적서 엑셀 생성 ───────────────────────────────────────
def export_estimate_excel(company: str, client: str, site: str,
                          items: list, overhead_r: float, profit_r: float,
                          include_vat: bool) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "견적서"

    # 스타일 정의
    green  = PatternFill("solid", fgColor="1E6E3A")
    lgray  = PatternFill("solid", fgColor="F2F2F2")
    border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin"),
    )

    def cell(row, col, value, bold=False, align="center", fill=None, fmt=None):
        c = ws.cell(row=row, column=col, value=value)
        c.font = Font(name="맑은 고딕", bold=bold, color="FFFFFF" if fill == green else "000000")
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
        c.border = border
        if fill:
            c.fill = fill
        if fmt:
            c.number_format = fmt
        return c

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 10
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["G"].width = 16

    row = 1
    # 제목
    ws.merge_cells(f"A{row}:G{row}")
    c = ws.cell(row=row, column=1, value="조  경  공  사  견  적  서")
    c.font = Font(name="맑은 고딕", bold=True, size=16)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.fill = green
    ws.row_dimensions[row].height = 36
    row += 1

    # 기본 정보
    today = datetime.date.today().strftime("%Y년 %m월 %d일")
    for label, value in [("견적일", today), ("수신", client or "-"), ("현장명", site or "-"), ("견적사", company or "-")]:
        ws.merge_cells(f"A{row}:B{row}")
        ws.merge_cells(f"C{row}:G{row}")
        cell(row, 1, label, bold=True, fill=lgray)
        cell(row, 3, value, align="left")
        ws.row_dimensions[row].height = 20
        row += 1

    row += 1  # 빈 행

    # 헤더
    for col, (w, h) in enumerate([("번호","A"), ("공종","B"), ("수량","C"), ("단위","D"), ("단가(원)","E"), ("금액(원)","F"), ("비고","G")], 1):
        cell(row, col, w, bold=True, fill=green)
    ws.row_dimensions[row].height = 22
    row += 1

    total_direct = 0
    for idx, (name, qty, unit, cost) in enumerate(items, 1):
        unit_price = cost / qty if qty else 0
        fill_r = lgray if idx % 2 == 0 else None
        cell(row, 1, idx,        fill=fill_r, fmt="0")
        cell(row, 2, name,       fill=fill_r, align="left")
        cell(row, 3, qty,        fill=fill_r, fmt="#,##0.##")
        cell(row, 4, unit,       fill=fill_r)
        cell(row, 5, unit_price, fill=fill_r, fmt="#,##0")
        cell(row, 6, cost,       fill=fill_r, fmt="#,##0")
        cell(row, 7, "",         fill=fill_r)
        ws.row_dimensions[row].height = 20
        total_direct += cost
        row += 1

    # 소계·간접·이윤·VAT
    overhead = total_direct * overhead_r
    profit   = total_direct * profit_r
    sub      = total_direct + overhead + profit
    vat      = sub * 0.10 if include_vat else 0
    grand    = sub + vat

    row += 1
    for label, value in [
        ("직접공사비 소계", total_direct),
        (f"간접비 ({overhead_r*100:.0f}%)", overhead),
        (f"이윤 ({profit_r*100:.0f}%)", profit),
        ("공사원가 합계", sub),
    ]:
        ws.merge_cells(f"A{row}:E{row}")
        cell(row, 1, label, bold=True, fill=lgray, align="right")
        ws.merge_cells(f"F{row}:G{row}")
        cell(row, 6, value, bold=True, fill=lgray, fmt="#,##0")
        ws.row_dimensions[row].height = 20
        row += 1

    if include_vat:
        ws.merge_cells(f"A{row}:E{row}")
        cell(row, 1, "부가가치세 (10%)", bold=True, fill=lgray, align="right")
        ws.merge_cells(f"F{row}:G{row}")
        cell(row, 6, vat, bold=True, fill=lgray, fmt="#,##0")
        ws.row_dimensions[row].height = 20
        row += 1

    ws.merge_cells(f"A{row}:E{row}")
    cell(row, 1, "최종 견적금액", bold=True, fill=green, align="right")
    ws.merge_cells(f"F{row}:G{row}")
    c2 = ws.cell(row=row, column=6, value=grand)
    c2.font = Font(name="맑은 고딕", bold=True, size=13, color="FFFFFF")
    c2.fill = green
    c2.alignment = Alignment(horizontal="center", vertical="center")
    c2.number_format = "#,##0"
    c2.border = border
    ws.row_dimensions[row].height = 28

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── 견적서 PDF 생성 ────────────────────────────────────────
def export_estimate_pdf(company: str, client: str, site: str,
                        items: list, overhead_r: float, profit_r: float,
                        include_vat: bool) -> bytes:
    pdf = FPDF()
    fp = get_korean_font()
    if not fp:
        return b""
    pdf.add_font("K", "", fp)

    pdf.set_margins(15, 15, 15)
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_font("K", size=16)
    pdf.cell(pdf.epw, 12, "조  경  공  사  견  적  서", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)

    today = datetime.date.today().strftime("%Y년 %m월 %d일")
    pdf.set_font("K", size=9)
    for label, value in [("견적일", today), ("수신", client or "-"), ("현장명", site or "-"), ("견적사", company or "-")]:
        pdf.cell(30, 7, label, border=1, align="C")
        pdf.cell(pdf.epw - 30, 7, value, border=1, new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)

    # 헤더
    pdf.set_font("K", size=9)
    col_w = [10, 60, 20, 15, 35, 35]
    headers = ["No", "공종", "수량", "단위", "단가(원)", "금액(원)"]
    for w, h in zip(col_w, headers):
        pdf.cell(w, 8, h, border=1, align="C")
    pdf.ln()

    total_direct = 0
    for idx, (name, qty, unit, cost) in enumerate(items, 1):
        unit_price = cost / qty if qty else 0
        row_data = [str(idx), name, f"{qty:g}", unit, f"{unit_price:,.0f}", f"{cost:,.0f}"]
        for w, d in zip(col_w, row_data):
            pdf.cell(w, 7, d, border=1, align="C")
        pdf.ln()
        total_direct += cost

    pdf.ln(3)
    overhead = total_direct * overhead_r
    profit   = total_direct * profit_r
    sub      = total_direct + overhead + profit
    vat      = sub * 0.10 if include_vat else 0
    grand    = sub + vat

    for label, value in [
        ("직접공사비 소계", total_direct),
        (f"간접비 ({overhead_r*100:.0f}%)", overhead),
        (f"이윤 ({profit_r*100:.0f}%)", profit),
        ("공사원가 합계", sub),
    ] + ([("부가가치세 10%", vat)] if include_vat else []):
        pdf.cell(pdf.epw - 40, 7, label, border=1, align="R")
        pdf.cell(40, 7, f"{value:,.0f}", border=1, align="R", new_x="LMARGIN", new_y="NEXT")

    pdf.set_font("K", size=11)
    pdf.cell(pdf.epw - 40, 9, "최종 견적금액", border=1, align="R")
    pdf.cell(40, 9, f"{grand:,.0f} 원", border=1, align="R", new_x="LMARGIN", new_y="NEXT")

    return bytes(pdf.output())


# ── 식물 이미지 패널 ───────────────────────────────────────
def show_plant_panel(plant_name: str):
    """선택된 항목의 이미지를 상단 패널로 표시."""
    with st.container(border=True):
        col_title, col_close = st.columns([5, 1])
        with col_title:
            st.subheader(f"📷 {plant_name}")
        with col_close:
            if st.button("✕ 닫기", key="close_plant"):
                st.query_params.clear()
        with st.spinner(f"{plant_name} 이미지 불러오는 중..."):
            paths, cat_name = get_images_for_item(plant_name, count=10)
        if paths:
            for row_start in range(0, len(paths), 5):
                row = paths[row_start:row_start + 5]
                cols = st.columns(len(row))
                for i, path in enumerate(row):
                    with cols[i]:
                        try:
                            st.image(path.read_bytes(), use_container_width=True)
                        except Exception:
                            st.caption("로드 실패")
            if cat_name:
                st.caption(f"📁 이미지/{cat_name}/{plant_name}/")
        else:
            st.info(f"'{plant_name}' 이미지를 찾을 수 없습니다.")

# ── UI ────────────────────────────────────────────────────
st.set_page_config(
    page_title="제주 조경 지식 시스템",
    page_icon="🌿",
    layout="wide",
)

st.title("🌿 제주 조경 지식 시스템")
data = load_all_files()

plant_selected = st.query_params.get("plant", "")

# ── 통합 검색창 (항상 상단 표시) ───────────────────────────
global_query = st.text_input(
    "🔎 통합 검색",
    placeholder="수종명·공사 방법·병충해·원가·관리 작업 등 무엇이든 검색...",
    label_visibility="collapsed",
    key="global_search",
)

# 사이드바
with st.sidebar:
    st.header("메뉴")
    mode = st.radio("", ["📂 카테고리 조회", "🌿 수종 검색", "📅 월별 관리 달력", "💰 원가 계산기"],
                    label_visibility="collapsed", key="mode_radio")
    st.divider()

    if mode == "📂 카테고리 조회":
        selected_cat = st.selectbox(
            "카테고리",
            options=list(CATEGORIES.keys()),
            format_func=lambda k: CATEGORIES[k],
            key="selected_cat",
        )
        files_in_cat = list(data.get(selected_cat, {}).get("files", {}).keys())
        selected_file = st.selectbox(
            "파일", options=files_in_cat, key="selected_file"
        ) if files_in_cat else None

# ── 통합 검색 결과 (global_query 있으면 모드 무관하게 우선 표시) ───
if global_query:
    q = global_query.strip()
    q_lower = q.lower()

    # 1) 지식 파일 검색
    file_hits = []
    for folder, info in data.items():
        for fname, content in info["files"].items():
            if q_lower in content.lower():
                idx = content.lower().find(q_lower)
                start, end = max(0, idx - 80), min(len(content), idx + 160)
                snippet = content[start:end].replace("\n", " ").strip()
                file_hits.append({
                    "label": info["label"], "folder": folder,
                    "fname": fname, "snippet": f"...{snippet}...",
                    "content": content,
                })

    # 2) 수종 DB 검색
    plant_hits = [p for p in PLANTS
                  if q_lower in p["name"].lower()
                  or q_lower in p["sci"].lower()
                  or q_lower in p["desc"].lower()
                  or any(q_lower in u.lower() for u in p["use"])]

    # 3) 달력 DB 검색
    cal_hits = [t for t in CALENDAR
                if q_lower in t["task"].lower() or q_lower in t["desc"].lower()]

    total_hits = len(file_hits) + len(plant_hits) + len(cal_hits)
    st.markdown(f"**검색어: `{q}`** — 총 **{total_hits}건** 검색됨")

    # ── 지식 자료 결과 ──
    if file_hits:
        st.markdown(f"#### 📚 지식 자료 ({len(file_hits)}건)")
        chosen_label = st.selectbox(
            "결과 선택",
            [f"{h['label']} > {h['fname']}" for h in file_hits],
            key="gsearch_file",
        )
        chosen_idx = [f"{h['label']} > {h['fname']}" for h in file_hits].index(chosen_label)
        chosen_h = file_hits[chosen_idx]
        st.caption(chosen_h["snippet"])
        with st.expander("전체 내용 보기", expanded=True):
            highlighted = re.sub(f"({re.escape(q)})", r"**\1**",
                                 chosen_h["content"], flags=re.IGNORECASE)
            st.markdown(inject_plant_links(highlighted), unsafe_allow_html=True)
            pdf_b = export_pdf(chosen_h["fname"], chosen_h["content"])
            if pdf_b:
                st.download_button("📄 PDF", data=pdf_b,
                                   file_name=f"{chosen_h['fname']}.pdf",
                                   mime="application/pdf")

    # ── 수종 정보 결과 ──
    if plant_hits:
        st.markdown(f"#### 🌿 수종 정보 ({len(plant_hits)}건)")
        STAR = {1:"★☆☆", 2:"★★☆", 3:"★★★"}
        CAT_L = {"교목_상록":"🌲 교목(상록)","교목_낙엽":"🍂 교목(낙엽)","관목":"🌸 관목","지피_초화":"🌿 지피·초화"}
        for p in plant_hits:
            with st.expander(f"**{p['name']}** ({p['sci']}) · {CAT_L.get(p['cat'], p['cat'])}"):
                ci, cg = st.columns([3, 2])
                with ci:
                    st.markdown(f"**{p['desc']}**")
                    st.markdown(
                        f"내염 {STAR[p['salt']]}  내한 {STAR[p['cold']]}  "
                        f"내음 {STAR[p['shade']]}  내건 {STAR[p['drought']]}"
                    )
                    if p["bloom"]:
                        st.markdown(f"개화: {'·'.join(p['bloom'])}")
                    st.markdown(f"용도: {', '.join(p['use'])} | 성장: {p['growth']}")
                with cg:
                    paths, _ = get_images_for_item(p["name"], count=3)
                    if paths:
                        cols = st.columns(len(paths))
                        for i, path in enumerate(paths):
                            try:
                                cols[i].image(path.read_bytes(), use_container_width=True)
                            except Exception:
                                pass

    # ── 관리 작업 결과 ──
    if cal_hits:
        st.markdown(f"#### 📅 관리 작업 ({len(cal_hits)}건)")
        for t in cal_hits:
            color = PRIORITY_COLOR[t["priority"]]
            cat_c = CAT_COLOR.get(t["cat"], "#999")
            months_str = "·".join([f"{m}월" for m in t["months"]])
            st.markdown(
                f'<div style="border-left:4px solid {color};padding:8px 12px;margin:4px 0;background:#f8f9fa;">'
                f'<b style="color:{color}">[{t["priority"]}]</b> '
                f'<span style="color:{cat_c}">[{t["cat"]}]</span> '
                f'<b>{t["task"]}</b> — <small>{months_str}</small><br>'
                f'<small style="color:#555">{t["desc"]}</small></div>',
                unsafe_allow_html=True,
            )

    if total_hits == 0:
        st.warning(f"'{q}'에 대한 결과가 없습니다.")

    st.stop()

# ── 카테고리 조회 ──────────────────────────────────────────
if mode == "📂 카테고리 조회":
    if selected_file:
        content = data[selected_cat]["files"][selected_file]
        col1, col2 = st.columns([6, 1])
        with col1:
            st.subheader(selected_file.replace("_", " "))
        with col2:
            pdf_bytes = export_pdf(selected_file, content)
            if pdf_bytes:
                st.download_button(
                    label="📄 PDF",
                    data=pdf_bytes,
                    file_name=f"{selected_file}.pdf",
                    mime="application/pdf",
                )
        if plant_selected:
            show_plant_panel(plant_selected)

        st.divider()
        st.markdown(inject_plant_links(content), unsafe_allow_html=True)
    else:
        st.info("왼쪽 사이드바에서 카테고리와 파일을 선택하세요.")

# ── 수종 검색 ─────────────────────────────────────────────
elif mode == "🌿 수종 검색":
    st.subheader("수종 검색")
    st.caption("조건별 필터로 현장에 맞는 수종을 빠르게 찾아보세요.")

    # ── 필터 사이드바 ──
    with st.sidebar:
        st.subheader("필터")
        f_name  = st.text_input("수종명 검색", placeholder="예: 동백, pine...")
        f_cat   = st.multiselect("분류", ["교목_상록", "교목_낙엽", "관목", "지피_초화"],
                                 default=["교목_상록","교목_낙엽","관목","지피_초화"])
        f_salt  = st.checkbox("내염성 강함 (해안·방풍)")
        f_shade = st.checkbox("내음성 좋음 (그늘·하목)")
        f_cold  = st.checkbox("내한성 강함 (고지대·혹한기)")
        f_drought = st.checkbox("내건성 강함 (척박지·건조)")
        f_bloom = st.multiselect("개화 계절", ["봄","여름","가을","겨울"])
        f_use   = st.multiselect("용도", sorted({u for p in PLANTS for u in p["use"]}))
        f_growth = st.multiselect("성장 속도", ["빠름","보통","느림"])

    # ── 필터 적용 ──
    result = PLANTS
    if f_name:
        kw = f_name.lower()
        result = [p for p in result if kw in p["name"].lower() or kw in p["sci"].lower()]
    if f_cat:
        result = [p for p in result if p["cat"] in f_cat]
    if f_salt:
        result = [p for p in result if p["salt"] >= 3]
    if f_shade:
        result = [p for p in result if p["shade"] >= 3]
    if f_cold:
        result = [p for p in result if p["cold"] >= 3]
    if f_drought:
        result = [p for p in result if p["drought"] >= 3]
    if f_bloom:
        result = [p for p in result if any(b in p["bloom"] for b in f_bloom)]
    if f_use:
        result = [p for p in result if any(u in p["use"] for u in f_use)]
    if f_growth:
        result = [p for p in result if p["growth"] in f_growth]

    st.caption(f"**{len(result)}종** 검색됨")

    if not result:
        st.warning("조건에 맞는 수종이 없습니다. 필터를 완화해 보세요.")
    else:
        STAR = {1:"★☆☆", 2:"★★☆", 3:"★★★"}
        CAT_LABEL = {"교목_상록":"🌲 교목(상록)","교목_낙엽":"🍂 교목(낙엽)","관목":"🌸 관목","지피_초화":"🌿 지피·초화"}

        for p in result:
            with st.expander(f"**{p['name']}** ({p['sci']})  ·  {CAT_LABEL.get(p['cat'],p['cat'])}  ·  {p['ht']}"):
                col_info, col_img = st.columns([3, 2])
                with col_info:
                    st.markdown(f"**특징:** {p['desc']}")
                    st.markdown(
                        f"내염성 {STAR[p['salt']]}  "
                        f"내한성 {STAR[p['cold']]}  "
                        f"내음성 {STAR[p['shade']]}  "
                        f"내건성 {STAR[p['drought']]}"
                    )
                    if p["bloom"]:
                        st.markdown(f"**개화:** {'·'.join(p['bloom'])}")
                    st.markdown(f"**용도:** {', '.join(p['use'])}  |  **성장:** {p['growth']}")
                with col_img:
                    paths, _ = get_images_for_item(p["name"], count=3)
                    if paths:
                        cols = st.columns(len(paths))
                        for i, path in enumerate(paths):
                            try:
                                cols[i].image(path.read_bytes(), use_container_width=True)
                            except Exception:
                                pass
                    else:
                        st.caption("이미지 없음")

# ── 월별 관리 달력 ────────────────────────────────────────
elif mode == "📅 월별 관리 달력":
    st.subheader("월별 조경 관리 달력")
    st.caption("제주 기후 기준 / 필수·권장·선택 우선순위 표시")

    with st.sidebar:
        st.subheader("보기 설정")
        view_month = st.selectbox("월 선택", ["전체 보기"] + MONTHS_KO, key="cal_month")
        view_cats  = st.multiselect("작업 분류", CATS, default=CATS, key="cal_cats")
        view_prio  = st.multiselect("우선순위", ["필수","권장","선택"], default=["필수","권장"], key="cal_prio")

    # ── 연간 히트맵 ──
    if view_month == "전체 보기":
        st.markdown("### 연간 작업 현황")

        # 열: 월, 행: 카테고리
        header = "| 작업 분류 | " + " | ".join(["**" + m[:2] + "**" for m in MONTHS_KO]) + " |"
        sep    = "|---|" + "---|" * 12
        rows   = [header, sep]

        for cat in CATS:
            if cat not in view_cats:
                continue
            cells = []
            for mo in range(1, 13):
                tasks_here = [t for t in CALENDAR
                              if cat == t["cat"] and mo in t["months"]
                              and t["priority"] in view_prio]
                if not tasks_here:
                    cells.append("&nbsp;")
                else:
                    prio_top = tasks_here[0]["priority"]
                    dot = "🔴" if prio_top == "필수" else "🟡" if prio_top == "권장" else "🟢"
                    cells.append(f"{dot}{len(tasks_here)}")
            color = CAT_COLOR.get(cat, "#999")
            rows.append(f"| <span style='color:{color};font-weight:bold'>{cat}</span> | " + " | ".join(cells) + " |")

        st.markdown("\n".join(rows), unsafe_allow_html=True)
        st.caption("🔴 필수  🟡 권장  🟢 선택  숫자=작업 수")
        st.divider()

        # 이번 달 강조
        import datetime
        this_month = datetime.date.today().month
        st.markdown(f"### {this_month}월 주요 작업")
        month_tasks = [t for t in CALENDAR
                       if this_month in t["months"]
                       and t["cat"] in view_cats
                       and t["priority"] in view_prio]
        if month_tasks:
            for t in sorted(month_tasks, key=lambda x: ["필수","권장","선택"].index(x["priority"])):
                color = PRIORITY_COLOR[t["priority"]]
                cat_c = CAT_COLOR.get(t["cat"], "#999")
                st.markdown(
                    f'<div style="border-left:4px solid {color};padding:8px 12px;margin:6px 0;background:#f8f9fa;">'
                    f'<b style="color:{color}">[{t["priority"]}]</b> '
                    f'<span style="color:{cat_c};font-weight:bold">[{t["cat"]}]</span> '
                    f'<b>{t["task"]}</b><br>'
                    f'<small style="color:#555">{t["desc"]}</small>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
        else:
            st.info("해당 조건의 작업이 없습니다.")

    else:
        # ── 특정 월 상세 보기 ──
        sel_mo = MONTHS_KO.index(view_month) + 1
        st.markdown(f"### {view_month} 작업 목록")
        month_tasks = [t for t in CALENDAR
                       if sel_mo in t["months"]
                       and t["cat"] in view_cats
                       and t["priority"] in view_prio]

        if not month_tasks:
            st.info("해당 조건의 작업이 없습니다.")
        else:
            for cat in CATS:
                cat_tasks = [t for t in month_tasks if t["cat"] == cat]
                if not cat_tasks:
                    continue
                cat_c = CAT_COLOR.get(cat, "#999")
                st.markdown(f"#### <span style='color:{cat_c}'>■ {cat}</span>", unsafe_allow_html=True)
                for t in sorted(cat_tasks, key=lambda x: ["필수","권장","선택"].index(x["priority"])):
                    color = PRIORITY_COLOR[t["priority"]]
                    st.markdown(
                        f'<div style="border-left:4px solid {color};padding:8px 12px;margin:4px 0;background:#f8f9fa;">'
                        f'<b style="color:{color}">[{t["priority"]}]</b> <b>{t["task"]}</b><br>'
                        f'<small style="color:#555">{t["desc"]}</small>'
                        f'</div>',
                        unsafe_allow_html=True,
                    )

# ── 원가 계산기 ────────────────────────────────────────────
elif mode == "💰 원가 계산기":
    st.subheader("조경 원가 계산기")
    st.caption("표준품셈 기준 / 제주 지역 실세 단가 적용")

    # 공통 인건비 설정
    with st.expander("⚙️ 인건비 기준 설정", expanded=True):
        wc1, wc2, wc3 = st.columns(3)
        with wc1:
            worker_wage = st.number_input("조경공 일당 (원)", min_value=0, value=215000, step=5000, key="w_wage")
        with wc2:
            helper_wage = st.number_input("보통인부 일당 (원)", min_value=0, value=175000, step=5000, key="h_wage")
        with wc3:
            jeju_ratio = st.slider("제주 가산율 (%)", 0, 30, 10, key="j_ratio")

    eff_w = worker_wage * (1 + jeju_ratio / 100)
    eff_h = helper_wage * (1 + jeju_ratio / 100)

    tab1, tab2, tab3, tab4, tab5 = st.tabs(
        ["🌳 교목 식재", "🌿 관목 식재", "🌱 잔디 식재", "🪨 포장 공사", "📋 복합 견적"]
    )

    # ── Tab1: 교목 ──────────────────────────────────────────
    with tab1:
        st.caption("교목(키 큰 나무) 식재 공사비 — 표준품셈 제3장")
        a1, a2 = st.columns(2)
        with a1:
            t_size = st.selectbox("수목 규격", ["H2.0m·R4cm 이하", "H3.0m·R6cm", "H4.0m·R10cm", "H5.0m 이상"], key="t_sz")
            t_qty  = st.number_input("수량 (주)", min_value=1, value=10, key="t_qty")
        with a2:
            t_price = st.number_input("수목 단가 (원/주)", min_value=0, value=50000, step=5000, key="t_prc")

        t_lmap = {
            "H2.0m·R4cm 이하": (0.10, 0.20),
            "H3.0m·R6cm":      (0.20, 0.40),
            "H4.0m·R10cm":     (0.35, 0.70),
            "H5.0m 이상":       (0.60, 1.20),
        }
        tw, th = t_lmap[t_size]
        t_labor = tw * eff_w + th * eff_h
        t_total = (t_labor + t_price) * t_qty
        t_oh = t_total * 0.06
        t_pr = t_total * 0.10

        st.divider()
        m1, m2, m3 = st.columns(3)
        m1.metric("주당 재료비", f"{t_price:,.0f}원")
        m2.metric("주당 노무비", f"{t_labor:,.0f}원")
        m3.metric("주당 직접비", f"{t_price + t_labor:,.0f}원")
        r1, r2, r3 = st.columns(3)
        r1.metric(f"직접공사비 ({t_qty}주)", f"{t_total:,.0f}원")
        r2.metric("간접비 6%", f"{t_oh:,.0f}원")
        r3.metric("이윤 10%", f"{t_pr:,.0f}원")
        st.success(f"### 합계 (VAT 별도): **{t_total + t_oh + t_pr:,.0f}원**")
        st.caption("⚠️ 지주목·관수·운반비 별도.")

    # ── Tab2: 관목 ──────────────────────────────────────────
    with tab2:
        st.caption("관목·화목류 식재 공사비 — 표준품셈 제3장")
        b1, b2 = st.columns(2)
        with b1:
            s_size  = st.selectbox("관목 규격", ["H0.3m 이하", "H0.5m", "H0.8m", "H1.0m", "H1.2m 이상"], key="s_sz")
            s_qty   = st.number_input("수량 (주)", min_value=1, value=50, key="s_qty")
        with b2:
            s_price = st.number_input("관목 단가 (원/주)", min_value=0, value=8000, step=1000, key="s_prc")

        s_lmap = {
            "H0.3m 이하":  (0.03, 0.04),
            "H0.5m":       (0.04, 0.06),
            "H0.8m":       (0.06, 0.09),
            "H1.0m":       (0.10, 0.15),
            "H1.2m 이상":  (0.15, 0.22),
        }
        sw, sh = s_lmap[s_size]
        s_labor = sw * eff_w + sh * eff_h
        s_total = (s_labor + s_price) * s_qty
        s_oh = s_total * 0.06
        s_pr = s_total * 0.10

        st.divider()
        m1, m2, m3 = st.columns(3)
        m1.metric("주당 재료비", f"{s_price:,.0f}원")
        m2.metric("주당 노무비", f"{s_labor:,.0f}원")
        m3.metric("주당 직접비", f"{s_price + s_labor:,.0f}원")
        r1, r2, r3 = st.columns(3)
        r1.metric(f"직접공사비 ({s_qty}주)", f"{s_total:,.0f}원")
        r2.metric("간접비 6%", f"{s_oh:,.0f}원")
        r3.metric("이윤 10%", f"{s_pr:,.0f}원")
        st.success(f"### 합계 (VAT 별도): **{s_total + s_oh + s_pr:,.0f}원**")
        st.caption("⚠️ 멀칭·지주 별도. 군식 시 수량 할증 검토.")

    # ── Tab3: 잔디 ──────────────────────────────────────────
    with tab3:
        st.caption("잔디 식재 공사비 — 표준품셈 제3장")
        c1, c2 = st.columns(2)
        with c1:
            l_type  = st.selectbox("식재 공법", ["평떼 (전면붙이기)", "줄떼 (줄붙이기 50%)", "종자뿌리기 (파종)"], key="l_tp")
            l_area  = st.number_input("면적 (m²)", min_value=1.0, value=100.0, step=10.0, key="l_area")
        with c2:
            l_price = st.number_input("잔디 단가 (원/m²)", min_value=0, value=4000, step=500, key="l_prc")

        l_lmap = {
            "평떼 (전면붙이기)":       (0.15, 0.23),
            "줄떼 (줄붙이기 50%)":     (0.08, 0.12),
            "종자뿌리기 (파종)":       (0.02, 0.03),
        }
        lw, lh = l_lmap[l_type]
        l_labor = lw * eff_w + lh * eff_h
        l_mat   = l_price
        l_total = (l_labor + l_mat) * l_area
        l_oh = l_total * 0.06
        l_pr = l_total * 0.10

        st.divider()
        m1, m2, m3 = st.columns(3)
        m1.metric("m²당 재료비", f"{l_mat:,.0f}원")
        m2.metric("m²당 노무비", f"{l_labor:,.0f}원")
        m3.metric("m²당 직접비", f"{l_mat + l_labor:,.0f}원")
        r1, r2, r3 = st.columns(3)
        r1.metric(f"직접공사비 ({l_area:.0f}m²)", f"{l_total:,.0f}원")
        r2.metric("간접비 6%", f"{l_oh:,.0f}원")
        r3.metric("이윤 10%", f"{l_pr:,.0f}원")
        st.success(f"### 합계 (VAT 별도): **{l_total + l_oh + l_pr:,.0f}원**")
        st.caption("⚠️ 정지·객토·관수 별도. 줄떼는 실제 잔디 사용량 50% 기준.")

    # ── Tab4: 포장 ──────────────────────────────────────────
    with tab4:
        st.caption("조경 포장 공사비 — 표준품셈 제5장")
        d1, d2 = st.columns(2)
        with d1:
            p_type  = st.selectbox("포장 공종", [
                "점토벽돌 포장", "자연석(판석) 포장", "투수콘 포장",
                "화강석 포장", "자갈 깔기", "목재 데크 설치",
            ], key="p_tp")
            p_area  = st.number_input("면적 (m²)", min_value=1.0, value=50.0, step=5.0, key="p_area")
        with d2:
            p_mat   = st.number_input("자재 단가 (원/m²)", min_value=0, value=35000, step=5000, key="p_mat")

        p_lmap = {
            "점토벽돌 포장":      (0.15, 0.20),
            "자연석(판석) 포장":  (0.18, 0.25),
            "투수콘 포장":        (0.12, 0.15),
            "화강석 포장":        (0.20, 0.28),
            "자갈 깔기":          (0.05, 0.08),
            "목재 데크 설치":     (0.25, 0.35),
        }
        pw, ph = p_lmap[p_type]
        p_labor = pw * eff_w + ph * eff_h
        p_total = (p_labor + p_mat) * p_area
        p_oh = p_total * 0.06
        p_pr = p_total * 0.10

        st.divider()
        m1, m2, m3 = st.columns(3)
        m1.metric("m²당 자재비", f"{p_mat:,.0f}원")
        m2.metric("m²당 노무비", f"{p_labor:,.0f}원")
        m3.metric("m²당 직접비", f"{p_mat + p_labor:,.0f}원")
        r1, r2, r3 = st.columns(3)
        r1.metric(f"직접공사비 ({p_area:.0f}m²)", f"{p_total:,.0f}원")
        r2.metric("간접비 6%", f"{p_oh:,.0f}원")
        r3.metric("이윤 10%", f"{p_pr:,.0f}원")
        st.success(f"### 합계 (VAT 별도): **{p_total + p_oh + p_pr:,.0f}원**")
        st.caption("⚠️ 기층(콘크리트·모르타르)·경계석 별도.")

    # ── Tab5: 복합 견적 ─────────────────────────────────────
    with tab5:
        st.caption("여러 공종을 한 번에 합산 — 수량 0 입력 시 해당 공종 제외")

        TREE_MAP   = {"H2.0m·R4cm 이하":(0.10,0.20),"H3.0m·R6cm":(0.20,0.40),"H4.0m·R10cm":(0.35,0.70),"H5.0m 이상":(0.60,1.20)}
        SHRUB_MAP  = {"H0.3m 이하":(0.03,0.04),"H0.5m":(0.04,0.06),"H0.8m":(0.06,0.09),"H1.0m":(0.10,0.15),"H1.2m 이상":(0.15,0.22)}
        LAWN_MAP   = {"평떼":(0.15,0.23),"줄떼":(0.08,0.12),"종자뿌리기":(0.02,0.03)}
        PAVE_MAP   = {"점토벽돌":(0.15,0.20),"자연석(판석)":(0.18,0.25),"투수콘":(0.12,0.15),"화강석":(0.20,0.28),"자갈 깔기":(0.05,0.08),"목재 데크":(0.25,0.35)}

        items = []

        with st.expander("🌳 교목 식재", expanded=True):
            x1, x2, x3 = st.columns(3)
            ct_sz = x1.selectbox("규격", list(TREE_MAP), key="ct_sz")
            ct_q  = x2.number_input("수량(주)", min_value=0, value=0, key="ct_q")
            ct_p  = x3.number_input("단가(원/주)", min_value=0, value=50000, step=5000, key="ct_p")
            if ct_q > 0:
                cw, ch = TREE_MAP[ct_sz]
                items.append(("교목 식재", ct_q, "주", (cw*eff_w + ch*eff_h + ct_p) * ct_q))

        with st.expander("🌿 관목 식재", expanded=True):
            x1, x2, x3 = st.columns(3)
            cs_sz = x1.selectbox("규격", list(SHRUB_MAP), key="cs_sz")
            cs_q  = x2.number_input("수량(주)", min_value=0, value=0, key="cs_q")
            cs_p  = x3.number_input("단가(원/주)", min_value=0, value=8000, step=1000, key="cs_p")
            if cs_q > 0:
                cw, ch = SHRUB_MAP[cs_sz]
                items.append(("관목 식재", cs_q, "주", (cw*eff_w + ch*eff_h + cs_p) * cs_q))

        with st.expander("🌱 잔디 식재", expanded=True):
            x1, x2, x3 = st.columns(3)
            cl_tp = x1.selectbox("공법", list(LAWN_MAP), key="cl_tp")
            cl_a  = x2.number_input("면적(m²)", min_value=0.0, value=0.0, step=10.0, key="cl_a")
            cl_p  = x3.number_input("단가(원/m²)", min_value=0, value=4000, step=500, key="cl_p")
            if cl_a > 0:
                cw, ch = LAWN_MAP[cl_tp]
                items.append(("잔디 식재", cl_a, "m²", (cw*eff_w + ch*eff_h + cl_p) * cl_a))

        with st.expander("🪨 포장 공사", expanded=True):
            x1, x2, x3 = st.columns(3)
            cp_tp = x1.selectbox("공종", list(PAVE_MAP), key="cp_tp")
            cp_a  = x2.number_input("면적(m²)", min_value=0.0, value=0.0, step=5.0, key="cp_a")
            cp_m  = x3.number_input("자재단가(원/m²)", min_value=0, value=35000, step=5000, key="cp_m")
            if cp_a > 0:
                cw, ch = PAVE_MAP[cp_tp]
                items.append(("포장 공사", cp_a, "m²", (cw*eff_w + ch*eff_h + cp_m) * cp_a))

        st.divider()
        if items:
            st.subheader("📋 견적 내역")
            total_direct = 0
            for name, qty, unit, cost in items:
                col_a, col_b = st.columns([3, 1])
                col_a.write(f"**{name}** ({qty:g}{unit})")
                col_b.write(f"{cost:,.0f}원")
                total_direct += cost

            # 간접비·이윤 비율 조정
            st.divider()
            ra1, ra2, ra3 = st.columns(3)
            e_oh_r  = ra1.slider("간접비 (%)", 0, 15, 6, key="e_oh") / 100
            e_pr_r  = ra2.slider("이윤 (%)",   0, 15, 10, key="e_pr") / 100
            e_vat   = ra3.checkbox("VAT 포함 (10%)", value=True, key="e_vat")

            c_oh  = total_direct * e_oh_r
            c_pr  = total_direct * e_pr_r
            c_sub = total_direct + c_oh + c_pr
            c_vat = c_sub * 0.10 if e_vat else 0

            g1, g2, g3, g4 = st.columns(4)
            g1.metric("직접공사비", f"{total_direct:,.0f}원")
            g2.metric(f"간접비 {e_oh_r*100:.0f}%", f"{c_oh:,.0f}원")
            g3.metric(f"이윤 {e_pr_r*100:.0f}%",   f"{c_pr:,.0f}원")
            g4.metric("VAT 10%",    f"{c_vat:,.0f}원")
            st.success(f"### 총 공사금액: **{c_sub + c_vat:,.0f}원**")

            # 견적서 발행 정보
            st.divider()
            st.subheader("📄 견적서 발행")
            q1, q2, q3 = st.columns(3)
            e_company = q1.text_input("회사명",   value="", placeholder="(주)제주조경", key="e_co")
            e_client  = q2.text_input("수신(고객명)", value="", placeholder="홍길동 귀중", key="e_cl")
            e_site    = q3.text_input("현장명",   value="", placeholder="제주시 ○○동 정원공사", key="e_site")

            dl1, dl2 = st.columns(2)
            with dl1:
                xlsx = export_estimate_excel(e_company, e_client, e_site,
                                             items, e_oh_r, e_pr_r, e_vat)
                fname = f"견적서_{datetime.date.today()}.xlsx"
                st.download_button("📊 엑셀 견적서 다운로드", data=xlsx,
                                   file_name=fname, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            with dl2:
                pdf_est = export_estimate_pdf(e_company, e_client, e_site,
                                              items, e_oh_r, e_pr_r, e_vat)
                if pdf_est:
                    st.download_button("📄 PDF 견적서 다운로드", data=pdf_est,
                                       file_name=f"견적서_{datetime.date.today()}.pdf",
                                       mime="application/pdf")
            st.caption("⚠️ 설계비·감리비·운반비 별도.")
        else:
            st.info("각 공종에 수량을 입력하면 합산 견적이 표시됩니다.")
