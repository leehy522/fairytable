import copy
import io
import os
import re

import pandas as pd
import pypdf
import streamlit as st
from pptx import Presentation
from pptx.util import Pt
from auth import check_password

# 1. 페이지 기본 설정
try:
    st.set_page_config(page_title="밀크런 PPT 자동변환", page_icon="🚚", layout="wide")
except Exception:
    pass

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  헬퍼 함수 (적재 용량 및 슬라이드 조작)
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def get_pallet_capacity(sku: str) -> int:
    """SKU 번호에 따른 팔레트당 최대 적재 박스 수"""
    sku = str(sku).strip()
    if sku in ["32058611", "15651222"]:
        return 300
    if sku in ["29558294", "32711887"]:
        return 192
    if sku == "32083343":
        return 400
    if sku == "32366753":
        return 560
    return 300

def duplicate_slide(prs: Presentation, index: int):
    """지정한 인덱스의 슬라이드를 복제하여 맨 뒤에 추가"""
    template = prs.slides[index]
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    new_slide = prs.slides.add_slide(blank_layout)
    for shp in list(new_slide.shapes):
        new_slide.shapes._spTree.remove(shp.element)
    for shape in template.shapes:
        new_el = copy.deepcopy(shape.element)
        new_slide.shapes._spTree.insert_element_before(new_el, "p:extLst")
    return new_slide

def set_bold_text(text_frame, content, is_bold: bool = True, font_size=None) -> None:
    """텍스트 프레임에 내용을 채우고 스타일 적용"""
    text_frame.text = str(content)
    for paragraph in text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.bold = is_bold
            if font_size:
                run.font.size = Pt(font_size)

def _add_table_row(table):
    """템플릿 테이블 행 수가 부족할 경우 마지막 행 XML을 복제해 행 추가"""
    new_tr = copy.deepcopy(table._tbl.tr_lst[-1])
    table._tbl.append(new_tr)
    return len(table.rows) - 1

def fill_slide_data(slide, pallet_info: dict, fc_name: str, year: str, month: str, day: str) -> None:
    """슬라이드 내 텍스트 및 테이블 업데이트 (단독 적재 및 다중 품목 합포장 모두 지원)"""
    items = pallet_info["items"]
    po_list = sorted(set(str(it["po_num"]).strip() for it in items if str(it["po_num"]).strip()))
    po_list_str = ", ".join(po_list)
    pallet_total_qty = sum(int(it["qty"]) for it in items)

    m_str = str(int(month)) if str(month).isdigit() else str(month)
    d_str = str(int(day)) if str(day).isdigit() else str(day)

    for shape in slide.shapes:
        if shape.has_text_frame:
            tf = shape.text_frame
            txt = shape.text
            if "박스수량" in txt or "BOX" in txt:
                set_bold_text(tf, f"{pallet_info['no']} / 총 박스수량  ({pallet_total_qty} BOX)", True)
            elif "입고예정일자" in txt or "납품센터명" in txt:
                set_bold_text(tf, f"입고예정일자 ({m_str}월 {d_str}일) / 납품센터명 ({fc_name} 센터)", True)
            elif "업체명" in txt:
                set_bold_text(tf, "업체명         (   주식회사 페어리드림    )", True)
            elif "발주번호" in txt:
                set_bold_text(tf, f"발주번호       ({po_list_str})", True)

        if shape.has_table:
            table = shape.table
            try:
                # 1행(헤더) 제외 데이터 행 초기화 및 채우기
                for idx, item in enumerate(items):
                    row_idx = idx + 1
                    if row_idx >= len(table.rows):
                        row_idx = _add_table_row(table)

                    display_name = f"[{item['po_num']}] {item['name']}"
                    font_sz = 10 if len(items) > 1 else 11

                    set_bold_text(table.cell(row_idx, 1).text_frame, item["sku"], False, font_size=font_sz)
                    set_bold_text(table.cell(row_idx, 2).text_frame, display_name, False, font_size=font_sz)
                    set_bold_text(table.cell(row_idx, 3).text_frame, str(item["qty"]), False, font_size=font_sz)
                    set_bold_text(table.cell(row_idx, 4).text_frame, str(item["qty"]), False, font_size=font_sz)
                    table.cell(row_idx, 5).text = f"-\n/{year}.{m_str}.{d_str}"

                # 템플릿에 미리 만들어져 있던 여분 빈 행이 있다면 내용 비우기
                for extra_idx in range(len(items) + 1, len(table.rows)):
                    for col_idx in range(1, len(table.columns)):
                        table.cell(extra_idx, col_idx).text = ""
            except Exception:
                pass

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  비즈니스 로직 (PDF 추출, 팔레트 패킹 계획 및 PPT 빌드)
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def _extract_pdf_data(pdf_files) -> list[dict]:
    """PDF에서 발주 정보를 정밀 추출"""
    all_extracted = []
    for pdf_file in pdf_files:
        reader = pypdf.PdfReader(pdf_file)
        for i, page in enumerate(reader.pages):
            if i % 2 != 0:
                continue  # 쿠팡 발주서는 홀수 페이지만 데이터 존재
            text = page.extract_text() + "\n"
            po_match = re.search(r"(?:발주번호|PO|no|Info)\s*[:\s\n]*(\d{9})", text, re.I) or re.search(r"(\d{9})", text)
            if not po_match:
                continue
            po_num = po_match.group(1)
            fc_match = re.search(r"(?:FC명|FC\s*Name|센터명)\s*[:\s\n]*([A-Z0-9가-힣]+)", text, re.I) or re.search(r"([가-힣]+)센터", text)
            fc_name = fc_match.group(1).strip() if fc_match else "알수없음"
            date_match = re.search(r"(\d{4}-\d{2}-\d{2})", text)
            date_raw = date_match.group(1) if date_match else "2026-03-27"

            processed_in_page = set()
            for m in re.finditer(r"\b(\d{8})\b", text):
                sku = m.group(1)
                if sku in processed_in_page:
                    continue
                block = text[m.end():m.end() + 450]
                name_search = re.search(r"([가-힣]{2,}[가-힣\s\d\-\(\)]+)", block)
                real_name = name_search.group(1).strip() if name_search else "상품명확인"
                nums = re.findall(r"\b\d{1,4}\b", block)
                qty = int(nums[1]) if len(nums) >= 2 else (int(nums[0]) if len(nums) == 1 else 0)
                if qty > 0:
                    all_extracted.append({
                        "발주번호": po_num,
                        "센터": fc_name,
                        "SKU": sku,
                        "상품명": real_name[:40],
                        "확정수량": qty,
                        "date": date_raw,
                    })
                    processed_in_page.add(sku)
    return all_extracted

def build_pallet_plan(edited_df: pd.DataFrame, mix_products: bool = False) -> list[dict]:
    """
    입고예정일(date) + 입고지(센터) 기준으로 통합 그룹화 후 팔레트 적재 계획 수립.
    - mix_products=False: 동일 센터/입고일 내 통합 번호를 부여하되 팔레트에는 SKU별 단독 적재
    - mix_products=True : 동일 센터/입고일 내 잔여 박스 물량을 부피 비율(1.0 파레트 한도) 기준으로 합포장 적재
    """
    all_pallets = []

    # 1. 발주번호가 달라도 입고예정일과 센터가 같으면 하나의 그룹으로 묶음
    for (date_str, center), group in edited_df.groupby(["date", "센터"], sort=True):
        group_pallets = []

        if not mix_products:
            # [방식 1] SKU별 단독 적재
            for _, row in group.iterrows():
                try:
                    qty_total = int(row["확정수량"])
                except Exception:
                    qty_total = 0
                if qty_total <= 0:
                    continue
                cap = get_pallet_capacity(row["SKU"])
                num_plt = (qty_total // cap) + (1 if qty_total % cap > 0 else 0)

                for i in range(1, num_plt + 1):
                    curr_qty = cap if (i * cap <= qty_total) else (qty_total % cap)
                    group_pallets.append({
                        "items": [{
                            "po_num": str(row["발주번호"]),
                            "sku": str(row["SKU"]),
                            "name": str(row["상품명"]),
                            "qty": curr_qty,
                        }],
                        "fill_ratio": curr_qty / cap
                    })
        else:
            # [방식 2] 한 팔레트 내 다중 상품 합포장(혼적) 적재
            remainders = []
            for _, row in group.iterrows():
                try:
                    qty_total = int(row["확정수량"])
                except Exception:
                    qty_total = 0
                if qty_total <= 0:
                    continue
                cap = get_pallet_capacity(row["SKU"])
                full_plts = qty_total // cap
                rem_qty = qty_total % cap

                for _ in range(full_plts):
                    group_pallets.append({
                        "items": [{
                            "po_num": str(row["발주번호"]),
                            "sku": str(row["SKU"]),
                            "name": str(row["상품명"]),
                            "qty": cap,
                        }],
                        "fill_ratio": 1.0
                    })

                if rem_qty > 0:
                    remainders.append({
                        "po_num": str(row["발주번호"]),
                        "sku": str(row["SKU"]),
                        "name": str(row["상품명"]),
                        "qty": rem_qty,
                        "cap": cap,
                        "ratio": rem_qty / cap
                    })

            # 잔여 물량을 점유율(ratio) 큰 순서대로 정렬해 빈 공간(<= 1.0)에 합적
            remainders.sort(key=lambda x: x["ratio"], reverse=True)
            mixed_bins = []

            for rem in remainders:
                placed = False
                for b in mixed_bins:
                    if round(b["fill_ratio"] + rem["ratio"], 4) <= 1.0:
                        b["items"].append({
                            "po_num": rem["po_num"],
                            "sku": rem["sku"],
                            "name": rem["name"],
                            "qty": rem["qty"],
                        })
                        b["fill_ratio"] += rem["ratio"]
                        placed = True
                        break
                if not placed:
                    mixed_bins.append({
                        "items": [{
                            "po_num": rem["po_num"],
                            "sku": rem["sku"],
                            "name": rem["name"],
                            "qty": rem["qty"],
                        }],
                        "fill_ratio": rem["ratio"]
                    })

            group_pallets.extend(mixed_bins)

        # 3. 해당 센터+입고일 그룹의 통합 팔레트 번호(N-M) 부여
        total_in_group = len(group_pallets)
        for idx, plt_data in enumerate(group_pallets, start=1):
            all_pallets.append({
                "date": str(date_str),
                "center": str(center),
                "no": f"{total_in_group}-{idx}",
                "items": plt_data["items"],
                "fill_ratio": plt_data["fill_ratio"],
            })

    return all_pallets

def pallet_plan_to_df(pallet_plan: list[dict]) -> pd.DataFrame:
    """수립된 팔레트 계획 리스트를 사용자 편집이 용이한 평탄화 DataFrame으로 변환"""
    rows = []
    for p in pallet_plan:
        for it in p["items"]:
            rows.append({
                "팔레트번호": str(p["no"]),
                "입고예정일": str(p["date"]),
                "납품센터": str(p["center"]),
                "발주번호": str(it["po_num"]),
                "SKU": str(it["sku"]),
                "상품명": str(it["name"]),
                "수량": int(it["qty"]),
            })
    return pd.DataFrame(rows)

def df_to_pallet_plan(df: pd.DataFrame) -> list[dict]:
    """편집된 DataFrame으로부터 실제 PPT 슬라이드 생성용 팔레트 계획 복원"""
    if df is None or df.empty:
        return []

    pallets = []
    # (팔레트번호, 입고예정일, 납품센터) 그룹별로 묶어 슬라이드 1장(2부)씩 매핑
    # 사용자가 작성한 순서를 유지하기 위해 행 순서대로 그룹화
    grouped = df.groupby(["팔레트번호", "입고예정일", "납품센터"], sort=False)

    for (plt_no, date_str, center), grp in grouped:
        items = []
        for _, r in grp.iterrows():
            try:
                qty_val = int(r["수량"]) if pd.notna(r["수량"]) else 0
            except Exception:
                qty_val = 0

            sku_val = str(r["SKU"]).strip() if pd.notna(r["SKU"]) else ""
            name_val = str(r["상품명"]).strip() if pd.notna(r["상품명"]) else ""
            po_val = str(r["발주번호"]).strip() if pd.notna(r["발주번호"]) else ""

            if qty_val > 0 or sku_val:
                items.append({
                    "po_num": po_val,
                    "sku": sku_val,
                    "name": name_val,
                    "qty": qty_val,
                })

        if items:
            pallets.append({
                "date": str(date_str).strip(),
                "center": str(center).strip(),
                "no": str(plt_no).strip(),
                "items": items,
            })

    return pallets

def _build_pptx(tpl_file_path: str, pallet_plan: list[dict]) -> bytes:
    """수립된 팔레트 계획(단독 또는 합포장)을 바탕으로 PPT 생성"""
    prs = Presentation(tpl_file_path)

    # 템플릿 외 기존 슬라이드 정리
    slide_ids = [s.slide_id for s in prs.slides]
    for s_id in slide_ids[1:]:
        idx = prs.slides._sldIdLst.index(next(s for s in prs.slides._sldIdLst if s.id == s_id))
        del prs.slides._sldIdLst[idx]

    for plt_info in pallet_plan:
        raw_date = plt_info["date"]
        date_parts = re.findall(r"\d+", raw_date)
        if len(date_parts) >= 3:
            y, m, d = date_parts[0], date_parts[1], date_parts[2]
        else:
            y, m, d = "2026", "03", "27"

        center = plt_info["center"]

        # 제출용/보관용 총 2장씩 생성
        for _ in range(2):
            new_slide = duplicate_slide(prs, 0)
            fill_slide_data(new_slide, plt_info, center, y, m, d)

    # 기준이 되었던 0번 템플릿 슬라이드 삭제
    del prs.slides._sldIdLst[0]

    ppt_out = io.BytesIO()
    prs.save(ppt_out)
    return ppt_out.getvalue()

# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
#  메인 UI 실행부
# ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

def show_milkrun_ppt():
    st.title("🚚 페어리드림 밀크런 통합 관리 시스템")

    if "extracted_data" not in st.session_state:
        st.session_state.extracted_data = []
    if "final_pallet_df" not in st.session_state:
        st.session_state.final_pallet_df = None

    current_dir = os.path.dirname(os.path.abspath(__file__))
    TEMPLATE_PATH = os.path.join(current_dir, "밀크런_양식.pptx")

    if not os.path.exists(TEMPLATE_PATH):
        st.error(f"⚠️ 기준 양식 파일이 없습니다: {TEMPLATE_PATH}")
        return

    st.success("✅ '밀크런_양식.pptx' 로드 완료")
    pdf_files = st.file_uploader("📄 발주서 PDF 업로드 (다중 선택 가능)", type=["pdf"], accept_multiple_files=True)

    if pdf_files:
        if st.button("🔍 발주 정보 정밀 분석"):
            with st.spinner("PDF 데이터 파싱 중..."):
                extracted = _extract_pdf_data(pdf_files)
                st.session_state.extracted_data = extracted
                # 초기화 시 편집 데이터도 자동 구성되도록 플래그 설정
                st.session_state.final_pallet_df = None
            st.rerun()

        if st.session_state.extracted_data:
            st.subheader("📊 1. 발주 데이터 편집")
            st.caption("입고예정일(date)과 센터가 동일하면 발주번호가 달라도 같은 센터 물량으로 묶입니다.")
            edited_df = st.data_editor(
                pd.DataFrame(st.session_state.extracted_data),
                use_container_width=True,
                key="editor_raw_orders"
            )

            st.divider()
            st.subheader("📦 2. 팔레트 자동 배분 방식 설정")

            col_opt1, col_opt2 = st.columns([3, 1])
            with col_opt1:
                packing_mode = st.radio(
                    "자동 배분 시 적재 방식",
                    options=[
                        "한 팔레트에 상품 합포장 (잔여 수량 자동 합치기)",
                        "상품(SKU)별 팔레트 분리 적재"
                    ],
                    index=0,
                    horizontal=True,
                    help="합포장 선택 시 동일 센터·입고예정일 내에서 1팔레트 미만 잔여 박스들을 적재율 100% 한도 내로 한 팔레트에 묶습니다."
                )
            with col_opt2:
                recalc = st.button("🔄 팔레트 자동 계획 재생성", help="1단계 발주 데이터와 선택된 배분 방식을 기준으로 3단계 검수 테이블을 새로 계산합니다.")

            is_mix_mode = packing_mode.startswith("한 팔레트에 상품 합포장")

            # 처음이거나 재생성 버튼을 눌렀을 경우 세션에 검수용 DataFrame 반영
            if st.session_state.final_pallet_df is None or recalc:
                init_plan = build_pallet_plan(edited_df, mix_products=is_mix_mode)
                st.session_state.final_pallet_df = pallet_plan_to_df(init_plan)

            st.divider()
            st.subheader("🛠️ 3. 최종 검수 및 팔레트 상세 수정 (자유 수정 가능)")
            st.markdown(
                """
                - **팔레트 번호 / 수량 / 품목명 / 발주번호 / 납품센터 / 입고예정일**을 테이블에서 직접 더블클릭하여 수정할 수 있습니다.
                - **품목 추가 (합포장)**: 표 맨 아래의 `+` 행 추가 버튼을 누르고 **기존 팔레트 번호**를 동일하게 입력하면 해당 팔레트에 품목이 추가됩니다.
                - **신규 팔레트 추가**: 새로운 팔레트 번호(예: `5-5`)를 입력하여 새 팔레트를 생성할 수 있습니다.
                - **삭제**: 행 왼쪽 체크박스를 선택한 후 상단의 휴지통 버튼이나 `Delete` 키를 누르면 삭제됩니다.
                """
            )

            # 3단계: 사용자가 팔레트 번호, 품목, 수량 등을 직접 수정할 수 있는 data_editor
            edited_pallet_df = st.data_editor(
                st.session_state.final_pallet_df,
                use_container_width=True,
                num_rows="dynamic",
                key="editor_final_pallets",
                column_config={
                    "팔레트번호": st.column_config.TextColumn("팔레트번호", help="동일한 팔레트번호를 가진 품목들은 한 팔레트에 합포장됩니다.", required=True),
                    "입고예정일": st.column_config.TextColumn("입고예정일", required=True),
                    "납품센터": st.column_config.TextColumn("납품센터", required=True),
                    "발주번호": st.column_config.TextColumn("발주번호"),
                    "SKU": st.column_config.TextColumn("SKU"),
                    "상품명": st.column_config.TextColumn("상품명"),
                    "수량": st.column_config.NumberColumn("수량(BOX)", min_value=1, step=1, required=True),
                }
            )

            # 수정된 내용으로 최종 팔레트 계획 복원
            final_pallet_plan = df_to_pallet_plan(edited_pallet_df)

            total_plts = len(final_pallet_plan)
            total_boxes = sum(sum(it["qty"] for it in p["items"]) for p in final_pallet_plan)
            total_slides = total_plts * 2

            m1, m2, m3 = st.columns(3)
            m1.metric("총 팔레트 수", f"{total_plts} 개")
            m2.metric("총 박스 수량", f"{total_boxes:,} BOX")
            m3.metric("생성 슬라이드 수", f"{total_slides} 장 (제출/보관용 각 1장)")

            if total_plts == 0:
                st.warning("⚠️ 팔레트에 배정된 상품 내역이 없습니다. 표에 데이터를 입력해 주세요.")
            else:
                if st.button(f"🚀 최종 PPT 생성하기 (총 {total_plts}팔레트 / {total_slides}장)", type="primary"):
                    try:
                        ppt_bytes = _build_pptx(TEMPLATE_PATH, final_pallet_plan)
                        st.download_button(
                            label=f"📥 최종 PPT 다운로드 (밀크런_{total_plts}팔레트_{total_slides}장.pptx)",
                            data=ppt_bytes,
                            file_name=f"밀크런_{total_plts}팔레트_{total_slides}장.pptx",
                            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                        )
                        st.success(f"✅ 총 {total_plts}개 팔레트({total_slides}슬라이드)의 PPT 생성이 완료되었습니다!")
                    except Exception as e:
                        st.error(f"작업 중 오류 발생: {e}")

if check_password():
    show_milkrun_ppt()