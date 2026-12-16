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
    po_list_str = ", ".join(sorted(set(str(it["po_num"]) for it in items)))
    pallet_total_qty = sum(int(it["qty"]) for it in items)

    for shape in slide.shapes:
        if shape.has_text_frame:
            tf = shape.text_frame
            txt = shape.text
            if "박스수량" in txt or "BOX" in txt:
                set_bold_text(tf, f"{pallet_info['no']} / 총 박스수량  ({pallet_total_qty} BOX)", True)
            elif "입고예정일자" in txt or "납품센터명" in txt:
                set_bold_text(tf, f"입고예정일자 ({int(month)}월 {int(day)}일) / 납품센터명 ({fc_name} 센터)", True)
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
                    table.cell(row_idx, 5).text = f"-\n/{year}.{int(month)}.{int(day)}"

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
        group_pallets = []  # 각 원소는 {"items": [...], "fill_ratio": float}

        if not mix_products:
            # [방식 1] SKU별 단독 적재
            for _, row in group.iterrows():
                qty_total = int(row["확정수량"])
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
            # 1) 만차(Full Pallet) 물량은 단독 팔레트로 먼저 배정하고, 잔여 박스만 별도 수집
            remainders = []
            for _, row in group.iterrows():
                qty_total = int(row["확정수량"])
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

            # 2) 잔여 물량을 점유율(ratio) 큰 순서대로 정렬해 빈 공간(<= 1.0)에 합적 (First-Fit Decreasing)
            remainders.sort(key=lambda x: x["ratio"], reverse=True)
            mixed_bins = []  # [{"items": [...], "fill_ratio": float}]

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

def _build_pptx(tpl_file_path: str, pallet_plan: list[dict]) -> bytes:
    """수립된 팔레트 계획(단독 또는 합포장)을 바탕으로 PPT 생성"""
    prs = Presentation(tpl_file_path)

    # 템플릿 외 기존 슬라이드 정리
    slide_ids = [s.slide_id for s in prs.slides]
    for s_id in slide_ids[1:]:
        idx = prs.slides._sldIdLst.index(next(s for s in prs.slides._sldIdLst if s.id == s_id))
        del prs.slides._sldIdLst[idx]

    for plt_info in pallet_plan:
        y, m, d = plt_info["date"].split("-")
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
                st.session_state.extracted_data = _extract_pdf_data(pdf_files)
            st.rerun()

        if st.session_state.extracted_data:
            st.subheader("📊 1. 발주 데이터 통합 편집 (수정 가능)")
            st.caption("입고예정일(date)과 센터가 동일하면 발주번호가 달라도 같은 센터 물량으로 자동 묶입니다.")
            edited_df = st.data_editor(pd.DataFrame(st.session_state.extracted_data), use_container_width=True)

            st.divider()
            st.subheader("📦 2. 팔레트 적재 방식 선택 및 미리보기")

            packing_mode = st.radio(
                "팔레트 내 상품 구성 방식",
                options=[
                    "한 팔레트에 상품 합포장 (잔여 수량 자동 합치기)",
                    "상품(SKU)별 팔레트 분리 적재"
                ],
                index=0,
                horizontal=True,
                help="합포장 선택 시 동일 센터·입고예정일 내에서 1팔레트 미만 잔여 박스들을 적재율 100% 한도 내로 한 팔레트에 묶습니다."
            )
            is_mix_mode = packing_mode.startswith("한 팔레트에 상품 합포장")

            # 선택한 옵션에 따른 팔레트 계획 실시간 계산 및 미리보기 표시
            pallet_plan = build_pallet_plan(edited_df, mix_products=is_mix_mode)

            preview_rows = []
            for p in pallet_plan:
                po_summary = ", ".join(sorted(set(it["po_num"] for it in p["items"])))
                item_summary = " / ".join([f"{it['name']}({it['qty']}박스)" for it in p["items"]])
                total_boxes = sum(it["qty"] for it in p["items"])
                preview_rows.append({
                    "입고예정일": p["date"],
                    "입고센터": p["center"],
                    "팔레트 번호": p["no"],
                    "포함 발주번호": po_summary,
                    "적재 상품 내역": item_summary,
                    "총 박스수": total_boxes,
                    "적재율": f"{min(p['fill_ratio'] * 100, 100):.0f}%"
                })

            st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)

            total_slides = len(pallet_plan) * 2
            mode_tag = "합포장" if is_mix_mode else "SKU분리"

            if st.button(f"🚀 PPT 생성하기 (총 {len(pallet_plan)}팔레트 / {total_slides}장)"):
                try:
                    ppt_bytes = _build_pptx(TEMPLATE_PATH, pallet_plan)
                    st.download_button(
                        label=f"📥 최종 PPT 다운로드 (밀크런_{mode_tag}_{total_slides}장.pptx)",
                        data=ppt_bytes,
                        file_name=f"밀크런_{mode_tag}_{total_slides}장.pptx",
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                    )
                    st.success(f"✅ 총 {len(pallet_plan)}개 팔레트({total_slides}슬라이드) 구성으로 PPT 생성이 완료되었습니다!")
                except Exception as e:
                    st.error(f"작업 중 오류 발생: {e}")

if check_password():
    show_milkrun_ppt()
