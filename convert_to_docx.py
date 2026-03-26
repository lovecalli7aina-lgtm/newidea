# -*- coding: utf-8 -*-
"""
SK하이닉스 반도체 직무 가이드 MD → DOCX 변환 스크립트
python-docx를 사용하여 서식이 적용된 워드 문서를 생성합니다.
"""

import re
from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

# ─── 스타일 상수 ───
COLOR_PRIMARY = RGBColor(0x1A, 0x56, 0xDB)    # 파란색 (제목)
COLOR_SECONDARY = RGBColor(0x2D, 0x3A, 0x4A)  # 짙은 회색 (부제목)
COLOR_ACCENT = RGBColor(0xE7, 0x4C, 0x3C)     # 빨간색 (강조)
COLOR_TEXT = RGBColor(0x33, 0x33, 0x33)        # 본문 텍스트
COLOR_TABLE_HEADER = "1A56DB"                   # 테이블 헤더 배경
COLOR_TABLE_ALT = "F0F4FA"                      # 테이블 줄무늬
FONT_NAME = "맑은 고딕"


def set_cell_shading(cell, color_hex):
    """테이블 셀 배경색 설정"""
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def add_styled_table(doc, headers, rows):
    """스타일이 적용된 테이블 추가"""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = 'Table Grid'

    # 헤더 행
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(header)
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.name = FONT_NAME
        run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
        set_cell_shading(cell, COLOR_TABLE_HEADER)

    # 데이터 행
    for r_idx, row_data in enumerate(rows):
        for c_idx, cell_text in enumerate(row_data):
            cell = table.rows[r_idx + 1].cells[c_idx]
            cell.text = ""
            p = cell.paragraphs[0]
            run = p.add_run(cell_text)
            run.font.size = Pt(9)
            run.font.name = FONT_NAME
            run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
            # 첫 번째 열 볼드
            if c_idx == 0:
                run.bold = True
            # 짝수 행 배경
            if r_idx % 2 == 1:
                set_cell_shading(cell, COLOR_TABLE_ALT)

    # 테이블 너비 자동 조정
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_before = Pt(2)
                paragraph.paragraph_format.space_after = Pt(2)

    return table


def add_heading(doc, text, level=1):
    """스타일 적용된 제목 추가"""
    heading = doc.add_heading(level=level)
    run = heading.add_run(text)
    run.font.name = FONT_NAME
    run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    if level == 0:
        run.font.size = Pt(24)
        run.font.color.rgb = COLOR_PRIMARY
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif level == 1:
        run.font.size = Pt(18)
        run.font.color.rgb = COLOR_PRIMARY
    elif level == 2:
        run.font.size = Pt(14)
        run.font.color.rgb = COLOR_SECONDARY
    elif level == 3:
        run.font.size = Pt(12)
        run.font.color.rgb = COLOR_SECONDARY
    return heading


def add_paragraph(doc, text, bold=False, italic=False, font_size=10, color=None, alignment=None):
    """스타일 적용된 본문 추가"""
    p = doc.add_paragraph()
    if alignment:
        p.alignment = alignment
    run = p.add_run(text)
    run.font.name = FONT_NAME
    run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    run.font.size = Pt(font_size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color
    return p


def add_bullet(doc, text, level=0):
    """불릿 포인트 추가"""
    p = doc.add_paragraph(style='List Bullet')
    p.clear()
    # 들여쓰기 레벨 적용
    if level > 0:
        p.paragraph_format.left_indent = Cm(1.27 * level)
    
    # 볼드 텍스트 처리 (**text**)
    parts = re.split(r'\*\*(.*?)\*\*', text)
    for i, part in enumerate(parts):
        run = p.add_run(part)
        run.font.name = FONT_NAME
        run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
        run.font.size = Pt(10)
        if i % 2 == 1:  # 볼드 부분
            run.bold = True
    return p


def add_quote_box(doc, text):
    """인용 박스 스타일 (들여쓰기 + 이탤릭)"""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1)
    p.paragraph_format.right_indent = Cm(1)

    # 볼드 처리
    parts = re.split(r'\*\*(.*?)\*\*', text)
    for i, part in enumerate(parts):
        run = p.add_run(part)
        run.font.name = FONT_NAME
        run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
        run.font.size = Pt(10)
        run.italic = True
        run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
        if i % 2 == 1:
            run.bold = True
    return p


def build_document():
    """메인 문서 생성"""
    doc = Document()

    # ─── 기본 스타일 설정 ───
    style = doc.styles['Normal']
    style.font.name = FONT_NAME
    style.font.size = Pt(10)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)

    # ─── 페이지 여백 설정 ───
    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    # ════════════════════════════════════════
    # 표지
    # ════════════════════════════════════════
    doc.add_paragraph()  # 여백
    doc.add_paragraph()
    doc.add_paragraph()

    add_heading(doc, "SK하이닉스", level=0)
    add_heading(doc, "반도체 전공 직무 가이드", level=0)
    doc.add_paragraph()
    add_paragraph(doc, "반도체 전공자를 위한 SK하이닉스 주요 직무 안내",
                  font_size=12, color=COLOR_SECONDARY,
                  alignment=WD_ALIGN_PARAGRAPH.CENTER)
    add_paragraph(doc, "2026년 3월 26일 작성",
                  font_size=10, color=RGBColor(0x99, 0x99, 0x99),
                  alignment=WD_ALIGN_PARAGRAPH.CENTER)

    doc.add_page_break()

    # ════════════════════════════════════════
    # 목차
    # ════════════════════════════════════════
    add_heading(doc, "📌 목차", level=1)
    toc_items = [
        "1. 회사 개요",
        "2. 주요 직무 소개",
        "   2-1. 회로설계 (Circuit Design)",
        "   2-2. 소자 (Device)",
        "   2-3. R&D 공정 (Process)",
        "   2-4. 패키지 개발 (Package Development)",
        "   2-5. 테스트/품질 (Test & Quality)",
        "   2-6. 양산기술 (Manufacturing)",
        "3. 직무별 비교 요약",
        "4. 연봉 및 처우",
        "5. 채용 프로세스",
        "6. 산업 전망",
        "7. 준비 전략",
    ]
    for item in toc_items:
        add_paragraph(doc, item, font_size=11)

    doc.add_page_break()

    # ════════════════════════════════════════
    # 1. 회사 개요
    # ════════════════════════════════════════
    add_heading(doc, "1. 회사 개요", level=1)
    add_paragraph(doc,
        "SK하이닉스는 세계 2위 메모리 반도체 기업으로, DRAM과 NAND Flash 메모리를 주력으로 생산합니다. "
        "특히 HBM(고대역폭 메모리) 시장에서 글로벌 1위를 차지하며, AI 시대의 핵심 반도체 기업으로 자리매김하고 있습니다.")

    add_styled_table(doc,
        ["항목", "내용"],
        [
            ["본사", "경기도 이천"],
            ["주요 사업장", "이천, 청주"],
            ["주요 제품", "DRAM, NAND Flash, HBM, CIS"],
            ["직원 수", "약 3만명+"],
            ["2025 평균 연봉", "약 1억 8,500만원 (성과급 포함)"],
        ])

    doc.add_page_break()

    # ════════════════════════════════════════
    # 2. 주요 직무 소개
    # ════════════════════════════════════════
    add_heading(doc, "2. 주요 직무 소개", level=1)

    # ── 2-1. 회로설계 ──
    add_heading(doc, "2-1. 회로설계 (Circuit Design)", level=2)
    add_quote_box(doc, "💡 한 줄 요약: 메모리 반도체 칩 내부의 회로를 설계하고 검증하는 직무")

    add_heading(doc, "주요 업무", level=3)
    for item in [
        "시장/고객 요구에 맞는 메모리 반도체 제품 **회로 설계**",
        "선행 회로 연구 및 양산 제품 설계",
        "**On/Off-Chip 설계** 및 분석",
        "불량 분석, 품질 개선, 수율 향상",
        "시뮬레이션 및 Silicon Validation",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "세부 분야", level=3)
    add_styled_table(doc,
        ["세부 직무", "설명"],
        [
            ["아날로그 설계", "PLL, ADC/DAC, 전압 레귤레이터 등 아날로그/혼합 신호 회로 설계"],
            ["디지털 설계", "RTL 설계, 디지털 로직 구현, Verilog/VHDL 코딩"],
            ["배치설계 (Layout)", "설계된 회로를 물리적 레이아웃으로 구현"],
            ["회로검증 (Verification)", "설계 검증, 시뮬레이션, 기능 검증 (UVM, SystemVerilog)"],
        ])

    add_heading(doc, "관련 전공", level=3)
    add_paragraph(doc, "전자공학, 전기공학, 전파공학, 반도체공학, 정보통신, 컴퓨터공학, 물리학")

    add_heading(doc, "필요 역량", level=3)
    for item in [
        "반도체 회로 설계 이론 (CMOS 회로, 전자기학)",
        "**HDL (Verilog, VHDL)** 활용 능력",
        "SPICE 시뮬레이션 경험",
        "C/C++, Python 프로그래밍",
        "MATLAB 활용 능력",
        "영어 커뮤니케이션 능력",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "추천 대상", level=3)
    for item in [
        "회로 이론과 설계를 좋아하는 분",
        "논리적 사고와 디테일에 강한 분",
        "시뮬레이션/코딩에 흥미가 있는 분",
    ]:
        add_bullet(doc, item)

    doc.add_page_break()

    # ── 2-2. 소자 ──
    add_heading(doc, "2-2. 소자 (Device)", level=2)
    add_quote_box(doc, "💡 한 줄 요약: 반도체 소자 기술 개발 및 설계-공정 간 가교 역할을 하는 직무")

    add_heading(doc, "주요 업무", level=3)
    for item in [
        "**Cell/Peri Scheme** 결정 및 요소기술 도출",
        "차세대 핵심 요소 기술 개발",
        "**Device Scaling** 한계 극복 연구",
        "불량 원인 분석 및 개선",
        "Tech Platform 구축 및 관리",
        "메모리 셀/주변 회로의 전기적 특성 최적화",
    ]:
        add_bullet(doc, item)

    add_quote_box(doc, "📌 소자 직무는 설계와 공정을 잇는 가교 역할을 하며, 문제 발생 시 다양한 직무와 협력합니다.")

    add_heading(doc, "관련 전공", level=3)
    add_paragraph(doc, "전자공학, 전기공학, 화공, 화학, 재료공학, 물리학, 반도체공학")

    add_heading(doc, "필요 역량", level=3)
    for item in [
        "반도체 소자 물리 심층 이해",
        "**TCAD, SPICE** 시뮬레이션 경험",
        "소자 모델링 능력",
        "Python, C++ 데이터 분석",
        "불량 분석 및 신뢰성 테스트 역량",
        "공정-소자 간 상호작용 이해",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "추천 대상", level=3)
    for item in [
        "반도체 물리에 깊은 관심이 있는 분",
        "문제 해결 능력이 뛰어난 분",
        "여러 부서와 소통하며 일하는 것을 좋아하는 분",
    ]:
        add_bullet(doc, item)

    doc.add_page_break()

    # ── 2-3. R&D 공정 ──
    add_heading(doc, "2-3. R&D 공정 (Process)", level=2)
    add_quote_box(doc, "💡 한 줄 요약: 웨이퍼 위에 회로를 구현하기 위한 반도체 제조 공정을 연구/개발하는 직무")

    add_heading(doc, "주요 업무", level=3)
    for item in [
        "신규 공정 및 차세대 장비 연구/개발",
        "원가 절감 및 공정 최적화",
        "양산 제품의 최고 품질 구현",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "세부 공정 분야", level=3)
    add_styled_table(doc,
        ["공정", "설명"],
        [
            ["Photo (노광)", "DUV, EUV 등 리소그래피 공정"],
            ["Etch (식각)", "패턴 형성을 위한 식각 공정"],
            ["Diffusion (확산)", "이온주입, 열처리 등"],
            ["Thin Film (박막)", "CVD, PVD 등 박막 증착 공정"],
            ["CMP & Cleaning", "화학적 기계적 연마 및 세정"],
            ["Wafer Bonding", "웨이퍼 접합 기술 (3D 적층)"],
        ])

    add_heading(doc, "관련 전공", level=3)
    add_paragraph(doc, "전자공학, 전기공학, 재료공학, 신소재, 화학, 화공, 물리학, 기계공학, 고분자공학")

    add_heading(doc, "필요 역량", level=3)
    for item in [
        "반도체 공정 전반에 대한 이해",
        "재료공학/반도체 물리 지식",
        "데이터 분석 및 통계 활용 (**Minitab, JMP**)",
        "실험 설계(DOE) 경험",
        "협업 및 소통 능력",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "추천 대상", level=3)
    for item in [
        "실험과 분석을 즐기는 분",
        "화학/재료/물리 배경이 탄탄한 분",
        "꼼꼼하고 체계적인 성격의 분",
    ]:
        add_bullet(doc, item)

    doc.add_page_break()

    # ── 2-4. 패키지 개발 ──
    add_heading(doc, "2-4. 패키지 개발 (Package Development)", level=2)
    add_quote_box(doc, "💡 한 줄 요약: 웨이퍼 상의 칩을 완제품 형태로 만드는 후공정 기술을 개발하는 직무")

    add_heading(doc, "주요 업무", level=3)
    for item in [
        "칩의 물리적 보호, 열 방출, 전기적 연결 구조 구현",
        "제품 특성/고객 요구에 맞춘 재료 및 공정 조건 조정",
        "원가 및 기술 경쟁력 확보",
        "**HBM** 등 첨단 패키징 기술 개발 (TSV, 3D 적층)",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "관련 전공", level=3)
    add_paragraph(doc, "재료공학, 화학공학, 전자공학, 기계공학, 물리학")

    add_heading(doc, "필요 역량", level=3)
    for item in [
        "반도체 후공정 전반 이해",
        "소재 특성 분석 능력",
        "열/전기/기계적 시뮬레이션 경험",
        "불량 분석 및 문제 해결 능력",
    ]:
        add_bullet(doc, item)

    add_quote_box(doc, "⚡ 트렌드: 반도체 미세화 한계로 인해 후공정(패키징) 기술의 중요성이 급격히 증가하고 있으며, HBM이 그 핵심입니다.")

    doc.add_page_break()

    # ── 2-5. 테스트/품질 ──
    add_heading(doc, "2-5. 테스트/품질 (Test & Quality)", level=2)
    add_quote_box(doc, "💡 한 줄 요약: 완성된 반도체 제품이 설계대로 작동하는지 검증하고 품질을 보증하는 직무")

    add_heading(doc, "주요 업무", level=3)
    for item in [
        "패키징된 반도체의 **기능/성능 검증**",
        "테스트 데이터 분석 → 오류 식별 및 개선 방향 도출",
        "**수율 향상** 및 공정 효율화를 위한 정보 제공",
        "최종 제품 출하 기준 설정 및 품질 보증",
        "고객 불량 대응 및 재발 방지",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "관련 전공", level=3)
    add_paragraph(doc, "전자공학, 전기공학, 컴퓨터공학, 물리학")

    add_heading(doc, "필요 역량", level=3)
    for item in [
        "반도체 제조 전 과정에 대한 이해",
        "데이터 분석 능력 (빅데이터 활용)",
        "테스트 장비 운영 경험",
        "문제 해결 능력 및 팀워크",
    ]:
        add_bullet(doc, item)

    # ── 2-6. 양산기술 ──
    add_heading(doc, "2-6. 양산기술 (Manufacturing)", level=2)
    add_quote_box(doc, "💡 한 줄 요약: 개발된 기술을 대량 생산 라인에 적용하여 제품을 양산하는 직무")

    add_heading(doc, "주요 업무", level=3)
    for item in [
        "양산 라인의 공정 관리 및 최적화",
        "수율/품질 향상을 위한 개선 활동",
        "신규 제품의 양산 전환 (R&D → Fab 이관)",
        "공정 이상 원인 분석 및 대응",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "관련 전공", level=3)
    add_paragraph(doc, "전자공학, 재료공학, 화학공학, 기계공학")

    add_heading(doc, "필요 역량", level=3)
    for item in [
        "반도체 공정 지식",
        "통계적 공정 관리 (SPC)",
        "문제 해결 및 개선 역량",
        "교대근무 적응 가능 여부",
    ]:
        add_bullet(doc, item)

    doc.add_page_break()

    # ════════════════════════════════════════
    # 3. 직무별 비교 요약
    # ════════════════════════════════════════
    add_heading(doc, "3. 직무별 비교 요약", level=1)

    add_styled_table(doc,
        ["항목", "회로설계", "소자", "R&D 공정", "패키지", "테스트/품질", "양산기술"],
        [
            ["핵심 키워드", "회로 구현", "기술 가교", "공정 개발", "후공정", "품질 보증", "대량 생산"],
            ["업무 성격", "설계/시뮬", "분석/협업", "실험/개발", "소재/공정", "검증/분석", "관리/최적화"],
            ["연구 vs 양산", "R&D", "R&D", "R&D", "R&D", "R&D+양산", "양산"],
            ["학위 권장", "석사+", "석사+", "석사+", "석사+", "학사+", "학사+"],
            ["코딩 비중", "★★★★☆", "★★★☆☆", "★★☆☆☆", "★★☆☆☆", "★★★☆☆", "★☆☆☆☆"],
            ["실험 비중", "★☆☆☆☆", "★★★☆☆", "★★★★★", "★★★★☆", "★★★☆☆", "★★★★☆"],
        ])

    doc.add_page_break()

    # ════════════════════════════════════════
    # 4. 연봉 및 처우
    # ════════════════════════════════════════
    add_heading(doc, "4. 연봉 및 처우", level=1)

    add_heading(doc, "2025년 기준 연봉 정보", level=2)
    add_styled_table(doc,
        ["항목", "내용"],
        [
            ["평균 연봉", "약 1억 8,500만원 (성과급 포함)"],
            ["신입 초봉 (학사)", "약 5,500~6,000만원"],
            ["신입 초봉 (석사)", "약 6,500~7,000만원"],
            ["성과급", "반도체 호황 시 연봉의 50~100%+ 지급"],
        ])

    add_quote_box(doc, "⚠️ 연봉은 반도체 시황에 따라 성과급 변동이 큽니다. 2025년은 AI/HBM 호황으로 역대 최고 수준이었습니다.")

    add_heading(doc, "복리후생", level=2)
    for item in [
        "이천/청주 사택 제공",
        "통근 셔틀버스 운영",
        "학자금 지원, 의료비 지원",
        "자기 개발비 지원",
        "사내 교육 프로그램 (반도체 아카데미 등)",
    ]:
        add_bullet(doc, item)

    doc.add_page_break()

    # ════════════════════════════════════════
    # 5. 채용 프로세스
    # ════════════════════════════════════════
    add_heading(doc, "5. 채용 프로세스", level=1)

    add_heading(doc, "연간 채용 일정", level=2)
    add_styled_table(doc,
        ["시기", "채용 유형", "입사 시기"],
        [
            ["3월", "상반기 신입 채용 (Talent hy-way)", "7~8월"],
            ["6~10월", "월별 경력 채용", "수시"],
            ["9~10월", "하반기 신입 채용", "1~2월 (다음해)"],
        ])

    add_heading(doc, "전형 단계", level=2)
    add_paragraph(doc, "서류전형 → SKCT(역량검사) / 코딩테스트 → 면접(직무+인성) → 최종합격",
                  bold=True, font_size=11, color=COLOR_PRIMARY)

    for item in [
        "**서류**: 자기소개서 + 학력/경력 사항",
        "**SKCT**: SK종합역량검사 (일부 직무는 코딩테스트로 대체)",
        "**면접**: 직무 전공 면접 + 인성 면접 (2~3차)",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "지원 자격", level=2)
    for item in [
        "4년제 학사 이상 졸업(예정)자",
        "병역필 또는 면제자",
        "해외여행 결격 사유 없는 자",
    ]:
        add_bullet(doc, item)

    doc.add_page_break()

    # ════════════════════════════════════════
    # 6. 산업 전망
    # ════════════════════════════════════════
    add_heading(doc, "6. 산업 전망", level=1)

    add_heading(doc, "왜 SK하이닉스인가?", level=2)
    add_styled_table(doc,
        ["성장 동력", "설명"],
        [
            ["🤖 AI 인프라 확산", "AI 학습/추론에 필수적인 HBM 수요 폭증"],
            ["📈 HBM 시장 지배", "HBM 글로벌 시장 점유율 1위 유지"],
            ["🇺🇸 미국 상장 추진", "글로벌 자금 유치로 기술/생산 역량 확대"],
            ["💹 실적 호조", "2026~2027 영업이익 전망치 대폭 상향"],
        ])

    add_heading(doc, "주목할 기술 트렌드", level=2)
    for item in [
        "**HBM3E / HBM4**: 차세대 고대역폭 메모리",
        "**EUV 공정**: 극자외선 노광 기술 확대",
        "**3D NAND 300단+**: 적층 기술 고도화",
        "**Advanced Packaging**: TSV, 하이브리드 본딩",
        "**CXL 메모리**: 차세대 메모리 인터페이스",
    ]:
        add_bullet(doc, item)

    doc.add_page_break()

    # ════════════════════════════════════════
    # 7. 준비 전략
    # ════════════════════════════════════════
    add_heading(doc, "7. 준비 전략", level=1)

    add_heading(doc, "공통 준비사항", level=2)
    for idx, item in enumerate([
        "**전공 기초 탄탄히**: 반도체 공학, 전자회로, 반도체 물리 등 기본기 확보",
        "**프로그래밍 역량**: Python, C/C++ 기본 이상 (데이터 분석 활용)",
        "**영어 능력**: 논문 읽기, 기술 문서 이해 수준",
        "**최신 트렌드 파악**: HBM, AI 반도체, 첨단 공정 등 업계 동향 숙지",
        "**학부 연구/프로젝트 경험**: 관련 실험, 시뮬레이션 경험 축적",
    ], 1):
        add_bullet(doc, f"{idx}. {item}")

    add_heading(doc, "직무별 추가 준비", level=2)
    add_styled_table(doc,
        ["직무", "추가 준비 사항"],
        [
            ["회로설계", "Verilog/VHDL 학습, SPICE 시뮬레이션, 전자회로 심화, Digital/Analog 설계 프로젝트"],
            ["소자", "TCAD 시뮬레이션 경험, 소자 물리 심화, 반도체 특성 분석 실습"],
            ["R&D 공정", "클린룸 실습 경험, 공정 장비 이해, 박막/식각/노광 이론, DOE/통계 학습"],
            ["패키지", "소재 특성 분석, 열/전기 시뮬레이션, 3D 패키징 기술 이해"],
            ["테스트/품질", "데이터 분석/통계, 반도체 전공정/후공정 전반 이해, 테스트 방법론"],
        ])

    add_heading(doc, "추천 학습 자료", level=2)
    for item in [
        "**SK하이닉스 뉴스룸** (skhynix.co.kr) - 기술 트렌드 및 직무 소개",
        "**반도체 이야기 시리즈** (SK하이닉스 블로그)",
        "학회 논문: IEEE, IEDM, VLSI 등",
    ]:
        add_bullet(doc, item)

    # ════════════════════════════════════════
    # 마무리
    # ════════════════════════════════════════
    doc.add_paragraph()
    add_paragraph(doc, "─" * 50, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()

    add_heading(doc, "핵심 요약", level=2)
    add_quote_box(doc,
        "반도체 전공으로 SK하이닉스에 입사하려면, 회로설계·소자·공정 3대 핵심 직무를 중심으로 "
        "자신의 적성과 강점에 맞는 직무를 선택하는 것이 중요합니다.")

    for item in [
        "**이론/설계 성향** → 회로설계, 소자",
        "**실험/개발 성향** → R&D 공정, 패키지",
        "**분석/관리 성향** → 테스트/품질, 양산기술",
    ]:
        add_bullet(doc, item)

    doc.add_paragraph()
    add_paragraph(doc,
        "AI 시대에 HBM 기술을 선도하는 SK하이닉스는 반도체 전공자에게 "
        "최고의 커리어 기회를 제공하고 있습니다. 🚀",
        bold=True, font_size=11, color=COLOR_PRIMARY,
        alignment=WD_ALIGN_PARAGRAPH.CENTER)

    doc.add_paragraph()
    add_paragraph(doc,
        "본 가이드는 2025~2026년 공개 정보를 기반으로 작성되었으며, 실제 채용 조건은 변경될 수 있습니다.",
        font_size=8, italic=True, color=RGBColor(0x99, 0x99, 0x99),
        alignment=WD_ALIGN_PARAGRAPH.CENTER)

    return doc


if __name__ == "__main__":
    output_path = r"c:\서강대학교\s-core\1회차\SK하이닉스_반도체_직무_가이드.docx"
    doc = build_document()
    doc.save(output_path)
    print(f"✅ 워드 문서가 생성되었습니다: {output_path}")
