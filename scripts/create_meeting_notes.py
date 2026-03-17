#!/usr/bin/env python3
"""
회의록 .docx 파일 생성 스크립트
"""

import argparse
import sys
from datetime import datetime
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def set_cell_background(cell, color_hex):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color_hex)
    shd.set(qn('w:val'), 'clear')
    tcPr.append(shd)


def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    p.runs[0].font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
    return p


def add_section_title(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(f'■ {text}')
    run.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    return p


def add_subsection(doc, text):
    p = doc.add_paragraph()
    run = p.add_run(f'[{text}]')
    run.bold = True
    run.font.size = Pt(11)
    run.font.color.rgb = RGBColor(0x26, 0x4F, 0x78)
    p.paragraph_format.space_before = Pt(6)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style='List Bullet')
    p.add_run(text)
    p.paragraph_format.space_after = Pt(2)
    return p


def add_action_table(doc, actions):
    """액션 아이템 테이블 생성. actions: list of (담당자, 내용, 기한)"""
    table = doc.add_table(rows=1 + len(actions), cols=3)
    table.style = 'Table Grid'

    # 헤더
    headers = ['담당자', '내용', '기한']
    header_row = table.rows[0]
    for i, h in enumerate(headers):
        cell = header_row.cells[i]
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        set_cell_background(cell, '1F497D')

    # 데이터 행
    for row_idx, action in enumerate(actions):
        row = table.rows[row_idx + 1]
        parts = action.split('/')
        for col_idx in range(3):
            val = parts[col_idx].strip() if col_idx < len(parts) else '미정'
            row.cells[col_idx].text = val
            if row_idx % 2 == 1:
                set_cell_background(row.cells[col_idx], 'EBF3FB')

    return table


def create_meeting_notes(args):
    doc = Document()

    # 페이지 여백 설정
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1.2)
    section.right_margin = Inches(1.2)

    # 제목
    title = doc.add_heading('회의록', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

    doc.add_paragraph()

    # 기본 정보
    info_table = doc.add_table(rows=2, cols=2)
    info_table.style = 'Table Grid'

    info_data = [
        ('회의 일시', args.date or datetime.now().strftime('%Y년 %m월 %d일')),
        ('참석자', args.attendees or '미확인'),
    ]
    for i, (label, value) in enumerate(info_data):
        row = info_table.rows[i]
        row.cells[0].text = label
        row.cells[0].paragraphs[0].runs[0].bold = True
        set_cell_background(row.cells[0], 'D6E4F0')
        row.cells[1].text = value

    doc.add_paragraph()

    # 안건
    agendas = [a.strip() for a in args.agenda.split('|')] if args.agenda else []
    if agendas:
        add_section_title(doc, '안건')
        for i, a in enumerate(agendas, 1):
            add_bullet(doc, f'{i}. {a}')

    doc.add_paragraph()

    # 논의 내용
    discussions = [d.strip() for d in args.discussion.split('|')] if args.discussion else []
    if discussions:
        add_section_title(doc, '논의 내용')
        for i, disc in enumerate(discussions):
            agenda_label = agendas[i] if i < len(agendas) else f'안건 {i+1}'
            add_subsection(doc, agenda_label)
            for line in disc.split(';'):
                line = line.strip()
                if line:
                    add_bullet(doc, line)

    doc.add_paragraph()

    # 결정 사항
    decisions = [d.strip() for d in args.decisions.split('|')] if args.decisions else []
    if decisions:
        add_section_title(doc, '결정 사항')
        for i, d in enumerate(decisions, 1):
            add_bullet(doc, f'{i}. {d}')

    doc.add_paragraph()

    # 액션 아이템
    actions = [a.strip() for a in args.actions.split('|')] if args.actions else []
    if actions:
        add_section_title(doc, '액션 아이템')
        add_action_table(doc, actions)

    # 저장
    output_path = args.output or f'회의록_{datetime.now().strftime("%Y%m%d")}.docx'
    doc.save(output_path)
    print(f'회의록이 저장되었습니다: {output_path}')
    return output_path


def main():
    parser = argparse.ArgumentParser(description='회의록 docx 파일 생성')
    parser.add_argument('--input', help='입력 txt 파일 경로 (참고용)')
    parser.add_argument('--output', help='출력 docx 파일 경로')
    parser.add_argument('--title', default='회의록', help='회의 제목')
    parser.add_argument('--date', help='회의 일시')
    parser.add_argument('--attendees', help='참석자 (쉼표 구분)')
    parser.add_argument('--agenda', help='안건 (| 구분)')
    parser.add_argument('--discussion', help='논의내용 (안건별 | 구분, 항목은 ; 구분)')
    parser.add_argument('--decisions', help='결정사항 (| 구분)')
    parser.add_argument('--actions', help='액션아이템 (| 구분, 각 항목은 담당자/내용/기한)')

    args = parser.parse_args()
    create_meeting_notes(args)


if __name__ == '__main__':
    main()
