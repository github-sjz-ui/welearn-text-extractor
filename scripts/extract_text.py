import os
import re
import json
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

TEMP = os.environ.get('TEMP', '/tmp')

def parse_texta_html(unit_num):
    """Parse the downloaded Text A HTML and return clean English paragraphs."""
    path = os.path.join(TEMP, f'unit{unit_num}_texta.html')
    with open(path, 'r', encoding='utf-8', errors='ignore') as f:
        html = f.read()
    soup = BeautifulSoup(html, 'html.parser')
    for tag in soup(['script', 'style']):
        tag.decompose()
    text = soup.get_text(separator='\n', strip=True)
    return text

def extract_paragraphs(text):
    """
    Extract English paragraphs indexed by number.
    Structure: a line with just a number, then English lines, then '译文', then Chinese, then '译文'.
    """
    lines = [ln.strip() for ln in text.splitlines()]
    paragraphs = {}
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i]
        # Paragraph number: standalone digits, possibly after an empty line
        if re.fullmatch(r'\d+', line):
            para_num = int(line)
            i += 1
            eng_lines = []
            while i < n and lines[i] != '译文':
                if lines[i]:
                    eng_lines.append(lines[i])
                i += 1
            # skip Chinese translation block
            if i < n and lines[i] == '译文':
                i += 1
                while i < n and lines[i] != '译文':
                    i += 1
                if i < n and lines[i] == '译文':
                    i += 1
            paragraphs[para_num] = ' '.join(eng_lines)
        else:
            i += 1
    return paragraphs

def get_title(text):
    """Get unit title and article title from the text."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    unit_title = ''
    article_title = ''
    author = ''
    for idx, line in enumerate(lines[:30]):
        if line.startswith('Unit '):
            unit_title = line
        if idx > 0 and not article_title and line and not line.startswith('Unit') and not line.startswith('Reading') and not line.startswith('字号') and not line.startswith('显示') and not line.startswith('划字') and not line.startswith('语速') and not line.startswith('生词') and not line.startswith('返回') and not line.startswith('Loading'):
            # article title usually appears after the intro sentence
            if len(line) > 5 and not line.endswith('...'):
                pass
    # Try a simpler approach: first few non-meta lines
    return unit_title

UNIT_RANGES = {
    1: [(12, 14), (24, 27)],
    2: [(2, 9)],
    4: [(3, 9)],
    6: [(22, 25), (31, 33)],
}

UNIT_URLS = {
    1: 'https://welearn.sflep.com/student/StudyCourse.aspx?cid=2426&classid=756174&sco=4-1-3',
    2: 'https://welearn.sflep.com/student/StudyCourse.aspx?cid=2426&classid=756174&sco=4-2-3',
    4: 'https://welearn.sflep.com/student/StudyCourse.aspx?cid=2426&classid=756174&sco=4-4-3',
    6: 'https://welearn.sflep.com/student/StudyCourse.aspx?cid=2426&classid=756174&sco=4-6-3',
}

ARTICLE_INFO = {
    1: {
        'unit_title': 'Unit 1 Unforgettable Teachers',
        'article_title': 'Take This Fish and Look at It',
        'author': 'Samuel Scudder'
    },
    2: {
        'unit_title': 'Unit 2 The Pace of Life',
        'article_title': 'Why Life in the Fast Lane Fails to Fulfill Us',
        'author': 'Jay Walljasper'
    },
    4: {
        'unit_title': 'Unit 4 Our Environment',
        'article_title': 'A Vision for Agriculture',
        'author': 'Randall D. Jackson'
    },
    6: {
        'unit_title': 'Unit 6 Nature and Man',
        'article_title': 'A Wilderness Experience',
        'author': 'Sally Carrighar'
    },
}

def main():
    doc = Document()
    # Title
    title = doc.add_heading('全新版大学高阶英语综合教程 4', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle = doc.add_paragraph('Reading Task > Text A 段落整理')
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.runs[0].font.size = Pt(14)
    doc.add_paragraph()

    for unit_num in sorted(UNIT_RANGES.keys()):
        text = parse_texta_html(unit_num)
        paras = extract_paragraphs(text)
        info = ARTICLE_INFO[unit_num]

        # Unit heading
        doc.add_heading(info['unit_title'], level=1)
        p = doc.add_paragraph()
        p.add_run(f"Article: {info['article_title']}").bold = True
        p.add_run(f"\nAuthor: {info['author']}")
        p.add_run(f"\nSource: {UNIT_URLS[unit_num]}")
        p.runs[0].font.size = Pt(11)

        for start, end in UNIT_RANGES[unit_num]:
            doc.add_heading(f'Paragraphs {start}–{end}', level=2)
            for num in range(start, end + 1):
                if num in paras:
                    p = doc.add_paragraph()
                    p.add_run(f'{num}. ').bold = True
                    p.add_run(paras[num])
                    p.paragraph_format.first_line_indent = Inches(0.3)
                    p.paragraph_format.space_after = Pt(10)
                else:
                    doc.add_paragraph(f'[Paragraph {num} not found]')
        doc.add_page_break()

    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Extracted_Text_A_Paragraphs.docx')
    doc.save(output_path)
    print(f'Saved Word document to: {output_path}')

if __name__ == '__main__':
    main()
