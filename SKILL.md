---
name: welearn-text-extractor
description: |
  Extract specified paragraphs from the Reading Task > Text A section of
  welearn.sflep.com (Shanghai Foreign Language Education Press online courseware)
  and generate formatted Word documents. Use when the user asks to pull textbook
  content from WE Learn / 全新版大学高阶英语 / sflep courseware, especially when
  paragraph ranges like "Unit X Paras. A-B" are given. Supports both English-only
  and English-Chinese bilingual output.
---

# welearn-text-extractor

Extract textbook paragraphs from WE Learn courseware and save them as Word documents.

## When to use

- The user provides a WE Learn course URL and asks for specific Text A paragraphs.
- The user wants an English-only or bilingual Word file of selected paragraphs.
- The target textbook is the Shanghai Foreign Language Education Press online
  courseware (`welearn.sflep.com` / `centercourseware.sflep.com`).

## Core workflow

1. **Locate the Text A iframe URL.**
   - Navigate to the WE Learn study page, e.g.
     `https://welearn.sflep.com/student/StudyCourse.aspx?cid=2426&classid=756174&sco=4-1-3`
   - The `sco` parameter encodes `book-unit-page`. For Text A the page is `3`
     (`4-1-3` = Book 4, Unit 1, Text A).
   - Read the iframe `src` from the page; it points to
     `https://centercourseware.sflep.com/<course>/unit_XX/main3.html?4-X-3`.

2. **Fetch the HTML.**
   - Download the iframe HTML with `curl` or fetch it through the browser.
   - Save it as `<TEMP>/unitX_texta.html`.

3. **Parse paragraphs.**
   - Use BeautifulSoup to strip scripts/styles and extract plain text.
   - Paragraphs are numbered standalone lines followed by English text, then the
     marker `译文`, then Chinese text, then `译文` again.
   - Build a dictionary `{paragraph_number: {"en": ..., "cn": ...}}`.

4. **Generate the DOCX.**
   - Use `python-docx`.
   - For each requested unit and paragraph range, add a heading and write the
     English paragraph plus its Chinese translation (if bilingual mode).

5. **Deliver the file path to the user.**

## Bundled scripts

- `scripts/extract_text.py` — English-only extraction.
- `scripts/extract_text_bilingual.py` — English + Chinese bilingual extraction.

Both scripts read HTML files from the system `TEMP` directory and write the
output DOCX to the current working directory.

## Required dependencies

Install before running the scripts:

```bash
pip install beautifulsoup4 python-docx lxml
```

## Typical usage

```powershell
curl.exe -s -L "https://centercourseware.sflep.com/New%20Advanced%20College%20English-Integrated%20Course%204/unit_01/main3.html?4-1-3" `
  -H "User-Agent: Mozilla/5.0" -o "$env:TEMP\unit1_texta.html"

cd E:\English
python scripts/extract_text_bilingual.py
```

The script produces `Extracted_Text_A_Paragraphs_Bilingual.docx` in the current
working directory.

## Customizing ranges

Edit the `UNIT_RANGES` and `ARTICLE_INFO` dictionaries near the top of each
script to match the requested units and paragraphs.

## Notes

- Always respect the user's login session when using WebBridge; do not attempt
  to bypass authentication.
- The Chinese translation is embedded in the downloaded HTML, so no extra
  browser interaction is needed after the HTML is saved.
- If the courseware layout changes, inspect a downloaded HTML file and update
  the paragraph splitter in `extract_paragraphs_bilingual()` accordingly.
