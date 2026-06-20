# welearn-text-extractor

A Kimi Code skill for extracting specified paragraphs from the **Reading Task > Text A** section of [WE Learn](https://welearn.sflep.com/) courseware (Shanghai Foreign Language Education Press) and generating formatted Word documents.

## Features

- Extract specific paragraph ranges from any unit's Text A.
- Output English-only or English-Chinese bilingual `.docx` files.
- Works with the online courseware iframe HTML.

## Installation

### As a Kimi Code skill

Copy or symlink this folder into your Kimi skills directory, for example:

```powershell
# User-level skill
Copy-Item -Recurse .\welearn-text-extractor $env:USERPROFILE\.kimi\skills\welearn-text-extractor

# Project-level skill
Copy-Item -Recurse .\welearn-text-extractor .\.kimi\skills\welearn-text-extractor
```

### Python dependencies

```bash
pip install beautifulsoup4 python-docx lxml
```

## Usage

1. Open the WE Learn study page for the unit you need, e.g.  
   `https://welearn.sflep.com/student/StudyCourse.aspx?cid=2426&classid=756174&sco=4-1-3`

2. Save the Text A iframe HTML. The iframe URL usually looks like:  
   `https://centercourseware.sflep.com/New%20Advanced%20College%20English-Integrated%20Course%204/unit_01/main3.html?4-1-3`

3. Run the desired script:

   ```powershell
   cd welearn-text-extractor\scripts
   python extract_text_bilingual.py
   ```

4. Find the generated DOCX in the current working directory.

## Customizing paragraph ranges

Edit `UNIT_RANGES` and `ARTICLE_INFO` in the script to match the units and paragraphs you want.

## License

[MIT](LICENSE)

## Contributors

- Kimi Code
