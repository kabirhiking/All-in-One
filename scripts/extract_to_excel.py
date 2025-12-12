import os
from typing import List, Tuple
import re

import pandas as pd
from docx import Document

# Config
DOCX_FILE = os.path.join(os.path.dirname(__file__), '..', 'All in One.docx')
OUTPUT_DIR = os.path.join(os.path.dirname(__file__), '..')

CHAPTERS_XLSX = os.path.join(OUTPUT_DIR, 'chapters_out.xlsx')
SECTIONS_XLSX = os.path.join(OUTPUT_DIR, 'sections_out.xlsx')
HADITHS_XLSX = os.path.join(OUTPUT_DIR, 'hadiths_out.xlsx')


def is_run_bold(run) -> bool:
    try:
        return bool(run.bold)
    except Exception:
        return False


def is_paragraph_bold(paragraph) -> bool:
    # Consider a paragraph bold if all non-empty runs are bold
    runs = [r for r in paragraph.runs if r.text.strip()]
    if not runs:
        return False
    return all(is_run_bold(r) for r in runs)


def extract_text_lines(doc: Document) -> List[Tuple[str, bool]]:
    lines = []
    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        lines.append((text, is_paragraph_bold(p)))
    return lines


def split_into_chapter_section_hadith(lines: List[Tuple[str, bool]]):
    chapters: List[str] = []
    sections: List[str] = []
    hadiths: List[str] = []

    current_chapter = None
    current_section = None
    # Hadith grouping: start a new hadith when a line begins with a hadith number
    # Examples: "[1]", "[২]", "(3)", "৩.", "1)" at the beginning
    hadith_buffer: List[str] = []

    def is_hadith_number_start(s: str) -> bool:
        s = s.strip()
        patterns = [
            r"^[\[\(]\s*\d+\s*[\]\)]",        # [1] or (1)
            r"^\d+\s*[\.|\)]",                   # 1.  or 1)
            r"^[\[\(]\s*[\u09E6-\u09EF]+\s*[\]\)]",  # [২] Bengali digits in [] or ()
            r"^[\u09E6-\u09EF]+\s*[\.|\)]",     # ২. or ২)
        ]
        return any(re.match(p, s) for p in patterns)

    for text, is_bold in lines:
        # Heuristic:
        # - Bold lines that look like chapter markers or start with known words are chapters
        # - Other bold lines are sections
        # - Non-bold lines are hadith/content (merge consecutive lines until next bold)
        normalized = text.replace('\u200c', '').strip()

        if is_bold:
            # Chapter detection: contains colon or starts with common chapter keywords
            if (':' in normalized) or any(
                normalized.startswith(prefix) for prefix in (
                    'অধ্যায়', 'অধ্যায়:', 'Chapter', 'CHAPTER', 'চ্যাপ্টার'
                )
            ):
                current_chapter = normalized
                chapters.append(normalized)
                # Reset section on new chapter
                current_section = None
            else:
                current_section = normalized
                sections.append(normalized)
            # Bold means heading break; finalize any buffered hadith
            if hadith_buffer:
                hadiths.append(" ".join(hadith_buffer))
                hadith_buffer = []
        else:
            # Non-bold: either starts a new hadith (numbered) or continues the current one
            if not normalized:
                continue
            if is_hadith_number_start(normalized):
                # flush previous
                if hadith_buffer:
                    hadiths.append(" ".join(hadith_buffer))
                    hadith_buffer = []
                hadith_buffer.append(normalized)
            else:
                # continue current hadith if any, otherwise start new
                if hadith_buffer:
                    hadith_buffer.append(normalized)
                else:
                    hadith_buffer.append(normalized)

    # flush remaining buffer at end
    if hadith_buffer:
        hadiths.append(" ".join(hadith_buffer))

    # Deduplicate while preserving order
    def unique(seq: List[str]) -> List[str]:
        seen = set()
        out = []
        for item in seq:
            if item not in seen:
                seen.add(item)
                out.append(item)
        return out

    return unique(chapters), unique(sections), hadiths


def write_to_excel(chapters: List[str], sections: List[str], hadiths: List[str]):
    global CHAPTERS_XLSX, SECTIONS_XLSX, HADITHS_XLSX
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    chapters_df = pd.DataFrame({
        'id': list(range(1, len(chapters) + 1)),
        'chapter': chapters,
    })
    sections_df = pd.DataFrame({
        'id': list(range(1, len(sections) + 1)),
        'section': sections,
    })
    # Ensure each hadith is a single non-empty cell
    clean_hadiths = [" ".join(h.split()) for h in hadiths if h and h.strip()]
    hadiths_df = pd.DataFrame({
        'id': list(range(1, len(clean_hadiths) + 1)),
        'hadith': clean_hadiths,
    })

    def safe_write(df: pd.DataFrame, path: str) -> str:
        try:
            df.to_excel(path, index=False)
            return path
        except PermissionError:
            base, ext = os.path.splitext(path)
            alt = f"{base}_alt{ext}"
            df.to_excel(alt, index=False)
            return alt

    chapters_path = safe_write(chapters_df, CHAPTERS_XLSX)
    sections_path = safe_write(sections_df, SECTIONS_XLSX)
    hadiths_path = safe_write(hadiths_df, HADITHS_XLSX)

    # Update globals for printed paths
    CHAPTERS_XLSX, SECTIONS_XLSX, HADITHS_XLSX = chapters_path, sections_path, hadiths_path


def main():
    if not os.path.exists(DOCX_FILE):
        raise FileNotFoundError(f'DOCX file not found: {DOCX_FILE}')

    doc = Document(DOCX_FILE)
    lines = extract_text_lines(doc)
    chapters, sections, hadiths = split_into_chapter_section_hadith(lines)
    write_to_excel(chapters, sections, hadiths)
    print(f'Wrote {len(chapters)} chapters -> {CHAPTERS_XLSX}')
    print(f'Wrote {len(sections)} sections -> {SECTIONS_XLSX}')
    print(f'Wrote {len(hadiths)} hadiths -> {HADITHS_XLSX}')


if __name__ == '__main__':
    main()
