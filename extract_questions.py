#!/usr/bin/env python3
"""
Gaokao Math PDF Question Extraction Pipeline
Extracts structured question data from Gaokao math PDFs using PyMuPDF.
"""

import json
import re
import sys
from pathlib import Path
from collections import defaultdict

import fitz  # PyMuPDF

DATA_DIR = Path("/Users/kaku/Downloads/05_个人事务/子女教育/gaokaomath-data")
OUTPUT_DIR = DATA_DIR / "extracted"
OUTPUT_DIR.mkdir(exist_ok=True)


def extract_text_from_pdf(pdf_path):
    """Extract full text from a PDF, preserving structure."""
    doc = fitz.open(str(pdf_path))
    full_text = ""
    for page in doc:
        full_text += page.get_text()
    doc.close()
    return full_text


def parse_exam_metadata(filename, text):
    """Extract year, region, type from filename and text."""
    # Parse from filename: e.g., "2024新高考1(山东,广东,...).pdf"
    stem = Path(filename).stem
    year_match = re.match(r"(\d{4})", stem)
    year = int(year_match.group(1)) if year_match else None
    
    parts = stem.split("(")
    exam_type = parts[0][4:] if len(parts[0]) > 4 else ""
    regions = ""
    if len(parts) > 1:
        regions = parts[1].rstrip(")")
    
    wen_li = ""
    if "文" in exam_type:
        wen_li = "文科"
    elif "理" in exam_type:
        wen_li = "理科"
    
    return {
        "year": year,
        "exam_type": exam_type,
        "regions": regions,
        "wen_li": wen_li,
        "filename": filename,
    }


def segment_questions(text):
    """
    Segment text into individual questions.
    Uses regex patterns for question numbering.
    """
    questions = []
    
    # Try to find question sections: 一、选择题, 二、多选题, etc.
    section_pattern = r"([一二三四五六七八九十]+)[、.](.*?题)"
    sections = list(re.finditer(section_pattern, text))
    
    if not sections:
        # Fallback: split by numbered questions
        q_pattern = r"(\d+)[\.、．]\s*"
        q_matches = list(re.finditer(q_pattern, text))
        for i, m in enumerate(q_matches):
            start = m.start()
            end = q_matches[i+1].start() if i+1 < len(q_matches) else len(text)
            q_num = int(m.group(1))
            q_text = text[start:end].strip()
            questions.append({"number": q_num, "text": q_text, "section": "unknown"})
        return questions
    
    for i, sec in enumerate(sections):
        section_name = sec.group(0)
        start = sec.end()
        end = sections[i+1].start() if i+1 < len(sections) else len(text)
        section_text = text[start:end].strip()
        
        # Determine question type from section name
        q_type = "unknown"
        if "选择" in section_name and "多" not in section_name:
            q_type = "single_choice"
        elif "多选" in section_name:
            q_type = "multiple_choice"
        elif "填空" in section_name:
            q_type = "fill_blank"
        elif "解答" in section_name or "计算" in section_name:
            q_type = "short_answer"
        
        # Split by question numbers within section
        q_pattern = r"(\d+)[\.、．]\s*"
        q_matches = list(re.finditer(q_pattern, section_text))
        
        for j, m in enumerate(q_matches):
            q_start = m.start()
            q_end = q_matches[j+1].start() if j+1 < len(q_matches) else len(section_text)
            q_num = int(m.group(1))
            q_text = section_text[q_start:q_end].strip()
            questions.append({
                "number": q_num,
                "text": q_text,
                "section": section_name.strip(),
                "type": q_type,
            })
    
    return questions


def extract_questions_from_pdf(pdf_path):
    """Full pipeline: extract text → segment → structure."""
    text = extract_text_from_pdf(pdf_path)
    metadata = parse_exam_metadata(pdf_path.name, text)
    questions = segment_questions(text)
    
    result = {
        "metadata": metadata,
        "total_questions": len(questions),
        "questions": questions,
        "raw_text_length": len(text),
    }
    return result


def batch_extract(year_start=2020, year_end=2024, limit=None):
    """Batch extract questions from a range of years."""
    all_results = []
    exam_dir = DATA_DIR / "普通高考"
    
    count = 0
    for year_dir in sorted(exam_dir.iterdir()):
        if not year_dir.is_dir():
            continue
        try:
            year = int(year_dir.name)
        except ValueError:
            continue
        
        if year < year_start or year > year_end:
            continue
        
        for pdf_file in sorted(year_dir.glob("*.pdf")):
            print(f"  Processing: {pdf_file.relative_to(DATA_DIR)} ...", end=" ")
            try:
                result = extract_questions_from_pdf(pdf_file)
                result["file_path"] = str(pdf_file.relative_to(DATA_DIR))
                all_results.append(result)
                print(f"OK ({result['total_questions']} questions)")
                count += 1
                if limit and count >= limit:
                    break
            except Exception as e:
                print(f"ERROR: {e}")
    
    return all_results


def main():
    import argparse
    parser = argparse.ArgumentParser(description="Extract questions from Gaokao math PDFs")
    parser.add_argument("--pdf", type=str, help="Single PDF file to process")
    parser.add_argument("--year", type=int, help="Process all PDFs from a specific year")
    parser.add_argument("--batch", type=int, nargs=2, default=[2020, 2024],
                        help="Year range for batch processing (default: 2020 2024)")
    parser.add_argument("--output", type=str, default="extracted_questions.json",
                        help="Output JSON file")
    parser.add_argument("--limit", type=int, help="Max number of PDFs to process")
    args = parser.parse_args()
    
    if args.pdf:
        pdf_path = Path(args.pdf)
        if not pdf_path.exists():
            pdf_path = DATA_DIR / args.pdf
        result = extract_questions_from_pdf(pdf_path)
        results = [result]
    elif args.year:
        results = batch_extract(args.year, args.year, args.limit)
    else:
        results = batch_extract(args.batch[0], args.batch[1], args.limit)
    
    output_path = OUTPUT_DIR / args.output
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(results, f, ensure_ascii=False, indent=2)
    
    total_q = sum(r["total_questions"] for r in results)
    print(f"\n{'='*60}")
    print(f"EXTRACTION COMPLETE")
    print(f"  PDFs processed: {len(results)}")
    print(f"  Total questions: {total_q}")
    print(f"  Output: {output_path}")


if __name__ == "__main__":
    main()
