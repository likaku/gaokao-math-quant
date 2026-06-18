#!/usr/bin/env python3
"""
Gaokao Math PDF Quality Assessment Tool
Analyzes PDFs from different eras to assess OCR/data extraction feasibility.
"""
import os
import json
import sys
from pathlib import Path

DATA_DIR = Path("/Users/kaku/Downloads/05_个人事务/子女教育/gaokaomath-data")

# Representative samples across eras
SAMPLES = {
    "1952_national": DATA_DIR / "普通高考/1952/1952.pdf",
    "1977_beijing_wen": DATA_DIR / "普通高考/1977/1977北京文.pdf",
    "1985_national": DATA_DIR / "普通高考/1985/1985全国文.pdf",
    "2008_new_curriculum": DATA_DIR / "普通高考/2008/2008新课标文(海南,宁夏).pdf",
    "2016_national1": DATA_DIR / "普通高考/2016/2016全国1文(河南,河北,山西,江西,湖北,湖南,广东,安徽,福建).pdf",
    "2024_new_gaokao1": DATA_DIR / "普通高考/2024/2024新高考1(山东,广东,湖南,湖北,河北,江苏,福建,浙江,河南,江西,安徽).pdf",
    "2024_shanghai": DATA_DIR / "普通高考/2024/2024上海.pdf",
}

def analyze_pdf(filepath):
    """Analyze a single PDF and return quality metrics."""
    result = {
        "file": str(filepath.relative_to(DATA_DIR)),
        "exists": filepath.exists(),
        "size_kb": 0,
        "num_pages": 0,
        "has_text_layer": False,
        "text_sample": "",
        "has_images": False,
        "is_scanned": False,
        "extraction_quality": "unknown",
    }
    
    if not filepath.exists():
        result["error"] = "file not found"
        return result
    
    result["size_kb"] = round(filepath.stat().st_size / 1024, 1)
    
    try:
        import fitz  # pymupdf
        
        doc = fitz.open(str(filepath))
        result["num_pages"] = len(doc)
        
        # Check first few pages for text
        text_parts = []
        image_count = 0
        total_text_len = 0
        
        for page_num in range(min(5, len(doc))):
            page = doc[page_num]
            text = page.get_text()
            text_parts.append(text[:500])
            total_text_len += len(text.strip())
            
            # Check for images
            images = page.get_images()
            image_count += len(images)
        
        result["has_images"] = image_count > 0
        result["text_sample"] = "\n---\n".join(text_parts[:3])[:1500]
        
        # Quality assessment
        avg_text_per_page = total_text_len / min(5, len(doc))
        
        if avg_text_per_page > 500:
            result["has_text_layer"] = True
            result["is_scanned"] = False
            result["extraction_quality"] = "excellent"
        elif avg_text_per_page > 100:
            result["has_text_layer"] = True
            result["is_scanned"] = False
            result["extraction_quality"] = "good"
        elif avg_text_per_page > 10:
            result["has_text_layer"] = True
            result["is_scanned"] = image_count > 0
            result["extraction_quality"] = "partial"
        else:
            result["has_text_layer"] = False
            result["is_scanned"] = True
            result["extraction_quality"] = "needs_ocr"
        
        doc.close()
        
    except ImportError:
        result["error"] = "pymupdf not installed"
    except Exception as e:
        result["error"] = str(e)
    
    return result


def main():
    print("=" * 80)
    print("GAOKAO MATH PDF QUALITY ASSESSMENT")
    print("=" * 80)
    
    results = {}
    for label, filepath in SAMPLES.items():
        print(f"\n{'='*60}")
        print(f"  {label}")
        print(f"{'='*60}")
        r = analyze_pdf(filepath)
        results[label] = r
        
        print(f"  File:      {r['file']}")
        print(f"  Size:      {r.get('size_kb', 'N/A')} KB")
        print(f"  Pages:     {r.get('num_pages', 'N/A')}")
        print(f"  Text layer: {r.get('has_text_layer', 'N/A')}")
        print(f"  Scanned:   {r.get('is_scanned', 'N/A')}")
        print(f"  Quality:   {r.get('extraction_quality', 'N/A')}")
        
        if r.get('text_sample'):
            print(f"\n  --- Text Sample (first 800 chars) ---")
            sample = r['text_sample']
            # Clean the text for display
            sample = sample.replace('\n', '\n  ')
            print(f"  {sample[:800]}")
    
    # Summary
    print(f"\n{'='*80}")
    print("SUMMARY")
    print(f"{'='*80}")
    
    quality_counts = {}
    for label, r in results.items():
        q = r.get('extraction_quality', 'error')
        quality_counts[q] = quality_counts.get(q, 0) + 1
    
    for q, count in sorted(quality_counts.items()):
        print(f"  {q}: {count} files")
    
    # Save results
    output_path = DATA_DIR / "pdf_quality_report.json"
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(results, f, ensure_ascii=False, indent=2)
    print(f"\nReport saved to: {output_path}")


if __name__ == "__main__":
    main()
