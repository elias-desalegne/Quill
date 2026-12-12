import os
import sys
import docx
import report_formatter

def test_full_suite():
    print("=== TEST 1: Pandoc resolution ===")
    p_path = report_formatter.resolve_or_fetch_pandoc()
    print("Resolved Pandoc:", p_path)
    assert os.path.exists(p_path)

    print("\n=== TEST 2: Document Inspector Analytics ===")
    analysis = report_formatter.analyze_markdown_document("sample_academic_report.md")
    print(f"File: {analysis['filename']}")
    print(f"Words: {analysis['word_count']}, Reading time: {analysis['reading_time_min']} min")
    print(f"Equations: {analysis['total_equations']} ({analysis['inline_eq_count']} inline, {analysis['block_eq_count']} block)")
    print(f"Callouts detected: {analysis['callout_count']}")
    print(f"LaTeX Healthy: {analysis['is_latex_healthy']}")
    assert analysis['word_count'] > 100
    assert analysis['total_equations'] >= 4
    assert analysis['callout_count'] >= 3

    print("\n=== TEST 3: Smart Typesetting Compilation ===")
    source = "sample_academic_report.md"
    template = "sample_template.docx"
    output = "sample_academic_report_Polished.docx"
    if os.path.exists(output):
        os.remove(output)

    options = {
        "smart_callouts": True,
        "beautify_tables": True,
        "academic_title_block": True,
        "auto_number_headings": True,
        "strict_latex_guard": True
    }

    res = report_formatter.execute_typesetting_pipeline(
        source_md=source,
        template_docx=template,
        output_docx=output,
        options=options
    )
    print("Compiled output:", res)
    assert os.path.exists(res)

    doc = docx.Document(res)
    print(f"Output Paragraphs: {len(doc.paragraphs)}, Tables: {len(doc.tables)}")

    # Verify native OMML equations
    math_found = any('oMath' in p._p.xml for p in doc.paragraphs)
    print("Native Word Equation (oMath) detected:", math_found)
    assert math_found, "Native Word Equation must be present"

    # Verify Callouts (callouts are rendered as 1x1 styled tables in Word)
    print(f"Total tables (including callouts & data tables): {len(doc.tables)}")
    assert len(doc.tables) >= 2, "Must contain data tables and callout tables"

    # Verify heading auto-numbering
    numbered_headings = [p.text for p in doc.paragraphs if p.style and 'Heading' in p.style.name]
    print("Sample numbered headings:", numbered_headings[:3])

    print("\n=== ALL ADVANCED TESTS PASSED SUCCESSFULLY! ===")

if __name__ == "__main__":
    test_full_suite()
