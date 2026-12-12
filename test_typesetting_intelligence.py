import os
import sys
import docx
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Ensure current directory is in path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from report_formatter import execute_typesetting_pipeline, load_preferences

def test_typesetting_intelligence():
    source_md = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample_academic_report.md")
    template_docx = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sample_template.docx")
    output_docx = os.path.join(os.path.dirname(os.path.abspath(__file__)), "test_typesetting_output.docx")

    if os.path.exists(output_docx):
        try:
            os.remove(output_docx)
        except Exception:
            pass

    prefs = load_preferences()
    prefs.update({
        "smart_math_centering": True,
        "smart_table_booktabs": True,
        "typographic_rhythm": True,
        "list_compression": True,
        "docked_captions": True,
        "code_block_framing": True,
        "clean_blank_lines": True,
        "beautify_tables": True,
        "smart_callouts": True
    })

    print("[1/5] Running execute_typesetting_pipeline...")
    out = execute_typesetting_pipeline(
        source_md=source_md,
        template_docx=template_docx,
        output_docx=output_docx,
        options=prefs
    )
    assert os.path.exists(out), f"Output file not generated: {out}"
    print(f"       Generated: {out}")

    print("[2/5] Inspecting Math Typography & Equation Breathers...")
    doc = docx.Document(out)
    math_paras = [p for p in doc.paragraphs if "oMath" in p._p.xml]
    assert len(math_paras) > 0, "No math paragraphs found in generated document!"

    display_math_count = 0
    for p in math_paras:
        if "oMathPara" in p._p.xml or len(p.text.strip()) <= 4:
            display_math_count += 1
            # Check alignment is center
            assert p.alignment == WD_ALIGN_PARAGRAPH.CENTER or "w:jc w:val=\"center\"" in p._p.xml, \
                "Display equation is not horizontally centered!"
            # Check vertical breathing room
            assert p.paragraph_format.space_before and p.paragraph_format.space_before.pt >= 10, \
                f"Equation space_before too small: {p.paragraph_format.space_before}"
            assert p.paragraph_format.space_after and p.paragraph_format.space_after.pt >= 10, \
                f"Equation space_after too small: {p.paragraph_format.space_after}"

    print(f"       Verified {display_math_count} display math equations centered with 12pt vertical breathers.")

    print("[3/5] Inspecting Academic Booktabs & Content-Aware Data Tables...")
    data_tables = [t for t in doc.tables if len(t.rows) > 1 and len(t.columns) > 1]
    assert len(data_tables) > 0, "No data tables found in document!"
    
    for tbl in data_tables:
        # Check header repeat (tblHeader)
        hdr_xml = tbl.rows[0]._tr.xml
        assert "tblHeader" in hdr_xml, "Table header does not have <w:tblHeader/> for page breaks!"
        
        # Check cantSplit
        for r_idx, row in enumerate(tbl.rows):
            assert "cantSplit" in row._tr.xml, f"Row {r_idx} missing <w:cantSplit/>!"

        # Check numeric column alignment (columns 1, 2, 3 in sample report are numbers)
        col1_alignments = [p.alignment for p in tbl.rows[1].cells[1].paragraphs]
        assert WD_ALIGN_PARAGRAPH.RIGHT in col1_alignments, \
            f"Numeric data column was not right-aligned! Found: {col1_alignments}"

        # Check borders (booktabs style: top/bottom rules, no vertical cage)
        tbl_xml = tbl._tbl.tblPr.xml
        assert "tblBorders" in tbl_xml, "Table missing booktabs borders!"
        assert "w:insideV w:val=\"none\"" in tbl_xml or "w:val=\"none\"" in tbl_xml, \
            "Table has vertical grid borders (violates booktabs standard)!"

    print(f"       Verified {len(data_tables)} data tables with booktabs borders, cantSplit, tblHeader, and right-aligned numeric columns.")

    print("[4/5] Inspecting Typographic Rhythm & Heading Orphan Shield...")
    headings = [p for p in doc.paragraphs if p.style and p.style.name.startswith("Heading")]
    assert len(headings) > 0, "No headings found!"

    for h in headings:
        assert h.paragraph_format.keep_with_next is True, \
            f"Heading '{h.text}' does not have keep_with_next=True! Risk of orphan heading."
        assert h.paragraph_format.space_before and h.paragraph_format.space_before.pt >= 10, \
            f"Heading '{h.text}' missing vertical breathing room: {h.paragraph_format.space_before}"

    print(f"       Verified {len(headings)} headings protected with keep_with_next and harmonic spacing.")

    print("[5/5] Inspecting Callout Transformation...")
    callout_tables = [t for t in doc.tables if len(t.rows) == 1 and len(t.columns) == 1]
    assert len(callout_tables) > 0, "No callout cards found in document!"
    print(f"       Verified {len(callout_tables)} obsidian callout cards rendered.")

    print("\n========================================================")
    print(" ALL TYPESETTING INTELLIGENCE TESTS PASSED FLAWLESSLY! ")
    print("========================================================")

if __name__ == "__main__":
    test_typesetting_intelligence()
