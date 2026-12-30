"""Reusable JSON-driven .docx tutorial generator + optional Word COM PDF/PNG preview."""
import argparse
import json
import os
import subprocess
import time
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

PALETTE = {
    "navy": RGBColor(0x16, 0x2A, 0x4A),
    "blue": RGBColor(0x1D, 0x4E, 0x89),
    "teal": RGBColor(0x0F, 0x76, 0x6E),
    "red": RGBColor(0xB9, 0x1C, 0x1C),
    "orange": RGBColor(0xC2, 0x41, 0x0C),
    "dark": RGBColor(0x1F, 0x29, 0x37),
    "muted": RGBColor(0x64, 0x74, 0x8B),
    "white": RGBColor(0xFF, 0xFF, 0xFF),
    "sky": RGBColor(0x93, 0xC5, 0xFD),
    "light": RGBColor(0xE2, 0xE8, 0xF0),
}

CALLOUT_THEMES = {
    "blue": ("EFF6FF", "1D4E89", PALETTE["blue"]),
    "sky": ("F0F9FF", "0284C7", PALETTE["blue"]),
    "orange": ("FFF7ED", "EA580C", PALETTE["orange"]),
    "red": ("FEF2F2", "DC2626", PALETTE["red"]),
    "green": ("ECFDF5", "059669", PALETTE["teal"]),
}


def resolve_color(c):
    if c is None:
        return None
    if isinstance(c, RGBColor):
        return c
    if c in PALETTE:
        return PALETTE[c]
    h = c.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_cell_shading(cell, fill_hex):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CBD5E1", sz="4"):
    table._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
            f'</w:tblBorders>'
        )
    )


def add_run_styled(p, text, bold=False, italic=False, color=None, size=None):
    r = p.add_run(text)
    r.font.name = "Microsoft YaHei"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    r.bold = bold
    r.italic = italic
    col = resolve_color(color)
    if col:
        r.font.color.rgb = col
    if size:
        r.font.size = Pt(size)
    return r


def render_inline(p, content, default_size=None):
    """content: str or list of str / [text, bold?, color?]"""
    if isinstance(content, str):
        add_run_styled(p, content, size=default_size)
        return
    for seg in content:
        if isinstance(seg, str):
            add_run_styled(p, seg, size=default_size)
        else:
            txt = seg[0]
            b = seg[1] if len(seg) > 1 else False
            c = seg[2] if len(seg) > 2 else None
            add_run_styled(p, txt, bold=b, color=c, size=default_size)


def build_docx(spec: dict) -> str:
    doc = Document()
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)
        section.different_first_page_header_footer = True

    normal = doc.styles["Normal"]
    normal.font.name = "Microsoft YaHei"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = PALETTE["dark"]
    normal.paragraph_format.line_spacing = 1.35
    normal.paragraph_format.space_after = Pt(6)

    # Header & Footer
    s0 = doc.sections[0]
    hp = s0.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_run_styled(hp, spec.get("header", ""), color="muted", size=8.5)
    fp = s0.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run_styled(fp, spec.get("footer", ""), color="muted", size=8.5)

    # Banner
    b = spec["banner"]
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner.autofit = False
    banner.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    bc = banner.cell(0, 0)
    bc.width = Cm(17.0)
    set_cell_shading(bc, "162A4A")
    set_cell_margins(bc, top=220, bottom=220, left=240, right=240)
    bp1 = bc.paragraphs[0]
    bp1.paragraph_format.space_after = Pt(4)
    add_run_styled(bp1, b["kicker"], bold=True, color="sky", size=10.5)
    bp2 = bc.add_paragraph()
    bp2.paragraph_format.space_after = Pt(6)
    add_run_styled(bp2, b["title"], bold=True, color="white", size=19.5)
    bp3 = bc.add_paragraph()
    bp3.paragraph_format.space_after = Pt(0)
    add_run_styled(bp3, b["subtitle"], color="light", size=10.5)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

    # Blocks
    for blk in spec["blocks"]:
        t = blk["type"]
        if t == "h1":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(16)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.keep_with_next = True
            p._p.get_or_add_pPr().append(
                parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="162A4A"/></w:pBdr>')
            )
            add_run_styled(p, blk["text"], bold=True, color="navy", size=14)
            if blk.get("ts"):
                add_run_styled(p, f"   [{blk['ts']}]", color="muted", size=9.8)
        elif t == "h2":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(11)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            add_run_styled(p, "▸ " + blk["text"], bold=True, color="blue", size=12)
        elif t == "p":
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(blk.get("space_after", 6))
            p.paragraph_format.line_spacing = 1.38
            render_inline(p, blk["content"])
        elif t == "bullet":
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.35
            if blk.get("lead"):
                add_run_styled(p, blk["lead"], bold=True, color=blk.get("lead_color", "navy"))
            render_inline(p, blk["content"])
        elif t == "callout":
            bg, border, tcol = CALLOUT_THEMES.get(blk.get("theme", "blue"), CALLOUT_THEMES["blue"])
            tbl = doc.add_table(rows=1, cols=1)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl.autofit = False
            tbl.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
            cell = tbl.cell(0, 0)
            cell.width = Cm(17.0)
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=120, bottom=120, left=180, right=160)
            cell._tc.get_or_add_tcPr().append(
                parse_xml(
                    f'<w:tcBorders {nsdecls("w")}>'
                    f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border}"/>'
                    f'<w:top w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                    f'<w:right w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                    f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                    f'</w:tcBorders>'
                )
            )
            p0 = cell.paragraphs[0]
            p0.paragraph_format.space_after = Pt(4)
            add_run_styled(p0, blk["title"], bold=True, color=tcol, size=11)
            lines = blk["lines"]
            for idx, line in enumerate(lines):
                pl = cell.add_paragraph()
                pl.paragraph_format.space_after = Pt(2 if idx < len(lines) - 1 else 0)
                pl.paragraph_format.line_spacing = 1.32
                render_inline(pl, line, default_size=10)
            doc.add_paragraph().paragraph_format.space_after = Pt(4)
        elif t == "figure":
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(6)
            p_img.paragraph_format.space_after = Pt(3)
            p_img.paragraph_format.keep_with_next = True
            p_img.add_run().add_picture(blk["path"], width=Inches(blk.get("width", 6.45)))
            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.space_after = Pt(8)
            add_run_styled(p_cap, blk["caption"], color="muted", size=9.2)
        elif t == "table":
            headers = blk["headers"]
            rows = blk["rows"]
            widths = blk["widths"]
            tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl.autofit = False
            set_table_borders(tbl)
            hdr = tbl.rows[0]
            hdr._tr.get_or_add_trPr().append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
            for i, h in enumerate(headers):
                c = hdr.cells[i]
                c.width = Cm(widths[i])
                c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                set_cell_shading(c, "162A4A")
                set_cell_margins(c, top=90, bottom=90, left=110, right=110)
                p = c.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                add_run_styled(p, h, bold=True, color="white", size=9.5)
            for r_idx, rdata in enumerate(rows):
                row = tbl.rows[r_idx + 1]
                row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
                bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
                for c_idx, val in enumerate(rdata):
                    c = row.cells[c_idx]
                    c.width = Cm(widths[c_idx])
                    c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                    set_cell_shading(c, bg)
                    set_cell_margins(c, top=80, bottom=80, left=110, right=110)
                    p = c.paragraphs[0]
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.25
                    add_run_styled(p, val, bold=(c_idx == 0), color=("navy" if c_idx == 0 else "dark"), size=9.3)
            doc.add_paragraph().paragraph_format.space_after = Pt(4)
        else:
            raise ValueError(f"Unknown block type: {t}")

    out_path = spec["output_path"]
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    doc.save(out_path)
    return out_path


def render_preview(docx_path: str, preview_dir: str):
    import pymupdf
    from PIL import Image

    os.makedirs(preview_dir, exist_ok=True)
    pdf_path = os.path.join(preview_dir, "preview.pdf")
    ps = f"""
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    try {{
        $d = $word.Documents.Open("{docx_path}", $false, $true)
        $d.SaveAs2("{pdf_path}", 17)
        $d.Close($false)
    }} finally {{
        $word.Quit()
    }}
    """
    subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)
    pdf = pymupdf.open(pdf_path)
    imgs = []
    for page in pdf:
        pix = page.get_pixmap(dpi=110)
        imgs.append(Image.frombytes("RGB", [pix.width, pix.height], pix.samples))
    sheets = []
    for g in range(0, len(imgs), 4):
        chunk = imgs[g:g + 4]
        w, h = chunk[0].size
        grid = Image.new("RGB", (w * 2 + 20, h * 2 + 20), (220, 226, 234))
        for idx, im in enumerate(chunk):
            r, c = divmod(idx, 2)
            grid.paste(im, (c * (w + 10) + 5, r * (h + 10) + 5))
        sp = os.path.join(preview_dir, f"preview_{g // 4 + 1:02d}.jpg")
        grid.save(sp, quality=88)
        sheets.append(sp)
    print(f"PREVIEW: {len(imgs)} pages -> {len(sheets)} sheets in {preview_dir}")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("spec", help="Path to JSON document specification")
    parser.add_argument("--preview-dir", help="Optional dir to export PDF and 2x2 PNG preview sheets")
    args = parser.parse_args()

    t0 = time.perf_counter()
    with open(args.spec, "r", encoding="utf-8") as f:
        spec = json.load(f)
    out_path = build_docx(spec)
    print(f"DOCX: {out_path} ({os.path.getsize(out_path) // 1024} KB) in {time.perf_counter() - t0:.2f}s")
    if args.preview_dir:
        t1 = time.perf_counter()
        render_preview(out_path, args.preview_dir)
        print(f"PREVIEW DONE in {time.perf_counter() - t1:.2f}s")


if __name__ == "__main__":
    main()
