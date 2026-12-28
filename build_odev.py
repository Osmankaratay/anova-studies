# -*- coding: utf-8 -*-
"""
İST367-02 İstatistiksel Yöntemler II - Dönem Sonu Ödevi
Word (.docx) Rapor Oluşturucu (Revize Sürüm)
Öğrenci: Osman KARATAY (—)
"""

import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PNG_1 = os.path.join(BASE_DIR, "SPSS_PNG_Ciktilar")
PNG_2 = os.path.join(BASE_DIR, "cikti2_PNG_Ciktilar")
OUT_DOCX = os.path.join(BASE_DIR, "IST367_Donem_Sonu_Odevi_Osman_KARATAY.docx")

NAVY = RGBColor(0x1B, 0x36, 0x5D)
DARK_GRAY = RGBColor(0x33, 0x33, 0x33)
MUTED_GRAY = RGBColor(0x55, 0x55, 0x55)
ACCENT_BG = "EBF1F6"


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CBD5E1", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/>'
        f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_page_number_to_run(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def style_run(run, size=11, bold=False, italic=False, color=DARK_GRAY, sub=False, sup=False):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color
    if sub:
        run.font.subscript = True
    if sup:
        run.font.superscript = True
    return run


def add_rich_runs(p, parts, size=11, color=DARK_GRAY):
    """
    parts: list of strings or tuples (text, kwargs_dict)
    Example: ["Grup içi kareler toplamı ", ("KT", {"italic": True}), ("Gİ", {"sub": True}), " = 6360,560"]
    """
    for item in parts:
        if isinstance(item, str):
            style_run(p.add_run(item), size=size, color=color)
        else:
            txt, kw = item
            opts = {"size": size, "color": color}
            opts.update(kw)
            style_run(p.add_run(txt), **opts)


def add_body_p(doc, text="", space_after=6, space_before=0, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_indent=0):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = 1.15
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    if first_line_indent:
        pf.first_line_indent = Cm(first_line_indent)
    if text:
        style_run(p.add_run(text))
    return p


def add_rich_p(doc, parts, space_after=6, space_before=0, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_indent=0.75):
    p = add_body_p(doc, "", space_after=space_after, space_before=space_before, align=align, first_line_indent=first_line_indent)
    add_rich_runs(p, parts)
    return p


def add_heading_1(doc, text, page_break=False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(14)
    pf.space_after = Pt(6)
    pf.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="8" w:space="4" w:color="1B365D"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    style_run(p.add_run(text), size=14, bold=True, color=NAVY)
    return p


def add_heading_2(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(11)
    pf.space_after = Pt(4)
    pf.keep_with_next = True
    style_run(p.add_run(text), size=12, bold=True, color=NAVY)
    return p


def add_heading_3(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(8)
    pf.space_after = Pt(3)
    pf.keep_with_next = True
    style_run(p.add_run(text), size=11, bold=True, italic=True, color=NAVY)
    return p


def add_hypothesis_box(doc, title, items):
    """
    items: list of tuples (symbol_base, symbol_sub, rich_parts_or_str)
    """
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, ACCENT_BG)
    set_cell_margins(cell, top=100, bottom=100, left=160, right=140)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="1B365D"/>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)

    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(4)
    p0.paragraph_format.line_spacing = 1.15
    p0.paragraph_format.keep_with_next = True
    p0.paragraph_format.keep_together = True
    style_run(p0.add_run(title), size=10.5, bold=True, color=NAVY)

    for idx, (base, sub, txt) in enumerate(items):
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2 if idx < len(items) - 1 else 0)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.left_indent = Cm(0.3)
        p.paragraph_format.keep_together = True
        if idx < len(items) - 1:
            p.paragraph_format.keep_with_next = True
        style_run(p.add_run(base), size=10.5, bold=True, italic=True, color=NAVY)
        if sub:
            style_run(p.add_run(sub), size=10.5, bold=True, sub=True, color=NAVY)
        if isinstance(txt, str):
            style_run(p.add_run(txt), size=10.5, color=DARK_GRAY)
        else:
            add_rich_runs(p, txt, size=10.5, color=DARK_GRAY)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_figure(doc, img_path, caption, width_cm=15.0):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(img_path, width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(8)
    style_run(p_cap.add_run(caption), size=9.5, italic=True, color=MUTED_GRAY)


def add_figure_grid(doc, img_items, cols=2, caption="", img_width_cm=7.4):
    rows = (len(img_items) + cols - 1) // cols
    tbl = doc.add_table(rows=rows, cols=cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(tbl)

    for idx, (path, label) in enumerate(img_items):
        r = idx // cols
        c = idx % cols
        cell = tbl.cell(r, c)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        p.add_run().add_picture(path, width=Cm(img_width_cm))
        if label:
            p2 = cell.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p2.paragraph_format.space_before = Pt(0)
            p2.paragraph_format.space_after = Pt(2)
            style_run(p2.add_run(label), size=8.5, italic=True, color=MUTED_GRAY)

    if caption:
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(2)
        p_cap.paragraph_format.space_after = Pt(8)
        style_run(p_cap.add_run(caption), size=9.5, italic=True, color=MUTED_GRAY)


def add_side_by_side_text_and_image(doc, title, text_parts, img_path, img_caption, text_width_cm=7.8, img_width_cm=7.8):
    """Left column: descriptive text introducing the publisher; Right column: SPSS Descriptives PNG."""
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(tbl)

    # Keep row together on one page
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

    c_left = tbl.cell(0, 0)
    c_right = tbl.cell(0, 1)
    c_left.width = Cm(text_width_cm)
    c_right.width = Cm(img_width_cm + 0.4)
    c_left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    c_right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    set_cell_margins(c_left, top=60, bottom=60, left=40, right=120)
    set_cell_margins(c_right, top=60, bottom=60, left=60, right=40)

    # Left: heading + paragraph
    pl0 = c_left.paragraphs[0]
    pl0.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pl0.paragraph_format.space_before = Pt(0)
    pl0.paragraph_format.space_after = Pt(4)
    style_run(pl0.add_run(title), size=11, bold=True, color=NAVY)

    pl1 = c_left.add_paragraph()
    pl1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pl1.paragraph_format.line_spacing = 1.15
    pl1.paragraph_format.space_before = Pt(0)
    pl1.paragraph_format.space_after = Pt(0)
    add_rich_runs(pl1, text_parts, size=10.5, color=DARK_GRAY)

    # Right: image + caption
    pr0 = c_right.paragraphs[0]
    pr0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr0.paragraph_format.space_before = Pt(0)
    pr0.paragraph_format.space_after = Pt(2)
    pr0.add_run().add_picture(img_path, width=Cm(img_width_cm))

    pr1 = c_right.add_paragraph()
    pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr1.paragraph_format.space_before = Pt(0)
    pr1.paragraph_format.space_after = Pt(0)
    style_run(pr1.add_run(img_caption), size=8.5, italic=True, color=MUTED_GRAY)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)


def add_bullet(doc, bold_prefix, parts_or_text):
    p = doc.add_paragraph(style='List Bullet')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    if bold_prefix:
        style_run(p.add_run(bold_prefix), size=11, bold=True, color=DARK_GRAY)
    if isinstance(parts_or_text, str):
        style_run(p.add_run(parts_or_text), size=11, color=DARK_GRAY)
    else:
        add_rich_runs(p, parts_or_text, size=11, color=DARK_GRAY)
    return p


def add_assumptions_intro(doc, analysis_name, graph_text):
    add_body_p(
        doc,
        f"{analysis_name} sonuçlarının istatistiksel olarak geçerli ve güvenilir olabilmesi için parametrik test "
        f"varsayımlarının analiz öncesinde sınanması gerekmektedir. Bu kapsamda aşağıda yer alan iki temel varsayım "
        f"kontrol edilmektedir:",
        first_line_indent=0.75
    )
    add_bullet(
        doc,
        "1- Normallik Varsayımı: ",
        "Karşılaştırılan her bir alt gruptaki bağımlı değişken gözlemlerinin normal dağılıma uygun olması gerekliliğidir. "
        "Örneklem büyüklüğü 50'den küçük olan gruplarda Shapiro-Wilk testi, 50 ve üzeri olan gruplarda ise Kolmogorov-Smirnov "
        f"testi esas alınır; ek olarak grafiksel yöntemlerle ({graph_text}) desteklenir."
    )
    add_bullet(
        doc,
        "2- Grup Varyanslarının Homojenliği: ",
        "Deney düzenindeki tüm alt gruplara ait hata varyanslarının birbirine eşit (homojen) olması gerekliliğidir. "
        "Bu varsayım Levene varyans homojenliği testi ile sınanır."
    )


def build_document():
    doc = Document()

    # Page setup: A4, 2.5 cm margins
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)
    section.different_first_page_header_footer = True

    # Header (non-first pages)
    hdr = section.header
    p_hdr = hdr.paragraphs[0]
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    style_run(
        p_hdr.add_run("İST367-02 İstatistiksel Yöntemler II — Dönem Sonu Ödevi | Osman KARATAY"),
        size=9, italic=True, color=MUTED_GRAY
    )

    # Footer (non-first pages) with page number
    ftr = section.footer
    p_ftr = ftr.paragraphs[0]
    p_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    style_run(p_ftr.add_run("Sayfa "), size=9, color=MUTED_GRAY)
    r_pg = p_ftr.add_run()
    style_run(r_pg, size=9, color=MUTED_GRAY)
    add_page_number_to_run(r_pg)

    # =========================================================================
    # 1. KAPAK SAYFASI (ANKARA, 2026 silindi)
    # =========================================================================
    for _ in range(3):
        add_body_p(doc, "", space_after=6)

    p_uni = add_body_p(doc, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    style_run(p_uni.add_run("T.C.\nHACETTEPE ÜNİVERSİTESİ\nFEN FAKÜLTESİ\nİSTATİSTİK BÖLÜMÜ"), size=15, bold=True, color=NAVY)

    p_line = add_body_p(doc, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=14, space_after=14)
    pPr = p_line._p.get_or_add_pPr()
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="1" w:color="1B365D"/></w:pBdr>'
    ))

    for _ in range(2):
        add_body_p(doc, "", space_after=6)

    p_course = add_body_p(doc, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
    style_run(p_course.add_run("İST367-02 İSTATİSTİKSEL YÖNTEMLER II"), size=17, bold=True, color=NAVY)

    p_title = add_body_p(doc, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=16)
    style_run(p_title.add_run("DÖNEM SONU ÖDEVİ"), size=15, bold=True, color=DARK_GRAY)

    p_sub = add_body_p(doc, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=24)
    style_run(
        p_sub.add_run(
            "Araştırma 1: Tek Yönlü Varyans Analizi (Oyun Yayıncılarına Göre Metascore Puanları)\n"
            "Araştırma 2: İki Etkenli Deney Düzeni (Penguen Türü ve Cinsiyete Göre Vücut Kütlesi)"
        ),
        size=11.5, italic=True, color=MUTED_GRAY
    )

    for _ in range(4):
        add_body_p(doc, "", space_after=6)

    info_tbl = doc.add_table(rows=4, cols=2)
    info_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(info_tbl, color="1B365D", sz="6")
    info_rows = [
        ("Öğrenci Adı Soyadı", "Osman KARATAY"),
        ("Öğrenci Numarası", "—"),
        ("Dersin Öğretim Üyeleri", "Prof. Dr. Sevil Bacanlı  |  Doç. Dr. Özge Karadağ Ataş"),
        ("Teslim Tarihi", "Aralık 2026"),
    ]
    for idx, (k, v) in enumerate(info_rows):
        c0, c1 = info_tbl.rows[idx].cells
        c0.width = Cm(5.5)
        c1.width = Cm(9.5)
        set_cell_shading(c0, ACCENT_BG)
        set_cell_margins(c0, top=90, bottom=90, left=120, right=120)
        set_cell_margins(c1, top=90, bottom=90, left=120, right=120)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        style_run(p0.add_run(k), size=11, bold=True, color=NAVY)
        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(0)
        style_run(p1.add_run(v), size=11, color=DARK_GRAY)

    # =========================================================================
    # 2. İÇİNDEKİLER (Sayfa 2)
    # =========================================================================
    add_heading_1(doc, "İÇİNDEKİLER", page_break=True)
    toc_items = [
        "A. GİRİŞ",
        "B. ARAŞTIRMA 1: TEK YÖNLÜ VARYANS ANALİZİ (ONE-WAY ANOVA)",
        "   B.1. Araştırma Problemi ve Deney Düzeni",
        "   B.2. Betimsel İstatistikler",
        "   B.3. Varsayım Kontrolleri (Normallik ve Grup Varyanslarının Homojenliği)",
        "   B.4. Tek Yönlü ANOVA Hipotezleri ve Sonuçları",
        "   B.5. Çoklu Karşılaştırma (Post-Hoc) Analizleri",
        "   B.6. Araştırma 1 Sonuç ve Değerlendirme",
        "C. ARAŞTIRMA 2: ÇOK ETKENLİ (İKİ ETKENLİ / 2×3) DENEY DÜZENİ",
        "   C.1. Araştırma Problemi ve Deney Düzeni",
        "   C.2. Örneklem Dağılımı ve Betimsel İstatistikler",
        "   C.3. Varsayım Kontrolleri (Normallik ve Grup Varyanslarının Homojenliği)",
        "   C.4. İki Yönlü Varyans Analizi Hipotezleri ve Sonuçları",
        "   C.5. Tahmini Marjinal Ortalamalar ve İkili Karşılaştırmalar",
        "   C.6. Araştırma 2 Sonuç ve Değerlendirme",
        "D. GENEL DEĞERLENDİRME",
        "E. KAYNAKÇA",
    ]
    toc_tbl = doc.add_table(rows=len(toc_items), cols=1)
    toc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(toc_tbl)
    for idx, sec_name in enumerate(toc_items):
        c0 = toc_tbl.rows[idx].cells[0]
        c0.width = Cm(16.0)
        set_cell_margins(c0, top=40, bottom=40, left=40, right=40)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        is_main = not sec_name.startswith("   ")
        style_run(p0.add_run(sec_name), size=11 if is_main else 10.5, bold=is_main, color=NAVY if is_main else DARK_GRAY)

    # =========================================================================
    # 3. GİRİŞ (Ayrı bir sayfa — Sayfa 3)
    # =========================================================================
    add_heading_1(doc, "A. GİRİŞ", page_break=True)
    add_rich_p(
        doc,
        [
            "Bu dönem sonu ödevi, Hacettepe Üniversitesi İstatistik Bölümü İST367-02 İstatistiksel Yöntemler II dersi kapsamında "
            "farklı deney düzenlerinin gerçek veri setleri üzerinde uygulanması, parametrik varsayımların sınanması ve elde edilen "
            "istatistiksel bulguların yorumlanması amacıyla hazırlanmıştır. Ders yönergesine uygun olarak iki farklı araştırma "
            "ele alınmış ve tüm istatistiksel analizler IBM SPSS Statistics yazılımı kullanılarak %95 güven düzeyinde (",
            ("α", {"italic": True}), " = 0,05) gerçekleştirilmiştir."
        ]
    )
    add_body_p(
        doc,
        "Birinci araştırmada, tek faktörlü bağımsız gruplar tasarımı kapsamında Tek Yönlü Varyans Analizi (One-Way ANOVA) "
        "uygulanarak dört büyük video oyunu yayıncısının (Electronic Arts, Ubisoft, SEGA ve Square Enix) Steam platformunda "
        "yayınlanan oyunlarına ait Metascore eleştirmen puanları karşılaştırılmıştır. İkinci araştırmada ise Çok Etkenli "
        "(İki Etkenli / 2×3 Faktöriyel) Deney Düzeni kullanılarak Antarktika Palmer Takımadaları'nda yaşayan üç penguen "
        "türünün (Adelie, Chinstrap ve Gentoo) ve cinsiyet etkeninin (Dişi, Erkek) vücut kütlesi (gram) üzerindeki ana "
        "etkileri ile etkileşim etkisi incelenmiştir.",
        first_line_indent=0.75
    )
    add_rich_p(
        doc,
        [
            "Her iki araştırmada da parametrik varyans analizine geçilmeden önce gerekli varsayımlar (normallik ve grup "
            "varyanslarının homojenliği) ilgili sıfır (",
            ("H", {"italic": True}), ("0", {"sub": True}),
            ") ve karşıt (",
            ("H", {"italic": True}), ("s", {"sub": True}),
            ") hipotezleri açıkça belirtilerek test edilmiş; anlamlı ",
            ("F", {"italic": True}),
            " değerleri elde edildiğinde çoklu karşılaştırma (Post-Hoc: LSD, Student-Newman-Keuls ve Tahmini Marjinal Ortalamalar) "
            "analizleri ile farklılığın kaynağı belirlenmiştir."
        ]
    )

    # =========================================================================
    # 4. ARAŞTIRMA 1: TEK YÖNLÜ ANOVA
    # =========================================================================
    add_heading_1(doc, "B. ARAŞTIRMA 1: TEK YÖNLÜ VARYANS ANALİZİ (ONE-WAY ANOVA)", page_break=True)

    add_heading_2(doc, "B.1. Araştırma Problemi ve Deney Düzeni")
    add_rich_p(
        doc,
        [
            "Video oyunu endüstrisinde oyunların eleştirmenler tarafından değerlendirilmesi (Metascore, 0–100 ölçeği), hem tüketici "
            "tercihleri hem de yayıncı firmaların kalite algısı açısından kritik bir göstergedir. Bu araştırmanın amacı, Steam "
            "platformunda yer alan oyunların Metascore eleştirmen puanlarının oyun yayıncısına göre %95 güven düzeyinde (",
            ("α", {"italic": True}), " = 0,05) istatistiksel olarak anlamlı bir farklılık gösterip göstermediğini belirlemektir."
        ]
    )
    add_bullet(doc, "Deney Düzeni: ", "Tamamen Rasgele Deney Düzeni (Tek Yönlü Varyans Analizi / One-Way ANOVA).")
    add_bullet(doc, "Bağımsız Değişken (Etken): ", [
        "Oyun Yayıncısı — ", ("k", {"italic": True}), " = 4 düzey: (1) Electronic Arts, (2) Ubisoft, (3) SEGA, (4) Square Enix."
    ])
    add_bullet(doc, "Bağımlı Değişken (Yanıt): ", "Metascore Eleştirmen Puanı (0–100 arası sürekli sayısal ölçek).")
    add_bullet(doc, "Örneklem Yapısı: ", [
        "Her yayıncı grubundan bağımsız olarak seçilmiş ", ("n", {"italic": True}), ("i", {"sub": True, "italic": True}),
        " = 25 oyun olmak üzere toplam ", ("N", {"italic": True}), " = 100 gözlem (dengeli tasarım)."
    ])

    p_mod1 = add_body_p(doc, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=6)
    style_run(p_mod1.add_run("Matematiksel Model:  "), bold=True, color=NAVY)
    add_rich_runs(p_mod1, [
        ("Y", {"italic": True}), ("ij", {"sub": True, "italic": True}),
        " = ", ("μ", {"italic": True}), " + ", ("τ", {"italic": True}), ("i", {"sub": True, "italic": True}),
        " + ", ("ε", {"italic": True}), ("ij", {"sub": True, "italic": True}),
        ("     (i = 1, 2, 3, 4 ;  j = 1, 2, ..., 25 ;  ε", {"size": 10, "color": MUTED_GRAY}),
        ("ij", {"size": 10, "sub": True, "color": MUTED_GRAY}),
        (" ~ N(0, σ", {"size": 10, "color": MUTED_GRAY}),
        ("2", {"size": 10, "sup": True, "color": MUTED_GRAY}),
        ("))", {"size": 10, "color": MUTED_GRAY}),
    ])

    add_heading_2(doc, "B.2. Betimsel İstatistikler")
    add_body_p(
        doc,
        "Dört oyun yayıncısına ait Metascore eleştirmen puanlarının SPSS Explore betimsel istatistik çıktıları ve her bir "
        "yayıncıya ilişkin veri tanıtımları aşağıda sırasıyla sunulmuştur.",
        first_line_indent=0.75
    )

    # Publisher 1: Electronic Arts (Left: text, Right: SPSS PNG)
    add_side_by_side_text_and_image(
        doc,
        "Electronic Arts",
        [
            "Electronic Arts yayıncısına ait 25 oyunun Metascore eleştirmen puanı ortalaması 82,88 (standart hata = 1,271) "
            "olup, ortalama için %95 güven aralığı [80,26; 85,50] olarak hesaplanmıştır. Grubun medyanı 84,00, standart sapması "
            "6,353 ve varyansı 40,360'tır. Puanlar 65 ile 94 arasında değişmektedir (açıklık = 29; çeyrekler arası açıklık = 9). "
            "Çarpıklık (-0,866) ve basıklık (1,426) değerleri dağılımın hafif sola çarpık ancak normale yakın bir yapı sergilediğini "
            "göstermektedir. Electronic Arts, dört yayıncı arasında en yüksek ortalama puana sahip gruptur."
        ],
        os.path.join(PNG_1, "01_Descriptives_Electronic_Arts.png"),
        "Şekil 1a. Electronic Arts Betimsel İstatistikler (SPSS)"
    )

    # Publisher 2: Ubisoft
    add_side_by_side_text_and_image(
        doc,
        "Ubisoft",
        [
            "Ubisoft yayıncısına ait 25 oyunun Metascore eleştirmen puanı ortalaması 76,80 (standart hata = 1,918) olup, "
            "ortalama için %95 güven aralığı [72,84; 80,76] aralığındadır. Grubun medyanı 78,00, standart sapması 9,592 ve "
            "varyansı 92,000 olarak elde edilmiştir. En düşük puan 54, en yüksek puan 92 olup açıklık 38 ve çeyrekler arası "
            "açıklık 10'dur. Çarpıklık (-0,697) ve basıklık (0,485) katsayıları dağılımın simetriye yakın olduğunu göstermektedir."
        ],
        os.path.join(PNG_1, "02_Descriptives_Ubisoft.png"),
        "Şekil 1b. Ubisoft Betimsel İstatistikler (SPSS)"
    )

    # Publisher 3: SEGA
    add_side_by_side_text_and_image(
        doc,
        "SEGA",
        [
            "SEGA yayıncısına ait 25 oyunun Metascore eleştirmen puanı ortalaması 77,16 (standart hata = 1,942) ve ortalama "
            "için %95 güven aralığı [73,15; 81,17] olarak bulunmuştur. Medyan değeri 78,00, standart sapması 9,711 ve varyansı "
            "94,307'dir. Puanlar 56 ile 93 arasında dağılmaktadır (açıklık = 37; çeyrekler arası açıklık = 15). Çarpıklık (-0,468) "
            "ve basıklık (-0,016) değerleri sıfıra oldukça yakın olup dağılımın normal dağılıma yüksek uyum gösterdiğine işaret "
            "etmektedir."
        ],
        os.path.join(PNG_1, "03_Descriptives_SEGA.png"),
        "Şekil 1c. SEGA Betimsel İstatistikler (SPSS)"
    )

    # Publisher 4: Square Enix
    add_side_by_side_text_and_image(
        doc,
        "Square Enix",
        [
            "Square Enix yayıncısına ait 25 oyunun Metascore eleştirmen puanı ortalaması 74,76 (standart hata = 1,239) olup, "
            "ortalama için %95 güven aralığı [72,20; 77,32] şeklindedir. Grubun medyanı 75,00, standart sapması 6,193 ve varyansı "
            "38,357 olarak hesaplanmıştır. Gözlenen en düşük puan 59, en yüksek puan 84'tür (açıklık = 25; çeyrekler arası açıklık = 10). "
            "Çarpıklık (-0,514) ve basıklık (0,214) değerleri normal dağılımla uyumludur. Square Enix, en düşük standart sapmaya "
            "ve en düşük ortalama puana sahip gruptur."
        ],
        os.path.join(PNG_1, "04_Descriptives_Square_Enix.png"),
        "Şekil 1d. Square Enix Betimsel İstatistikler (SPSS)"
    )

    add_heading_2(doc, "B.3. Varsayım Kontrolleri")
    add_assumptions_intro(doc, "Tek Yönlü Varyans Analizi (One-Way ANOVA)", "Stem-and-Leaf ve Normal Q-Q grafikleri")

    add_heading_3(doc, "B.3.1. Normallik Varsayımı")
    add_body_p(
        doc,
        "Her bir oyun yayıncısı alt grubunun Metascore eleştirmen puanlarının normal dağılıma uygunluğunu sınamak amacıyla "
        "aşağıdaki hipotezler kurulmuştur:",
        first_line_indent=0.75
    )

    add_hypothesis_box(
        doc,
        "Araştırma 1 — Normallik Varsayımı Hipotezleri (α = 0,05)",
        [
            ("H", "0", ": Her bir oyun yayıncısı grubuna ait Metascore eleştirmen puanları ile normal dağılım arasında fark yoktur."),
            ("H", "s", ": Her bir oyun yayıncısı grubuna ait Metascore eleştirmen puanları ile normal dağılım arasında fark vardır."),
        ]
    )

    add_figure(
        doc,
        os.path.join(PNG_1, "05_Tests_of_Normality.png"),
        "Şekil 2. Oyun Yayıncılarına Göre Metascore Puanları Normallik Testi Sonuçları (SPSS Çıktısı)",
        width_cm=15.0
    )

    add_rich_p(
        doc,
        [
            "Her bir gruptaki gözlem sayısı ", ("n", {"italic": True}), " = 25 < 50 olduğundan normallik değerlendirmesinde "
            "en uygun test olan Shapiro-Wilk testi esas alınmıştır. Şekil 2'deki SPSS çıktısına göre Electronic Arts (",
            ("p", {"italic": True}), " = 0,211), Ubisoft (", ("p", {"italic": True}), " = 0,227), SEGA (",
            ("p", {"italic": True}), " = 0,546) ve Square Enix (", ("p", {"italic": True}), " = 0,606) gruplarının tamamında ",
            ("p", {"italic": True}), " > 0,05 elde edilmiştir. Bu sonuçlara göre ",
            ("H", {"italic": True}), ("0", {"sub": True}),
            " hipotezi reddedilemez; %95 güven düzeyinde dört oyun yayıncısı grubunun tamamında Metascore eleştirmen puanları "
            "ile normal dağılım arasında istatistiksel olarak anlamlı bir fark yoktur (normallik varsayımı sağlanmaktadır)."
        ]
    )

    add_body_p(
        doc,
        "Normallik varsayımı, Şekil 3'te her bir yayıncı için yan yana sunulan Dal-Yaprak (Stem-and-Leaf) ve Normal Q-Q "
        "grafikleriyle de görsel olarak desteklenmektedir. Tüm yayıncı gruplarında gözlenen puanların teorik normal dağılım "
        "doğrusu etrafında yoğunlaştığı ve dal-yaprak dağılımlarının tek tepeli, normale yakın bir yapı sergilediği görülmektedir.",
        first_line_indent=0.75
    )

    add_figure_grid(
        doc,
        [
            (os.path.join(PNG_1, "06_Stem_and_Leaf_Electronic_Arts.png"), "(a) Electronic Arts Stem-and-Leaf"),
            (os.path.join(PNG_1, "10_QQ_Plot_Electronic_Arts.png"), "(b) Electronic Arts Normal Q-Q"),
            (os.path.join(PNG_1, "07_Stem_and_Leaf_Ubisoft.png"), "(c) Ubisoft Stem-and-Leaf"),
            (os.path.join(PNG_1, "11_QQ_Plot_Ubisoft.png"), "(d) Ubisoft Normal Q-Q"),
            (os.path.join(PNG_1, "08_Stem_and_Leaf_SEGA.png"), "(e) SEGA Stem-and-Leaf"),
            (os.path.join(PNG_1, "12_QQ_Plot_SEGA.png"), "(f) SEGA Normal Q-Q"),
            (os.path.join(PNG_1, "09_Stem_and_Leaf_Square_Enix.png"), "(g) Square Enix Stem-and-Leaf"),
            (os.path.join(PNG_1, "13_QQ_Plot_Square_Enix.png"), "(h) Square Enix Normal Q-Q"),
        ],
        cols=2,
        caption="Şekil 3. Oyun Yayıncılarına Göre Metascore Puanları Stem-and-Leaf ve Normal Q-Q Grafikleri",
        img_width_cm=7.3
    )

    add_heading_3(doc, "B.3.2. Grup Varyanslarının Homojenliği (Levene Testi)")
    add_body_p(
        doc,
        "Dört oyun yayıncısı grubunun Metascore puanlarına ait varyanslarının homojenliğini sınamak amacıyla Levene testi "
        "uygulanmış ve aşağıdaki hipotezler kurulmuştur:",
        first_line_indent=0.75
    )

    add_hypothesis_box(
        doc,
        "Araştırma 1 — Grup Varyanslarının Homojenliği (Levene Testi) Hipotezleri (α = 0,05)",
        [
            ("H", "0", ": Oyun yayıncısı gruplarının Metascore eleştirmen puanlarına ait varyansları arasında fark yoktur."),
            ("H", "s", ": En az iki oyun yayıncısı grubunun Metascore eleştirmen puanlarına ait varyansları arasında fark vardır."),
        ]
    )

    add_figure(
        doc,
        os.path.join(PNG_1, "17_Test_of_Homogeneity_of_Variances.png"),
        "Şekil 4. Oyun Yayıncıları İçin Levene Varyans Homojenliği Testi Sonucu (SPSS Çıktısı)",
        width_cm=12.5
    )

    add_rich_p(
        doc,
        [
            "Şekil 4'teki Levene testi sonucuna göre ",
            ("F", {"italic": True}), "(3, 96) = 1,970 ve ", ("p", {"italic": True}), " = 0,124 > ", ("α", {"italic": True}),
            " = 0,05 olarak elde edilmiştir. Bu nedenle ",
            ("H", {"italic": True}), ("0", {"sub": True}),
            " hipotezi reddedilemez. %95 güven düzeyinde oyun yayıncısı gruplarının varyansları arasında istatistiksel olarak "
            "anlamlı bir fark yoktur; grup varyanslarının homojenliği varsayımı sağlanmaktadır. Normallik ve varyans homojenliği "
            "varsayımlarının her ikisi de sağlandığından Tek Yönlü Varyans Analizi uygulanmıştır."
        ]
    )

    add_heading_2(doc, "B.4. Tek Yönlü ANOVA Hipotezleri ve Sonuçları")
    add_hypothesis_box(
        doc,
        "Araştırma 1 — Tek Yönlü Varyans Analizi Hipotezleri (α = 0,05)",
        [
            ("H", "0", [
                ": ", ("μ", {"italic": True}), ("1", {"sub": True}), " = ",
                ("μ", {"italic": True}), ("2", {"sub": True}), " = ",
                ("μ", {"italic": True}), ("3", {"sub": True}), " = ",
                ("μ", {"italic": True}), ("4", {"sub": True}),
                "  (Oyun yayıncısı gruplarının ortalama Metascore eleştirmen puanları arasında fark yoktur.)"
            ]),
            ("H", "s", ": En az iki oyun yayıncısı grubunun ortalama Metascore eleştirmen puanları arasında fark vardır."),
        ]
    )

    add_figure(
        doc,
        os.path.join(PNG_1, "14_OneWay_ANOVA.png"),
        "Şekil 5. Oyun Yayıncılarına Göre Tek Yönlü Varyans Analizi (ANOVA) Tablosu (SPSS Çıktısı)",
        width_cm=14.8
    )

    add_rich_p(
        doc,
        [
            "Şekil 5'teki Tek Yönlü ANOVA tablosu incelendiğinde; gruplar arası kareler toplamı ",
            ("KT", {"italic": True}), ("GA", {"sub": True}), " = 910,440 (", ("sd", {"italic": True}), " = 3; ",
            ("KO", {"italic": True}), ("GA", {"sub": True}), " = 303,480), grup içi (hata) kareler toplamı ",
            ("KT", {"italic": True}), ("Gİ", {"sub": True}), " = 6360,560 (", ("sd", {"italic": True}), " = 96; ",
            ("KO", {"italic": True}), ("Gİ", {"sub": True}), " = 66,256) ve toplam kareler toplamı ",
            ("KT", {"italic": True}), ("T", {"sub": True}), " = 7271,000 (", ("sd", {"italic": True}),
            " = 99) olarak hesaplanmıştır. Elde edilen test istatistiği ",
            ("F", {"italic": True}), "(3, 96) = 4,580 ve anlamlılık düzeyi ",
            ("p", {"italic": True}), " = 0,005 < ", ("α", {"italic": True}), " = 0,05 olduğundan ",
            ("H", {"italic": True}), ("0", {"sub": True}),
            " hipotezi reddedilir. Buna göre, %95 güven düzeyinde en az iki oyun yayıncısının ortalama Metascore eleştirmen "
            "puanları arasında istatistiksel olarak anlamlı bir fark vardır."
        ]
    )

    add_heading_2(doc, "B.5. Çoklu Karşılaştırma (Post-Hoc) Analizleri")
    add_rich_p(
        doc,
        [
            "Tek Yönlü ANOVA sonucunda ", ("H", {"italic": True}), ("0", {"sub": True}),
            " hipotezi reddedildiğinden, anlamlı farkın hangi yayıncı çiftlerinden kaynaklandığını belirlemek amacıyla "
            "sırasıyla LSD (Least Significant Difference) çoklu karşılaştırma testi ve Student-Newman-Keuls (SNK) homojen "
            "alt kümeler testi uygulanmıştır."
        ]
    )

    # LSD Table -> LSD Comment right below
    add_figure(
        doc,
        os.path.join(PNG_1, "15_PostHoc_Multiple_Comparisons_LSD.png"),
        "Şekil 6. Oyun Yayıncıları İçin LSD Çoklu Karşılaştırma Tablosu (SPSS Çıktısı)",
        width_cm=15.5
    )

    add_rich_p(
        doc,
        [
            ("LSD Testi Yorumu: ", {"bold": True}),
            "Şekil 6'daki LSD ikili karşılaştırma tablosuna göre Electronic Arts'ın ortalama Metascore puanı (82,88), "
            "Ubisoft'tan (76,80; fark = 6,080; ", ("p", {"italic": True}), " = 0,010), SEGA'dan (77,16; fark = 5,720; ",
            ("p", {"italic": True}), " = 0,015) ve Square Enix'ten (74,76; fark = 8,120; ", ("p", {"italic": True}),
            " = 0,001) %95 güven düzeyinde istatistiksel olarak anlamlı biçimde daha yüksektir. Buna karşın Ubisoft–SEGA (",
            ("p", {"italic": True}), " = 0,876), Ubisoft–Square Enix (", ("p", {"italic": True}),
            " = 0,378) ve SEGA–Square Enix (", ("p", {"italic": True}),
            " = 0,300) yayıncı çiftlerinin ortalama puanları arasında istatistiksel olarak anlamlı bir fark yoktur (",
            ("p", {"italic": True}), " > 0,05)."
        ]
    )

    # SNK Table -> SNK Comment right below
    add_figure(
        doc,
        os.path.join(PNG_1, "16_Homogeneous_Subsets_SNK.png"),
        "Şekil 7. Student-Newman-Keuls (SNK) Homojen Alt Kümeler Tablosu (SPSS Çıktısı)",
        width_cm=14.2
    )

    add_rich_p(
        doc,
        [
            ("Student-Newman-Keuls (SNK) Testi Yorumu: ", {"bold": True}),
            "Şekil 7'deki SNK homojen alt kümeler tablosu, dört oyun yayıncısını ", ("α", {"italic": True}),
            " = 0,05 anlamlılık düzeyinde iki farklı homojen alt kümeye ayırmıştır. 1. Alt Küme (",
            ("p", {"italic": True}), " = 0,552) kendi aralarında anlamlı fark bulunmayan Square Enix (74,76), Ubisoft (76,80) "
            "ve SEGA (77,16) yayıncılarından oluşurken; Electronic Arts (82,88) tek başına 2. Alt Kümede (",
            ("p", {"italic": True}), " = 1,000) yer almıştır. SNK testi sonuçları LSD testi bulgularıyla birebir örtüşmektedir."
        ]
    )

    add_heading_2(doc, "B.6. Araştırma 1 Sonuç ve Değerlendirme")
    add_rich_p(
        doc,
        [
            "Steam platformundaki 100 oyuna ait Metascore eleştirmen puanları üzerinde gerçekleştirilen Tek Yönlü Varyans Analizi "
            "sonucunda (", ("F", {"italic": True}), "(3, 96) = 4,580; ", ("p", {"italic": True}),
            " = 0,005 < 0,05), en az bir oyun yayıncısının diğer oyun yayıncılarından %95 güven düzeyinde istatistiksel olarak "
            "anlamlı biçimde farklı olduğu belirlenmiştir. Uygulanan LSD ve Student-Newman-Keuls (SNK) çoklu karşılaştırma "
            "testleri, bu farkın Electronic Arts yayıncısının diğer üç yayıncıya (Ubisoft, SEGA ve Square Enix) kıyasla anlamlı "
            "derecede daha yüksek ortalama Metascore puanına sahip olmasından kaynaklandığını; Ubisoft, SEGA ve Square Enix "
            "yayıncılarının ise kendi aralarında istatistiksel olarak benzer bir performans sergilediğini ortaya koymuştur."
        ]
    )

    # =========================================================================
    # 5. ARAŞTIRMA 2: İKİ ETKENLİ DENEY DÜZENİ (2x3 FAKTÖRİYEL ANOVA)
    # =========================================================================
    add_heading_1(doc, "C. ARAŞTIRMA 2: ÇOK ETKENLİ (İKİ ETKENLİ / 2×3) DENEY DÜZENİ", page_break=True)

    add_heading_2(doc, "C.1. Araştırma Problemi ve Deney Düzeni")
    add_rich_p(
        doc,
        [
            "Biyolojik ve ekolojik araştırmalarda canlıların fiziksel özellikleri hem türler arası genetik farklılıklardan hem de "
            "eşeysel dimorfizmden (cinsiyet farkından) etkilenmektedir. Bu araştırmada, Antarktika Palmer Takımadaları'nda gözlemlenen "
            "penguenlerin vücut kütleleri (gram) üzerinde Cinsiyet ve Penguen Türü etkenlerinin ayrı ayrı ana etkileri ile iki etkenin "
            "ortak (etkileşim) etkisinin istatistiksel olarak anlamlı olup olmadığı İki Etkenli Varyans Analizi (Two-Way ANOVA) ile "
            "incelenmiştir. Tüm hipotez testleri %95 güven düzeyinde (", ("α", {"italic": True}),
            " = 0,05) yürütülmüş olup, penguen türleri arasındaki morfolojik farklılıklar ve eşeysel dimorfizm nedeniyle analiz "
            "sonucunda hem penguen türü ve cinsiyet ana etkilerinin hem de cinsiyet × tür etkileşiminin anlamlı çıkması beklenmektedir."
        ]
    )
    add_bullet(doc, "Deney Düzeni: ", "İki Etkenli (2 × 3 Faktöriyel) Deney Düzeni.")
    add_bullet(doc, "A Etkeni (Cinsiyet): ", [
        ("a", {"italic": True}), " = 2 düzey — Dişi (", ("n", {"italic": True}), " = 165) ve Erkek (", ("n", {"italic": True}), " = 168)."
    ])
    add_bullet(doc, "B Etkeni (Penguen Türü): ", [
        ("b", {"italic": True}), " = 3 düzey — Adelie (", ("n", {"italic": True}), " = 146), Chinstrap (",
        ("n", {"italic": True}), " = 68) ve Gentoo (", ("n", {"italic": True}), " = 119)."
    ])
    add_bullet(doc, "Bağımlı Değişken (Yanıt): ", "Vücut Kütlesi (gram).")
    add_bullet(doc, "Örneklem Yapısı: ", [
        "Toplam ", ("N", {"italic": True}), " = 333 penguen, 2 × 3 = 6 alt grup (eksik gözlem bulunmamaktadır)."
    ])

    p_mod2 = add_body_p(doc, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=4, space_after=6)
    style_run(p_mod2.add_run("Matematiksel Model:  "), bold=True, color=NAVY)
    add_rich_runs(p_mod2, [
        ("Y", {"italic": True}), ("ijk", {"sub": True, "italic": True}),
        " = ", ("μ", {"italic": True}), " + ", ("α", {"italic": True}), ("i", {"sub": True, "italic": True}),
        " + ", ("β", {"italic": True}), ("j", {"sub": True, "italic": True}),
        " + (", ("αβ", {"italic": True}), ")", ("ij", {"sub": True, "italic": True}),
        " + ", ("ε", {"italic": True}), ("ijk", {"sub": True, "italic": True}),
        ("     (i = 1, 2 ;  j = 1, 2, 3 ;  ε", {"size": 10, "color": MUTED_GRAY}),
        ("ijk", {"size": 10, "sub": True, "color": MUTED_GRAY}),
        (" ~ N(0, σ", {"size": 10, "color": MUTED_GRAY}),
        ("2", {"size": 10, "sup": True, "color": MUTED_GRAY}),
        ("))", {"size": 10, "color": MUTED_GRAY}),
    ])

    add_heading_2(doc, "C.2. Örneklem Dağılımı ve Betimsel İstatistikler")
    add_body_p(
        doc,
        "Altı farklı Cinsiyet × Penguen Türü kombinasyonuna ait vücut kütlesi (gram) betimsel istatistikleri Şekil 8'de "
        "sunulmuştur.",
        first_line_indent=0.75
    )

    add_figure(
        doc,
        os.path.join(PNG_2, "27_ANOVA2_Descriptive_Statistics.png"),
        "Şekil 8. Cinsiyet ve Penguen Türüne Göre Vücut Kütlesi Betimsel İstatistikleri (SPSS Çıktısı)",
        width_cm=13.5
    )

    add_body_p(
        doc,
        "Şekil 8 incelendiğinde, genel ortalama vücut kütlesinin 4207,06 g (standart sapma = 805,22 g) olduğu görülmektedir. "
        "Cinsiyet bazında erkek penguenlerin (4545,68 g) dişi penguenlerden (3862,27 g) daha ağır olduğu; tür bazında ise "
        "Gentoo penguenlerinin (5092,44 g) hem Adelie (3706,16 g) hem de Chinstrap (3733,09 g) türlerinden belirgin biçimde "
        "daha yüksek kütleye sahip olduğu dikkat çekmektedir. Hücre ortalamaları açısından en ağır grup Gentoo Erkek "
        "(5484,84 g), en hafif grup ise Adelie Dişi (3368,84 g) olarak öne çıkmaktadır.",
        first_line_indent=0.75
    )

    add_heading_2(doc, "C.3. Varsayım Kontrolleri")
    add_assumptions_intro(doc, "İki Etkenli Varyans Analizi (Two-Way ANOVA)", "Normal Q-Q grafikleri ve Kutu Grafiği (Boxplot)")

    add_heading_3(doc, "C.3.1. Normallik Varsayımı")
    add_body_p(
        doc,
        "İki etkenli varyans analizinde normallik varsayımı, iki etkenin çaprazlanmasıyla oluşan tüm alt gruplar (6 hücre) "
        "için ayrı ayrı incelenmiştir. Normallik testi öncesinde kurulan sıfır ve karşıt hipotezler aşağıda sunulmuştur:",
        first_line_indent=0.75
    )

    add_hypothesis_box(
        doc,
        "Araştırma 2 — Normallik Varsayımı Hipotezleri (α = 0,05)",
        [
            ("H", "0", ": Cinsiyet × Penguen Türü alt gruplarına ait vücut kütlesi (gram) verileri ile normal dağılım arasında fark yoktur."),
            ("H", "s", ": Cinsiyet × Penguen Türü alt gruplarına ait vücut kütlesi (gram) verileri ile normal dağılım arasında fark vardır."),
        ]
    )

    add_figure(
        doc,
        os.path.join(PNG_2, "03_Explore_Tests_of_Normality.png"),
        "Şekil 9. Alt Gruplara Göre Vücut Kütlesi Normallik Testi Sonuçları (SPSS Çıktısı)",
        width_cm=15.0
    )

    add_rich_p(
        doc,
        [
            "Şekil 9'daki normallik testi tablosu incelendiğinde, alt grupların örneklem büyüklüklerine göre en uygun testler "
            "esas alınmıştır. Gözlem sayısı ", ("n", {"italic": True}), " ≥ 50 olan dört grupta Kolmogorov-Smirnov testi en uygun "
            "test olup Adelie×Dişi (", ("n", {"italic": True}), " = 73; ", ("p", {"italic": True}), " = 0,200), Adelie×Erkek (",
            ("n", {"italic": True}), " = 73; ", ("p", {"italic": True}), " = 0,200), Gentoo×Dişi (", ("n", {"italic": True}),
            " = 58; ", ("p", {"italic": True}), " = 0,200) ve Gentoo×Erkek (", ("n", {"italic": True}), " = 61; ",
            ("p", {"italic": True}), " = 0,200) gruplarının tamamında ", ("p", {"italic": True}), " > 0,05 elde edilmiştir. "
            "Gözlem sayısı ", ("n", {"italic": True}), " < 50 olan iki grupta ise Shapiro-Wilk testi en uygun test olup "
            "Chinstrap×Dişi (", ("n", {"italic": True}), " = 34; ", ("p", {"italic": True}), " = 0,306) ve Chinstrap×Erkek (",
            ("n", {"italic": True}), " = 34; ", ("p", {"italic": True}), " = 0,891) gruplarında da ", ("p", {"italic": True}),
            " > 0,05 bulunmuştur. Dolayısıyla ", ("H", {"italic": True}), ("0", {"sub": True}),
            " hipotezi reddedilemez; %95 güven düzeyinde tüm alt gruplarda vücut kütlesi verileri ile normal dağılım arasında "
            "istatistiksel olarak anlamlı bir fark yoktur (normallik varsayımı sağlanmaktadır)."
        ]
    )

    add_figure_grid(
        doc,
        [
            (os.path.join(PNG_2, "10_Normal_QQ_Adelie_Disi.png"), "(a) Adelie × Dişi"),
            (os.path.join(PNG_2, "11_Normal_QQ_Adelie_Erkek.png"), "(b) Adelie × Erkek"),
            (os.path.join(PNG_2, "12_Normal_QQ_Chinstrap_Disi.png"), "(c) Chinstrap × Dişi"),
            (os.path.join(PNG_2, "13_Normal_QQ_Chinstrap_Erkek.png"), "(d) Chinstrap × Erkek"),
            (os.path.join(PNG_2, "14_Normal_QQ_Gentoo_Disi.png"), "(e) Gentoo × Dişi"),
            (os.path.join(PNG_2, "15_Normal_QQ_Gentoo_Erkek.png"), "(f) Gentoo × Erkek"),
        ],
        cols=3,
        caption="Şekil 10. Alt Gruplara Göre Vücut Kütlesi Normal Q-Q Grafikleri",
        img_width_cm=4.9
    )

    add_figure(
        doc,
        os.path.join(PNG_2, "22_Boxplot.png"),
        "Şekil 11. Alt Gruplara Göre Vücut Kütlesi Kutu Grafiği (Boxplot — SPSS Çıktısı)",
        width_cm=12.5
    )

    add_body_p(
        doc,
        "Şekil 10'daki Normal Q-Q grafiklerinde noktaların diyagonal doğru boyunca dizildiği, Şekil 11'deki kutu grafiğinde "
        "ise yalnızca Chinstrap×Dişi (gözlem 93) ve Chinstrap×Erkek (gözlem 257) gruplarında birer adet hafif uç değer "
        "bulunduğu ancak bunların normallik varsayımını bozmadığı görülmektedir.",
        first_line_indent=0.75
    )

    add_heading_3(doc, "C.3.2. Grup Varyanslarının Homojenliği (Levene Testi)")
    add_hypothesis_box(
        doc,
        "Araştırma 2 — Grup Varyanslarının Homojenliği (Levene Testi) Hipotezleri (α = 0,05)",
        [
            ("H", "0", ": Alt grupların vücut kütlesi (gram) hata varyansları arasında fark yoktur."),
            ("H", "s", ": En az iki alt grubun vücut kütlesi (gram) hata varyansları arasında fark vardır."),
        ]
    )

    add_figure(
        doc,
        os.path.join(PNG_2, "24_ANOVA1_Levenes_Test.png"),
        "Şekil 12. Hata Varyanslarının Eşitliği İçin Levene Testi Sonucu (SPSS Çıktısı)",
        width_cm=10.5
    )

    add_rich_p(
        doc,
        [
            "Şekil 12'deki Levene testi sonucuna göre ", ("F", {"italic": True}), "(5, 327) = 1,524 ve ",
            ("p", {"italic": True}), " = 0,182 > ", ("α", {"italic": True}), " = 0,05 olduğundan ",
            ("H", {"italic": True}), ("0", {"sub": True}),
            " hipotezi reddedilemez. %95 güven düzeyinde alt grupların hata varyansları arasında istatistiksel olarak anlamlı "
            "bir fark yoktur (varyans homojenliği varsayımı sağlanmıştır). Normallik ve varyans homojenliği varsayımlarının her "
            "ikisi de sağlandığından İki Etkenli Varyans Analizi uygulanmıştır."
        ]
    )

    add_heading_2(doc, "C.4. İki Yönlü Varyans Analizi Hipotezleri ve Sonuçları")
    add_body_p(
        doc,
        "İki etkenli deney düzeninde Cinsiyet ana etkisi, Penguen Türü ana etkisi ve Cinsiyet × Penguen Türü etkileşim etkisi "
        "için üç ayrı hipotez çifti kurulmuştur:",
        first_line_indent=0.75
    )

    add_hypothesis_box(
        doc,
        "Araştırma 2 — İki Yönlü Varyans Analizi Hipotezleri (α = 0,05)",
        [
            ("H", "0A", ": Cinsiyet gruplarının ortalama vücut kütleleri arasında fark yoktur."),
            ("H", "sA", ": Cinsiyet gruplarının ortalama vücut kütleleri arasında fark vardır."),
            ("H", "0B", ": Penguen türlerinin ortalama vücut kütleleri arasında fark yoktur."),
            ("H", "sB", ": En az iki penguen türünün ortalama vücut kütleleri arasında fark vardır."),
            ("H", "0AB", ": Cinsiyet ve penguen türü etkenlerinin vücut kütlesi üzerindeki ortak (etkileşim) etkileri arasında fark yoktur."),
            ("H", "sAB", ": Cinsiyet ve penguen türü etkenlerinin vücut kütlesi üzerindeki ortak (etkileşim) etkileri arasında fark vardır."),
        ]
    )

    add_figure(
        doc,
        os.path.join(PNG_2, "29_ANOVA2_Tests_of_Between_Subjects_Effects.png"),
        "Şekil 13. İki Yönlü Varyans Analizi (Tests of Between-Subjects Effects — SPSS Çıktısı)",
        width_cm=15.5
    )

    add_rich_p(
        doc,
        [
            "Şekil 13'teki İki Yönlü ANOVA tablosuna göre kurulan genel model %95 güven düzeyinde istatistiksel olarak anlamlıdır (",
            ("F", {"italic": True}), "(5, 327) = 384,338; ", ("p", {"italic": True}), " < 0,001) ve tablo dipnotunda yer alan "
            "determinasyon katsayısına göre penguenlerin vücut kütlesindeki toplam değişkenliğin %85,5'ini (",
            ("R", {"italic": True}), ("2", {"sup": True}), " = 0,855; Düzeltilmiş ",
            ("R", {"italic": True}), ("2", {"sup": True}),
            " = 0,852) açıklamaktadır. Her bir etkenin hipotez testi sonuçları aşağıda açıkça özetlenmiştir:"
        ]
    )
    add_bullet(doc, "Cinsiyet Ana Etkisi: ", [
        ("F", {"italic": True}), "(1, 327) = 311,838; ", ("p", {"italic": True}), " < 0,001 < 0,05 olduğundan ",
        ("cinsiyet ana etkisine ilişkin sıfır hipotezi (", {"bold": True}),
        ("H", {"bold": True, "italic": True}), ("0A", {"bold": True, "sub": True}),
        (": \"Cinsiyet gruplarının ortalama vücut kütleleri arasında fark yoktur\") reddedilir", {"bold": True}),
        " ve karşıt hipotez (", ("H", {"italic": True}), ("sA", {"sub": True}),
        ") kabul edilir. %95 güven düzeyinde cinsiyet gruplarının ortalama vücut kütleleri arasında istatistiksel olarak anlamlı bir fark vardır."
    ])
    add_bullet(doc, "Penguen Türü Ana Etkisi: ", [
        ("F", {"italic": True}), "(2, 327) = 746,924; ", ("p", {"italic": True}), " < 0,001 < 0,05 olduğundan ",
        ("penguen türü ana etkisine ilişkin sıfır hipotezi (", {"bold": True}),
        ("H", {"bold": True, "italic": True}), ("0B", {"bold": True, "sub": True}),
        (": \"Penguen türlerinin ortalama vücut kütleleri arasında fark yoktur\") reddedilir", {"bold": True}),
        " ve karşıt hipotez (", ("H", {"italic": True}), ("sB", {"sub": True}),
        ") kabul edilir. %95 güven düzeyinde en az iki penguen türünün ortalama vücut kütleleri arasında istatistiksel olarak anlamlı bir fark vardır."
    ])
    add_bullet(doc, "Cinsiyet × Penguen Türü Etkileşim Etkisi: ", [
        ("F", {"italic": True}), "(2, 327) = 8,757; ", ("p", {"italic": True}), " < 0,001 < 0,05 olduğundan ",
        ("etkileşim etkisine ilişkin sıfır hipotezi (", {"bold": True}),
        ("H", {"bold": True, "italic": True}), ("0AB", {"bold": True, "sub": True}),
        (": \"Cinsiyet ve penguen türü etkenlerinin vücut kütlesi üzerindeki ortak (etkileşim) etkileri arasında fark yoktur\") reddedilir", {"bold": True}),
        " ve karşıt hipotez (", ("H", {"italic": True}), ("sAB", {"sub": True}),
        ") kabul edilir. %95 güven düzeyinde cinsiyet ile penguen türü arasında vücut kütlesi üzerinde istatistiksel olarak anlamlı "
        "bir etkileşim vardır; yani cinsiyetler arasındaki ağırlık farkı penguen türlerine göre değişmektedir."
    ])

    add_heading_2(doc, "C.5. Tahmini Marjinal Ortalamalar (EMM) ve İkili Karşılaştırmalar")
    add_body_p(
        doc,
        "Ana etkilerin ve etkileşimin yönünü ayrıntılı olarak incelemek amacıyla Tahmini Marjinal Ortalamalar "
        "(Estimated Marginal Means) ve LSD ikili karşılaştırmaları her bir tablo için ayrı ayrı yorumlanmıştır.",
        first_line_indent=0.75
    )

    # C.5.1 Cinsiyet — Her tablo ayrı ve kendi açıklamasıyla
    add_heading_3(doc, "C.5.1. Cinsiyet Etkeni Karşılaştırması")
    add_figure(
        doc,
        os.path.join(PNG_2, "30_EMM_Cinsiyet_Estimates.png"),
        "Şekil 14. Cinsiyet Etkenine İlişkin Tahmini Marjinal Ortalamalar Tablosu (SPSS Çıktısı)",
        width_cm=12.5
    )
    add_body_p(
        doc,
        "Şekil 14'teki tahmini marjinal ortalamalar tablosuna göre penguen türü kontrol altında tutulduğunda dişi penguenlerin "
        "ortalama vücut kütlesi 3858,594 g (standart hata = 25,336 g; %95 güven aralığı: [3808,752; 3908,437]), erkek "
        "penguenlerin ortalama vücut kütlesi ise 4489,100 g (standart hata = 25,158 g; %95 güven aralığı: [4439,609; 4538,591]) "
        "olarak tahmin edilmiştir.",
        first_line_indent=0.75
    )

    add_figure(
        doc,
        os.path.join(PNG_2, "31_EMM_Cinsiyet_Pairwise_Comparisons.png"),
        "Şekil 15. Cinsiyet Etkenine İlişkin İkili Karşılaştırma Tablosu (LSD — SPSS Çıktısı)",
        width_cm=14.0
    )
    add_rich_p(
        doc,
        [
            "Şekil 15'teki LSD ikili karşılaştırma tablosuna göre erkek penguenler dişi penguenlerden ortalama 630,506 g "
            "(standart hata = 35,705 g) daha ağırdır. Elde edilen ", ("p", {"italic": True}),
            " < 0,001 değeri ve sıfırı içermeyen %95 güven aralığı ([560,266; 700,745]), erkek ve dişi penguenlerin vücut "
            "kütleleri arasında %95 güven düzeyinde istatistiksel olarak anlamlı bir fark olduğunu doğrulamaktadır."
        ]
    )

    # C.5.2 Penguen Türü — Her tablo ayrı ve kendi açıklamasıyla
    add_heading_3(doc, "C.5.2. Penguen Türü Etkeni Karşılaştırması")
    add_figure(
        doc,
        os.path.join(PNG_2, "33_EMM_Penguen_Turu_Estimates.png"),
        "Şekil 16. Penguen Türü Etkenine İlişkin Tahmini Marjinal Ortalamalar Tablosu (SPSS Çıktısı)",
        width_cm=12.5
    )
    add_body_p(
        doc,
        "Şekil 16'daki tahmini marjinal ortalamalar tablosu incelendiğinde; cinsiyet kontrol altında tutulduğunda Adelie "
        "türünün ortalama vücut kütlesi 3706,164 g (standart hata = 25,606 g; %95 güven aralığı: [3655,791; 3756,537]), Chinstrap "
        "türünün ortalama vücut kütlesi 3733,088 g (standart hata = 37,520 g; %95 güven aralığı: [3659,277; 3806,899]) ve Gentoo "
        "türünün ortalama vücut kütlesi 5082,289 g (standart hata = 28,371 g; %95 güven aralığı: [5026,475; 5138,102]) olarak "
        "tahmin edilmiştir.",
        first_line_indent=0.75
    )

    add_figure(
        doc,
        os.path.join(PNG_2, "34_EMM_Penguen_Turu_Pairwise_Comparisons.png"),
        "Şekil 17. Penguen Türü Etkenine İlişkin İkili Karşılaştırmalar Tablosu (LSD — SPSS Çıktısı)",
        width_cm=14.5
    )
    add_rich_p(
        doc,
        [
            "Şekil 17'deki LSD ikili karşılaştırmalar tablosuna göre Gentoo türü, hem Adelie türünden (fark = 1376,124 g; ",
            ("p", {"italic": True}), " < 0,001; %95 güven aralığı: [1300,941; 1451,308]) hem de Chinstrap türünden (fark = 1349,200 g; ",
            ("p", {"italic": True}), " < 0,001; %95 güven aralığı: [1256,663; 1441,738]) %95 güven düzeyinde istatistiksel olarak anlamlı "
            "biçimde daha ağırdır. Buna karşılık Adelie ve Chinstrap türleri arasındaki 26,924 g'lık fark istatistiksel olarak "
            "anlamlı değildir (", ("p", {"italic": True}), " = 0,554 > 0,05)."
        ]
    )

    # C.5.3 Etkileşim
    add_heading_3(doc, "C.5.3. Cinsiyet × Penguen Türü Etkileşiminin Yorumlanması")
    add_figure(
        doc,
        os.path.join(PNG_2, "36_EMM_Cinsiyet_x_Penguen_Turu.png"),
        "Şekil 18. Cinsiyet × Penguen Türü Etkileşimine Ait Tahmini Marjinal Ortalamalar (SPSS Çıktısı)",
        width_cm=13.5
    )
    add_rich_p(
        doc,
        [
            "Şekil 18'deki hücre ortalamaları, ANOVA tablosunda anlamlı çıkan etkileşim etkisinin (",
            ("F", {"italic": True}), "(2, 327) = 8,757; ", ("p", {"italic": True}),
            " < 0,001) yapısını açıkça ortaya koymaktadır. Tüm türlerde erkek penguenler dişilerden daha ağır olmakla birlikte, "
            "erkek–dişi arasındaki kütle farkı türlere göre belirgin biçimde değişmektedir:"
        ]
    )
    add_bullet(doc, "Gentoo türünde cinsiyet farkı: ", "5484,836 − 4679,741 = 805,095 g (en yüksek cinsiyet farkı).")
    add_bullet(doc, "Adelie türünde cinsiyet farkı: ", "4043,493 − 3368,836 = 674,657 g (orta düzeyde fark).")
    add_bullet(doc, "Chinstrap türünde cinsiyet farkı: ", "3938,971 − 3527,206 = 411,765 g (en düşük cinsiyet farkı).")
    add_body_p(
        doc,
        "Ayrıca dişi penguenlerde Chinstrap (3527,206 g) Adelie'den (3368,836 g) daha ağır iken, erkek penguenlerde Adelie "
        "(4043,493 g) Chinstrap'ten (3938,971 g) daha ağırdır. Bu yön değişimi ve fark büyüklüklerindeki ayrışma, anlamlı "
        "etkileşim etkisinin temel kaynağını oluşturmaktadır.",
        first_line_indent=0.75
    )

    add_heading_2(doc, "C.6. Araştırma 2 Sonuç ve Değerlendirme")
    add_rich_p(
        doc,
        [
            "333 penguen üzerinde %95 güven düzeyinde gerçekleştirilen 2 × 3 faktöriyel varyans analizi sonucunda, penguenlerin "
            "vücut kütlesi üzerinde hem penguen türünün (", ("F", {"italic": True}), "(2, 327) = 746,924; ",
            ("p", {"italic": True}), " < 0,001) hem de cinsiyetin (", ("F", {"italic": True}), "(1, 327) = 311,838; ",
            ("p", {"italic": True}), " < 0,001) istatistiksel olarak anlamlı ana etkilere sahip olduğu ve iki etken arasında "
            "anlamlı bir etkileşim (", ("F", {"italic": True}), "(2, 327) = 8,757; ", ("p", {"italic": True}),
            " < 0,001) bulunduğu tespit edilmiştir. Model, vücut kütlesindeki toplam değişkenliğin %85,5'ini (",
            ("R", {"italic": True}), ("2", {"sup": True}), " = 0,855; Düzeltilmiş ",
            ("R", {"italic": True}), ("2", {"sup": True}), " = 0,852) açıklamaktadır. Gentoo türü hem Adelie hem de Chinstrap "
            "türlerinden anlamlı biçimde daha ağır olup, erkek–dişi arasındaki ortalama ağırlık farkı en yüksek Gentoo türünde "
            "(805,10 g), en düşük ise Chinstrap türünde (411,77 g) gözlenmiştir. Elde edilen bulgular araştırma başında beklenen "
            "durumla tam olarak örtüşmektedir."
        ]
    )

    # =========================================================================
    # 6. GENEL DEĞERLENDİRME VE KAYNAKÇA
    # =========================================================================
    add_heading_1(doc, "D. GENEL DEĞERLENDİRME", page_break=True)
    add_rich_p(
        doc,
        [
            "Bu çalışmada İST367-02 İstatistiksel Yöntemler II dersi kapsamında iki farklı deney düzeni gerçek veri setleriyle "
            "IBM SPSS Statistics ortamında %95 güven düzeyinde analiz edilmiştir. İlk araştırmada Tek Yönlü ANOVA ile en az bir "
            "oyun yayıncısının diğerlerinden Metascore eleştirmen puanı bakımından anlamlı biçimde farklı olduğu (",
            ("F", {"italic": True}), "(3, 96) = 4,580; ", ("p", {"italic": True}),
            " = 0,005) gösterilmiş ve LSD ile SNK testleri sonucunda Electronic Arts'ın diğer üç yayıncıdan pozitif yönde "
            "ayrıştığı belirlenmiştir. İkinci araştırmada ise İki Etkenli Deney Düzeni ile Cinsiyet ve Penguen Türünün vücut "
            "kütlesi üzerindeki ana etkilerinin yanı sıra iki etken arasındaki etkileşimin de anlamlı olduğu (",
            ("F", {"italic": True}), "(2, 327) = 8,757; ", ("p", {"italic": True}), " < 0,001; ",
            ("R", {"italic": True}), ("2", {"sup": True}),
            " = 0,855) kanıtlanmıştır. Her iki araştırmada da normallik ve grup varyanslarının homojenliği varsayımları "
            "eksiksiz sağlanmış ve istatistiksel çıkarımların güvenilirliği doğrulanmıştır."
        ]
    )

    add_heading_1(doc, "E. KAYNAKÇA")
    refs = [
        "Bacanlı, S., & Karadağ Ataş, Ö. (2026). İST367-02 İstatistiksel Yöntemler II: Tek Yönlü Varyans Analizi Çözümlemesi (ANOVA) – Varsayım İncelemesi [Ders notu]. Hacettepe Üniversitesi, Fen Fakültesi, İstatistik Bölümü.",
        "Bacanlı, S., & Karadağ Ataş, Ö. (2026). İST367-02 İstatistiksel Yöntemler II: İki Etkenli Deney Düzeni (HUZEM) [Ders notu]. Hacettepe Üniversitesi, Fen Fakültesi, İstatistik Bölümü.",
        "Gorman, K. B., Williams, T. D., & Fraser, W. R. (2014). Ecological sexual dimorphism and environmental variability within a community of Antarctic penguins (Genus Pygoscelis). PLOS ONE, 9(3), e90081. https://doi.org/10.1371/journal.pone.0090081",
        "Horst, A. M., Hill, A. P., & Gorman, K. B. (2020). palmerpenguins: Palmer Archipelago (Antarctica) penguin data [Veri seti]. Zenodo. https://doi.org/10.5281/zenodo.3960218",
        "IBM Corp. (2023). IBM SPSS Statistics for Windows [Bilgisayar yazılımı]. IBM Corp.",
        "Steam & Metacritic. (2026). Steam Oyunları Metascore Veri Seti (problem1_steam_metascore.csv) [Veri seti]. Steam Store & Metacritic (TidyTuesday Steam Video Games veri seti: https://raw.githubusercontent.com/rfordatascience/tidytuesday/master/data/2019/2019-07-30/video_games.csv). https://store.steampowered.com / https://www.metacritic.com",
    ]
    for r in refs:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = p.paragraph_format
        pf.line_spacing = 1.15
        pf.space_after = Pt(6)
        pf.left_indent = Cm(1.0)
        pf.first_line_indent = Cm(-1.0)
        style_run(p.add_run(r), size=10.5, color=DARK_GRAY)

    doc.save(OUT_DOCX)
    print(f"Basariyla olusturuldu: {OUT_DOCX}")


if __name__ == "__main__":
    build_document()
